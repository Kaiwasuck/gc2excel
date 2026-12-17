"""
Wax Extraction Excel template importer.

- Reads Agilent ChemStation Report00 / REPORT01 CSV pairs
- Matches peaks against target retention times stored in an Excel template
- Sorts calibration/spike/control standards to user-designated cells
- writes three sheets:
    * Data(original template sheet)
    * Shift_Patterns                    RT shift diagnostics and quality flags across all runs
    * Raw_Data                          every peak from every sample
"""

import csv
import io
import json
import re
import shutil
import sys
import tkinter as tk
from copy import copy
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.formula.translate import Translator
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.cell import coordinate_to_tuple


# ==============================================================================
# CONFIGURATION & DEFAULTS
# ==============================================================================
def get_base_dir() -> Path:
    """Folder of the script, or of the .exe when frozen (e.g. PyInstaller)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


CONFIG_FILE = get_base_dir() / "last_used_paths.json"

DEFAULT_PROCESSING_SHEET = "Data Processing"
DEFAULT_RAW_SHEET = "Raw_Data"
SHIFT_SHEET_NAME = "Shift_Patterns"

# Default GUI cell inputs
DEFAULT_RT_CELLS = "D4, E4, F4"
DEFAULT_CAL_START_CELL = "D8"       # cal1 -> D8:F8, cal2 -> D9:F9, ..., cal9 -> D16:F16
DEFAULT_SPIKE_CELL = "D22"          # spike -> D22:F22
DEFAULT_CONTROL_CELL = "D18"        # control -> D23:F23 (leave blank to skip)
DEFAULT_SAMPLE_START_CELL = "B30"   # Sample Info in B30, areas in C30:E30+
DEFAULT_TEMPLATE_DATA_ROWS = 8      # Pre-existing blank rows before formulas/totals shift down
STYLE_COPY_LAST_COLUMN = 26         # Columns A..Z for style & formula translation

# --- Sample classification & filtering rules (case-insensitive) ----------------
# Matches cal1, cal1-1, cal1_2, cal 2-3, etc.
# Group 1 = level (e.g. 1), Group 2 = optional replicate (e.g. 1..4)
CAL_PATTERN = re.compile(r"(?:^|[^a-z0-9])cal[\s_-]*(\d+)(?:[\s_-]*(\d+))?(?:$|[^a-z0-9])",re.IGNORECASE)
SPIKE_PATTERN = re.compile(r"(?:^|[^a-z0-9])(?:spike|spk)[\s_-]*\d*(?:$|[^a-z0-9])", re.IGNORECASE)
CONTROL_PATTERN = re.compile(r"(?:^|[^a-z0-9])(?:control|ctrl)[\s_-]*\d*(?:$|[^a-z0-9])", re.IGNORECASE)
EXCLUDE_PATTERN = re.compile(r"(?:^|[^a-z0-9])blank\d*(?:$|[^a-z0-9])", re.IGNORECASE)

# --- Matching & flagging thresholds (minutes) ----------------------------------
RT_TOLERANCE = 0.10
MAX_STEP_JUMP = 0.03
MAX_SPACING_DRIFT = 0.03
DIRECTION_DEADBAND = 0.005

SHIFT_FLAG_COLUMN = 7  # Column G: "Flags / Alerts"
FLAG_OK_TEXT = "OK"
MAX_UNMATCHED_SHOWN = 8

RAW_HEADERS = [
    "Sample Name",
    "Sample Info",
    "Acq. Method",
    "Time Created",
    "Retention Time (min)",
    "Width (min)",
    "Area",
    "Peak #",
    "Compound Name",
    "Data File",
]

FILL_WARN = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
FILL_ALERT = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
FILL_OK = PatternFill(start_color="D1E7DD", end_color="D1E7DD", fill_type="solid")
BOLD = Font(bold=True)


# ==============================================================================
# DATA MODELS
# ==============================================================================
@dataclass
class CellLayout:
    """User inputted Template Cell Locations"""
    rt_cells: list[str]
    cal_start: tuple[int, int]        # (row, col) for cal1
    spike_start: tuple[int, int] | None
    control_start: tuple[int, int] | None
    sample_start: tuple[int, int]     # (row, col) for sample name; areas start at col + 1
    template_data_rows: int


@dataclass
class Peak:
    number: int
    rt: float
    width: float
    area: float
    compound: str


@dataclass
class Sample:
    prefix: str
    name: str
    info: str
    acq_method: str
    time_created: str
    peaks: list[Peak]

    @property
    def display_info(self) -> str:
        return self.info or self.name

    @property
    def real_peaks(self) -> list[Peak]:
        return [p for p in self.peaks if p.area > 0 or p.width > 0]

    @property
    def role(self) -> str:
        """Classify as 'cal<level>-<rep>' / 'cal<level>', 'spike', 'control', 'excluded', or 'sample'."""
        if not self.info.strip() and not self.name.strip():
            return "excluded"

        search_text = f"{self.info} {self.name} {self.prefix}"
        cal_match = CAL_PATTERN.search(search_text)
        if cal_match:
            level = int(cal_match.group(1))
            rep = int(cal_match.group(2)) if cal_match.group(2) else None
            return f"cal{level}-{rep}" if rep is not None else f"cal{level}"
        if SPIKE_PATTERN.search(search_text):
            return "spike"
        if CONTROL_PATTERN.search(search_text):
            return "control"
        if EXCLUDE_PATTERN.search(search_text):
            return "excluded"
        return "sample"


@dataclass
class TargetMatch:
    peak: Peak | None = None
    shift: float | None = None
    candidate_count: int = 0
    note: str = "None"


@dataclass
class ProcessedSample:
    role: str
    display_info: str
    areas: list[float | None]
    multi_peak_targets: list[int]
    flags: list[str]


@dataclass
class ImportRequest:
    csv_dir: Path
    template_path: Path
    output_dir: Path
    proc_sheet: str
    raw_sheet: str
    layout: CellLayout
    pairs: list[tuple[str, Path, Path]]
    unmatched: list[str]


# ==============================================================================
# SAVED GUI STATE & CELL PARSING
# ==============================================================================
def load_saved_state() -> dict:
    if not CONFIG_FILE.exists():
        return {}
    try:
        return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def safe_initial_dir(saved_path: str) -> str:
    if saved_path:
        path = Path(saved_path)
        folder = path if path.is_dir() else path.parent
        if folder.exists():
            return str(folder)
    return str(get_base_dir())


def parse_single_cell(ref: str, label: str, optional: bool = False) -> tuple[int, int] | None:
    """ Cleans up cells into readable format """
    cleaned = ref.strip().upper().replace("$", "")
    if not cleaned:
        if optional:
            return None
        raise ValueError(f"'{label}' cannot be blank. Enter a cell like D8 or C30.")
    try:
        return coordinate_to_tuple(cleaned)
    except Exception as exc:
        raise ValueError(f"Invalid Excel cell '{ref}' for '{label}'.") from exc


def parse_cell_list(raw: str, label: str) -> list[str]:
    """ Break up the excel cell input into readable format """
    cells = [text.strip().upper().replace("$", "") for text in re.split(r"[,;\s]+", raw.strip()) if text.strip()]
    if not cells:
        raise ValueError(f"'{label}' cannot be blank. Separate cells with commas like: D4, E4, F4")
    for c in cells:
        try:
            coordinate_to_tuple(c)
        except Exception as exc:
            raise ValueError(f"Invalid Excel cell '{c}' in '{label}'.") from exc
    return cells


# ==============================================================================
# CSV DISCOVERY & PARSING
# ==============================================================================
REPORT00_PATTERN = re.compile(r"^(?:(.+)_)?report00\.csv$", re.IGNORECASE)
REPORT01_PATTERN = re.compile(r"^(?:(.+)_)?report01\.csv$", re.IGNORECASE)
PairKey = tuple[str, str]


def read_chemstation_csv(path: Path) -> list[list[str]]:
    raw = path.read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("latin-1")
    return list(csv.reader(io.StringIO(text, newline="")))


def natural_sort_key(text: str) -> list:
    return [int(inputText) if inputText.isdigit() else inputText.lower() for inputText in re.split(r"(\d+)", text)]


def to_float(value: str) -> float:
    return float(value.strip().replace(",", ""))


def _match_report_file(
    item: Path, folder: Path, pattern: re.Pattern
) -> tuple[PairKey, tuple[str, Path]] | None:
    match = pattern.match(item.name)
    if not match:
        return None
    prefix = match.group(1) or ""
    label = prefix or item.parent.name
    rel_parent = str(item.parent.relative_to(folder)).lower()
    return (rel_parent, prefix.lower()), (label, item)


def find_report_pairs(
    folder: Path, include_subfolders: bool = False
) -> tuple[list[tuple[str, Path, Path]], list[str]]:
    report00_files: dict[PairKey, tuple[str, Path]] = {}
    report01_files: dict[PairKey, tuple[str, Path]] = {}

    items = folder.rglob("*") if include_subfolders else folder.iterdir()
    for item in items:
        if not item.is_file():
            continue
        for pattern, bucket in ((REPORT00_PATTERN, report00_files), (REPORT01_PATTERN, report01_files)):
            found = _match_report_file(item, folder, pattern)
            if found:
                key, value = found
                bucket[key] = value
                break

    all_keys = sorted(
        report00_files.keys() | report01_files.keys(),
        key=lambda key: natural_sort_key(f"{key[0]}/{key[1]}"),
    )

    pairs: list[tuple[str, Path, Path]] = []
    unmatched: list[str] = []
    for key in all_keys:
        has_00, has_01 = key in report00_files, key in report01_files
        if has_00 and has_01:
            label, path00 = report00_files[key]
            pairs.append((label, path00, report01_files[key][1]))
        else:
            label = (report00_files if has_00 else report01_files)[key][0]
            missing = "REPORT01" if has_00 else "Report00"
            unmatched.append(f"{label} (missing {missing})")

    return pairs, unmatched


def parse_sample_pair(prefix: str, report00_path: Path, report01_path: Path) -> Sample:
    metadata_rows = read_chemstation_csv(report00_path)
    meta = {row[0].strip(): row[1].strip() for row in metadata_rows if len(row) >= 2}

    peaks = []
    for row in read_chemstation_csv(report01_path):
        if len(row) < 5:
            continue
        peaks.append(Peak(
            number=int(float(row[0].strip())),
            rt=to_float(row[1]),
            width=to_float(row[3]),
            area=to_float(row[4]),
            compound=row[6].strip() if len(row) >= 7 else "",
        ))

    return Sample(
        prefix=prefix,
        name=meta.get("Sample Name", ""),
        info=meta.get("Sample Info", ""),
        acq_method=meta.get("Acq. Method", ""),
        time_created=meta.get("Results Created") or meta.get("Injection Date", ""),
        peaks=peaks,
    )


# ==============================================================================
# PEAK MATCHING & SHIFT ANALYSIS
# ==============================================================================
def find_target_match(peaks: list[Peak], target_rt: float) -> TargetMatch:
    candidates = sorted(
        (p for p in peaks if abs(p.rt - target_rt) <= RT_TOLERANCE),
        key=lambda p: abs(p.rt - target_rt),
    )
    if not candidates:
        return TargetMatch()

    chosen = candidates[0]
    if len(candidates) == 1:
        note = "OK (1 peak)"
    else:
        details = "; ".join(f"RT={p.rt:.4f} (Area={p.area:.1f})" for p in candidates)
        note = f"{len(candidates)} peaks: {details}"

    return TargetMatch(
        peak=chosen,
        shift=chosen.rt - target_rt,
        candidate_count=len(candidates),
        note=note,
    )


def shift_change_flags(label: str, shift: float, prev_shift: float) -> list[str]:
    """ detect if a shift occurred in the retention times """
    flags = []
    step = shift - prev_shift
    if abs(step) > MAX_STEP_JUMP:
        flags.append(f"SHIFT_STEP_JUMP[{label}: {step:+.4f} min]")

    reversed_direction = (
        (prev_shift > DIRECTION_DEADBAND and shift < -DIRECTION_DEADBAND)
        or (prev_shift < -DIRECTION_DEADBAND and shift > DIRECTION_DEADBAND)
    )
    if reversed_direction:
        flags.append(f"SHIFT_DIRECTION_REVERSAL[{label}: {prev_shift:+.4f} -> {shift:+.4f}]")
    return flags


def target_flags(label: str, match: TargetMatch) -> list[str]:
    if match.peak is None:
        return [f"NO_PEAK_FOUND[{label}]"]
    if match.candidate_count > 1:
        return [f"MULTIPLE_PEAKS_IN_WINDOW[{label}: {match.candidate_count} peaks]"]
    return []


def round_or_blank(value: float | None, digits: int):
    return round(value, digits) if value is not None else ""


def format_role_label(role: str) -> str:
    if role.startswith("cal"):
        return f"Cal {role[3:]}"
    if role == "spike":
        return "Spike"
    if role == "control":
        return "Control"
    if role == "excluded":
        return "Filtered (Blank)"
    return "Sample"


def build_shift_row(
    run_order: int,
    sample: Sample,
    flags: list[str],
    matches: list[TargetMatch],
    spacings: list[float | None],
) -> list:
    row = [
        run_order,
        format_role_label(sample.role),
        sample.prefix,
        sample.name,
        sample.info,
        sample.time_created,
        FLAG_OK_TEXT if not flags else " | ".join(flags),
    ]
    for match in matches:
        peak = match.peak
        row.extend([
            round_or_blank(peak.rt if peak else None, 5),
            round_or_blank(match.shift, 5),
            round_or_blank(peak.width if peak else None, 5),
            round_or_blank(peak.area if peak else None, 3),
            match.note,
        ])
    row.extend(round_or_blank(spacing, 5) for spacing in spacings)
    return row


def match_peaks_and_analyze_shifts(
    samples: list[Sample], target_rts: list[float]
) -> tuple[list[ProcessedSample], list[list]]:
    processed: list[ProcessedSample] = []
    shift_rows: list[list] = []

    prev_shifts: list[float | None] = [None] * len(target_rts)
    prev_spacings: list[float | None] = [None] * max(0, len(target_rts) - 1)

    for run_order, sample in enumerate(samples, start=1):
        role = sample.role
        real_peaks = sample.real_peaks
        flags: list[str] = []
        matches: list[TargetMatch] = []
        multi_peak_targets: list[int] = []

        for t_idx, target in enumerate(target_rts):
            label = f"T{t_idx + 1}({target:.3f})"
            match = find_target_match(real_peaks, target)
            matches.append(match)

            if role == "control":
                # Control should be clean: flag if ANY peak is found in the window
                if match.peak is not None:
                    flags.append(
                        f"UNEXPECTED_PEAK_IN_CONTROL[{label}: RT={match.peak.rt:.4f}, Area={match.peak.area:.1f}]"
                    )
                continue  # Don't run shift/spacing checks against a control

            if role != "excluded":
                flags.extend(target_flags(label, match))

            if match.peak is None:
                continue
            if match.candidate_count > 1:
                multi_peak_targets.append(t_idx)

            prev_shift = prev_shifts[t_idx]
            if prev_shift is not None:
                flags.extend(shift_change_flags(label, match.shift, prev_shift))
            prev_shifts[t_idx] = match.shift

        spacings: list[float | None] = []
        for s_idx in range(len(target_rts) - 1):
            peak_a, peak_b = matches[s_idx].peak, matches[s_idx + 1].peak
            if peak_a is None or peak_b is None:
                spacings.append(None)
                continue

            spacing = peak_b.rt - peak_a.rt
            spacings.append(spacing)
            prev_spacing = prev_spacings[s_idx]
            if prev_spacing is not None:
                drift = spacing - prev_spacing
                if abs(drift) > MAX_SPACING_DRIFT:
                    flags.append(f"SPACING_DRIFT[T{s_idx + 2}-T{s_idx + 1}: {drift:+.4f} min]")
            prev_spacings[s_idx] = spacing

        processed.append(ProcessedSample(
            role=role,
            display_info=sample.display_info,
            areas=[m.peak.area if m.peak else None for m in matches],
            multi_peak_targets=multi_peak_targets,
            flags=flags,
        ))
        shift_rows.append(build_shift_row(run_order, sample, flags, matches, spacings))

    return processed, shift_rows


# ==============================================================================
# EXCEL HELPERS
# ==============================================================================
def copy_row_style(ws, src_row: int, dst_row: int, min_col: int = 1, max_col: int = STYLE_COPY_LAST_COLUMN):
    """Copy cell formatting AND translate formulas from src_row onto dst_row."""
    src_height = ws.row_dimensions[src_row].height
    if src_height is not None:
        ws.row_dimensions[dst_row].height = src_height

    for col in range(min_col, max_col + 1):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)

        if src.has_style:
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format

        if isinstance(src.value, str) and src.value.startswith("="):
            dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate)


def insert_rows_preserving_merges(ws, insert_at: int, amount: int, template_row: int):
    if amount <= 0:
        return

    merges_below = []
    template_merges = []
    for merged in list(ws.merged_cells.ranges):
        if merged.min_row >= insert_at:
            merges_below.append((merged.min_row, merged.min_col, merged.max_row, merged.max_col))
            ws.unmerge_cells(str(merged))
        elif merged.min_row == template_row and merged.max_row == template_row:
            template_merges.append((merged.min_col, merged.max_col))

    ws.insert_rows(insert_at, amount=amount)

    for min_row, min_col, max_row, max_col in merges_below:
        ws.merge_cells(
            start_row=min_row + amount,
            start_column=min_col,
            end_row=max_row + amount,
            end_column=max_col,
        )

    for new_row in range(insert_at, insert_at + amount):
        copy_row_style(ws, template_row, new_row, min_col=1, max_col=STYLE_COPY_LAST_COLUMN)
        for min_col, max_col in template_merges:
            ws.merge_cells(start_row=new_row, start_column=min_col, end_row=new_row, end_column=max_col)


def write_cell_safe(ws, row: int, column: int, value=None, fill=None):
    cell = ws.cell(row=row, column=column)
    if isinstance(cell, MergedCell):
        raise ValueError(
            f"Cell {cell.coordinate} on '{ws.title}' is merged! "
            f"Check your configured start cells / TEMPLATE_DATA_ROWS."
        )
    if value is not None:
        cell.value = value
    if fill is not None:
        cell.fill = fill


def get_or_create_blank_sheet(wb, title: str):
    if title not in wb.sheetnames:
        return wb.create_sheet(title=title)
    ws = wb[title]
    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row)
    return ws


def append_header_row(ws, headers: list[str]):
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        ws.cell(row=1, column=col).font = BOLD


def read_target_rts(template_path: Path, sheet_name: str, rt_cells: list[str]) -> list[float]:
    wb = openpyxl.load_workbook(template_path, data_only=True, read_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise KeyError(f"Sheet '{sheet_name}' was not found in '{template_path.name}'.")
        ws = wb[sheet_name]

        target_rts = []
        for cell_ref in rt_cells:
            value = ws[cell_ref].value
            if not isinstance(value, (int, float)):
                raise ValueError(
                    f"Cell {sheet_name}!{cell_ref} must contain a numeric Retention Time (found: {value!r})."
                )
            target_rts.append(float(value))
        return target_rts
    finally:
        wb.close()


def build_shift_headers(rt_cells: list[str], target_rts: list[float]) -> list[str]:
    headers = [
        "Run Order",
        "Sample Role",
        "Data File",
        "Sample Name",
        "Sample Info",
        "Time Created",
        "Flags / Alerts",
    ]
    for n, (cell_ref, rt) in enumerate(zip(rt_cells, target_rts), start=1):
        headers.extend([
            f"T{n} ({rt:.3f}) Ret Time (min)",
            f"T{n} Shift (min)",
            f"T{n} Width (min)",
            f"T{n} Area",
            f"T{n} Window Match",
        ])
    headers.extend(f"Spacing T{n + 1}-T{n} (min)" for n in range(1, len(target_rts)))
    return headers


# ==============================================================================
# WORKBOOK SECTIONS
# ==============================================================================
def _write_area_row(ws, row: int, start_col: int, item: ProcessedSample):
    for t_idx, area in enumerate(item.areas):
        fill = FILL_WARN if t_idx in item.multi_peak_targets else None
        write_cell_safe(
            ws,
            row,
            start_col + t_idx,
            value=area if area is not None else 0.0,
            fill=fill,
        )

def _cal_sort_key(role: str) -> tuple[int, int]:
    """Sort 'cal1-1' < 'cal1-2' < 'cal1-4' < 'cal2-1' < 'cal9-1'."""
    parts = role[3:].split("-")
    level = int(parts[0])
    rep = int(parts[1]) if len(parts) > 1 else 0
    return (level, rep)


def write_processing_sheet(
    ws, processed_samples: list[ProcessedSample], layout: CellLayout
) -> dict[str, int]:
    """Route Cal 1-1..Cal N-M (stacked from cal_start), Spike, Control, skip blanks, and write samples."""
    cal_items: list[ProcessedSample] = []
    regular_samples: list[ProcessedSample] = []
    counts = {"cal": 0, "spike": 0, "control": 0, "excluded": 0, "samples": 0}

    cal_start_row, cal_start_col = layout.cal_start
    sample_start_row, sample_name_col = layout.sample_start
    sample_area_col = sample_name_col + 1

    for item in processed_samples:
        if item.role.startswith("cal"):
            cal_items.append(item)
        elif item.role == "spike" and layout.spike_start is not None:
            _write_area_row(ws, layout.spike_start[0], layout.spike_start[1], item)
            counts["spike"] += 1
        elif item.role == "control" and layout.control_start is not None:
            _write_area_row(ws, layout.control_start[0], layout.control_start[1], item)
            counts["control"] += 1
        elif item.role == "excluded":
            counts["excluded"] += 1
        else:
            regular_samples.append(item)

    # Sort calibrations by (level, rep) and stack them downward from Cal 1 Start Cell
    cal_items.sort(key=lambda item: _cal_sort_key(item.role))
    for offset, item in enumerate(cal_items):
        _write_area_row(ws, cal_start_row + offset, cal_start_col, item)
    counts["cal"] = len(cal_items)

    counts["samples"] = len(regular_samples)

    extra_rows = max(0, len(regular_samples) - layout.template_data_rows)
    if extra_rows:
        last_template_row = sample_start_row + layout.template_data_rows - 1
        insert_rows_preserving_merges(ws, last_template_row + 1, extra_rows, last_template_row)

    for offset, item in enumerate(regular_samples):
        row = sample_start_row + offset
        write_cell_safe(ws, row, sample_name_col, value=item.display_info)
        _write_area_row(ws, row, sample_area_col, item)

    return counts

def write_shift_sheet(wb, shift_rows: list[list], rt_cells: list[str], target_rts: list[float]) -> int:
    ws = get_or_create_blank_sheet(wb, SHIFT_SHEET_NAME)
    append_header_row(ws, build_shift_headers(rt_cells, target_rts))

    flagged_count = 0
    for row in shift_rows:
        ws.append(row)
        flag_cell = ws.cell(row=ws.max_row, column=SHIFT_FLAG_COLUMN)
        if flag_cell.value == FLAG_OK_TEXT:
            flag_cell.fill = FILL_OK
        else:
            flag_cell.fill = FILL_ALERT
            flagged_count += 1
    return flagged_count


def write_raw_sheet(wb, sheet_name: str, samples: list[Sample]):
    ws = get_or_create_blank_sheet(wb, sheet_name)
    append_header_row(ws, RAW_HEADERS)

    for sample in samples:
        for peak in sample.peaks:
            ws.append([
                sample.name,
                sample.info,
                sample.acq_method,
                sample.time_created,
                peak.rt,
                peak.width,
                peak.area,
                peak.number,
                peak.compound,
                sample.prefix,
            ])


# ==============================================================================
# GUI
# ==============================================================================
class ChemStationImporterApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("ChemStation CSV -> Excel Template Importer")
        self.root.resizable(False, False)

        saved = load_saved_state()
        self.csv_dir_var = tk.StringVar(value=saved.get("csv_dir", ""))
        self.include_subfolders_var = tk.BooleanVar(value=saved.get("include_subfolders", True))
        self.template_var = tk.StringVar(value=saved.get("template_path", ""))
        self.output_dir_var = tk.StringVar(value=saved.get("output_dir", str(get_base_dir())))
        self.proc_sheet_var = tk.StringVar(value=saved.get("proc_sheet", DEFAULT_PROCESSING_SHEET))
        self.raw_sheet_var = tk.StringVar(value=saved.get("raw_sheet", DEFAULT_RAW_SHEET))

        # Configurable cell locations
        self.rt_cells_var = tk.StringVar(value=saved.get("rt_cells", DEFAULT_RT_CELLS))
        self.cal_start_var = tk.StringVar(value=saved.get("cal_start_cell", DEFAULT_CAL_START_CELL))
        self.spike_cell_var = tk.StringVar(value=saved.get("spike_cell", DEFAULT_SPIKE_CELL))
        self.control_cell_var = tk.StringVar(value=saved.get("control_cell", DEFAULT_CONTROL_CELL))
        self.sample_start_var = tk.StringVar(value=saved.get("sample_start_cell", DEFAULT_SAMPLE_START_CELL))
        self.template_rows_var = tk.StringVar(
            value=str(saved.get("template_data_rows", DEFAULT_TEMPLATE_DATA_ROWS))
        )

        self.status_var = tk.StringVar(value="Ready.")

        self._build_ui()
        self._refresh_sheet_choices(keep_current=True)
        self._update_pair_count_status()

    # ---- UI construction ------------------------------------------------------
    def _build_ui(self):
        frame = ttk.Frame(self.root, padding=16)
        frame.grid(row=0, column=0, sticky="nsew")

        self._add_path_row(frame, 0, "Run CSV Folder:", self.csv_dir_var, self.browse_csv_dir)

        ttk.Checkbutton(frame, text="Search inside subfolders",
            variable=self.include_subfolders_var, command=self.on_toggle_subfolders,
        ).grid(row=1, column=1, columnspan=2, sticky="w", pady=(0, 8))

        self._add_path_row(frame, 2, "Excel Template:", self.template_var, self.browse_template)
        self.proc_combo = self._add_sheet_combo(
            frame, 3, "Data Processing Sheet:", self.proc_sheet_var, DEFAULT_PROCESSING_SHEET
        )
        self.raw_combo = self._add_sheet_combo(
            frame, 4, "Raw Data Sheet:", self.raw_sheet_var, DEFAULT_RAW_SHEET
        )
        self._add_path_row(frame, 5, "Save Output To:", self.output_dir_var, self.browse_output_dir)

        # ---- Cell mapping section ---------------------------------------------
        cell_box = ttk.LabelFrame(frame, text="Template Cell Mapping", padding=10)
        cell_box.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(12, 6))

        ttk.Label(cell_box, text="Peak Ret Time Cells:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(cell_box, textvariable=self.rt_cells_var, width=18).grid(row=0, column=1, sticky="w", pady=4)

        ttk.Label(cell_box, text="Cal 1 Start Cell (stacks down):").grid(row=0, column=2, sticky="w", padx=(16, 8), pady=4)
        ttk.Entry(cell_box, textvariable=self.cal_start_var, width=10).grid(row=0, column=3, sticky="w", pady=4)

        ttk.Label(cell_box, text="Spike Start Cell:").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(cell_box, textvariable=self.spike_cell_var, width=18).grid(row=1, column=1, sticky="w", pady=4)

        ttk.Label(cell_box, text="Control Start Cell (optional):").grid(row=1, column=2, sticky="w", padx=(16, 8), pady=4)
        ttk.Entry(cell_box, textvariable=self.control_cell_var, width=10).grid(row=1, column=3, sticky="w", pady=4)

        ttk.Label(cell_box, text="Samples Start Cell (Name):").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(cell_box, textvariable=self.sample_start_var, width=18).grid(row=2, column=1, sticky="w", pady=4)

        ttk.Label(cell_box, text="Pre-built Sample Rows:").grid(row=2, column=2, sticky="w", padx=(16, 8), pady=4)
        ttk.Entry(cell_box, textvariable=self.template_rows_var, width=10).grid(row=2, column=3, sticky="w", pady=4)

        ttk.Button(frame, text="Import Run & Generate Excel", command=self.run_import).grid(
            row=7, column=0, columnspan=3, pady=(14, 8)
        )
        ttk.Label(frame, textvariable=self.status_var).grid(row=8, column=0, columnspan=3, sticky="w")

    @staticmethod
    def _add_path_row(frame, row: int, label: str, variable: tk.StringVar, browse_command):
        ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", padx=(0, 10), pady=6)
        ttk.Entry(frame, textvariable=variable, width=52, state="readonly").grid(row=row, column=1, pady=6)
        ttk.Button(frame, text="Browse...", command=browse_command).grid(
            row=row, column=2, padx=(10, 0), pady=6
        )

    def _add_sheet_combo(
        self, frame, row: int, label: str, variable: tk.StringVar, default_sheet: str
    ) -> ttk.Combobox:
        ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", padx=(0, 10), pady=6)
        combo = ttk.Combobox(frame, textvariable=variable, values=[default_sheet], state="readonly", width=49)
        combo.grid(row=row, column=1, sticky="w", pady=6)
        combo.bind("<<ComboboxSelected>>", lambda _event: self._save_state())
        return combo

    # ---- State & status -------------------------------------------------------
    def _save_state(self):
        data = {
            "csv_dir": self.csv_dir_var.get(),
            "include_subfolders": self.include_subfolders_var.get(),
            "template_path": self.template_var.get(),
            "output_dir": self.output_dir_var.get(),
            "proc_sheet": self.proc_sheet_var.get(),
            "raw_sheet": self.raw_sheet_var.get(),
            "rt_cells": self.rt_cells_var.get().strip(),
            "cal_start_cell": self.cal_start_var.get().strip(),
            "spike_cell": self.spike_cell_var.get().strip(),
            "control_cell": self.control_cell_var.get().strip(),
            "sample_start_cell": self.sample_start_var.get().strip(),
            "template_data_rows": self.template_rows_var.get().strip(),
        }
        CONFIG_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")

    def _set_status(self, message: str):
        self.status_var.set(message)
        self.root.update_idletasks()

    def _update_pair_count_status(self):
        folder = self.csv_dir_var.get()
        if not (folder and Path(folder).is_dir()):
            return
        include_sub = self.include_subfolders_var.get()
        pairs, _ = find_report_pairs(Path(folder), include_sub)
        mode = "including subfolders" if include_sub else "top folder only"
        self.status_var.set(f"Found {len(pairs)} Report00/REPORT01 pair(s) ({mode}).")

    def on_toggle_subfolders(self):
        self._save_state()
        self._update_pair_count_status()

    def _refresh_sheet_choices(self, keep_current: bool = False):
        sheet_names = self._read_template_sheet_names()
        proc_choices = sheet_names or [DEFAULT_PROCESSING_SHEET]
        raw_choices = sheet_names + ([DEFAULT_RAW_SHEET] if DEFAULT_RAW_SHEET not in sheet_names else [])
        self._update_combo(self.proc_combo, self.proc_sheet_var, proc_choices, DEFAULT_PROCESSING_SHEET, keep_current)
        self._update_combo(self.raw_combo, self.raw_sheet_var, raw_choices, DEFAULT_RAW_SHEET, keep_current)

    def _read_template_sheet_names(self) -> list[str]:
        template = self.template_var.get()
        if not (template and Path(template).is_file()):
            return []
        try:
            wb = openpyxl.load_workbook(template, read_only=True)
            names = list(wb.sheetnames)
            wb.close()
            return names
        except Exception:
            return []

    @staticmethod
    def _update_combo(combo, variable, choices: list[str], default: str, keep_current: bool):
        combo["values"] = choices
        if keep_current and variable.get() in choices:
            return
        variable.set(default if default in choices else choices[0])

    # ---- Browse buttons -------------------------------------------------------
    def browse_csv_dir(self):
        folder = filedialog.askdirectory(
            title="Select Run Folder (Flat CSV Folder or Parent Run Folder with .D Subfolders)",
            initialdir=safe_initial_dir(self.csv_dir_var.get()),
        )
        if folder:
            self.csv_dir_var.set(folder)
            self._save_state()
            self._update_pair_count_status()

    def browse_template(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel Template",
            initialdir=safe_initial_dir(self.template_var.get()),
            filetypes=[("Excel Workbook", "*.xlsx"), ("Macro-Enabled Workbook", "*.xlsm"), ("All Files", "*.*")],
        )
        if file_path:
            self.template_var.set(file_path)
            self._refresh_sheet_choices(keep_current=True)
            self._save_state()

    def browse_output_dir(self):
        folder = filedialog.askdirectory(
            title="Select Folder to Save Populated Excel File",
            initialdir=safe_initial_dir(self.output_dir_var.get()),
        )
        if folder:
            self.output_dir_var.set(folder)
            self._save_state()

    # ---- Import ---------------------------------------------------------------
    def run_import(self):
        request = self._collect_request()
        if request is None:
            return

        self._save_state()
        try:
            self._set_status(f"Processing {len(request.pairs)} sample set(s)...")
            self._perform_import(request)
        except Exception as error:
            self.status_var.set("Error during import.")
            messagebox.showerror("Error", str(error))

    def _collect_request(self) -> ImportRequest | None:
        csv_dir = self._path_from(self.csv_dir_var)
        template_path = self._path_from(self.template_var)
        output_dir = self._path_from(self.output_dir_var)
        proc_sheet = self.proc_sheet_var.get().strip()
        raw_sheet = self.raw_sheet_var.get().strip() or DEFAULT_RAW_SHEET
        include_sub = self.include_subfolders_var.get()

        if not csv_dir or not csv_dir.is_dir():
            messagebox.showerror("Missing CSV Folder", "Please browse and select a valid run CSV folder.")
            return None
        if not template_path or not template_path.is_file():
            messagebox.showerror("Missing Template", "Please browse and select a valid Excel template.")
            return None
        if not output_dir or not output_dir.is_dir():
            messagebox.showerror("Missing Output Folder", "Please browse and select a valid output folder.")
            return None
        if proc_sheet == raw_sheet:
            messagebox.showerror("Sheet Conflict", "Data Processing Sheet and Raw Data Sheet must be different tabs.")
            return None

        try:
            rt_cells = parse_cell_list(self.rt_cells_var.get(), "Peak Ret Time Cells")
            cal_start = parse_single_cell(self.cal_start_var.get(), "Cal 1 Start Cell")
            spike_start = parse_single_cell(self.spike_cell_var.get(), "Spike Start Cell", optional=True)
            control_start = parse_single_cell(self.control_cell_var.get(), "Control Start Cell", optional=True)
            sample_start = parse_single_cell(self.sample_start_var.get(), "Samples Start Cell")
            template_data_rows = int(self.template_rows_var.get().strip() or "0")
            if template_data_rows < 0:
                raise ValueError("Pre-built Sample Rows must be 0 or greater.")
        except ValueError as err:
            messagebox.showerror("Invalid Cell Mapping", str(err))
            return None

        layout = CellLayout(
            rt_cells=rt_cells,
            cal_start=cal_start,
            spike_start=spike_start,
            control_start=control_start,
            sample_start=sample_start,
            template_data_rows=template_data_rows,
        )

        pairs, unmatched = find_report_pairs(csv_dir, include_subfolders=include_sub)
        if not pairs:
            hint = "" if include_sub else "\n\nTip: Try checking 'Search inside subfolders'."
            messagebox.showerror(
                "No Pairs Found",
                f"No matching Report00 / REPORT01 CSV pairs were found in:\n{csv_dir}{hint}",
            )
            return None

        return ImportRequest(csv_dir, template_path, output_dir, proc_sheet, raw_sheet, layout, pairs, unmatched)

    @staticmethod
    def _path_from(variable: tk.StringVar) -> Path | None:
        value = variable.get()
        return Path(value) if value else None

    def _perform_import(self, request: ImportRequest):
        target_rts = read_target_rts(request.template_path, request.proc_sheet, request.layout.rt_cells)

        samples = [parse_sample_pair(prefix, p00, p01) for prefix, p00, p01 in request.pairs]
        processed, shift_rows = match_peaks_and_analyze_shifts(samples, target_rts)

        output_path = self._create_output_copy(request)
        keep_vba = request.template_path.suffix.lower() == ".xlsm"
        wb = openpyxl.load_workbook(output_path, keep_vba=keep_vba)

        counts = write_processing_sheet(wb[request.proc_sheet], processed, request.layout)
        flagged_count = write_shift_sheet(wb, shift_rows, request.layout.rt_cells, target_rts)
        write_raw_sheet(wb, request.raw_sheet, samples)
        wb.save(output_path)

        self.status_var.set(
            f"Done! {counts['samples']} samples, {counts['cal']} cals, "
            f"{counts['spike']} spike, {counts['control']} ctrl ({flagged_count} flagged)."
        )
        messagebox.showinfo(
            "Import Complete",
            self._build_summary(request, counts, target_rts, flagged_count, output_path),
        )

    @staticmethod
    def _create_output_copy(request: ImportRequest) -> Path:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        template = request.template_path
        output_path = request.output_dir / f"{request.csv_dir.name}_{template.stem}_{timestamp}{template.suffix}"
        shutil.copyfile(template, output_path)
        return output_path

    @staticmethod
    def _build_summary(
        request: ImportRequest,
        counts: dict[str, int],
        target_rts: list[float],
        flagged_count: int,
        output_path: Path,
    ) -> str:
        rt_list = ", ".join(f"{rt:.3f}" for rt in target_rts)
        summary = (
            f"Processed sequence using target RTs {rt_list} (±{RT_TOLERANCE} min):\n\n"
            f"• Calibrations written starting at {request.cal_start_cell if hasattr(request, 'cal_start_cell') else 'configured cell'}: "
            f"{counts['cal']} standard(s)\n"
            f"• Spike written: {counts['spike']} standard(s)\n"
            f"• Control written: {counts['control']} standard(s)\n"
            f"• Samples written: {counts['samples']} sample(s)\n"
            f"• Blanks filtered out: {counts['excluded']}\n"
            f"• Shift diagnostics & flags on '{SHIFT_SHEET_NAME}': {flagged_count} injection(s) flagged\n\n"
            f"Saved to:\n{output_path}"
        )
        if request.unmatched:
            skipped = "\n• ".join(request.unmatched[:MAX_UNMATCHED_SHOWN])
            summary += f"\n\nSkipped incomplete file(s):\n• {skipped}"
        return summary


if __name__ == "__main__":
    root = tk.Tk()
    app = ChemStationImporterApp(root)
    root.mainloop()