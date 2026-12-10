import csv
import io
import json
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import Font


def get_base_dir() -> Path:
    """Return folder containing the .exe (Windows) or .py script (Mac/Win)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent


CONFIG_FILE = get_base_dir() / "last_used_paths.json"
DEFAULT_RAW_SHEET = "Raw_Data"

HEADERS = [
    "Sample Name",
    "Sample Info",
    "Acq. Method",
    "Time Created",
    "Peak #",
    "Retention Time (min)",
    "Width (min)",
    "Area",
    "Compound Name",
    "Data File",
]


def load_saved_state() -> dict:
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def safe_initial_dir(saved_path: str) -> str:
    if saved_path:
        p = Path(saved_path)
        folder = p if p.is_dir() else p.parent
        if folder.exists():
            return str(folder)
    return str(get_base_dir())


def read_chemstation_csv(path: Path) -> list[list[str]]:
    """Decode UTF-16 (Agilent default) or UTF-8 CSVs while preserving quoted newlines."""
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
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def find_report_pairs(
    folder: Path, include_subfolders: bool = False
) -> tuple[list[tuple[str, Path, Path]], list[str]]:
    """
    Match Report00.CSV and REPORT01.CSV case-insensitively.
    Supports both:
      - Prefixed files: '11.13.25_5TO10063.D_Report00.CSV'
      - Unprefixed files inside .D folders: '11.13.25_5TO10063.D/Report00.CSV'
    """
    # Keyed by (relative_parent_dir_lower, prefix_lower) so identically named
    # Report00.CSV files in different .D subfolders never collide.
    r00_map: dict[tuple[str, str], tuple[str, Path]] = {}
    r01_map: dict[tuple[str, str], tuple[str, Path]] = {}

    pat00 = re.compile(r"^(?:(.+)_)?report00\.csv$", re.IGNORECASE)
    pat01 = re.compile(r"^(?:(.+)_)?report01\.csv$", re.IGNORECASE)

    iterator = folder.rglob("*") if include_subfolders else folder.iterdir()

    for item in iterator:
        if not item.is_file():
            continue

        rel_parent = str(item.parent.relative_to(folder)).lower()

        m00 = pat00.match(item.name)
        if m00:
            # Use filename prefix if present; otherwise fall back to parent folder name (e.g. Sample.D)
            label = m00.group(1) if m00.group(1) else item.parent.name
            key = (rel_parent, (m00.group(1) or "").lower())
            r00_map[key] = (label, item)
            continue

        m01 = pat01.match(item.name)
        if m01:
            label = m01.group(1) if m01.group(1) else item.parent.name
            key = (rel_parent, (m01.group(1) or "").lower())
            r01_map[key] = (label, item)

    all_keys = sorted(
        set(r00_map.keys()) | set(r01_map.keys()),
        key=lambda k: natural_sort_key(f"{k[0]}/{k[1]}"),
    )

    pairs = []
    unmatched = []

    for key in all_keys:
        if key in r00_map and key in r01_map:
            label, p00 = r00_map[key]
            _, p01 = r01_map[key]
            pairs.append((label, p00, p01))
        else:
            label = r00_map[key][0] if key in r00_map else r01_map[key][0]
            missing = "REPORT01" if key in r00_map else "Report00"
            unmatched.append(f"{label} (missing {missing})")

    return pairs, unmatched


def to_number(val: str) -> float | int | str:
    cleaned = val.strip().replace(",", "")
    try:
        num = float(cleaned)
        return int(num) if num.is_integer() and "." not in cleaned else num
    except ValueError:
        return val.strip()


def extract_pair_rows(prefix: str, report00_path: Path, report01_path: Path) -> list[list]:
    """Combine metadata from Report00 with peak rows (cols 2, 4, 5) from REPORT01."""
    r00_rows = read_chemstation_csv(report00_path)
    meta = {row[0].strip(): row[1].strip() for row in r00_rows if len(row) >= 2}

    sample_name = meta.get("Sample Name", "")
    sample_info = meta.get("Sample Info", "")
    acq_method = meta.get("Acq. Method", "")
    time_created = meta.get("Results Created") or meta.get("Injection Date", "")

    r01_rows = read_chemstation_csv(report01_path)
    output_rows = []

    for row in r01_rows:
        if not row or len(row) < 5:
            continue
        peak_num = to_number(row[0])          # Col 1: Peak Number
        ret_time = to_number(row[1])          # Col 2: Retention Time
        width = to_number(row[3])             # Col 4: Peak Width
        area = to_number(row[4])              # Col 5: Area
        compound = row[6].strip() if len(row) >= 7 else ""  # Col 7: Compound Name

        output_rows.append([
            sample_name,
            sample_info,
            acq_method,
            time_created,
            peak_num,
            ret_time,
            width,
            area,
            compound,
            prefix,
        ])

    return output_rows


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
        self.target_sheet_var = tk.StringVar(value=saved.get("target_sheet", DEFAULT_RAW_SHEET))

        self._build_ui()
        self._refresh_sheet_choices(keep_current=True)
        self._update_pair_count_status()

    def _build_ui(self):
        frame = ttk.Frame(self.root, padding=16)
        frame.grid(row=0, column=0, sticky="nsew")

        # Row 0: Run CSV Folder
        ttk.Label(frame, text="Run CSV Folder:").grid(row=0, column=0, sticky="w", padx=(0, 10), pady=6)
        ttk.Entry(frame, textvariable=self.csv_dir_var, width=48, state="readonly").grid(row=0, column=1, pady=6)
        ttk.Button(frame, text="Browse...", command=self.browse_csv_dir).grid(row=0, column=2, padx=(10, 0), pady=6)

        # Row 1: Subfolder Toggle
        ttk.Checkbutton(
            frame,
            text="Search inside subfolders (e.g. grab directly from .D folders)",
            variable=self.include_subfolders_var,
            command=self.on_toggle_subfolders,
        ).grid(row=1, column=1, columnspan=2, sticky="w", pady=(0, 8))

        # Row 2: Excel Template
        ttk.Label(frame, text="Excel Template:").grid(row=2, column=0, sticky="w", padx=(0, 10), pady=6)
        ttk.Entry(frame, textvariable=self.template_var, width=48, state="readonly").grid(row=2, column=1, pady=6)
        ttk.Button(frame, text="Browse...", command=self.browse_template).grid(row=2, column=2, padx=(10, 0), pady=6)

        # Row 3: Target Raw Data Sheet
        ttk.Label(frame, text="Raw Data Sheet:").grid(row=3, column=0, sticky="w", padx=(0, 10), pady=6)
        self.sheet_combo = ttk.Combobox(
            frame,
            textvariable=self.target_sheet_var,
            values=[DEFAULT_RAW_SHEET],
            state="readonly",
            width=45,
        )
        self.sheet_combo.grid(row=3, column=1, sticky="w", pady=6)
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _e: self._save_state())

        # Row 4: Output Folder
        ttk.Label(frame, text="Save Output To:").grid(row=4, column=0, sticky="w", padx=(0, 10), pady=6)
        ttk.Entry(frame, textvariable=self.output_dir_var, width=48, state="readonly").grid(row=4, column=1, pady=6)
        ttk.Button(frame, text="Browse...", command=self.browse_output_dir).grid(row=4, column=2, padx=(10, 0), pady=6)

        # Row 5: Run Button
        ttk.Button(frame, text="Import Run & Generate Excel", command=self.run_import).grid(
            row=5, column=0, columnspan=3, pady=(16, 8)
        )

        # Row 6: Status Bar
        self.status_var = tk.StringVar(value="Ready.")
        ttk.Label(frame, textvariable=self.status_var).grid(row=6, column=0, columnspan=3, sticky="w")

    def _save_state(self):
        data = {
            "csv_dir": self.csv_dir_var.get(),
            "include_subfolders": self.include_subfolders_var.get(),
            "template_path": self.template_var.get(),
            "output_dir": self.output_dir_var.get(),
            "target_sheet": self.target_sheet_var.get(),
        }
        CONFIG_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")

    def _update_pair_count_status(self):
        folder_str = self.csv_dir_var.get()
        if folder_str and Path(folder_str).is_dir():
            pairs, _ = find_report_pairs(Path(folder_str), self.include_subfolders_var.get())
            mode = "including subfolders" if self.include_subfolders_var.get() else "top folder only"
            self.status_var.set(f"Found {len(pairs)} Report00/REPORT01 pair(s) ({mode}).")

    def on_toggle_subfolders(self):
        self._save_state()
        self._update_pair_count_status()

    def _refresh_sheet_choices(self, keep_current: bool = False):
        choices = [DEFAULT_RAW_SHEET]
        tpl = self.template_var.get()
        if tpl and Path(tpl).is_file():
            try:
                wb = openpyxl.load_workbook(tpl, read_only=True)
                sheet_names = list(wb.sheetnames)
                wb.close()
                choices = sheet_names + ([DEFAULT_RAW_SHEET] if DEFAULT_RAW_SHEET not in sheet_names else [])
            except Exception:
                pass

        self.sheet_combo["values"] = choices
        if not keep_current or self.target_sheet_var.get() not in choices:
            self.target_sheet_var.set(DEFAULT_RAW_SHEET if DEFAULT_RAW_SHEET in choices else choices[0])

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

    def run_import(self):
        csv_dir = Path(self.csv_dir_var.get()) if self.csv_dir_var.get() else None
        template_path = Path(self.template_var.get()) if self.template_var.get() else None
        output_dir = Path(self.output_dir_var.get()) if self.output_dir_var.get() else None
        target_sheet = self.target_sheet_var.get().strip() or DEFAULT_RAW_SHEET
        include_sub = self.include_subfolders_var.get()

        if not csv_dir or not csv_dir.is_dir():
            messagebox.showerror("Missing CSV Folder", "Please browse and select a valid run CSV folder.")
            return
        if not template_path or not template_path.is_file():
            messagebox.showerror("Missing Template", "Please browse and select a valid Excel template.")
            return
        if not output_dir or not output_dir.is_dir():
            messagebox.showerror("Missing Output Folder", "Please browse and select a valid output folder.")
            return

        pairs, unmatched = find_report_pairs(csv_dir, include_subfolders=include_sub)
        if not pairs:
            hint = "" if include_sub else "\n\nTip: Try checking 'Search inside subfolders'."
            messagebox.showerror(
                "No Pairs Found",
                f"No matching Report00 / REPORT01 CSV pairs were found in:\n{csv_dir}{hint}",
            )
            return

        self._save_state()

        try:
            self.status_var.set(f"Importing {len(pairs)} sample set(s)...")
            self.root.update_idletasks()

            all_rows = []
            for prefix, p00, p01 in pairs:
                all_rows.extend(extract_pair_rows(prefix, p00, p01))

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_path = output_dir / f"{csv_dir.name}_{template_path.stem}_{timestamp}{template_path.suffix}"
            shutil.copyfile(template_path, output_path)

            keep_vba = template_path.suffix.lower() == ".xlsm"
            wb = openpyxl.load_workbook(output_path, keep_vba=keep_vba)

            if target_sheet in wb.sheetnames:
                ws = wb[target_sheet]
                if ws.max_row > 0:
                    ws.delete_rows(1, ws.max_row)
            else:
                ws = wb.create_sheet(title=target_sheet)

            ws.append(HEADERS)
            bold_font = Font(bold=True)
            for col_idx in range(1, len(HEADERS) + 1):
                ws.cell(row=1, column=col_idx).font = bold_font

            for data_row in all_rows:
                ws.append(data_row)

            wb.save(output_path)
            self.status_var.set(f"Done! Imported {len(pairs)} sets ({len(all_rows)} peak rows).")

            summary = (
                f"Imported {len(pairs)} sample set(s) ({len(all_rows)} total peak rows) "
                f"into sheet '{target_sheet}'.\n\nSaved to:\n{output_path}"
            )
            if unmatched:
                summary += "\n\nSkipped incomplete file(s):\n• " + "\n• ".join(unmatched[:8])
            messagebox.showinfo("Import Complete", summary)

        except Exception as e:
            self.status_var.set("Error during import.")
            messagebox.showerror("Error", str(e))


if __name__ == "__main__":
    root = tk.Tk()
    app = ChemStationImporterApp(root)
    root.mainloop()