from __future__ import annotations

import importlib.util
import json
import os
import re
import subprocess
import sys
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

# Exact third-party packages required by Part A, B, C, and D:
# (import_name, pip_package_name)
REQUIRED_PACKAGES: list[tuple[str, str]] = [
    ("openpyxl", "openpyxl"),
    ("pandas", "pandas"),
    ("matplotlib", "matplotlib"),
    ("docx", "python-docx"),
    ("pptx", "python-pptx"),
]

EMAIL_CONFIG_PATH = BASE_DIR / "config" / "email_settings.json"
DEFAULT_EMAIL_SETTINGS = {
    "smtp_host": "smtp.gmail.com",
    "smtp_port": 465,
    "sender": "",
    "username": "",
    "password": "",
    "to": [],
    "cc": [],
}

PLACEHOLDER_A = "Select or paste your System A folder path (click Browse...)"
PLACEHOLDER_B = "Select or paste your System B folder path (click Browse...)"


def find_missing_packages(packages=REQUIRED_PACKAGES) -> list[tuple[str, str]]:
    """Check all required libraries and return [(import_name, pip_name), ...] for missing ones."""
    missing: list[tuple[str, str]] = []
    for mod_name, pip_name in packages:
        if importlib.util.find_spec(mod_name) is None:
            missing.append((mod_name, pip_name))
    return missing


def _resolve_pip_executable() -> str:
    """Prefer python.exe next to pythonw.exe on Windows if available."""
    exe = sys.executable
    if sys.platform.startswith("win") and exe.lower().endswith("pythonw.exe"):
        candidate = Path(exe).with_name("python.exe")
        if candidate.exists():
            return str(candidate)
    return exe


def _restart_current_process() -> None:
    """Restart the current Python process so newly installed packages load cleanly."""
    py_exe = _resolve_pip_executable()
    os.execv(py_exe, [py_exe, *sys.argv])


def _resolve_project_path(raw_path: str) -> str:
    p = Path(raw_path.strip())
    if p.is_absolute():
        return str(p)
    return str(BASE_DIR / p)


def _open_file_or_folder(target_path: str) -> bool:
    p = Path(target_path)
    if not p.exists():
        return False
    if sys.platform.startswith("win"):
        os.startfile(str(p))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.run(["open", str(p)], check=False)
    else:
        subprocess.run(["xdg-open", str(p)], check=False)
    return True


def _parse_address_list(raw: str) -> list[str]:
    return [item.strip() for item in raw.replace(";", ",").split(",") if item.strip()]


def _load_email_settings(config_path: Path = EMAIL_CONFIG_PATH) -> dict:
    defaults = {
        **DEFAULT_EMAIL_SETTINGS,
        "to": [],
        "cc": [],
    }
    if not config_path.exists():
        return defaults
    try:
        data = json.loads(config_path.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            return defaults
        merged = dict(defaults)
        merged.update(data)
        if isinstance(merged.get("to"), str):
            merged["to"] = _parse_address_list(merged["to"])
        elif not isinstance(merged.get("to"), list):
            merged["to"] = []
        if isinstance(merged.get("cc"), str):
            merged["cc"] = _parse_address_list(merged["cc"])
        elif not isinstance(merged.get("cc"), list):
            merged["cc"] = []
        return merged
    except Exception:
        return defaults


def _save_email_settings(settings: dict, config_path: Path = EMAIL_CONFIG_PATH) -> None:
    config_path.parent.mkdir(parents=True, exist_ok=True)
    config_path.write_text(
        json.dumps(settings, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )


def _extract_period_key(filename: str) -> str:
    """Extract period key (e.g. 202609 / 2026-09) from filename for pairing A and B."""
    stem = Path(filename).stem
    m_sep = re.search(r"(?<!\d)(20\d{2})[-_](0[1-9]|1[0-2])(?!\d)", stem)
    if m_sep:
        return f"{m_sep.group(1)}{m_sep.group(2)}"
    m_compact = re.search(r"(?<!\d)(20\d{2})(0[1-9]|1[0-2])(?!\d)", stem)
    if m_compact:
        return f"{m_compact.group(1)}{m_compact.group(2)}"
    cleaned = re.sub(r"^(?:erp|sys)[_\-\s]*[ab][_\-\s]*", "", stem, flags=re.IGNORECASE)
    return cleaned.strip().lower() or stem.strip().lower()


def _classify_error_type(raw_msg: str, default_type: str) -> str:
    """Return a concise error type label without verbose details or tracebacks."""
    msg = (raw_msg or "").lower()
    if any(k in msg for k in ("invalid date", "calendar", "posting date")):
        return "Date Format Error"
    if any(k in msg for k in ("fx", "exchange rate", "exchange-rate", "currency", "frankfurter")):
        return "FX Rate Error"
    if any(k in msg for k in ("header", "column", "missing required", "unrecognized", "duplicate")):
        return "Header Validation Error"
    if any(k in msg for k in ("not a number", "required field", "clean", "sort", "standard", "numeric")):
        return "Data Cleaning Error"
    if any(k in msg for k in ("in use", "permission", "open in excel")):
        return "File In Use Error"
    if any(k in msg for k in ("report", "word", "ppt", "docx", "pptx", "reporting month", "reconciled")):
        return "Report Generation Error"
    return default_type


def _load_create_word_and_ppt():
    """Ensure BASE_DIR is on sys.path and load create_word_and_ppt from src.part_d_report."""
    if str(BASE_DIR) not in sys.path:
        sys.path.insert(0, str(BASE_DIR))

    try:
        from src.part_d_report import create_word_and_ppt
        return create_word_and_ppt
    except ModuleNotFoundError:
        report_file = BASE_DIR / "src" / "part_d_report.py"
        if not report_file.exists():
            raise ModuleNotFoundError(
                f"No module named 'src.part_d_report' (expected file at: {report_file})"
            )
        spec = importlib.util.spec_from_file_location("src.part_d_report", str(report_file))
        if spec is None or spec.loader is None:
            raise ModuleNotFoundError(f"Could not load module spec from {report_file}")
        module = importlib.util.module_from_spec(spec)
        sys.modules["src.part_d_report"] = module
        spec.loader.exec_module(module)
        if not hasattr(module, "create_word_and_ppt"):
            raise ImportError(f"'create_word_and_ppt' not found in {report_file}")
        return module.create_word_and_ppt


def run_batch_reconciliation_flow(
    folder_a_path: str,
    folder_b_path: str,
    on_step=None,
    on_log=None,
) -> dict:
    """Scan two folders, pair files by filename/period, and run A -> B -> C -> D automatically."""
    if str(BASE_DIR) not in sys.path:
        sys.path.insert(0, str(BASE_DIR))

    from src.part_a_check_and_fx import check_excel_headers, fetch_daily_fx_rates
    from src.part_b_clean import clean_and_sort_data
    from src.part_c_compare import compare_two_tables

    def notify(step_idx: int, state: str):
        if callable(on_step):
            on_step(step_idx, state)

    def log_line(line: str):
        if callable(on_log):
            on_log(line)

    dir_a = Path(_resolve_project_path(folder_a_path))
    dir_b = Path(_resolve_project_path(folder_b_path))

    if not dir_a.is_dir() or not dir_b.is_dir():
        return {"ok": False, "errorType": "Folder Selection Error"}

    files_a = sorted(
        [
            p for p in dir_a.iterdir()
            if p.is_file() and p.suffix.lower() in (".xlsx", ".xls") and not p.name.startswith("~$")
        ]
    )
    files_b = sorted(
        [
            p for p in dir_b.iterdir()
            if p.is_file() and p.suffix.lower() in (".xlsx", ".xls") and not p.name.startswith("~$")
        ]
    )

    groups_a: dict[str, list[Path]] = {}
    groups_b: dict[str, list[Path]] = {}
    for p in files_a:
        groups_a.setdefault(_extract_period_key(p.name), []).append(p)
    for p in files_b:
        groups_b.setdefault(_extract_period_key(p.name), []).append(p)

    all_keys = sorted(set(groups_a.keys()) | set(groups_b.keys()))
    if not all_keys:
        return {"ok": False, "errorType": "Empty Folder Error"}

    temp_dir = BASE_DIR / "temp"
    output_dir = BASE_DIR / "output"
    temp_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    try:
        create_word_and_ppt = _load_create_word_and_ppt()
    except Exception:
        create_word_and_ppt = None

    has_diff_excel = False
    success_count = 0
    error_count = 0

    for key in all_keys:
        list_a = groups_a.get(key, [])
        list_b = groups_b.get(key, [])

        name_a = ", ".join(p.name for p in list_a) if list_a else "MISSING"
        name_b = ", ".join(p.name for p in list_b) if list_b else "MISSING"

        if len(list_a) > 1 or len(list_b) > 1:
            error_count += 1
            log_line(f"{name_a} - {name_b}：Duplicate File Error")
            continue

        pa = list_a[0] if list_a else None
        pb = list_b[0] if list_b else None
        if pa is None or pb is None:
            error_count += 1
            log_line(f"{name_a} - {name_b}：File Pairing Error")
            continue

        safe_key = re.sub(r"[^A-Za-z0-9._-]", "_", key)
        fx_rel = f"temp/daily_fx_rates_{safe_key}.csv"
        std_a_rel = f"temp/standardized_A_{safe_key}.csv"
        std_b_rel = f"temp/standardized_B_{safe_key}.csv"
        master_rel = f"temp/reconciled_master_{safe_key}.csv"
        diff_rel = f"output/discrepancy_list_{safe_key}.xlsx"
        word_abs = str(output_dir / f"Financial_Report_{safe_key}.docx")
        ppt_abs = str(output_dir / f"Management_Summary_{safe_key}.pptx")

        # Step 1 (Part A): Header validation & daily FX table
        notify(1, "active")
        res_a = check_excel_headers(str(pa), "SYS_A")
        if not res_a.get("isValid"):
            notify(1, "error")
            error_count += 1
            err_type = _classify_error_type(res_a.get("errorMessage", ""), "Header Validation Error")
            log_line(f"{name_a} - {name_b}：{err_type}")
            continue

        res_b = check_excel_headers(str(pb), "SYS_B")
        if not res_b.get("isValid"):
            notify(1, "error")
            error_count += 1
            err_type = _classify_error_type(res_b.get("errorMessage", ""), "Header Validation Error")
            log_line(f"{name_a} - {name_b}：{err_type}")
            continue

        res_fx = fetch_daily_fx_rates(str(pa), str(pb), str(BASE_DIR / fx_rel))
        if not res_fx.get("isFxGenerated"):
            notify(1, "error")
            error_count += 1
            err_type = _classify_error_type(res_fx.get("errorMessage", ""), "FX Rate Error")
            log_line(f"{name_a} - {name_b}：{err_type}")
            continue
        notify(1, "done")

        # Step 2 (Part B): Cleaning, USD conversion, and A-Z column sorting
        notify(2, "active")
        res_clean_a = clean_and_sort_data(str(pa), "SYS_A", fx_rel, std_a_rel)
        if not res_clean_a.get("isSuccess"):
            notify(2, "error")
            error_count += 1
            err_type = _classify_error_type(res_clean_a.get("errorMessage", ""), "Data Cleaning Error")
            log_line(f"{name_a} - {name_b}：{err_type}")
            continue

        res_clean_b = clean_and_sort_data(str(pb), "SYS_B", fx_rel, std_b_rel)
        if not res_clean_b.get("isSuccess"):
            notify(2, "error")
            error_count += 1
            err_type = _classify_error_type(res_clean_b.get("errorMessage", ""), "Data Cleaning Error")
            log_line(f"{name_a} - {name_b}：{err_type}")
            continue
        notify(2, "done")

        # Step 3 (Part C): Reconciliation & automatic discrepancy email
        notify(3, "active")
        res_cmp = compare_two_tables(
            std_a_path=std_a_rel,
            std_b_path=std_b_rel,
            master_csv_path=master_rel,
            diff_excel_path=diff_rel,
        )
        if res_cmp.get("errorMessage"):
            notify(3, "error")
            error_count += 1
            err_type = _classify_error_type(res_cmp.get("errorMessage", ""), "Reconciliation Error")
            log_line(f"{name_a} - {name_b}：{err_type}")
            continue

        if not bool(res_cmp.get("isAllMatched")):
            notify(3, "warning")
            error_count += 1
            if (BASE_DIR / diff_rel).exists():
                has_diff_excel = True
            log_line(f"{name_a} - {name_b}：Discrepancy Error")
            continue
        notify(3, "done")

        # Step 4 (Part D): Auto-generate independent Word & PPT without prompting
        notify(4, "active")
        if create_word_and_ppt is None:
            notify(4, "error")
            error_count += 1
            log_line(f"{name_a} - {name_b}：Report Generation Error")
            continue

        try:
            res_d = create_word_and_ppt(
                master_csv_path=_resolve_project_path(res_cmp.get("masterCsvPath") or master_rel),
                summary_dict=None,
                word_path=word_abs,
                ppt_path=ppt_abs,
            )
        except Exception:
            notify(4, "error")
            error_count += 1
            log_line(f"{name_a} - {name_b}：Report Generation Error")
            continue

        if not res_d.get("isGenerated"):
            notify(4, "error")
            error_count += 1
            err_type = _classify_error_type(res_d.get("errorMessage", ""), "Report Generation Error")
            log_line(f"{name_a} - {name_b}：{err_type}")
            continue

        notify(4, "done")
        success_count += 1
        log_line(f"{name_a} - {name_b}：Successful with no error detected. PPT & Word Report already generated in [output] folder. ")

    return {
        "ok": True,
        "successCount": success_count,
        "errorCount": error_count,
        "hasDiffExcel": has_diff_excel,
    }


class MissingDepsDialog:
    """Prompt user when required packages are missing and install them via pip."""

    def __init__(self, root: tk.Tk, missing_pkgs: list[tuple[str, str]]):
        self.root = root
        self.missing_pkgs = missing_pkgs
        self.installed_ok = False
        self._installing = False

        self.win = tk.Toplevel(root)
        self.win.title("Missing Dependencies")
        self.win.geometry("460x250")
        self.win.resizable(False, False)
        self.win.configure(bg="#FFFFFF")
        self.win.transient(root)
        self.win.grab_set()
        self.win.protocol("WM_DELETE_WINDOW", self._on_close)

        self._build_ui()

    def _build_ui(self):
        box = tk.Frame(self.win, bg="#FFFFFF", padx=22, pady=18)
        box.pack(fill="both", expand=True)

        tk.Label(
            box,
            text="Required Packages Not Found",
            bg="#FFFFFF",
            fg="#0F172A",
            font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w")

        pip_names = ", ".join(pip_name for _, pip_name in self.missing_pkgs)
        tk.Label(
            box,
            text="Click 'Install Now' to install them automatically using pip:",
            bg="#FFFFFF",
            fg="#64748B",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(4, 8))

        pkg_box = tk.Frame(
            box,
            bg="#F8FAFC",
            highlightbackground="#E2E8F0",
            highlightthickness=1,
            padx=12,
            pady=10,
        )
        pkg_box.pack(fill="x")
        tk.Label(
            pkg_box,
            text=pip_names,
            bg="#F8FAFC",
            fg="#0F766E",
            font=("Segoe UI", 9, "bold"),
            wraplength=390,
            justify="left",
        ).pack(anchor="w")

        self.status_var = tk.StringVar(value="Ready to install.")
        tk.Label(
            box,
            textvariable=self.status_var,
            bg="#FFFFFF",
            fg="#475569",
            font=("Segoe UI", 9),
            wraplength=410,
            justify="left",
        ).pack(anchor="w", pady=(12, 0))

        btn_bar = tk.Frame(box, bg="#FFFFFF")
        btn_bar.pack(fill="x", side="bottom")

        self.btn_exit = ttk.Button(btn_bar, text="Exit", command=self._on_close)
        self.btn_exit.pack(side="right", padx=(8, 0))

        self.btn_install = ttk.Button(
            btn_bar,
            text="Install Now",
            style="Primary.TButton",
            command=self._start_install,
        )
        self.btn_install.pack(side="right")

    def _on_close(self):
        if self._installing:
            return
        self.win.destroy()

    def _start_install(self):
        if self._installing:
            return
        self._installing = True
        self.btn_install.configure(state="disabled")
        self.btn_exit.configure(state="disabled")
        self.status_var.set("Installing packages via pip, please wait...")

        pip_targets = [pip_name for _, pip_name in self.missing_pkgs]
        py_exe = _resolve_pip_executable()

        def worker():
            cmd = [py_exe, "-m", "pip", "install", *pip_targets]
            creationflags = subprocess.CREATE_NO_WINDOW if sys.platform.startswith("win") else 0
            try:
                proc = subprocess.run(
                    cmd,
                    capture_output=True,
                    text=True,
                    creationflags=creationflags,
                )
                still_missing = find_missing_packages(self.missing_pkgs)
                ok = (proc.returncode == 0) and (len(still_missing) == 0)
                err_tail = (proc.stderr or proc.stdout or "").strip().splitlines()[-3:]
                err_msg = "\n".join(err_tail) if err_tail else "pip install failed."
            except Exception as exc:
                ok = False
                err_msg = str(exc)

            self.root.after(0, lambda: self._on_install_done(ok, err_msg))

        threading.Thread(target=worker, daemon=True).start()

    def _on_install_done(self, ok: bool, err_msg: str):
        self._installing = False
        if ok:
            self.installed_ok = True
            self.status_var.set("Installation complete! Restarting application...")
            self.win.destroy()
            return

        self.btn_install.configure(state="normal")
        self.btn_exit.configure(state="normal")
        self.status_var.set("Installation failed. See details below.")
        messagebox.showerror(
            "Install Failed",
            f"Could not install missing packages automatically:\n\n{err_msg}",
            parent=self.win,
        )


class StepProgressBar(tk.Canvas):
    """Custom 4-step horizontal progress indicator drawn with standard Canvas."""

    STEPS = [
        "1. Headers & FX",
        "2. Clean & Sort",
        "3. Reconcile",
        "4. Reports",
    ]

    def __init__(self, parent, bg="#FFFFFF"):
        super().__init__(parent, height=58, bg=bg, highlightthickness=0, bd=0)
        self.states = ["pending", "pending", "pending", "pending"]
        self.bind("<Configure>", lambda _e: self.redraw())

    def set_step_state(self, step_num: int, state: str):
        if 1 <= step_num <= 4:
            self.states[step_num - 1] = state
            self.redraw()

    def reset_steps(self):
        self.states = ["pending", "pending", "pending", "pending"]
        self.redraw()

    def redraw(self):
        self.delete("all")
        width = max(self.winfo_width(), 520)
        pad_x = 76
        usable = max(width - pad_x * 2, 240)
        step_gap = usable / 3
        cy = 18
        r = 9

        for i in range(3):
            x1 = pad_x + i * step_gap + r
            x2 = pad_x + (i + 1) * step_gap - r
            line_color = "#10B981" if self.states[i] == "done" else "#E2E8F0"
            self.create_line(x1, cy, x2, cy, fill=line_color, width=2)

        for i, label in enumerate(self.STEPS):
            cx = pad_x + i * step_gap
            st = self.states[i]

            if st == "done":
                fill_c, outline_c, mark, text_c = "#10B981", "#10B981", "✓", "#0F172A"
            elif st == "active":
                fill_c, outline_c, mark, text_c = "#0F766E", "#99F6E4", "•", "#0F172A"
            elif st == "warning":
                fill_c, outline_c, mark, text_c = "#D97706", "#FDE68A", "!", "#0F172A"
            elif st == "error":
                fill_c, outline_c, mark, text_c = "#DC2626", "#FECACA", "×", "#0F172A"
            else:
                fill_c, outline_c, mark, text_c = "#FFFFFF", "#CBD5E1", "", "#64748B"

            if st in ("active", "warning", "error"):
                self.create_oval(
                    cx - r - 3, cy - r - 3, cx + r + 3, cy + r + 3,
                    fill=outline_c, outline=""
                )
            self.create_oval(
                cx - r, cy - r, cx + r, cy + r,
                fill=fill_c, outline=outline_c if st == "pending" else fill_c, width=1.5
            )
            if mark:
                self.create_text(
                    cx, cy, text=mark, fill="#FFFFFF",
                    font=("Segoe UI", 9, "bold")
                )

            font_weight = "bold" if st in ("active", "done", "warning", "error") else "normal"
            self.create_text(
                cx, cy + 22, text=label, fill=text_c,
                font=("Segoe UI", 9, font_weight)
            )


class PlaceholderEntry(tk.Entry):
    """Standard tk.Entry with built-in placeholder prompt support."""

    def __init__(
        self,
        parent,
        placeholder: str,
        on_change=None,
        placeholder_color: str = "#94A3B8",
        text_color: str = "#0F172A",
        **kwargs,
    ):
        super().__init__(parent, **kwargs)
        self.placeholder = placeholder
        self.placeholder_color = placeholder_color
        self.text_color = text_color
        self.on_change = on_change
        self.showing_placeholder = False

        self.bind("<FocusIn>", self._handle_focus_in)
        self.bind("<FocusOut>", self._handle_focus_out)
        self.bind("<KeyRelease>", self._handle_key_release)
        self.show_placeholder()

    def show_placeholder(self):
        self.delete(0, "end")
        self.insert(0, self.placeholder)
        self.configure(fg=self.placeholder_color)
        self.showing_placeholder = True

    def set_real_value(self, value: str):
        cleaned = value.strip()
        if not cleaned:
            self.show_placeholder()
        else:
            self.delete(0, "end")
            self.insert(0, cleaned)
            self.configure(fg=self.text_color)
            self.showing_placeholder = False
        if callable(self.on_change):
            self.on_change()

    def get_real_value(self) -> str:
        if self.showing_placeholder:
            return ""
        return self.get().strip()

    def _handle_focus_in(self, _event=None):
        if self.showing_placeholder:
            self.delete(0, "end")
            self.configure(fg=self.text_color)
            self.showing_placeholder = False

    def _handle_focus_out(self, _event=None):
        if not self.get().strip():
            self.show_placeholder()
            if callable(self.on_change):
                self.on_change()

    def _handle_key_release(self, _event=None):
        if callable(self.on_change):
            self.on_change()


class EmailSettingsDialog(tk.Toplevel):
    """Modal dialog for configuring SMTP email settings in config/email_settings.json."""

    def __init__(self, parent, config_path: Path = EMAIL_CONFIG_PATH):
        super().__init__(parent)
        self.config_path = config_path
        self.title("Email Settings")
        self.geometry("490x375")
        self.resizable(False, False)
        self.configure(bg="#FFFFFF")
        self.transient(parent)
        self.grab_set()

        cfg = _load_email_settings(self.config_path)

        self.var_sender = tk.StringVar(value=str(cfg.get("sender", "")))
        self.var_username = tk.StringVar(value=str(cfg.get("username", "")))
        self.var_password = tk.StringVar(value=str(cfg.get("password", "")))
        self.var_to = tk.StringVar(value=", ".join(cfg.get("to", [])))
        self.var_cc = tk.StringVar(value=", ".join(cfg.get("cc", [])))
        self.var_host = tk.StringVar(value=str(cfg.get("smtp_host", DEFAULT_EMAIL_SETTINGS["smtp_host"])))
        self.var_port = tk.StringVar(value=str(cfg.get("smtp_port", DEFAULT_EMAIL_SETTINGS["smtp_port"])))
        self.show_password = False

        self._build_form()
        self.wait_window(self)

    def _build_form(self):
        container = tk.Frame(self, bg="#FFFFFF", padx=22, pady=18)
        container.pack(fill="both", expand=True)

        tk.Label(
            container,
            text="Discrepancy Email Configuration",
            bg="#FFFFFF",
            fg="#0F172A",
            font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w")
        tk.Label(
            container,
            text="Saved locally to config/email_settings.json (use a 16-char App Password for Gmail).",
            bg="#FFFFFF",
            fg="#64748B",
            font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(2, 12))

        form = tk.Frame(container, bg="#FFFFFF")
        form.pack(fill="x")

        def add_row(row_idx: int, label: str, var: tk.StringVar, is_password: bool = False):
            tk.Label(
                form,
                text=label,
                bg="#FFFFFF",
                fg="#0F172A",
                font=("Segoe UI", 9, "bold"),
                width=15,
                anchor="w",
            ).grid(row=row_idx, column=0, sticky="w", pady=5)

            entry = tk.Entry(
                form,
                textvariable=var,
                bg="#F8FAFC",
                fg="#0F172A",
                relief="solid",
                bd=1,
                font=("Segoe UI", 9),
                show="*" if is_password else "",
            )
            entry.grid(row=row_idx, column=1, sticky="ew", ipady=3, pady=5)
            return entry

        add_row(0, "Sender Email", self.var_sender)
        add_row(1, "SMTP Username", self.var_username)

        self.pwd_entry = add_row(2, "App Password", self.var_password, is_password=True)
        self.btn_toggle_pwd = ttk.Button(
            form,
            text="Show",
            command=self._toggle_password,
            width=7,
        )
        self.btn_toggle_pwd.grid(row=2, column=2, padx=(6, 0), pady=5)

        add_row(3, "To Recipients", self.var_to)
        add_row(4, "CC (Optional)", self.var_cc)

        smtp_row = tk.Frame(form, bg="#FFFFFF")
        smtp_row.grid(row=5, column=1, columnspan=2, sticky="ew", pady=5)
        tk.Label(
            form,
            text="SMTP Host / Port",
            bg="#FFFFFF",
            fg="#0F172A",
            font=("Segoe UI", 9, "bold"),
            width=15,
            anchor="w",
        ).grid(row=5, column=0, sticky="w", pady=5)

        tk.Entry(
            smtp_row,
            textvariable=self.var_host,
            bg="#F8FAFC",
            fg="#0F172A",
            relief="solid",
            bd=1,
            font=("Segoe UI", 9),
        ).pack(side="left", fill="x", expand=True, ipady=3)

        tk.Entry(
            smtp_row,
            textvariable=self.var_port,
            bg="#F8FAFC",
            fg="#0F172A",
            relief="solid",
            bd=1,
            font=("Segoe UI", 9),
            width=8,
        ).pack(side="left", padx=(8, 0), ipady=3)

        form.columnconfigure(1, weight=1)

        btn_bar = tk.Frame(container, bg="#FFFFFF")
        btn_bar.pack(fill="x", side="bottom", pady=(12, 0))

        ttk.Button(
            btn_bar,
            text="Reset Defaults",
            style="Action.TButton",
            command=self._on_reset_defaults,
        ).pack(side="left")

        ttk.Button(btn_bar, text="Cancel", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(
            btn_bar,
            text="Save Settings",
            style="Primary.TButton",
            command=self._on_save,
        ).pack(side="right")

    def _toggle_password(self):
        self.show_password = not self.show_password
        self.pwd_entry.configure(show="" if self.show_password else "*")
        self.btn_toggle_pwd.configure(text="Hide" if self.show_password else "Show")

    def _on_reset_defaults(self):
        self.var_sender.set("")
        self.var_username.set("")
        self.var_password.set("")
        self.var_to.set("")
        self.var_cc.set("")
        self.var_host.set(str(DEFAULT_EMAIL_SETTINGS["smtp_host"]))
        self.var_port.set(str(DEFAULT_EMAIL_SETTINGS["smtp_port"]))
        self.show_password = False
        self.pwd_entry.configure(show="*")
        self.btn_toggle_pwd.configure(text="Show")

    def _on_save(self):
        sender = self.var_sender.get().strip()
        username = self.var_username.get().strip() or sender
        password = self.var_password.get().strip()
        to_list = _parse_address_list(self.var_to.get())
        cc_list = _parse_address_list(self.var_cc.get())
        host = self.var_host.get().strip()
        port_text = self.var_port.get().strip()

        if (sender or to_list or password) and (not sender or not to_list):
            messagebox.showwarning(
                "Missing Fields",
                "Please enter both Sender Email and at least one To Recipient, or click Reset Defaults to clear all fields.",
                parent=self,
            )
            return

        try:
            port = int(port_text)
            if not (1 <= port <= 65535):
                raise ValueError
        except ValueError:
            messagebox.showwarning(
                "Invalid Port",
                "SMTP Port must be a valid number between 1 and 65535.",
                parent=self,
            )
            return

        existing = _load_email_settings(self.config_path)
        existing.update(
            {
                "smtp_host": host or str(DEFAULT_EMAIL_SETTINGS["smtp_host"]),
                "smtp_port": port,
                "sender": sender,
                "username": username,
                "password": password,
                "to": to_list,
                "cc": cc_list,
            }
        )

        try:
            _save_email_settings(existing, self.config_path)
        except Exception as exc:
            messagebox.showerror(
                "Save Failed",
                f"Could not save email settings:\n{exc}",
                parent=self,
            )
            return

        messagebox.showinfo(
            "Settings Saved",
            "Email settings saved to config/email_settings.json.",
            parent=self,
        )
        self.destroy()


class FinanceReconciliationApp:
    BG_APP = "#F4F7F9"
    BG_CARD = "#FFFFFF"
    BG_HEADER = "#172536"
    TEAL_PRIMARY = "#0F766E"
    TEAL_HOVER = "#115E59"
    BORDER_SOFT = "#E2E8F0"
    TEXT_DARK = "#0F172A"
    TEXT_MUTED = "#64748B"

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Finance Reconciliation Studio")
        self.root.geometry("860x640")
        self.root.minsize(780, 560)
        self.root.configure(bg=self.BG_APP)

        self.is_running = False
        self.has_diff_excel = False

        self._configure_styles()
        self._build_ui()
        self._sync_folder_badges()
        self._refresh_buttons()

    def _configure_styles(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            "Primary.TButton",
            background=self.TEAL_PRIMARY,
            foreground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            padding=(18, 9),
            borderwidth=0,
        )
        style.map(
            "Primary.TButton",
            background=[("disabled", "#94A3B8"), ("active", self.TEAL_HOVER)],
            foreground=[("disabled", "#F8FAFC"), ("active", "#FFFFFF")],
        )

        style.configure(
            "Action.TButton",
            background="#FFFFFF",
            foreground=self.TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
            padding=(12, 8),
            bordercolor=self.BORDER_SOFT,
            lightcolor="#FFFFFF",
            darkcolor="#FFFFFF",
        )
        style.map(
            "Action.TButton",
            background=[("disabled", "#F8FAFC"), ("active", "#F1F5F9")],
            foreground=[("disabled", "#94A3B8"), ("active", self.TEXT_DARK)],
        )

        style.configure(
            "Browse.TButton",
            background="#F0FDFA",
            foreground=self.TEAL_PRIMARY,
            font=("Segoe UI", 9, "bold"),
            padding=(12, 6),
            bordercolor="#99F6E4",
        )
        style.map(
            "Browse.TButton",
            background=[("disabled", "#F8FAFC"), ("active", "#CCFBF1")],
            foreground=[("disabled", "#94A3B8"), ("active", self.TEAL_HOVER)],
        )

    def _build_ui(self):
        # Top Header Bar
        header = tk.Frame(self.root, bg=self.BG_HEADER, height=74)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        header_inner = tk.Frame(header, bg=self.BG_HEADER)
        header_inner.pack(fill="both", expand=True, padx=24)

        left_header = tk.Frame(header_inner, bg=self.BG_HEADER)
        left_header.pack(side="left", pady=14)

        mark = tk.Canvas(left_header, width=34, height=34, bg=self.BG_HEADER, highlightthickness=0)
        mark.pack(side="left", padx=(0, 12))
        mark.create_oval(2, 2, 32, 32, fill="#1E3A5F", outline="#2DD4BF", width=1.5)
        mark.create_line(10, 14, 24, 14, fill="#5EEAD4", width=2)
        mark.create_line(10, 20, 20, 20, fill="#99F6E4", width=2)

        title_box = tk.Frame(left_header, bg=self.BG_HEADER)
        title_box.pack(side="left")
        tk.Label(
            title_box,
            text="Finance Reconciliation Studio",
            bg=self.BG_HEADER,
            fg="#FFFFFF",
            font=("Segoe UI", 14, "bold"),
        ).pack(anchor="w")
        tk.Label(
            title_box,
            text="Batch Folder Reconciliation & Reporting",
            bg=self.BG_HEADER,
            fg="#94A3B8",
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        version_pill = tk.Label(
            header_inner,
            text="v1.1",
            bg="#243B53",
            fg="#CBD5E1",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=3,
        )
        version_pill.pack(side="right", pady=22)

        # Main Content Area
        body = tk.Frame(self.root, bg=self.BG_APP)
        body.pack(fill="both", expand=True, padx=24, pady=16)

        # Section: Select Source Folders
        tk.Label(
            body,
            text="Select Source Folders",
            bg=self.BG_APP,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", pady=(0, 6))

        files_card = tk.Frame(
            body,
            bg=self.BG_CARD,
            highlightbackground=self.BORDER_SOFT,
            highlightthickness=1,
            padx=18,
            pady=12,
        )
        files_card.pack(fill="x", pady=(0, 12))

        # Folder A
        row_a = tk.Frame(files_card, bg=self.BG_CARD)
        row_a.pack(fill="x", pady=(0, 8))
        tk.Label(
            row_a,
            text="System A Folder (EUR)",
            bg=self.BG_CARD,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
            width=22,
            anchor="w",
        ).pack(side="left")

        self.badge_a = tk.Label(
            row_a,
            text="Not Selected",
            bg="#F1F5F9",
            fg="#64748B",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
        )
        self.badge_a.pack(side="right", padx=(8, 0))

        self.btn_browse_a = ttk.Button(
            row_a,
            text="Browse...",
            style="Browse.TButton",
            command=self._browse_folder_a,
        )
        self.btn_browse_a.pack(side="right", padx=(8, 0))

        self.entry_a = PlaceholderEntry(
            row_a,
            placeholder=PLACEHOLDER_A,
            on_change=self._on_folder_input_changed,
            bg="#F8FAFC",
            text_color=self.TEXT_DARK,
            relief="solid",
            bd=1,
            font=("Segoe UI", 9),
        )
        self.entry_a.pack(side="left", fill="x", expand=True, ipady=4)

        # Folder B
        row_b = tk.Frame(files_card, bg=self.BG_CARD)
        row_b.pack(fill="x")
        tk.Label(
            row_b,
            text="System B Folder (USD)",
            bg=self.BG_CARD,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
            width=22,
            anchor="w",
        ).pack(side="left")

        self.badge_b = tk.Label(
            row_b,
            text="Not Selected",
            bg="#F1F5F9",
            fg="#64748B",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=3,
        )
        self.badge_b.pack(side="right", padx=(8, 0))

        self.btn_browse_b = ttk.Button(
            row_b,
            text="Browse...",
            style="Browse.TButton",
            command=self._browse_folder_b,
        )
        self.btn_browse_b.pack(side="right", padx=(8, 0))

        self.entry_b = PlaceholderEntry(
            row_b,
            placeholder=PLACEHOLDER_B,
            on_change=self._on_folder_input_changed,
            bg="#F8FAFC",
            text_color=self.TEXT_DARK,
            relief="solid",
            bd=1,
            font=("Segoe UI", 9),
        )
        self.entry_b.pack(side="left", fill="x", expand=True, ipady=4)

        # Section: Run Batch Reconciliation
        tk.Label(
            body,
            text="Run Batch Reconciliation & Auto Reports",
            bg=self.BG_APP,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", pady=(0, 6))

        actions_card = tk.Frame(
            body,
            bg=self.BG_CARD,
            highlightbackground=self.BORDER_SOFT,
            highlightthickness=1,
            padx=18,
            pady=12,
        )
        actions_card.pack(fill="x", pady=(0, 12))

        btn_row = tk.Frame(actions_card, bg=self.BG_CARD)
        btn_row.pack(fill="x", pady=(0, 8))

        self.btn_run = ttk.Button(
            btn_row,
            text="↻  Run Batch Reconciliation",
            style="Primary.TButton",
            command=self._on_run_batch,
        )
        self.btn_run.pack(side="left", padx=(0, 10))

        self.btn_open_output = ttk.Button(
            btn_row,
            text="Open Output Folder",
            style="Action.TButton",
            command=self._on_open_output,
        )
        self.btn_open_output.pack(side="left", padx=(0, 10))

        self.btn_reset = ttk.Button(
            btn_row,
            text="Reset",
            style="Action.TButton",
            command=self._on_reset,
        )
        self.btn_reset.pack(side="right")

        self.btn_email_settings = ttk.Button(
            btn_row,
            text="Email Settings",
            style="Action.TButton",
            command=self._on_open_email_settings,
        )
        self.btn_email_settings.pack(side="right", padx=(0, 8))

        self.progress_bar = StepProgressBar(actions_card, bg=self.BG_CARD)
        self.progress_bar.pack(fill="x")

        # Section: Results Window at the bottom
        tk.Label(
            body,
            text="Results",
            bg=self.BG_APP,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", pady=(0, 6))

        results_card = tk.Frame(
            body,
            bg=self.BG_CARD,
            highlightbackground=self.BORDER_SOFT,
            highlightthickness=1,
            padx=12,
            pady=10,
        )
        results_card.pack(fill="both", expand=True)

        scroll = ttk.Scrollbar(results_card, orient="vertical")
        scroll.pack(side="right", fill="y")

        self.result_text = tk.Text(
            results_card,
            height=8,
            bg="#F8FAFC",
            fg=self.TEXT_DARK,
            font=("Consolas", 10),
            relief="flat",
            wrap="word",
            yscrollcommand=scroll.set,
            state="disabled",
        )
        self.result_text.pack(side="left", fill="both", expand=True)
        scroll.configure(command=self.result_text.yview)

    def _append_result(self, line: str):
        self.result_text.configure(state="normal")
        self.result_text.insert("end", line + "\n")
        self.result_text.see("end")
        self.result_text.configure(state="disabled")

    def _clear_results(self):
        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.configure(state="disabled")

    def _on_open_email_settings(self):
        EmailSettingsDialog(self.root, EMAIL_CONFIG_PATH)

    def _on_folder_input_changed(self):
        self.has_diff_excel = False
        self.progress_bar.reset_steps()
        self._sync_folder_badges()
        self._refresh_buttons()

    def _sync_folder_badges(self):
        val_a = self.entry_a.get_real_value()
        val_b = self.entry_b.get_real_value()
        a_ok = bool(val_a) and Path(_resolve_project_path(val_a)).is_dir()
        b_ok = bool(val_b) and Path(_resolve_project_path(val_b)).is_dir()

        if a_ok:
            self.badge_a.configure(text="✓ Selected", bg="#DCFCE7", fg="#15803D")
        else:
            self.badge_a.configure(text="Not Selected", bg="#F1F5F9", fg="#64748B")

        if b_ok:
            self.badge_b.configure(text="✓ Selected", bg="#DCFCE7", fg="#15803D")
        else:
            self.badge_b.configure(text="Not Selected", bg="#F1F5F9", fg="#64748B")

    def _refresh_buttons(self):
        has_both = bool(self.entry_a.get_real_value()) and bool(self.entry_b.get_real_value())
        state_idle = "disabled" if self.is_running else "normal"

        self.btn_browse_a.configure(state=state_idle)
        self.btn_browse_b.configure(state=state_idle)
        self.btn_reset.configure(state=state_idle)
        self.btn_email_settings.configure(state=state_idle)
        self.btn_open_output.configure(state=state_idle)
        self.btn_run.configure(state="normal" if (not self.is_running and has_both) else "disabled")

    def _browse_folder_a(self):
        selected = filedialog.askdirectory(
            title="Select System A Folder",
            initialdir=str(BASE_DIR / "data"),
        )
        if selected:
            self.entry_a.set_real_value(selected)

    def _browse_folder_b(self):
        selected = filedialog.askdirectory(
            title="Select System B Folder",
            initialdir=str(BASE_DIR / "data"),
        )
        if selected:
            self.entry_b.set_real_value(selected)

    def _on_open_output(self):
        output_dir = BASE_DIR / "output"
        output_dir.mkdir(parents=True, exist_ok=True)
        _open_file_or_folder(str(output_dir))

    def _on_run_batch(self):
        folder_a = self.entry_a.get_real_value()
        folder_b = self.entry_b.get_real_value()
        if not folder_a or not folder_b:
            return

        self.is_running = True
        self.has_diff_excel = False
        self.progress_bar.reset_steps()
        self._clear_results()
        self._refresh_buttons()

        def step_cb(step_idx: int, state: str):
            self.root.after(0, lambda: self.progress_bar.set_step_state(step_idx, state))

        def log_cb(line: str):
            self.root.after(0, lambda l=line: self._append_result(l))

        def worker():
            try:
                result = run_batch_reconciliation_flow(
                    folder_a,
                    folder_b,
                    on_step=step_cb,
                    on_log=log_cb,
                )
            except Exception:
                traceback.print_exc()
                result = {"ok": False, "errorType": "Batch Execution Error"}
            self.root.after(0, lambda: self._after_batch(result))

        threading.Thread(target=worker, daemon=True).start()

    def _after_batch(self, result: dict):
        self.is_running = False
        self.has_diff_excel = bool(result.get("hasDiffExcel"))
        self._refresh_buttons()

        if not result.get("ok"):
            err_type = result.get("errorType") or "Batch Execution Error"
            self._append_result(f"{self.entry_a.get_real_value()} - {self.entry_b.get_real_value()}：{err_type}")

    def _on_reset(self):
        self.has_diff_excel = False
        self.entry_a.show_placeholder()
        self.entry_b.show_placeholder()
        self.progress_bar.reset_steps()
        self._clear_results()
        self._sync_folder_badges()
        self._refresh_buttons()


def main():
    root = tk.Tk()
    root.withdraw()

    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure(
        "Primary.TButton",
        background=FinanceReconciliationApp.TEAL_PRIMARY,
        foreground="#FFFFFF",
        font=("Segoe UI", 10, "bold"),
        padding=(18, 9),
        borderwidth=0,
    )

    missing = find_missing_packages(REQUIRED_PACKAGES)
    if missing:
        dlg = MissingDepsDialog(root, missing)
        root.wait_window(dlg.win)
        if dlg.installed_ok:
            root.destroy()
            _restart_current_process()
            return
        root.destroy()
        return

    root.deiconify()
    FinanceReconciliationApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()