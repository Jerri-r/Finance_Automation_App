from __future__ import annotations

import importlib.util
import json
import os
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

PLACEHOLDER_A = "Select or paste your System A file path (click Browse...)"
PLACEHOLDER_B = "Select or paste your System B file path (click Browse...)"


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


def run_reconciliation_flow(
    file_a_path: str,
    file_b_path: str,
    on_step=None,
) -> dict:
    """Execute A -> B -> C sequentially and return a structured result dictionary."""
    if str(BASE_DIR) not in sys.path:
        sys.path.insert(0, str(BASE_DIR))

    from src.part_a_check_and_fx import check_excel_headers, fetch_daily_fx_rates
    from src.part_b_clean import clean_and_sort_data
    from src.part_c_compare import compare_two_tables

    temp_dir = BASE_DIR / "temp"
    output_dir = BASE_DIR / "output"
    temp_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    path_a = _resolve_project_path(file_a_path)
    path_b = _resolve_project_path(file_b_path)

    fx_csv = str(temp_dir / "daily_fx_rates.csv")
    std_a_csv = str(temp_dir / "standardized_A.csv")
    std_b_csv = str(temp_dir / "standardized_B.csv")
    master_csv = str(temp_dir / "reconciled_master.csv")
    diff_xlsx = str(output_dir / "discrepancy_list.xlsx")

    def notify(step_idx: int, state: str):
        if callable(on_step):
            on_step(step_idx, state)

    # Step 1 (Part A): Header validation & daily FX table
    notify(1, "active")
    res_a = check_excel_headers(path_a, "SYS_A")
    if not res_a.get("isValid"):
        notify(1, "error")
        return {
            "ok": False,
            "errorMessage": res_a.get("errorMessage") or "System A header check failed.",
        }

    res_b = check_excel_headers(path_b, "SYS_B")
    if not res_b.get("isValid"):
        notify(1, "error")
        return {
            "ok": False,
            "errorMessage": res_b.get("errorMessage") or "System B header check failed.",
        }

    res_fx = fetch_daily_fx_rates(path_a, path_b, fx_csv)
    if not res_fx.get("isFxGenerated"):
        notify(1, "error")
        return {
            "ok": False,
            "errorMessage": res_fx.get("errorMessage") or "Daily FX rate generation failed.",
        }
    notify(1, "done")

    # Step 2 (Part B): Cleaning, USD conversion, and A-Z column sorting
    notify(2, "active")
    res_clean_a = clean_and_sort_data(path_a, "SYS_A", fx_csv, std_a_csv)
    if not res_clean_a.get("isSuccess"):
        notify(2, "error")
        return {
            "ok": False,
            "errorMessage": res_clean_a.get("errorMessage") or "System A data cleaning failed.",
        }

    res_clean_b = clean_and_sort_data(path_b, "SYS_B", fx_csv, std_b_csv)
    if not res_clean_b.get("isSuccess"):
        notify(2, "error")
        return {
            "ok": False,
            "errorMessage": res_clean_b.get("errorMessage") or "System B data cleaning failed.",
        }
    notify(2, "done")

    # Step 3 (Part C): Reconciliation & discrepancy output
    notify(3, "active")
    res_cmp = compare_two_tables(
        std_a_path=std_a_csv,
        std_b_path=std_b_csv,
        master_csv_path=master_csv,
        diff_excel_path=diff_xlsx,
    )
    if res_cmp.get("errorMessage"):
        notify(3, "error")
        return {
            "ok": False,
            "errorMessage": res_cmp["errorMessage"],
        }

    is_matched = bool(res_cmp.get("isAllMatched"))
    notify(3, "done" if is_matched else "warning")

    return {
        "ok": True,
        "isAllMatched": is_matched,
        "totalCount": res_cmp.get("totalCount", 0),
        "errorCount": res_cmp.get("errorCount", 0),
        "masterCsvPath": res_cmp.get("masterCsvPath") or master_csv,
        "diffExcelPath": res_cmp.get("diffExcelPath") or (diff_xlsx if Path(diff_xlsx).exists() else ""),
        "message": res_cmp.get("message") or "",
    }


def run_report_flow(master_csv_path: str, on_step=None) -> dict:
    """Execute Part D to generate Word and PPT deliverables."""
    if callable(on_step):
        on_step(4, "active")

    try:
        create_word_and_ppt = _load_create_word_and_ppt()
    except Exception as exc:
        if callable(on_step):
            on_step(4, "error")
        return {
            "ok": False,
            "errorMessage": f"Failed to load report module (src.part_d_report): {exc}",
        }

    output_dir = BASE_DIR / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    word_path = str(output_dir / "Financial_Report_202611.docx")
    ppt_path = str(output_dir / "Management_Summary_202611.pptx")

    try:
        res_d = create_word_and_ppt(
            master_csv_path=_resolve_project_path(master_csv_path),
            summary_dict=None,
            word_path=word_path,
            ppt_path=ppt_path,
        )
    except Exception as exc:
        if callable(on_step):
            on_step(4, "error")
        return {
            "ok": False,
            "errorMessage": f"Report generation crashed: {exc}",
        }

    if not res_d.get("isGenerated"):
        if callable(on_step):
            on_step(4, "error")
        return {
            "ok": False,
            "errorMessage": res_d.get("errorMessage") or "Report generation failed.",
        }

    if callable(on_step):
        on_step(4, "done")

    return {
        "ok": True,
        "wordPath": res_d.get("wordPath") or word_path,
        "pptPath": res_d.get("pptPath") or ppt_path,
    }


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
        self.root.geometry("840x450")
        self.root.minsize(760, 410)
        self.root.configure(bg=self.BG_APP)

        self.is_running = False
        self.reconciled_done = False
        self.master_csv_path = ""
        self.diff_excel_path = ""

        self._configure_styles()
        self._build_ui()
        self._sync_file_badges()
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
            text="ERP A to ERP B Automation",
            bg=self.BG_HEADER,
            fg="#94A3B8",
            font=("Segoe UI", 9),
        ).pack(anchor="w")

        version_pill = tk.Label(
            header_inner,
            text="v1.0",
            bg="#243B53",
            fg="#CBD5E1",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=3,
        )
        version_pill.pack(side="right", pady=22)

        # Main Content Area
        body = tk.Frame(self.root, bg=self.BG_APP)
        body.pack(fill="both", expand=True, padx=24, pady=20)

        # Section: Select Source Reports
        tk.Label(
            body,
            text="Select Source Reports",
            bg=self.BG_APP,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", pady=(0, 8))

        files_card = tk.Frame(
            body,
            bg=self.BG_CARD,
            highlightbackground=self.BORDER_SOFT,
            highlightthickness=1,
            padx=18,
            pady=14,
        )
        files_card.pack(fill="x", pady=(0, 18))

        # Row A
        row_a = tk.Frame(files_card, bg=self.BG_CARD)
        row_a.pack(fill="x", pady=(0, 10))
        tk.Label(
            row_a,
            text="System A File (EUR)",
            bg=self.BG_CARD,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
            width=20,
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
            command=self._browse_file_a,
        )
        self.btn_browse_a.pack(side="right", padx=(8, 0))

        self.entry_a = PlaceholderEntry(
            row_a,
            placeholder=PLACEHOLDER_A,
            on_change=self._on_file_input_changed,
            bg="#F8FAFC",
            text_color=self.TEXT_DARK,
            relief="solid",
            bd=1,
            font=("Segoe UI", 9),
        )
        self.entry_a.pack(side="left", fill="x", expand=True, ipady=4)

        # Row B
        row_b = tk.Frame(files_card, bg=self.BG_CARD)
        row_b.pack(fill="x")
        tk.Label(
            row_b,
            text="System B File (USD)",
            bg=self.BG_CARD,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 9, "bold"),
            width=20,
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
            command=self._browse_file_b,
        )
        self.btn_browse_b.pack(side="right", padx=(8, 0))

        self.entry_b = PlaceholderEntry(
            row_b,
            placeholder=PLACEHOLDER_B,
            on_change=self._on_file_input_changed,
            bg="#F8FAFC",
            text_color=self.TEXT_DARK,
            relief="solid",
            bd=1,
            font=("Segoe UI", 9),
        )
        self.entry_b.pack(side="left", fill="x", expand=True, ipady=4)

        # Section: Run Reconciliation & Reports
        tk.Label(
            body,
            text="Run Reconciliation & Reports",
            bg=self.BG_APP,
            fg=self.TEXT_DARK,
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", pady=(0, 8))

        actions_card = tk.Frame(
            body,
            bg=self.BG_CARD,
            highlightbackground=self.BORDER_SOFT,
            highlightthickness=1,
            padx=18,
            pady=16,
        )
        actions_card.pack(fill="x")

        btn_row = tk.Frame(actions_card, bg=self.BG_CARD)
        btn_row.pack(fill="x", pady=(0, 12))

        self.btn_run = ttk.Button(
            btn_row,
            text="↻  Run Reconciliation",
            style="Primary.TButton",
            command=self._on_run_reconciliation,
        )
        self.btn_run.pack(side="left", padx=(0, 10))

        self.btn_open_diff = ttk.Button(
            btn_row,
            text="Open Discrepancy List",
            style="Action.TButton",
            command=self._on_open_discrepancy,
        )
        self.btn_open_diff.pack(side="left", padx=(0, 10))

        self.btn_generate_report = ttk.Button(
            btn_row,
            text="Generate Word & PPT",
            style="Action.TButton",
            command=self._on_generate_report,
        )
        self.btn_generate_report.pack(side="left", padx=(0, 10))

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

    def _on_open_email_settings(self):
        EmailSettingsDialog(self.root, EMAIL_CONFIG_PATH)

    def _on_file_input_changed(self):
        self.reconciled_done = False
        self.diff_excel_path = ""
        self.progress_bar.reset_steps()
        self._sync_file_badges()
        self._refresh_buttons()

    def _sync_file_badges(self):
        a_ok = bool(self.entry_a.get_real_value())
        b_ok = bool(self.entry_b.get_real_value())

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
        diff_exists = bool(self.diff_excel_path) and Path(self.diff_excel_path).exists()

        self.btn_browse_a.configure(state="disabled" if self.is_running else "normal")
        self.btn_browse_b.configure(state="disabled" if self.is_running else "normal")
        self.btn_reset.configure(state="disabled" if self.is_running else "normal")
        self.btn_email_settings.configure(state="disabled" if self.is_running else "normal")
        self.btn_run.configure(state="normal" if (not self.is_running and has_both) else "disabled")
        self.btn_open_diff.configure(state="normal" if (not self.is_running and diff_exists) else "disabled")
        self.btn_generate_report.configure(
            state="normal" if (not self.is_running and self.reconciled_done) else "disabled"
        )

    def _browse_file_a(self):
        selected = filedialog.askopenfilename(
            title="Select System A File",
            initialdir=str(BASE_DIR / "data" / "raw"),
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
        )
        if selected:
            self.entry_a.set_real_value(selected)

    def _browse_file_b(self):
        selected = filedialog.askopenfilename(
            title="Select System B File",
            initialdir=str(BASE_DIR / "data" / "raw"),
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")],
        )
        if selected:
            self.entry_b.set_real_value(selected)

    def _on_run_reconciliation(self):
        file_a = self.entry_a.get_real_value()
        file_b = self.entry_b.get_real_value()
        if not file_a or not file_b:
            return

        self.is_running = True
        self.reconciled_done = False
        self.diff_excel_path = ""
        self.progress_bar.reset_steps()
        self._refresh_buttons()

        def step_cb(step_idx: int, state: str):
            self.root.after(0, lambda: self.progress_bar.set_step_state(step_idx, state))

        def worker():
            try:
                result = run_reconciliation_flow(file_a, file_b, on_step=step_cb)
            except Exception as exc:
                traceback.print_exc()
                result = {"ok": False, "errorMessage": f"Reconciliation crashed: {exc}"}
            self.root.after(0, lambda: self._after_reconciliation(result))

        threading.Thread(target=worker, daemon=True).start()

    def _after_reconciliation(self, result: dict):
        self.is_running = False

        if not result.get("ok"):
            self._refresh_buttons()
            messagebox.showerror(
                "Reconciliation Error",
                result.get("errorMessage") or "An error occurred during reconciliation.",
            )
            return

        self.master_csv_path = result.get("masterCsvPath") or ""
        self.diff_excel_path = result.get("diffExcelPath") or ""
        self.reconciled_done = True
        self._refresh_buttons()

        if result.get("isAllMatched"):
            messagebox.showinfo(
                "Reconciliation Complete",
                result.get("message")
                or f"All {result.get('totalCount', 0)} records matched. Ready to generate Word & PPT.",
            )
        else:
            err_cnt = result.get("errorCount", 0)
            messagebox.showwarning(
                "Discrepancies Found",
                result.get("message")
                or f"{err_cnt} discrepancy item(s) found.\n"
                "You can open the discrepancy list to review or click 'Generate Word & PPT' to proceed.",
            )

    def _on_open_discrepancy(self):
        if not self.diff_excel_path or not _open_file_or_folder(self.diff_excel_path):
            messagebox.showwarning(
                "File Not Found",
                "Discrepancy list file could not be found.",
            )

    def _on_generate_report(self):
        if not self.master_csv_path:
            return

        self.is_running = True
        self._refresh_buttons()

        def step_cb(step_idx: int, state: str):
            self.root.after(0, lambda: self.progress_bar.set_step_state(step_idx, state))

        def worker():
            try:
                result = run_report_flow(self.master_csv_path, on_step=step_cb)
            except Exception as exc:
                traceback.print_exc()
                result = {"ok": False, "errorMessage": f"Report generation crashed: {exc}"}
            self.root.after(0, lambda: self._after_report(result))

        threading.Thread(target=worker, daemon=True).start()

    def _after_report(self, result: dict):
        self.is_running = False
        self._refresh_buttons()

        if not result.get("ok"):
            messagebox.showerror(
                "Report Generation Error",
                result.get("errorMessage") or "Failed to generate Word and PPT reports.",
            )
            return

        messagebox.showinfo(
            "Reports Generated",
            f"Reports saved successfully:\n\n"
            f"Word: {result.get('wordPath', '')}\n"
            f"PPT:  {result.get('pptPath', '')}",
        )

    def _on_reset(self):
        self.reconciled_done = False
        self.master_csv_path = ""
        self.diff_excel_path = ""
        self.entry_a.show_placeholder()
        self.entry_b.show_placeholder()
        self.progress_bar.reset_steps()
        self._sync_file_badges()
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
