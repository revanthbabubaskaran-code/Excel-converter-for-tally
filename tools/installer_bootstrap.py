"""Small license-gated installer bootstrapper for the standalone application."""

from __future__ import annotations

import os
import json
from pathlib import Path
import shutil
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from tally_final_upload_build.licensing import (
    DEFAULT_LICENSE_SERVICE_URL,
    LicenseError,
    app_data_dir,
    activate_license,
    check_license_service,
    check_online_license_request,
    is_licensed,
    request_code,
    submit_online_license_request,
    verify_license,
)


APP_NAME = "Excel for Tally"
APP_EXE_NAME = "Excel for Tally.exe"
INSTALL_DIRECTORY = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "Programs" / APP_NAME
INSTALL_LOCATION_FILE = app_data_dir() / "install_location.txt"
INSTALL_MANIFEST_FILE = app_data_dir() / "install_manifest.json"


class SetupWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"{APP_NAME} Setup")
        self.root.geometry("660x580")
        self.root.minsize(600, 540)
        self.root.configure(bg="#f3f6f8")
        self.root.protocol("WM_DELETE_WINDOW", self.root.destroy)
        self.installed_directory = self._find_installed_directory()
        self.install_directory = self.installed_directory or INSTALL_DIRECTORY
        self._service_after_id: str | None = None
        self._retry_delay_ms = 5_000
        self._install_check_running = False

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TFrame", background="#f3f6f8")
        style.configure("TLabel", background="#f3f6f8", foreground="#23313a", font=("Segoe UI", 10))
        style.configure("Title.TLabel", font=("Segoe UI", 20, "bold"), foreground="#123d54")
        style.configure("Sub.TLabel", font=("Segoe UI", 9), foreground="#52636d")
        style.configure("Error.TLabel", foreground="#c62828", font=("Segoe UI", 10, "bold"))
        style.configure("TButton", font=("Segoe UI", 10), padding=(10, 7))
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=(12, 8))
        style.configure("TEntry", padding=(8, 7), font=("Segoe UI", 10))

        outer = ttk.Frame(root, padding=(30, 24, 30, 22))
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=f"Install {APP_NAME}", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            outer,
            text="Setup checks this device's license automatically. Keep this window open while the check completes.",
            style="Sub.TLabel",
            wraplength=520,
            justify="left",
        ).pack(anchor="w", pady=(7, 16))

        self.error_label = ttk.Label(outer, text="", style="Error.TLabel", wraplength=520)
        self.error_label.pack(anchor="w", pady=(0, 5))
        try:
            self.already_licensed = is_licensed()
            self.device_request_code = "" if self.already_licensed else request_code()
        except LicenseError as exc:
            self.already_licensed = False
            self.device_request_code = ""
            self.error_label.configure(text=str(exc))
        self.received_license = ""

        self.status = ttk.Label(
            outer,
            text="Checking this device's license…" if not self.already_licensed else "A valid license is saved for this device.",
            style="Sub.TLabel",
            wraplength=520,
        )
        self.status.pack(anchor="w", pady=(2, 8))

        ttk.Label(outer, text="Installation folder").pack(anchor="w", pady=(2, 2))
        install_path_row = ttk.Frame(outer)
        install_path_row.pack(fill="x", pady=(2, 12))
        self.install_path = tk.StringVar(value=str(self.install_directory))
        self.install_path_entry = ttk.Entry(install_path_row, textvariable=self.install_path, state="readonly")
        self.install_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.browse_button = ttk.Button(install_path_row, text="Browse…", command=self.choose_install_directory)
        self.browse_button.pack(side="right")

        action_row = ttk.Frame(outer)
        action_row.pack(fill="x", pady=(2, 14))
        self.uninstall_button = ttk.Button(
            action_row,
            text="Uninstall",
            command=self.uninstall,
        )
        if self.installed_directory is not None:
            self.uninstall_button.pack(side="left")
        self.install_button = ttk.Button(
            action_row,
            text="Install",
            style="Accent.TButton",
            command=self.install,
        )
        self.install_button.pack(side="right")

        try:
            if self.already_licensed:
                self.status.configure(text="A valid license is saved for this device. Click Install to continue.")
            elif self.device_request_code:
                self.service_call()
        except LicenseError as exc:
            self.error_label.configure(text=str(exc))

    def choose_install_directory(self) -> None:
        initial_directory = self.install_directory
        while not initial_directory.is_dir() and initial_directory != initial_directory.parent:
            initial_directory = initial_directory.parent
        selected = filedialog.askdirectory(
            parent=self.root,
            title="Select installation folder",
            initialdir=str(initial_directory),
            mustexist=True,
        )
        if selected:
            self.install_directory = Path(selected).expanduser()
            self.install_path.set(str(self.install_directory))

    @staticmethod
    def _find_installed_directory() -> Path | None:
        candidates = []
        try:
            saved = Path(INSTALL_LOCATION_FILE.read_text(encoding="utf-8").strip())
            candidates.append(saved)
        except (OSError, ValueError):
            pass
        candidates.append(INSTALL_DIRECTORY)
        for candidate in candidates:
            if candidate.is_dir() and (candidate / APP_EXE_NAME).is_file():
                return candidate
        return None

    def uninstall(self) -> None:
        target = self.installed_directory
        if target is None or not (target / APP_EXE_NAME).is_file():
            messagebox.showerror("Uninstall unavailable", "The installed application folder could not be found.", parent=self.root)
            return
        data_directory = app_data_dir()
        confirm = messagebox.askyesno(
            "Uninstall Excel for Tally?",
            "This will permanently remove the application folder and erase this Windows account's saved profile, license, and preferences.\n\n"
            f"Application folder:\n{target}\n\n"
            f"App data:\n{data_directory}\n\n"
            "Generated Excel files saved elsewhere will not be removed. Continue?",
            icon="warning",
            parent=self.root,
        )
        if not confirm:
            return
        try:
            if INSTALL_MANIFEST_FILE.is_file():
                installed_files = json.loads(INSTALL_MANIFEST_FILE.read_text(encoding="utf-8"))
                target_root = target.resolve()
                for relative in installed_files:
                    candidate = (target_root / relative).resolve()
                    if candidate.is_relative_to(target_root) and candidate.is_file():
                        candidate.unlink()
                for directory in sorted(target_root.rglob("*"), key=lambda path: len(path.parts), reverse=True):
                    if directory.is_dir():
                        try:
                            directory.rmdir()
                        except OSError:
                            pass
                try:
                    target_root.rmdir()
                except OSError:
                    pass
            elif target.resolve() == INSTALL_DIRECTORY.resolve():
                # Older standard-path installs predate the per-file manifest.
                shutil.rmtree(target)
            else:
                raise OSError("This older custom-path installation has no safe uninstall file list.")
            if data_directory.exists():
                shutil.rmtree(data_directory)
            messagebox.showinfo("Uninstall complete", "Excel for Tally and its saved app data were removed.", parent=self.root)
            self.root.destroy()
        except OSError as exc:
            messagebox.showerror("Uninstall failed", str(exc), parent=self.root)

    def service_call(self) -> None:
        self._service_after_id = None
        code = self.device_request_code
        if not code:
            self.status.configure(text="Could not create a license request for this device.", style="Error.TLabel")
            return
        self.install_button.configure(state="disabled")
        self.status.configure(text="Sending this device's license request…", style="Sub.TLabel")

        def worker() -> None:
            result: dict | None = None
            error = ""
            try:
                result = submit_online_license_request(code, DEFAULT_LICENSE_SERVICE_URL)
            except LicenseError as exc:
                error = str(exc)
            try:
                self.root.after(0, lambda: self.finish_service_call(result, error))
            except tk.TclError:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def finish_service_call(self, result: dict | None, error: str) -> None:
        self.install_button.configure(state="normal")
        if error:
            self.status.configure(
                text=f"Could not send the license request: {error} Retrying automatically in {self._retry_delay_ms // 1_000} seconds. Keep setup open.",
                style="Error.TLabel",
            )
            self._schedule_service_check(self._next_retry_delay(), submit=True)
            return
        if result is None:
            self.status.configure(
                text=f"The license service returned no result. Retrying automatically in {self._retry_delay_ms // 1_000} seconds. Keep setup open.",
                style="Error.TLabel",
            )
            self._schedule_service_check(self._next_retry_delay(), submit=True)
            return
        self._retry_delay_ms = 5_000
        state = result.get("status")
        if state == "approved" and result.get("license_token"):
            self._receive_license(str(result["license_token"]))
        elif state == "pending":
            self.status.configure(
                text="License request sent. Awaiting response.",
                style="Sub.TLabel",
            )
            self._schedule_service_check(5_000)
        elif state == "rejected":
            self.status.configure(text="A license could not be issued for this device.", style="Error.TLabel")
        else:
            self.status.configure(
                text=f"The license service returned an unexpected status. Retrying automatically in {self._retry_delay_ms // 1_000} seconds. Keep setup open.",
                style="Error.TLabel",
            )
            self._schedule_service_check(self._next_retry_delay(), submit=True)

    def _next_retry_delay(self) -> int:
        delay = self._retry_delay_ms
        self._retry_delay_ms = min(self._retry_delay_ms * 2, 60_000)
        return delay

    def _schedule_service_check(self, delay_ms: int, *, submit: bool = False) -> None:
        if self._service_after_id is not None:
            try:
                self.root.after_cancel(self._service_after_id)
            except tk.TclError:
                pass
        callback = self.service_call if submit else self.check_service_status
        self._service_after_id = self.root.after(delay_ms, callback)

    def check_service_status(self) -> None:
        self._service_after_id = None
        code = self.device_request_code
        if not code:
            return
        self.status.configure(text="Checking license status…", style="Sub.TLabel")

        def worker() -> None:
            result: dict | None = None
            error = ""
            try:
                result = check_online_license_request(code, DEFAULT_LICENSE_SERVICE_URL)
            except LicenseError as exc:
                error = str(exc)
            try:
                self.root.after(0, lambda: self.finish_status_check(result, error))
            except tk.TclError:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def finish_status_check(self, result: dict | None, error: str) -> None:
        if error or result is None:
            detail = error or "The license service returned no result."
            delay = self._next_retry_delay()
            self.status.configure(
                text=f"Could not check approval: {detail} Retrying automatically in {delay // 1_000} seconds. Keep setup open.",
                style="Error.TLabel",
            )
            self._schedule_service_check(delay)
            return
        self._retry_delay_ms = 5_000
        state = result.get("status")
        if state == "approved" and result.get("license_token"):
            self._receive_license(str(result["license_token"]))
        elif state == "pending":
            self.status.configure(
                text="License request sent. Awaiting response.",
                style="Sub.TLabel",
            )
            self._schedule_service_check(5_000)
        elif state == "rejected":
            self.status.configure(text="A license could not be issued for this device.", style="Error.TLabel")
        else:
            delay = self._next_retry_delay()
            self.status.configure(
                text=f"The license service returned an unexpected status. Retrying automatically in {delay // 1_000} seconds. Keep setup open.",
                style="Error.TLabel",
            )
            self._schedule_service_check(delay)

    def _receive_license(self, token: str) -> None:
        if self._service_after_id is not None:
            try:
                self.root.after_cancel(self._service_after_id)
            except tk.TclError:
                pass
            self._service_after_id = None
        self.received_license = token
        self.status.configure(text="License obtained successfully. You can install now.", style="Sub.TLabel")

    @staticmethod
    def payload_path() -> Path:
        bundle_root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
        return bundle_root / "payload"

    def install(self) -> None:
        if self._install_check_running:
            return
        self._install_check_running = True
        self.install_button.configure(state="disabled")
        self.status.configure(text="Checking the internet connection to the licensing service…", style="Sub.TLabel")

        def worker() -> None:
            error = ""
            try:
                check_license_service(DEFAULT_LICENSE_SERVICE_URL)
            except LicenseError as exc:
                error = str(exc)
            try:
                self.root.after(0, lambda: self.finish_network_check(error))
            except tk.TclError:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def finish_network_check(self, error: str) -> None:
        self._install_check_running = False
        self.install_button.configure(state="normal")
        if error:
            self.status.configure(
                text="Setup cannot reach the online licensing service. Connect this computer to the internet, then try again.",
                style="Error.TLabel",
            )
            messagebox.showwarning(
                "Internet connection required",
                "Connect this computer to the internet. Setup must reach the licensing service before it can install.",
                parent=self.root,
            )
            return
        self._install_after_network_check()

    def _install_after_network_check(self) -> None:
        try:
            already_licensed = is_licensed()
            token = None if already_licensed else self.received_license.strip()
            if not already_licensed and not token:
                self.status.configure(
                    text="License request sent. Awaiting response. Keep setup open.",
                    style="Sub.TLabel",
                )
                return
            if not already_licensed and not verify_license(token or ""):
                self.status.configure(
                    text="License is incorrect or belongs to a different device. Nothing was installed.",
                    style="Error.TLabel",
                )
                messagebox.showerror(
                    "License verification failed",
                    "This license is invalid or belongs to another device. The software was not installed.",
                    parent=self.root,
                )
                return

            payload = self.payload_path()
            if not payload.is_dir() or not (payload / APP_EXE_NAME).is_file():
                raise OSError("The application files are missing from this setup package.")
            if self.install_directory.exists() and not self.install_directory.is_dir():
                raise OSError("The selected installation path is not a folder.")

            self.install_button.configure(state="disabled")
            self.status.configure(
                text=(
                    "Installing with the license already saved on this device…"
                    if already_licensed
                    else "License verified. Installing…"
                ),
                style="Sub.TLabel",
            )
            self.install_directory.mkdir(parents=True, exist_ok=True)
            destination = self.install_directory / APP_EXE_NAME
            shutil.copytree(payload, self.install_directory, dirs_exist_ok=True)
            if token:
                activate_license(token)
            INSTALL_LOCATION_FILE.parent.mkdir(parents=True, exist_ok=True)
            INSTALL_LOCATION_FILE.write_text(str(self.install_directory.resolve()), encoding="utf-8")
            INSTALL_MANIFEST_FILE.write_text(
                json.dumps([str(path.relative_to(payload)) for path in payload.rglob("*") if path.is_file()], indent=2),
                encoding="utf-8",
            )
            self.installed_directory = self.install_directory
            if not self.uninstall_button.winfo_manager():
                self.uninstall_button.pack(side="left")

            completion = (
                "Installation completed using the license already saved on this device."
                if already_licensed
                else "Installation completed. This device's license is saved."
            )
            self.status.configure(text=completion, style="Sub.TLabel")
            messagebox.showinfo(
                "Installation complete",
                f"{APP_NAME} was installed. {completion}\n\nRun:\n{destination}",
                parent=self.root,
            )
            self.root.destroy()
        except (OSError, LicenseError) as exc:
            self.install_button.configure(state="normal")
            self.status.configure(text=f"Installation failed: {exc}", style="Error.TLabel")
            messagebox.showerror("Installation failed", str(exc), parent=self.root)


def main() -> None:
    root = tk.Tk()
    SetupWindow(root)
    root.mainloop()


if __name__ == "__main__":
    main()
