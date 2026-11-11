"""Small elevated Windows installer for the SKP Otomatis desktop app."""
import base64
import os
import shutil
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import winreg


def powershell(script):
    encoded = base64.b64encode(script.encode("utf-16le")).decode("ascii")
    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
        capture_output=True,
        text=True,
    )
    if result.returncode:
        raise RuntimeError(result.stderr.strip() or "Gagal membuat shortcut Windows.")


def shortcut(link_path, target, description):
    esc = lambda value: value.replace("'", "''")
    powershell(
        "$w=New-Object -ComObject WScript.Shell;"
        f"$s=$w.CreateShortcut('{esc(link_path)}');"
        f"$s.TargetPath='{esc(target)}';"
        f"$s.WorkingDirectory='{esc(os.path.dirname(target))}';"
        f"$s.Description='{esc(description)}';$s.Save()"
    )


def main():
    root = tk.Tk()
    root.title("Instal SKP Otomatis")
    root.geometry("520x350")
    root.resizable(False, False)
    root.configure(bg="#f3f6fb")
    style = ttk.Style(root)
    try:
        style.theme_use("vista")
    except tk.TclError:
        style.theme_use("clam")
    style.configure("TFrame", background="#f3f6fb")
    style.configure("TLabel", background="#f3f6fb", foreground="#18243a", font=("Segoe UI", 10))
    style.configure("Title.TLabel", font=("Segoe UI", 18, "bold"))
    style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 9))

    content = ttk.Frame(root, padding=24)
    content.pack(fill="both", expand=True)
    ttk.Label(content, text="SKP Otomatis", style="Title.TLabel").pack(anchor="w")
    ttk.Label(content, text="Pasang aplikasi untuk semua pengguna komputer ini.").pack(anchor="w", pady=(5, 20))
    ttk.Label(content, text="Lokasi pemasangan").pack(anchor="w")
    default_path = os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "SKP Otomatis")
    path_var = tk.StringVar(value=default_path)
    row = ttk.Frame(content)
    row.pack(fill="x", pady=(6, 16))
    ttk.Entry(row, textvariable=path_var).pack(side="left", fill="x", expand=True)
    def browse():
        folder = filedialog.askdirectory(title="Pilih lokasi pemasangan", initialdir=path_var.get())
        if folder:
            path_var.set(os.path.join(folder, "SKP Otomatis"))
    ttk.Button(row, text="Pilih…", command=browse).pack(side="left", padx=(8, 0))
    desktop_var = tk.BooleanVar(value=True)
    launch_var = tk.BooleanVar(value=True)
    ttk.Checkbutton(content, text="Buat shortcut di Desktop", variable=desktop_var).pack(anchor="w", pady=2)
    ttk.Checkbutton(content, text="Jalankan aplikasi setelah pemasangan", variable=launch_var).pack(anchor="w", pady=2)
    status = tk.StringVar(value="Pemasangan memerlukan izin Administrator Windows.")
    ttk.Label(content, textvariable=status, wraplength=460).pack(anchor="w", pady=(16, 8))
    progress = ttk.Progressbar(content, mode="indeterminate")
    progress.pack(fill="x", pady=(0, 12))
    buttons = ttk.Frame(content)
    buttons.pack(fill="x")

    def install():
        destination = os.path.abspath(os.path.expandvars(path_var.get().strip()))
        if not destination or destination == os.path.abspath(os.sep):
            messagebox.showerror("Lokasi tidak valid", "Pilih folder pemasangan yang valid.", parent=root)
            return
        app = os.path.join(destination, "SKP-Otomatis.exe")
        payload = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
        source_app = os.path.join(payload, "payload", "SKP-Otomatis.exe")
        source_uninstall = os.path.join(payload, "payload", "uninstall.ps1")
        if not os.path.isfile(source_app):
            messagebox.showerror("Paket tidak lengkap", "File aplikasi tidak ditemukan di dalam installer.", parent=root)
            return
        install_button.configure(state="disabled")
        cancel_button.configure(state="disabled")
        status.set("Memasang aplikasi…")
        progress.start(10)
        root.update_idletasks()
        try:
            os.makedirs(destination, exist_ok=True)
            shutil.copy2(source_app, app)
            if os.path.isfile(source_uninstall):
                shutil.copy2(source_uninstall, os.path.join(destination, "uninstall.ps1"))
            start_menu = os.path.join(os.environ.get("ProgramData", r"C:\ProgramData"), "Microsoft", "Windows", "Start Menu", "Programs", "SKP Otomatis")
            os.makedirs(start_menu, exist_ok=True)
            shortcut(os.path.join(start_menu, "SKP Otomatis.lnk"), app, "SKP Otomatis")
            if desktop_var.get():
                desktop = os.path.join(os.environ.get("PUBLIC", r"C:\Users\Public"), "Desktop", "SKP Otomatis.lnk")
                shortcut(desktop, app, "SKP Otomatis")
            key_path = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\SKP-Otomatis"
            with winreg.CreateKeyEx(winreg.HKEY_LOCAL_MACHINE, key_path, 0, winreg.KEY_SET_VALUE | winreg.KEY_WOW64_64KEY) as key:
                values = {
                    "DisplayName": "SKP Otomatis",
                    "DisplayVersion": "2.0.0",
                    "Publisher": "SKP Otomatis",
                    "InstallLocation": destination,
                    "DisplayIcon": app,
                    "UninstallString": 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File "' + os.path.join(destination, "uninstall.ps1") + '"',
                }
                for name, value in values.items():
                    winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)
            progress.stop()
            status.set("Pemasangan selesai.")
            messagebox.showinfo("Selesai", "SKP Otomatis berhasil dipasang.", parent=root)
            if launch_var.get():
                os.startfile(app)
            root.destroy()
        except Exception as exc:
            progress.stop()
            status.set("Pemasangan gagal.")
            install_button.configure(state="normal")
            cancel_button.configure(state="normal")
            messagebox.showerror("Gagal memasang", str(exc), parent=root)

    install_button = ttk.Button(buttons, text="Pasang", style="Accent.TButton", command=install)
    install_button.pack(side="right")
    cancel_button = ttk.Button(buttons, text="Batal", command=root.destroy)
    cancel_button.pack(side="right", padx=(0, 8))
    root.mainloop()


if __name__ == "__main__":
    main()
