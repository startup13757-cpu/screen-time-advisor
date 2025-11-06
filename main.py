"""
screentime_full.py
Modern Dark-mode Screen Time Advisor (Full) — features:
- Live tracking (background thread)
- Dark UI (customtkinter)
- Live app usage table + current active app + total time
- Pie chart dashboard (matplotlib)
- Export log (CSV)
- Minimize to system tray (pystray) with Restore/Exit
- Auto-start on Windows (create/remove shortcut in Startup folder)
"""

import time
import threading
import psutil
import win32gui
import win32process
import os
import sys
from collections import defaultdict
from datetime import datetime
import platform

# UI + plotting + tray
import customtkinter as ctk
from tkinter import ttk
from tkinter import messagebox
from matplotlib import pyplot as plt
import pandas as pd

# Tray & icon
import pystray
from PIL import Image, ImageDraw

# For creating Windows shortcut
try:
    import pythoncom
    from win32com.shell import shell, shellcon
    from win32com.client import Dispatch
except Exception:
    # Non-windows or modules missing: auto-start feature will be disabled
    pass

# --------------------------
# Utils
# --------------------------

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

def is_windows():
    return platform.system() == "Windows"

def normalize_name(process_name: str, window_title: str = ""):
    """Return a clean friendly app name."""
    if not process_name:
        # fallback to window_title text
        if window_title:
            # try last segment after " - "
            seg = window_title.split(" - ")[-1]
            return seg if seg.strip() else "Unknown"
        return "Unknown"
    proc = process_name.replace(".exe", "").strip().lower()
    name_map = {
        "code": "VS Code",
        "code.exe": "VS Code",
        "chrome": "Google Chrome",
        "msedge": "Microsoft Edge",
        "firefox": "Firefox",
        "notepad": "Notepad",
        "explorer": "File Explorer",
        "spotify": "Spotify",
        "discord": "Discord",
        "steam": "Steam",
        "python": "Python",
        "pycharm64": "PyCharm",
        "powershell": "PowerShell",
        "cmd": "Command Prompt",
        "excel": "MS Excel",
        "word": "MS Word",
        "powerpnt": "MS PowerPoint",
        "slack": "Slack",
    }
    return name_map.get(proc, proc.title())

def get_active_process_and_title():
    """Return (process_name, window_title) for current foreground window."""
    try:
        hwnd = win32gui.GetForegroundWindow()
        if hwnd == 0:
            return (None, None)
        window_title = win32gui.GetWindowText(hwnd)
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        process = psutil.Process(pid)
        return (process.name(), window_title)
    except Exception:
        return (None, None)

def ensure_dir(path):
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)

# --------------------------
# Main App Class
# --------------------------

class ScreenTimeApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("🕒 Screen Time Advisor — Full")
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.geometry("820x560")

        # Data
        self.usage = defaultdict(int)     # friendly_name -> seconds
        self.current_app = None           # friendly name
        self.current_app_raw = None       # raw process name
        self.last_switch_time = None
        self.tracking = False
        self.track_thread = None
        self.track_stop_event = threading.Event()

        # Logs folder
        self.log_folder = os.path.join(os.getcwd(), "DailyLogs")
        ensure_dir(self.log_folder)

        # Tray icon
        self.tray_icon = None
        self.tray_thread = None
        self.is_tray_active = False

        # Auto-start setting (Windows only)
        self.autostart_enabled = False
        self.startup_shortcut_name = "ScreenTimeAdvisor.lnk"

        # Build UI
        self._build_ui()

        # periodic UI refresh (table live)
        self.after(1000, self._periodic_refresh)

    # ---- UI ----
    def _build_ui(self):
        header = ctk.CTkFrame(self)
        header.pack(fill="x", padx=12, pady=8)

        title = ctk.CTkLabel(header, text="📊 Screen Time Advisor — Full", font=("Roboto", 20, "bold"))
        title.pack(side="left", padx=8)

        # Controls frame
        controls = ctk.CTkFrame(self)
        controls.pack(fill="x", padx=12, pady=(0,10))

        # Left controls
        left = ctk.CTkFrame(controls)
        left.pack(side="left", padx=8, pady=8)

        self.active_label = ctk.CTkLabel(left, text="Active App: —", font=("Roboto", 16))
        self.active_label.pack(anchor="w", pady=(4,6))

        self.total_label = ctk.CTkLabel(left, text="Total tracked: 0m", font=("Roboto", 14))
        self.total_label.pack(anchor="w", pady=(0,6))

        btn_row = ctk.CTkFrame(left)
        btn_row.pack(anchor="w", pady=6)
        self.start_btn = ctk.CTkButton(btn_row, text="▶ Start", width=120, command=self.start_tracking)
        self.start_btn.grid(row=0, column=0, padx=6)
        self.stop_btn = ctk.CTkButton(btn_row, text="⏹ Stop", width=120, command=self.stop_tracking, state="disabled")
        self.stop_btn.grid(row=0, column=1, padx=6)

        self.export_btn = ctk.CTkButton(left, text="💾 Export CSV", width=120, command=self.export_csv)
        self.export_btn.pack(pady=8, anchor="w")

        self.chart_btn = ctk.CTkButton(left, text="📈 Show Dashboard", width=160, command=self.show_dashboard)
        self.chart_btn.pack(pady=4, anchor="w")

        # Auto-start control (Windows only)
        if is_windows():
            self.autostart_toggle = ctk.CTkSwitch(left, text="Auto-start on Windows login", command=self.toggle_autostart)
            self.autostart_toggle.pack(pady=6, anchor="w")
            # Check existing shortcut
            self.autostart_toggle.configure(state="normal")
            self.autostart_enabled = self._check_autostart_shortcut()
            self.autostart_toggle.select() if self.autostart_enabled else self.autostart_toggle.deselect()
        else:
            lbl = ctk.CTkLabel(left, text="Auto-start only available on Windows", font=("Roboto", 11))
            lbl.pack(pady=6, anchor="w")

        # Right: table
        right = ctk.CTkFrame(controls)
        right.pack(side="left", padx=8, pady=8, fill="both", expand=True)

        tree_frame = ctk.CTkFrame(right)
        tree_frame.pack(fill="both", expand=True, padx=8, pady=8)

        cols = ("App", "Time (min)")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=18)
        self.tree.heading("App", text="Application")
        self.tree.heading("Time (min)", text="Time (min)")
        self.tree.column("App", width=420, anchor="w")
        self.tree.column("Time (min)", width=100, anchor="center")
        self.tree.pack(fill="both", expand=True)

        # Bottom status
        self.status_label = ctk.CTkLabel(self, text="Status: Stopped", anchor="w")
        self.status_label.pack(fill="x", padx=12, pady=(4,12))

    # ---- Tracking ----
    def start_tracking(self):
        if self.tracking:
            return
        self.tracking = True
        self.track_stop_event.clear()
        self.last_switch_time = time.time()
        self.track_thread = threading.Thread(target=self._track_loop, daemon=True)
        self.track_thread.start()
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.status_label.configure(text="Status: Tracking (in background)")

    def stop_tracking(self):
        if not self.tracking:
            return
        self.tracking = False
        self.track_stop_event.set()
        # record last app
        self._record_current_app()
        self.start_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.status_label.configure(text="Status: Stopped")
        # save a daily snapshot automatically
        self._save_daily_snapshot()

    def _track_loop(self):
        poll_interval = 1.0
        while not self.track_stop_event.is_set():
            proc_name, title = get_active_process_and_title()
            friendly = normalize_name(proc_name, title)
            now = time.time()

            if self.current_app is None:
                self.current_app = friendly
                self.current_app_raw = proc_name
                self.last_switch_time = now
            elif friendly != self.current_app:
                # accumulate duration for previous app
                duration = now - self.last_switch_time
                self.usage[self.current_app] += int(duration)
                # switch
                self.current_app = friendly
                self.current_app_raw = proc_name
                self.last_switch_time = now

            # if still same app, we don't update per-second to reduce GUI churn
            time.sleep(poll_interval)

        # When stopping, record last running span
        self._record_current_app()
        # Auto-save snapshot
        self._save_daily_snapshot()

    def _record_current_app(self):
        if self.current_app and self.last_switch_time:
            duration = time.time() - self.last_switch_time
            self.usage[self.current_app] += int(duration)
            self.last_switch_time = time.time()

    # ---- UI refresh / show ----
    def _periodic_refresh(self):
        # update labels and tree
        if self.tracking:
            total_seconds = sum(self.usage.values())
            # include currently running app duration
            if self.current_app and self.last_switch_time:
                total_seconds += int(time.time() - self.last_switch_time)
        else:
            total_seconds = sum(self.usage.values())

        total_mins = total_seconds // 60
        self.total_label.configure(text=f"Total tracked: {total_mins} min")
        if self.current_app:
            self.active_label.configure(text=f"Active App: {self.current_app}")
        else:
            self.active_label.configure(text="Active App: —")

        # refresh tree
        for item in self.tree.get_children():
            self.tree.delete(item)

        # sort by seconds desc
        items = sorted(self.usage.items(), key=lambda x: -x[1])
        for app, secs in items:
            # show minutes (1 decimal)
            mins = round(secs / 60, 2)
            self.tree.insert("", "end", values=(app, f"{mins:.2f}"))

        # schedule next refresh
        self.after(1500, self._periodic_refresh)

    # ---- Charts / Export ----
    def show_dashboard(self):
        if not self.usage:
            messagebox.showinfo("Dashboard", "No data yet to show.")
            return
        labels = []
        times = []
        for k, v in sorted(self.usage.items(), key=lambda x: -x[1]):
            labels.append(k)
            times.append(v / 60.0)
        plt.figure(figsize=(7,7))
        plt.pie(times, labels=labels, autopct='%1.1f%%', startangle=140)
        plt.title(f"App Usage Distribution ({datetime.now().date().isoformat()})")
        plt.show()

    def export_csv(self):
        if not self.usage:
            messagebox.showinfo("Export", "No data to export.")
            return
        df = pd.DataFrame([{"App": k, "Time (min)": round(v/60, 2)} for k, v in self.usage.items()])
        filename = os.path.join(self.log_folder, f"screentime_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.csv")
        df.to_csv(filename, index=False)
        messagebox.showinfo("Export", f"Saved CSV to:\n{filename}")

    # ---- Daily snapshot save ----
    def _save_daily_snapshot(self):
        """Save a daily CSV into DailyLogs folder for records."""
        if not self.usage:
            return
        ensure_dir(self.log_folder)
        filename = os.path.join(self.log_folder, f"daily_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.csv")
        df = pd.DataFrame([{"App": k, "Time (min)": round(v/60, 2)} for k, v in self.usage.items()])
        df.to_csv(filename, index=False)

    # ---- Tray integration ----
    def _create_image_for_tray(self, size=64, color1=(40, 120, 220), color2=(255,255,255)):
        # creates a simple circular icon with letter ST
        img = Image.new('RGBA', (size, size), (0,0,0,0))
        d = ImageDraw.Draw(img)
        d.ellipse((4,4,size-4,size-4), fill=color1)
        # draw letters ST
        d.text((size*0.28, size*0.22), "ST", fill=color2)
        return img

    def _start_tray(self):
        if self.is_tray_active:
            return
        image = self._create_image_for_tray()
        menu = pystray.Menu(
            pystray.MenuItem("Restore", lambda _, __=None: self.after(0, self._restore_from_tray)),
            pystray.MenuItem("Open Dashboard", lambda _, __=None: self.after(0, self._restore_from_tray)),
            pystray.MenuItem("Exit", lambda _, __=None: self.after(0, self._tray_exit))
        )
        self.tray_icon = pystray.Icon("screentime", image, "Screen Time Advisor", menu)
        # run icon in separate thread
        self.tray_thread = threading.Thread(target=self.tray_icon.run, daemon=True)
        self.tray_thread.start()
        self.is_tray_active = True

    def minimize_to_tray(self, event=None):
        # hide window and start tray
        self.withdraw()
        self._start_tray()
        self.status_label.configure(text="Status: Minimized to tray")

    def _restore_from_tray(self):
        if self.tray_icon:
            try:
                self.tray_icon.stop()
            except Exception:
                pass
        self.deiconify()
        self.is_tray_active = False
        self.status_label.configure(text="Status: Restored")

    def _tray_exit(self):
        # Stop tray and quit app
        try:
            if self.tray_icon:
                self.tray_icon.stop()
        except Exception:
            pass
        # ensure tracking stops and save
        if self.tracking:
            self.stop_tracking()
        self.destroy()
        sys.exit(0)

    # ---- Auto-start on Windows ----
    def _get_startup_shortcut_path(self):
        # user's startup folder
        if not is_windows():
            return None
        startup = shell.SHGetFolderPath(0, shellcon.CSIDL_STARTUP, None, 0)
        return os.path.join(startup, self.startup_shortcut_name)

    def _create_startup_shortcut(self):
        """Create a .lnk in user's Startup folder to run this script on login (Windows)."""
        if not is_windows():
            return False
        try:
            startup_path = self._get_startup_shortcut_path()
            target = sys.executable  # python exe
            script = os.path.abspath(__file__)
            args = f'"{script}"'
            shell_obj = Dispatch('WScript.Shell')
            shortcut = shell_obj.CreateShortcut(startup_path)
            shortcut.TargetPath = target
            shortcut.Arguments = args
            shortcut.WorkingDirectory = os.path.dirname(script)
            shortcut.IconLocation = script
            shortcut.save()
            return True
        except Exception as e:
            print("Auto-start create error:", e)
            return False

    def _remove_startup_shortcut(self):
        try:
            path = self._get_startup_shortcut_path()
            if path and os.path.exists(path):
                os.remove(path)
                return True
            return False
        except Exception as e:
            print("Auto-start remove error:", e)
            return False

    def _check_autostart_shortcut(self):
        path = self._get_startup_shortcut_path()
        return os.path.exists(path) if path else False

    def toggle_autostart(self):
        if not is_windows():
            messagebox.showinfo("Auto-start", "Auto-start is only available on Windows.")
            return
        current = self._check_autostart_shortcut()
        if current:
            ok = self._remove_startup_shortcut()
            if ok:
                messagebox.showinfo("Auto-start", "Auto-start disabled.")
                self.autostart_enabled = False
                self.autostart_toggle.deselect()
            else:
                messagebox.showwarning("Auto-start", "Couldn't remove startup shortcut (permissions?).")
        else:
            ok = self._create_startup_shortcut()
            if ok:
                messagebox.showinfo("Auto-start", "Auto-start enabled (shortcut created).")
                self.autostart_enabled = True
                self.autostart_toggle.select()
            else:
                messagebox.showwarning("Auto-start", "Couldn't create startup shortcut. Try running as administrator.")

    # ---- Closing behavior ----
    def on_close(self):
        # minimize to tray instead of closing
        if messagebox.askyesno("Minimize to tray?", "Minimize to tray instead of closing? (Yes = minimize, No = close)"):
            self.minimize_to_tray()
        else:
            # stop tracking & cleanup
            if self.tracking:
                self.stop_tracking()
            # stop tray if present
            if self.tray_icon:
                try:
                    self.tray_icon.stop()
                except Exception:
                    pass
            self.destroy()
            sys.exit(0)

# --------------------------
# Run app
# --------------------------

if __name__ == "__main__":
    app = ScreenTimeApp()
    # Bind minimize event (window manager minimize)
    app.bind("<Unmap>", lambda e: (app.minimize_to_tray() if e.widget.state() == 'iconic' else None))
    app.mainloop()
