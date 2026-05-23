import tkinter as tk
from tkinter import simpledialog, messagebox
import xlwings as xw
import ctypes
import threading
import time
import datetime
import pytz
import json
import os
import sys

# === Position storage file ===
POS_FILE = "widget_position.json"

# === Setup Prompt root ===
root_prompt = tk.Tk()
root_prompt.withdraw()

# === Prompt for Sheet Name (max 5 characters) ===
while True:
    sheet_name = simpledialog.askstring("Sheet Name", "Enter Excel sheet name (max 5 chars):", parent=root_prompt)
    if sheet_name is None:
        sys.exit(0)  # User cancelled
    sheet_name = sheet_name.strip()[:5]
    if sheet_name:
        break

# === Prompt for Target Time (max 5 characters) ===
def to_time(value):
    if isinstance(value, datetime.datetime):
        return value.time()
    elif isinstance(value, datetime.time):
        return value
    elif isinstance(value, float):
        seconds = int(value * 86400)
        return (datetime.datetime.min + datetime.timedelta(seconds=seconds)).time()
    elif isinstance(value, str):
        for fmt in ("%H:%M", "%I:%M %p"):
            try:
                return datetime.datetime.strptime(value.strip(), fmt).time()
            except:
                continue
    return None

while True:
    target_time_str = simpledialog.askstring("Target Time", "Enter target time (HH:MM, 24h):", parent=root_prompt)
    if target_time_str is None:
        sys.exit(0)
    target_time_str = target_time_str.strip()[:5]
    target_time = to_time(target_time_str)
    if target_time:
        break
    messagebox.showerror("Invalid Time", "Please enter time in HH:MM format.")

# === Timezone Setup ===
local_tz = datetime.datetime.now().astimezone().tzinfo
ph_tz = pytz.timezone("Asia/Manila")

def get_ph_now():
    return datetime.datetime.now(tz=local_tz).astimezone(ph_tz)

now_ph = get_ph_now()
target_datetime_ph = now_ph.replace(hour=target_time.hour, minute=target_time.minute, second=0, microsecond=0)
if target_datetime_ph <= now_ph:
    if messagebox.askyesno("Target Time", "Entered time is earlier than now. Did you mean tomorrow?"):
        target_datetime_ph += datetime.timedelta(days=1)

# === GUI Setup ===
win_width, win_height = 600, 60
user32 = ctypes.windll.user32
screen_width = user32.GetSystemMetrics(0)
screen_height = user32.GetSystemMetrics(1)
default_x = (screen_width - win_width) // 2
default_y = 0

def load_position():
    if os.path.exists(POS_FILE):
        try:
            with open(POS_FILE, "r") as f:
                data = json.load(f)
            x = data.get("x", default_x)
            y = data.get("y", default_y)
            if 0 <= x <= screen_width - win_width and 0 <= y <= screen_height - win_height:
                return x, y
        except:
            pass
    return default_x, default_y

def save_position(x, y):
    with open(POS_FILE, "w") as f:
        json.dump({"x": x, "y": y}, f)

start_x, start_y = load_position()

root = tk.Tk()
root.overrideredirect(True)
root.attributes("-topmost", True)
root.geometry(f"{win_width}x{win_height}+{start_x}+{start_y}")
root.configure(bg="black")

# === DRAG + LOCK ===
is_locked = False
drag_data = {"x": 0, "y": 0}

def start_drag(event):
    if not is_locked:
        drag_data["x"] = event.x
        drag_data["y"] = event.y

def do_drag(event):
    if not is_locked:
        x = root.winfo_x() + event.x - drag_data["x"]
        y = root.winfo_y() + event.y - drag_data["y"]
        root.geometry(f"+{x}+{y}")

def end_drag(event):
    if not is_locked:
        save_position(root.winfo_x(), root.winfo_y())

top_bar = tk.Frame(root, bg="black", height=20)
top_bar.pack(fill="x", side="top")
top_bar.bind("<ButtonPress-1>", start_drag)
top_bar.bind("<B1-Motion>", do_drag)
top_bar.bind("<ButtonRelease-1>", end_drag)

def toggle_lock():
    global is_locked
    is_locked = not is_locked
    lock_button.config(text="🔒" if is_locked else "🔓")

def reset_position():
    root.geometry(f"{win_width}x{win_height}+{default_x}+{default_y}")
    save_position(default_x, default_y)

def close_program():
    if messagebox.askyesno("Close Tracker", "Close tracker?"):
        root.destroy()
        os._exit(0)  # Kill everything without console message

# === Buttons in order: Reset 🔄, Lock 🔓, Close ❌ ===
reset_button = tk.Button(top_bar, text="🔄", font=("Segoe UI Emoji", 10), bg="black", fg="white",
                         relief="flat", bd=0, command=reset_position, width=2, padx=2)
lock_button = tk.Button(top_bar, text="🔓", font=("Segoe UI Emoji", 10), bg="black", fg="white",
                        relief="flat", bd=0, command=toggle_lock, width=2, padx=2)
close_button = tk.Button(top_bar, text="❌", font=("Segoe UI Emoji", 10), bg="black", fg="white",
                         relief="flat", bd=0, command=close_program, width=2, padx=2)

# ✅ Correct order
reset_button.pack(side="right", padx=(5, 0), pady=2)
lock_button.pack(side="right", padx=(5, 0), pady=2)
close_button.pack(side="right", padx=5, pady=2)

# === Labels ===
frame = tk.Frame(root, bg="black")
frame.pack(fill="both", expand=True)
label_titles = ["Current %", "Productivity", "Reports", "Pace Status", "Time/Productivity"]
labels = []

for title in label_titles:
    label = tk.Label(frame, text=title, font=("Consolas", 11, "bold"),
                     fg="white", bg="black", padx=10)
    label.pack(side="left", expand=True, fill="both", padx=5, pady=5)
    labels.append(label)

# === Helper functions ===
def get_earliest_log_time(sht):
    d_times = sht.range("D2:D100").value
    j_times = sht.range("J2:J100").value
    times = []
    for t in (d_times or []) + (j_times or []):
        if isinstance(t, datetime.datetime):
            times.append(t)
        elif isinstance(t, float):
            try:
                dt = datetime.datetime.combine(datetime.date.today(), datetime.time()) + datetime.timedelta(days=t)
                times.append(dt)
            except:
                pass
    if times:
        return min(times).replace(tzinfo=local_tz).astimezone(ph_tz)
    return None

def calculate_pace(current_percent, target_datetime_ph, start_time):
    now = get_ph_now()
    if not start_time:
        return "Waiting for logs...", "white"
    elapsed_hours = (now - start_time).total_seconds() / 3600
    total_hours = (target_datetime_ph - start_time).total_seconds() / 3600
    if total_hours <= 0:
        return "⚠️ Invalid target", "white"
    if elapsed_hours <= 0:
        return "⚠️ Not started", "white"
    current_pace = current_percent / elapsed_hours
    target_pace = 100 / total_hours
    status = f"{current_pace:.2f} vs {target_pace:.2f}%/hr"
    color = "green" if current_pace >= target_pace else "red"
    return status, color

def productivity_metrics(sht, now):
    try:
        recent_log_time = get_earliest_log_time(sht)
        if not recent_log_time:
            return "No logs found", "white"
        elapsed = now - recent_log_time
        elapsed_hours = elapsed.total_seconds() / 3600
        val_d7 = sht.range("D7").value
        if not isinstance(val_d7, (float, int)) or not (0 < val_d7 <= 1):
            return "Invalid productivity", "white"
        productivity = val_d7
        time_per_percent = elapsed.total_seconds() / (productivity * 100)
        return f"⏱️ {elapsed_hours:.2f}h | ⌛ {time_per_percent:.1f}s/%", "cyan"
    except Exception as e:
        return f"Err: {e}", "white"

# === Update loop ===
def update_loop():
    while True:
        try:
            wb = xw.apps.active.books.active
            sht = wb.sheets[sheet_name]
            val_d7 = sht.range("D7").value
            val_e7 = sht.range("E7").value
            val_u14 = sht.range("U14").value
            current_percent = (val_d7 if isinstance(val_d7, (int, float)) else 0) * 100
            productivity_percent = (val_e7 if isinstance(val_e7, (int, float)) else 0) * 100
            reports = int(val_u14) if isinstance(val_u14, (int, float)) else 0
            labels[0].config(text=f"{current_percent:.2f}%")
            labels[1].config(text=f"{productivity_percent:.2f}%")
            labels[2].config(text=f"{reports}")
            start_time = get_earliest_log_time(sht)
            pace_text, pace_color = calculate_pace(current_percent, target_datetime_ph, start_time)
            labels[3].config(text=pace_text, fg=pace_color)
            prod_text, prod_color = productivity_metrics(sht, get_ph_now())
            labels[4].config(text=prod_text, fg=prod_color)
        except Exception as e:
            print(f"[Error] {e}")
            for label in labels:
                label.config(text="Err", fg="white")
        time.sleep(2)

threading.Thread(target=update_loop, daemon=True).start()
root.mainloop()
