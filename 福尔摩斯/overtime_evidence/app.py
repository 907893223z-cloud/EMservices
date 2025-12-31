import argparse
import binascii
import datetime as dt
import json
import os
import shutil
import sys
import tkinter as tk
from tkinter import filedialog, messagebox

APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
DEFAULT_ROOT = r"C:\Users\RichardZuoYueming\Desktop\place holder\evi"
DEFAULT_REMINDER_TIME = "19:00"
EXPORT_NAME_SUFFIX = "_加班记录"  # User requirement for filename

CATEGORIES = [
    {
        "id": "arrived",
        "title": "Arrived (email to self)",
        "require_screenshot": True,
        "require_text": False,
        "multiline": False,
    },
    {
        "id": "overtime_start",
        "title": "Overtime start (Teams to self)",
        "require_screenshot": True,
        "require_text": False,
        "multiline": False,
    },
    {
        "id": "forti_log",
        "title": "Forti log (screenshot or copy)",
        "require_screenshot": True,
        "require_text": False,
        "multiline": False,
    },
    {
        "id": "overtime_end",
        "title": "Overtime end (email + timestamp)",
        "require_screenshot": True,
        "require_text": False,
        "multiline": False,
    },
    {
        "id": "daily_log",
        "title": "Daily 3-line log",
        "require_screenshot": False,
        "require_text": True,
        "multiline": True,
    },
]


def load_config():
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            pass
    return {
        "root_dir": DEFAULT_ROOT,
        "reminder_time": DEFAULT_REMINDER_TIME,
        "last_reminder_date": "",
    }


def save_config(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


def today_str():
    return dt.date.today().isoformat()


def ensure_dir(path):
    os.makedirs(path, exist_ok=True)


def record_path(root_dir, date_str):
    return os.path.join(root_dir, date_str, "record.json")


def load_record(root_dir, date_str):
    path = record_path(root_dir, date_str)
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            pass
    return {
        "date": date_str,
        "items": {cat["id"]: {"screenshots": [], "note": ""} for cat in CATEGORIES},
    }


def save_record(root_dir, date_str, record):
    day_dir = os.path.join(root_dir, date_str)
    ensure_dir(day_dir)
    with open(record_path(root_dir, date_str), "w", encoding="utf-8") as f:
        json.dump(record, f, indent=2, ensure_ascii=False)


def unique_copy(src, dst_dir):
    ensure_dir(dst_dir)
    base = os.path.basename(src)
    name, ext = os.path.splitext(base)
    target = os.path.join(dst_dir, base)
    idx = 1
    while os.path.exists(target):
        target = os.path.join(dst_dir, f"{name}_{idx}{ext}")
        idx += 1
    shutil.copy2(src, target)
    return target


def rtf_escape(text):
    text = text.replace("\\", r"\\").replace("{", r"\{").replace("}", r"\}")
    return text


def _png_size(data):
    if len(data) < 24:
        return None
    return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")


def _jpeg_size(data):
    i = 0
    while i < len(data) - 9:
        if data[i] == 0xFF and data[i + 1] in (0xC0, 0xC2):
            h = int.from_bytes(data[i + 5 : i + 7], "big")
            w = int.from_bytes(data[i + 7 : i + 9], "big")
            return w, h
        if data[i] == 0xFF and data[i + 1] not in (0xD8, 0xD9):
            seg_len = int.from_bytes(data[i + 2 : i + 4], "big")
            i += 2 + seg_len
        else:
            i += 1
    return None


def image_size(path):
    try:
        with open(path, "rb") as f:
            data = f.read(512)
        if data.startswith(b"\x89PNG"):
            return _png_size(data)
        if data.startswith(b"\xFF\xD8"):
            return _jpeg_size(data)
    except OSError:
        return None
    return None


def rtf_image(path):
    try:
        with open(path, "rb") as f:
            data = f.read()
    except OSError:
        return ""

    ext = os.path.splitext(path)[1].lower()
    if ext in (".png", ".jpg", ".jpeg"):
        w_h = image_size(path)
        picw = w_h[0] if w_h else 0
        pich = w_h[1] if w_h else 0
        picwgoal = picw * 15 if picw else 0
        pichgoal = pich * 15 if pich else 0
        blip = "\\pngblip" if ext == ".png" else "\\jpegblip"
        header = f"{{\\pict{blip}\\picw{picw}\\pich{pich}\\picwgoal{picwgoal}\\pichgoal{pichgoal} "
        hex_data = binascii.hexlify(data).decode("ascii")
        lines = [hex_data[i : i + 64] for i in range(0, len(hex_data), 64)]
        return header + "\n".join(lines) + "}"

    return ""


def build_rtf(record, root_dir):
    date_str = record.get("date", today_str())
    title = f"Overtime Record - {date_str}"
    parts = [
        r"{\rtf1\ansi\deff0",
        r"{\fonttbl{\f0 Calibri;}}",
        r"\fs24",
        rtf_escape(title) + r"\par",
        r"Generated: " + rtf_escape(dt.datetime.now().strftime("%Y-%m-%d %H:%M")) + r"\par\par",
    ]

    for cat in CATEGORIES:
        item = record["items"].get(cat["id"], {})
        parts.append(r"\b " + rtf_escape(cat["title"]) + r"\b0\par")
        note = (item.get("note") or "").strip()
        if note:
            for line in note.splitlines():
                parts.append(rtf_escape(line) + r"\par")
        else:
            parts.append(r"(no text)\par")

        for rel_path in item.get("screenshots", []):
            img_path = os.path.join(root_dir, date_str, rel_path)
            pict = rtf_image(img_path)
            if pict:
                parts.append(pict + r"\par")
            else:
                parts.append(rtf_escape(f"[unsupported image: {rel_path}]") + r"\par")
        parts.append(r"\par")

    parts.append("}")
    return "\n".join(parts)


class EvidenceApp(tk.Tk):
    def __init__(self, cfg, reminder_only=False):
        super().__init__()
        self.cfg = cfg
        self.reminder_only = reminder_only
        self.date_str = today_str()
        self.root_dir = self.cfg.get("root_dir", DEFAULT_ROOT)
        ensure_dir(self.root_dir)
        self.record = load_record(self.root_dir, self.date_str)
        self.widgets = {}
        self.title("Overtime Evidence Collector")
        self.geometry("900x720")
        self._build_ui()
        self._load_record_into_ui()
        self._update_export_state()
        self.after(30_000, self._check_reminder)
        if self.reminder_only:
            self._show_reminder()

    def _build_ui(self):
        top = tk.Frame(self)
        top.pack(fill="x", padx=10, pady=6)

        tk.Label(top, text="Root directory:").pack(side="left")
        self.root_label = tk.Label(top, text=self.root_dir)
        self.root_label.pack(side="left", padx=6)
        tk.Button(top, text="Change...", command=self._change_root).pack(side="left")

        settings = tk.Frame(self)
        settings.pack(fill="x", padx=10, pady=6)
        tk.Label(settings, text="Daily reminder time (HH:MM):").pack(side="left")
        self.reminder_entry = tk.Entry(settings, width=8)
        self.reminder_entry.pack(side="left", padx=6)
        self.reminder_entry.insert(0, self.cfg.get("reminder_time", DEFAULT_REMINDER_TIME))
        tk.Button(settings, text="Save settings", command=self._save_settings).pack(side="left")

        canvas = tk.Canvas(self)
        scrollbar = tk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self.form_frame = tk.Frame(canvas)
        self.form_frame.bind(
            "<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.form_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True, padx=10, pady=6)
        scrollbar.pack(side="right", fill="y")

        for cat in CATEGORIES:
            frame = tk.LabelFrame(self.form_frame, text=cat["title"], padx=8, pady=6)
            frame.pack(fill="x", pady=6)

            btns = tk.Frame(frame)
            btns.pack(fill="x")
            tk.Button(btns, text="Add screenshot(s)", command=lambda c=cat: self._add_screens(c)).pack(
                side="left"
            )
            tk.Button(btns, text="Remove selected", command=lambda c=cat: self._remove_selected(c)).pack(
                side="left", padx=6
            )

            listbox = tk.Listbox(frame, height=4)
            listbox.pack(fill="x", pady=4)

            if cat["multiline"]:
                note = tk.Text(frame, height=4)
                note.pack(fill="x")
                note.bind("<KeyRelease>", lambda e, c=cat: self._on_note_change(c))
            else:
                note = tk.Entry(frame)
                note.pack(fill="x")
                note.bind("<KeyRelease>", lambda e, c=cat: self._on_note_change(c))

            self.widgets[cat["id"]] = {"listbox": listbox, "note": note}

        actions = tk.Frame(self)
        actions.pack(fill="x", padx=10, pady=10)
        tk.Button(actions, text="Open today folder", command=self._open_today).pack(side="left")
        tk.Button(actions, text="Save", command=self._save_record).pack(side="left", padx=6)
        self.export_btn = tk.Button(actions, text="Export RTF", command=self._export)
        self.export_btn.pack(side="left", padx=6)

        rules = (
            "Completion rules: items 1-4 need at least 1 screenshot. "
            "Daily log needs at least 3 non-empty lines."
        )
        tk.Label(self, text=rules).pack(fill="x", padx=10, pady=6)

    def _change_root(self):
        new_dir = filedialog.askdirectory(initialdir=self.root_dir)
        if not new_dir:
            return
        self.root_dir = new_dir
        ensure_dir(self.root_dir)
        self.root_label.config(text=self.root_dir)
        self.record = load_record(self.root_dir, self.date_str)
        self._load_record_into_ui()
        self._save_settings()

    def _save_settings(self):
        self.cfg["root_dir"] = self.root_dir
        self.cfg["reminder_time"] = self.reminder_entry.get().strip() or DEFAULT_REMINDER_TIME
        save_config(self.cfg)
        messagebox.showinfo("Saved", "Settings saved.")

    def _load_record_into_ui(self):
        for cat in CATEGORIES:
            item = self.record["items"].get(cat["id"], {})
            widget = self.widgets[cat["id"]]
            listbox = widget["listbox"]
            listbox.delete(0, tk.END)
            for rel_path in item.get("screenshots", []):
                listbox.insert(tk.END, rel_path)

            note = item.get("note", "")
            if cat["multiline"]:
                widget["note"].delete("1.0", tk.END)
                widget["note"].insert("1.0", note)
            else:
                widget["note"].delete(0, tk.END)
                widget["note"].insert(0, note)

    def _save_record(self):
        save_record(self.root_dir, self.date_str, self.record)
        messagebox.showinfo("Saved", "Record saved.")

    def _on_note_change(self, cat):
        widget = self.widgets[cat["id"]]["note"]
        if cat["multiline"]:
            note = widget.get("1.0", tk.END).rstrip("\n")
        else:
            note = widget.get()
        self.record["items"][cat["id"]]["note"] = note
        save_record(self.root_dir, self.date_str, self.record)
        self._update_export_state()

    def _add_screens(self, cat):
        paths = filedialog.askopenfilenames(
            title="Select screenshots",
            filetypes=[
                ("Images", "*.png;*.jpg;*.jpeg"),
                ("All files", "*.*"),
            ],
        )
        if not paths:
            return
        day_dir = os.path.join(self.root_dir, self.date_str, cat["id"])
        for p in paths:
            copied = unique_copy(p, day_dir)
            rel = os.path.relpath(copied, os.path.join(self.root_dir, self.date_str))
            self.record["items"][cat["id"]]["screenshots"].append(rel)
            self.widgets[cat["id"]]["listbox"].insert(tk.END, rel)
        save_record(self.root_dir, self.date_str, self.record)
        self._update_export_state()

    def _remove_selected(self, cat):
        listbox = self.widgets[cat["id"]]["listbox"]
        selections = listbox.curselection()
        if not selections:
            return
        keep = []
        for idx, rel_path in enumerate(self.record["items"][cat["id"]]["screenshots"]):
            if idx not in selections:
                keep.append(rel_path)
        self.record["items"][cat["id"]]["screenshots"] = keep
        self._load_record_into_ui()
        save_record(self.root_dir, self.date_str, self.record)
        self._update_export_state()

    def _open_today(self):
        day_dir = os.path.join(self.root_dir, self.date_str)
        ensure_dir(day_dir)
        os.startfile(day_dir)

    def _completion_status(self):
        statuses = []
        for cat in CATEGORIES:
            item = self.record["items"].get(cat["id"], {})
            shots = item.get("screenshots", [])
            note = (item.get("note") or "").strip()
            ok = True
            if cat["require_screenshot"] and len(shots) == 0:
                ok = False
            if cat["id"] == "daily_log":
                lines = [ln.strip() for ln in note.splitlines() if ln.strip()]
                if len(lines) < 3:
                    ok = False
            statuses.append(ok)
        return all(statuses)

    def _update_export_state(self):
        if self._completion_status():
            self.export_btn.config(state="normal")
        else:
            self.export_btn.config(state="disabled")

    def _export(self):
        if not self._completion_status():
            messagebox.showwarning("Incomplete", "Please complete all 5 items first.")
            return
        save_record(self.root_dir, self.date_str, self.record)
        content = build_rtf(self.record, self.root_dir)
        day_dir = os.path.join(self.root_dir, self.date_str)
        ensure_dir(day_dir)
        out_path = os.path.join(day_dir, f"{self.date_str}{EXPORT_NAME_SUFFIX}.rtf")
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(content)
        os.startfile(day_dir)
        messagebox.showinfo("Exported", f"RTF exported:\n{out_path}")

    def _show_reminder(self):
        messagebox.showinfo(
            "Reminder",
            "Please upload the 5 evidence items and export today's record.",
        )

    def _check_reminder(self):
        try:
            target = self.cfg.get("reminder_time", DEFAULT_REMINDER_TIME)
            now = dt.datetime.now()
            today = now.date().isoformat()
            if self.cfg.get("last_reminder_date") != today:
                hh, mm = target.split(":")
                target_dt = now.replace(hour=int(hh), minute=int(mm), second=0, microsecond=0)
                if now >= target_dt:
                    self._show_reminder()
                    self.cfg["last_reminder_date"] = today
                    save_config(self.cfg)
        except Exception:
            pass
        self.after(30_000, self._check_reminder)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--reminder", action="store_true")
    args = parser.parse_args()

    cfg = load_config()
    app = EvidenceApp(cfg, reminder_only=args.reminder)
    app.mainloop()


if __name__ == "__main__":
    main()
