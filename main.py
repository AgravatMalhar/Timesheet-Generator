"""Hourly Work Log.  Install once:  pip install customtkinter openpyxl"""
import json
import sqlite3
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox
import customtkinter as ctk
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
DB = Path(__file__).with_name("work_log.db")
PAGE, SHEET, INK, SOFT = "#EEF0EC", "#FFFFFF", "#22302C", "#6D7A75"
LINE, PINE, PINE_DARK, HOVER = "#D8DDD7", "#2F5D50", "#24493F", "#E3E8E2"
FONT = "Segoe UI"
COLUMNS = (90, 90, 230)  # widths of start, hours, category
CATEGORIES = ["Electrical Design", "Instrumentation Design", "AutoCAD Electrical",
             "P&ID Documentation", "Meeting", "Training", "Documentation", "Other", "Break"]
STARTS = ["09:00", "10:00", "11:00", "12:00", "13:00", "13:30", "14:30", "15:30", "16:30"]

def template():
   return [["13:00", 0.5, "Break", ""] if s == "13:00" else [s, 1.0, CATEGORIES[0], ""]
           for s in STARTS]

def end_time(start, hours):
   return (datetime.strptime(start, "%H:%M") + timedelta(hours=hours)).strftime("%H:%M")

def worked(rows):
   """Hours with a description, excluding breaks."""
   return sum(h for _, h, cat, note in rows if note and cat != "Break")

class App(ctk.CTk):
   def __init__(self):
       ctk.set_appearance_mode("light")
       super().__init__(fg_color=PAGE)
       self.title("Work Log")
       self.geometry("960x700")
       self.minsize(860, 560)
       self.db = sqlite3.connect(DB)
       self.db.execute("CREATE TABLE IF NOT EXISTS days (day TEXT PRIMARY KEY, rows TEXT)")
       self.day = date.today().isoformat()
       self.widgets = []
       head = self.bar(pady=(18, 4))
       self.heading = self.label(head, "", 26, INK, "bold")
       self.total = self.label(head, "", 15, PINE, "bold", side="right")
       nav = self.bar()
       self.button(nav, "Previous day", lambda: self.step(-1))
       self.button(nav, "Next day", lambda: self.step(1))
       self.button(nav, "Today", lambda: self.go(date.today().isoformat()), 80)
       self.button(nav, "Open date", lambda: self.go(self.day_entry.get()), 90, side="right")
       self.day_entry = self.entry(nav, self.day, 120, side="right")
       self.day_entry.bind("<Return>", lambda e: self.go(self.day_entry.get()))
       card = ctk.CTkFrame(self, fg_color=SHEET, corner_radius=8)
       card.pack(fill="both", expand=True, padx=24, pady=8)
       names = ctk.CTkFrame(card, fg_color="transparent")
       names.pack(fill="x", padx=16, pady=(10, 0))
       for width, text in zip(COLUMNS, ("Start", "Hours", "Category")):
           self.label(names, text, 12, SOFT, width=width, padx=4)
       self.label(names, "What I did", 12, SOFT, padx=4)
       self.table = ctk.CTkScrollableFrame(card, fg_color=SHEET,
                                           scrollbar_button_color=LINE)
       self.table.pack(fill="both", expand=True, padx=8, pady=(0, 8))
       actions = self.bar()
       self.button(actions, "Add slot", self.add_row)
       self.button(actions, "Copy last day", self.copy_last)
       self.button(actions, "Copy as text", self.copy_text)
       self.button(actions, "Save day", self.save, main=True, side="right")
       export = self.bar()
       self.label(export, "Timesheet from", 13, SOFT, padx=4)
       self.from_entry = self.entry(export, self.day[:8] + "01", 120)
       self.label(export, "to", 13, SOFT, padx=4)
       self.to_entry = self.entry(export, self.day, 120)
       self.button(export, "Export to Excel", self.export, 130)
       self.status = ctk.CTkLabel(self, text="", text_color=SOFT, font=(FONT, 12))
       self.status.pack(pady=(2, 8))
       self.bind("<Control-s>", lambda e: self.save())
       self.render(self.load(self.day))
       self.protocol("WM_DELETE_WINDOW", self.close)
   # ---- small UI helpers ----
   def bar(self, pady=5):
       frame = ctk.CTkFrame(self, fg_color="transparent")
       frame.pack(fill="x", padx=24, pady=pady)
       return frame
   def label(self, parent, text, size, color, weight="normal", side="left", padx=0, width=0):
       item = ctk.CTkLabel(parent, text=text, text_color=color, width=width,
                           anchor="w", font=(FONT, size, weight))
       item.pack(side=side, padx=padx)
       return item
   def button(self, parent, text, command, width=110, main=False, side="left"):
       ctk.CTkButton(parent, text=text, command=command, width=width, height=34,
                     corner_radius=6, font=(FONT, 13), border_width=0 if main else 1,
                     border_color=LINE, fg_color=PINE if main else SHEET,
                     hover_color=PINE_DARK if main else HOVER,
                     text_color=SHEET if main else INK).pack(side=side, padx=4)
   def entry(self, parent, value, width, side="left"):
       box = ctk.CTkEntry(parent, width=width, height=34, corner_radius=6, border_width=1,
                          fg_color=SHEET, border_color=LINE, text_color=INK, font=(FONT, 13))
       if value:
           box.insert(0, value)
       box.pack(side=side, padx=4)
       return box
   def combo(self, parent, values, value, width):
       box = ctk.CTkComboBox(parent, values=values, width=width, height=34, corner_radius=6,
                             border_width=1, fg_color=SHEET, border_color=LINE,
                             button_color=LINE, button_hover_color=SOFT, text_color=INK,
                             dropdown_fg_color=SHEET, dropdown_text_color=INK,
                             dropdown_hover_color=HOVER, font=(FONT, 13))
       box.set(value)
       box.pack(side="left", padx=4)
       return box
   # ---- data ----
   def load(self, day):
       found = self.db.execute("SELECT rows FROM days WHERE day=?", (day,)).fetchone()
       return json.loads(found[0]) if found else template()
   def read_screen(self):
       rows = []
       for start, hours, cat, note, _ in self.widgets:
           text = start.get().strip()
           end_time(text, 0)  # raises ValueError if the time is wrong
           rows.append([text, float(hours.get()), cat.get().strip(), note.get().strip()])
       return rows
   def save(self):
       try:
           rows = self.read_screen()
       except ValueError:
           messagebox.showerror("Check entries", "Use HH:MM for time and a number for hours.")
           return False
       exists = self.db.execute("SELECT 1 FROM days WHERE day=?", (self.day,)).fetchone()
       if exists or any(r[3] for r in rows):
           with self.db:
               self.db.execute("REPLACE INTO days VALUES (?,?)", (self.day, json.dumps(rows)))
       self.total.configure(text=f"{worked(rows):g} h logged")
       self.status.configure(text=f"Saved {self.day}")
       return True
   def saved_days(self, first, last):
       query = "SELECT day, rows FROM days WHERE day BETWEEN ? AND ? ORDER BY day"
       return [(d, json.loads(r)) for d, r in self.db.execute(query, (first, last))]
   # ---- screen ----
   def render(self, rows):
       for child in self.table.winfo_children():
           child.destroy()
       self.widgets = []
       for row in rows:
           self.draw_row(*row)
       chosen = date.fromisoformat(self.day)
       self.heading.configure(text=f"{chosen:%A}, {chosen.day} {chosen:%B %Y}")
       self.total.configure(text=f"{worked(rows):g} h logged")
   def draw_row(self, start, hours, cat, note):
       line = ctk.CTkFrame(self.table, fg_color="transparent")
       line.pack(fill="x", pady=3)
       s = self.entry(line, start, COLUMNS[0] - 8)
       h = self.combo(line, ["0.5", "1", "1.5", "2"], f"{hours:g}", COLUMNS[1] - 8)
       c = self.combo(line, CATEGORIES, cat, COLUMNS[2] - 8)
       n = self.entry(line, note, 100)
       n.pack_configure(fill="x", expand=True)
       item = (s, h, c, n, line)
       ctk.CTkButton(line, text="Remove", width=64, fg_color="transparent", text_color=SOFT,
                     hover_color=HOVER, font=(FONT, 12),
                     command=lambda: self.remove(item)).pack(side="left")
       self.widgets.append(item)
   def add_row(self):
       try:
           rows = self.read_screen()
           start = end_time(rows[-1][0], rows[-1][1]) if rows else "09:00"
       except ValueError:
           return self.save()
       self.draw_row(start, 0.5, CATEGORIES[0], "")
   def remove(self, item):
       self.widgets.remove(item)
       item[4].destroy()
   # ---- actions ----
   def go(self, day):
       try:
           day = date.fromisoformat(day.strip()).isoformat()
       except ValueError:
           messagebox.showerror("Date", "Use YYYY-MM-DD.")
           return
       if not self.save():
           return
       self.day = day
       self.day_entry.delete(0, "end")
       self.day_entry.insert(0, day)
       self.render(self.load(day))
   def step(self, days):
       self.go((date.fromisoformat(self.day) + timedelta(days)).isoformat())
   def copy_last(self):
       if not self.save():
           return
       if any(r[3] for r in self.read_screen()):
           messagebox.showinfo("Not copied", "This day already has entries.")
           return
       earlier = [d for d in self.saved_days("0000", self.day)
                  if d[0] < self.day and worked(d[1])]
       if earlier:
           self.render(earlier[-1][1])
           self.save()
   def copy_text(self):
       if not self.save():
           return
       lines = [f"{s}-{end_time(s, h)} | {c} | {n}" for s, h, c, n in self.read_screen() if n]
       self.clipboard_clear()
       self.clipboard_append("\n".join([self.day] + lines))
       self.status.configure(text="Copied to clipboard")
   def export(self):
       if not self.save():
           return
       first, last = self.from_entry.get().strip(), self.to_entry.get().strip()
       days = [(d, r) for d, r in self.saved_days(first, last) if any(x[3] for x in r)]
       if not days:
           messagebox.showinfo("Export", "No entries in that date range.")
           return
       path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                           initialfile=f"Timesheet_{first}_to_{last}.xlsx",
                                           filetypes=[("Excel", "*.xlsx")])
       if not path:
           return
       book = Workbook()
       log, summary = book.active, book.create_sheet("Daily Summary")
       log.title = "Work Log"
       log.append(["Date", "Day", "From", "To", "Hours", "Category", "Work done"])
       summary.append(["Date", "Day", "Hours logged", "Status"])
       for d, rows in days:
           weekday = date.fromisoformat(d).strftime("%a")
           for s, h, c, n in rows:
               if n:
                   log.append([d, weekday, s, end_time(s, h), h, c, n])
                   for cell in log[log.max_row][5:]:
                       cell.data_type = "s"  # text starting with "=" stays text
           total = worked(rows)
           summary.append([d, weekday, total, "Full day" if total >= 8 else "Under 8 h"])
       for sheet, widths in ((log, [12, 7, 8, 8, 8, 24, 70]), (summary, [12, 7, 14, 12])):
           for i, width in enumerate(widths):
               sheet.column_dimensions["ABCDEFG"[i]].width = width
           for cell in sheet[1]:
               cell.font = Font(bold=True)
           for row in sheet.iter_rows(min_row=2):
               for cell in row:
                   cell.alignment = Alignment(wrap_text=True, vertical="top")
           sheet.freeze_panes = "A2"
           sheet.auto_filter.ref = sheet.dimensions
       try:
           book.save(path)
           self.status.configure(text=f"Exported {path}")
       except PermissionError:
           messagebox.showerror("Export", "Close that Excel file and try again.")
   def close(self):
       if self.save() or messagebox.askyesno("Exit", "Close without saving this day?"):
           self.db.close()
           self.destroy()

if __name__ == "__main__":
   App().mainloop()
