"""
Reusable Tkinter widgets (CalendarDialog).
"""
import calendar
from datetime import date
import tkinter as tk
from tkinter import ttk

from core.utils import to_date_obj


class CalendarDialog(tk.Toplevel):
    """Mini calendar picker dialog for selecting dates."""

    def __init__(self, parent, initial_date=None, callback=None):
        super().__init__(parent)
        self.title("Chọn Ngày")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.callback = callback
        if initial_date:
            self.current_date = to_date_obj(initial_date)
        else:
            self.current_date = date.today()

        self.view_year = self.current_date.year
        self.view_month = self.current_date.month

        self.setup_ui()
        self.update_calendar()

        self.geometry("+%d+%d" % (parent.winfo_rootx() + 150, parent.winfo_rooty() + 150))

    def setup_ui(self):
        nav_frame = ttk.Frame(self, padding=5)
        nav_frame.pack(fill='x')

        ttk.Button(nav_frame, text="<", width=3, command=self.prev_month).pack(side='left', padx=2)
        self.header_label = ttk.Label(nav_frame, text="", font=('Segoe UI', 10, 'bold'))
        self.header_label.pack(side='left', expand=True)
        ttk.Button(nav_frame, text=">", width=3, command=self.next_month).pack(side='right', padx=2)

        self.cal_frame = ttk.Frame(self, padding=5)
        self.cal_frame.pack()

    def update_calendar(self):
        for widget in self.cal_frame.winfo_children():
            widget.destroy()

        self.header_label.config(text=f"Tháng {self.view_month:02d} / {self.view_year}")

        days = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"]
        for c, day in enumerate(days):
            lbl = ttk.Label(self.cal_frame, text=day, font=('Segoe UI', 9, 'bold'), width=4, anchor='center')
            lbl.grid(row=0, column=c, padx=1, pady=2)

        cal = calendar.monthcalendar(self.view_year, self.view_month)
        for r, week in enumerate(cal, 1):
            for c, day in enumerate(week):
                if day != 0:
                    btn = tk.Button(
                        self.cal_frame,
                        text=str(day),
                        width=3,
                        relief='flat',
                        bg='#F1F5F9',
                        activebackground='#0284C7',
                        activeforeground='white',
                        font=('Segoe UI', 9),
                        command=lambda d=day: self.select_day(d)
                    )
                    if (self.view_year == self.current_date.year
                            and self.view_month == self.current_date.month
                            and day == self.current_date.day):
                        btn.config(bg='#0284C7', fg='white', font=('Segoe UI', 9, 'bold'))
                    btn.grid(row=r, column=c, padx=1, pady=1)

    def prev_month(self):
        if self.view_month == 1:
            self.view_month = 12
            self.view_year -= 1
        else:
            self.view_month -= 1
        self.update_calendar()

    def next_month(self):
        if self.view_month == 12:
            self.view_month = 1
            self.view_year += 1
        else:
            self.view_month += 1
        self.update_calendar()

    def select_day(self, day):
        chosen = date(self.view_year, self.view_month, day)
        if self.callback:
            self.callback(chosen)
        self.destroy()
