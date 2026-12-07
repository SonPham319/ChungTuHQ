"""
Backward-compatible entry point re-exporting AppGUI and CalendarDialog from ui/.
"""
from ui import AppGUI, CalendarDialog

__all__ = ['AppGUI', 'CalendarDialog']

if __name__ == '__main__':
    app = AppGUI()
    app.mainloop()
