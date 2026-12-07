"""
Central color palette and ttk styling for the Tkinter GUI.
"""
from tkinter import ttk

COLORS = {
    'PRIMARY': "#0F172A",     # Dark Navy
    'ACCENT': "#0284C7",      # Sky Blue
    'BG_LIGHT': "#F8FAFC",    # Off-white / light slate
    'CARD_BG': "#FFFFFF",     # White
    'SUCCESS': "#10B981",     # Green
    'WARNING': "#F59E0B",     # Orange
    'DANGER': "#EF4444",      # Red
    'TEXT_MAIN': "#1E293B",
    'TEXT_MUTED': "#64748B",
}


def apply_theme(root):
    """Configure ttk styles and root window background."""
    style = ttk.Style(root)
    try:
        style.theme_use('clam')
    except Exception:
        pass

    root.configure(bg=COLORS['BG_LIGHT'])

    style.configure('TNotebook', background=COLORS['BG_LIGHT'], borderwidth=0)
    style.configure(
        'TNotebook.Tab',
        font=('Segoe UI', 10, 'bold'),
        padding=[20, 8],
        background='#E2E8F0',
        foreground='#475569'
    )
    style.map(
        'TNotebook.Tab',
        background=[('selected', COLORS['CARD_BG']), ('!selected', '#E2E8F0')],
        foreground=[('selected', COLORS['ACCENT']), ('!selected', '#64748B')]
    )

    style.configure('Title.TLabel', font=('Segoe UI', 16, 'bold'), foreground=COLORS['PRIMARY'], background=COLORS['BG_LIGHT'])
    style.configure('Subtitle.TLabel', font=('Segoe UI', 10), foreground=COLORS['TEXT_MUTED'], background=COLORS['BG_LIGHT'])
    style.configure('SectionHeader.TLabel', font=('Segoe UI', 11, 'bold'), foreground=COLORS['PRIMARY'], background=COLORS['CARD_BG'])
    style.configure('Card.TFrame', background=COLORS['CARD_BG'], relief='flat')

    style.configure('Primary.TButton', font=('Segoe UI', 10, 'bold'), background=COLORS['ACCENT'], foreground='white')
    style.map('Primary.TButton', background=[('active', '#0369A1'), ('disabled', '#94A3B8')])

    style.configure('Success.TButton', font=('Segoe UI', 11, 'bold'), background=COLORS['SUCCESS'], foreground='white')
    style.map('Success.TButton', background=[('active', '#047857'), ('disabled', '#94A3B8')])

    style.configure('Outline.TButton', font=('Segoe UI', 9), background='#E2E8F0', foreground=COLORS['TEXT_MAIN'])
    style.map('Outline.TButton', background=[('active', '#CBD5E1')])

    return style
