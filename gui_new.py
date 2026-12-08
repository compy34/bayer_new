#!/usr/bin/env python3
"""
GUI для генерації маркетингових звітів та актів Bayer.

Бокова навігація, світла/темна тема, прокрутка сторінок і вкладок налаштувань.
Довгі операції (БД, генерація Excel) виконуються у фоновому потоці.
"""

import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
import tkinter.font as tkfont
import warnings
from datetime import datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pandas as pd

# Suppress pandas SQLAlchemy warnings (we use pyodbc directly)
warnings.filterwarnings('ignore', message='pandas only supports SQLAlchemy connectable')

import config as _config
from config import DB_BRAND_TO_TEMPLATE, LIK_BRANDS_TEMPLATE, DD_BRANDS_TEMPLATE
from act_generator import CHAIN_COL_CANDIDATES, extract_requisites, get_chain_column
from chain_normalizer import normalize_chain_name
from convertor import (
    build_report_dataframe,
    build_pivot_for_report,
    get_mhl_availability_sum,
    generate_excel_report,
    mhl_brand_counts,
    mhl_unknown_samples,
    get_brand_category,
    get_tma_auth_amount,
    set_tma_auth_amount,
    find_tma_auth_key,
    load_tma_auth,
    save_tma_auth,
    get_all_penetration_targets,
    set_penetration_target,
    reload_penetration_targets,
    set_mhl_action_percent_file,
    load_tma_action_percents,
    reload_tma_action_percents,
    set_tma_action_percent_file,
    get_all_la_prices,
    reload_la_price,
    set_la_price_file,
    set_la_price,
    remove_la_price,
    get_all_sku_classifications,
    set_sku_classification,
    remove_sku_classification,
    set_mhl_reward_settings,
    CONFIG_DEFAULTS,
    validate_reward_text_template,
    parse_reward_multiplier,
    get_settings_file_paths,
    load_user_settings,
    save_user_settings,
)
from Data.Controller import (
    get_mhl_data,
    get_pharmacy_data,
    load_requisites_file,
    get_tma_offtake_data,
    get_all_active_skus,
    save_contract_skus,
    load_contract_skus,
    delete_contract_sku,
    create_contract_skus_table,
)


# ============================================================
# THEME SYSTEM — Light / Dark palette with semantic colors
# ============================================================
class Theme:
    LIGHT = {
        'bg': '#f5f6f8', 'surface': '#ffffff', 'surface_hover': '#eef0f3', 'input_bg': '#ffffff',
        'primary': '#2563eb', 'primary_hover': '#1d4ed8', 'primary_light': '#dbeafe',
        'success': '#15803d', 'success_hover': '#166534', 'success_light': '#dcfce7',
        'warning': '#b45309', 'warning_light': '#fef3c7',
        'danger': '#dc2626', 'danger_hover': '#b91c1c', 'on_accent': '#ffffff',
        'text_main': '#111827', 'text_secondary': '#4b5563', 'text_muted': '#6b7280',
        'border': '#d9dce1', 'border_focus': '#2563eb',
        'sidebar_bg': '#ffffff', 'sidebar_item_hover': '#f3f4f6',
        'sidebar_item_active': '#eff6ff', 'sidebar_border': '#e5e7eb',
    }
    DARK = {
        'bg': '#18181b', 'surface': '#1f1f23', 'surface_hover': '#2a2a2f', 'input_bg': '#27272a',
        'primary': '#3b82f6', 'primary_hover': '#2563eb', 'primary_light': '#1e3a5f',
        'success': '#16a34a', 'success_hover': '#15803d', 'success_light': '#14532d',
        'warning': '#fbbf24', 'warning_light': '#422006',
        'danger': '#dc2626', 'danger_hover': '#ef4444', 'on_accent': '#ffffff',
        'text_main': '#fafafa', 'text_secondary': '#d4d4d8', 'text_muted': '#a1a1aa',
        'border': '#3f3f46', 'border_focus': '#3b82f6',
        'sidebar_bg': '#1f1f23', 'sidebar_item_hover': '#27272a',
        'sidebar_item_active': '#1e3a5f', 'sidebar_border': '#3f3f46',
    }


# Current theme (switched at runtime)
CURRENT_THEME = Theme.LIGHT


def t(key):
    """Get current theme color."""
    return CURRENT_THEME[key]


FONT_TITLE = ('Segoe UI', 16, 'bold')
FONT_SUBTITLE = ('Segoe UI', 11, 'bold')
FONT_BODY = ('Segoe UI', 10)
FONT_BODY_BOLD = ('Segoe UI', 10, 'bold')
FONT_SMALL = ('Segoe UI', 9)
FONT_BUTTON = ('Segoe UI', 10, 'bold')
FONT_BUTTON_SMALL = ('Segoe UI', 9, 'bold')
FONT_ICON = ('Segoe UI Emoji', 13)

PAD_X = 20
PAD_Y = 16
SIDEBAR_WIDTH = 220

# Display scale (1.0 = 96 DPI, 1.5 = Windows 150%). Set in ReportApp before widgets are built.
UI_SCALE = 1.0


def px(value):
    """Pixel size scaled for the current display DPI (fonts scale automatically, pixel sizes do not)."""
    return int(round(value * UI_SCALE))

MONTHS = [
    'Січень', 'Лютий', 'Березень', 'Квітень', 'Травень', 'Червень',
    'Липень', 'Серпень', 'Вересень', 'Жовтень', 'Листопад', 'Грудень',
]
MONTH_OPTIONS = [f'{i:02d} — {name}' for i, name in enumerate(MONTHS, start=1)]

DATA_SOURCES = {
    'pharmacy': 'викладка (calc_Merch_KA)',
    'mhl': 'MHL (calc_KA)',
    'offtake': 'продажі ТМА (supply_KA_TMA)',
}

# ============================================================
# SMALL HELPERS
# ============================================================
def clean_text(value):
    """str value without surrounding spaces; '' for None / NaN / 'nan'."""
    if value is None:
        return ''
    try:
        if pd.isna(value):
            return ''
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    return '' if text.lower() in ('nan', 'none', 'nat') else text


def parse_number(value):
    """Parse user number input: '1 200,50' -> 1200.5. Raises ValueError."""
    text = str(value).strip().replace('\u00a0', '').replace(' ', '').replace('%', '').replace(',', '.')
    number = float(text)
    if number != number or number in (float('inf'), float('-inf')):
        raise ValueError('not a finite number')
    return number


def parse_percent_target(value):
    """Penetration target input -> fraction 0..1 ('0.8', '80', '80%' -> 0.8). Raises ValueError."""
    raw = str(value)
    number = parse_number(raw)
    if '%' in raw or number > 1:
        number /= 100
    if not 0 <= number <= 1:
        raise ValueError('out of range')
    return number


def safe_float(value):
    try:
        number = float(value)
        return number if number == number else 0.0
    except (TypeError, ValueError):
        return 0.0


def normalize_category(value):
    """'лік', 'ЛИК', 'LIK' -> 'ЛІК'; 'дд', 'DD' -> 'ДД'; anything else -> ''."""
    text = clean_text(value).upper().replace('I', 'І')  # latin I -> cyrillic І
    if text in ('ЛІК', 'ЛИК', 'LІK'):
        return 'ЛІК'
    if text in ('ДД', 'DD'):
        return 'ДД'
    return ''


def fmt_money(value):
    return f'{safe_float(value):,.2f}'.replace(',', ' ')


def fmt_percent(fraction):
    return f'{safe_float(fraction) * 100:.1f}%'


def fmt_date(value):
    return value.strftime('%d.%m.%Y') if value else '—'


def period_label(period):
    start = datetime.strptime(period[0], '%Y-%m-%d')
    return f'{MONTHS[start.month - 1]} {start.year}'


def safe_filename(name):
    """Remove characters that are not allowed in Windows file names."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '', str(name)).strip(' .')
    return cleaned or 'Звіт'


def initial_dir(path):
    """Existing directory for file dialogs (directory of `path` or CWD)."""
    try:
        if path and Path(path).parent.is_dir():
            return str(Path(path).parent)
    except (TypeError, ValueError, OSError):
        pass
    return str(Path.cwd())


def df_len(df):
    return 0 if df is None else len(df)


def is_file_writable(path):
    """False if an existing file is locked (e.g. opened in Excel)."""
    target = Path(path)
    if not target.exists():
        return True
    try:
        with open(target, 'a+b'):
            return True
    except PermissionError:
        return False
    except OSError:
        return True


def open_path(path):
    """Open file or folder with the default OS application."""
    if sys.platform == 'win32':
        os.startfile(str(path))
    elif sys.platform == 'darwin':
        subprocess.run(['open', str(path)], check=False)
    else:
        subprocess.run(['xdg-open', str(path)], check=False)


def parent_bg(widget):
    """Background color of the widget's parent (fallback: page background)."""
    try:
        return widget.master.cget('bg')
    except (tk.TclError, AttributeError):
        return t('bg')


def auto_wrap(label, padding=4, minimum=120):
    """Make a label wrap its text to the available width."""
    def _on_configure(event):
        width = max(event.width - padding, minimum)
        if str(label.cget('wraplength')) != str(width):
            label.configure(wraplength=width)
    label.bind('<Configure>', _on_configure, add='+')
    return label


def template_brand_names():
    """All known brand names (template + DB names) for brand pickers."""
    names = set(DB_BRAND_TO_TEMPLATE.keys()) | set(DB_BRAND_TO_TEMPLATE.values())
    return sorted(names, key=str.casefold)


# ============================================================
# THEME REGISTRY — every themed widget registers its color roles
# ============================================================
class ThemeRegistry:
    """Keeps (widget, {option: color_key}) pairs and theme callbacks.

    On theme switch every registered widget is re-colored, so no widget
    keeps stale colors (the old GUI only updated some of them).
    """

    def __init__(self):
        self._widgets = {}  # widget path -> (widget, roles)
        self._callbacks = []

    def add(self, widget, **roles):
        self._widgets[str(widget)] = (widget, dict(roles))
        self._apply(widget, roles)
        return widget

    def restyle(self, widget, **roles):
        """Change color roles of an already registered widget (e.g. status label ok -> error)."""
        _, current = self._widgets.get(str(widget), (widget, {}))
        current = dict(current)
        current.update(roles)
        self._widgets[str(widget)] = (widget, current)
        self._apply(widget, roles)

    def on_change(self, callback):
        self._callbacks.append(callback)
        return callback

    @staticmethod
    def _apply(widget, roles):
        widget.configure(**{option: t(key) for option, key in roles.items()})

    def apply_all(self):
        alive = {}
        for path, (widget, roles) in self._widgets.items():
            try:
                if widget.winfo_exists():
                    self._apply(widget, roles)
                    alive[path] = (widget, roles)
            except tk.TclError:
                continue
        self._widgets = alive
        callbacks = []
        for callback in self._callbacks:
            try:
                callback()
                callbacks.append(callback)
            except tk.TclError:
                continue  # widget of this callback was destroyed
        self._callbacks = callbacks


THEME = ThemeRegistry()

STATUS_COLORS = {'ok': 'success', 'error': 'danger', 'warn': 'warning', 'info': 'text_secondary',
                 'muted': 'text_muted', 'primary': 'primary'}


def set_status_label(widget, text, kind='info'):
    """Update text and color (ok / warn / error / info / muted) of a status label."""
    widget.configure(text=text)
    THEME.restyle(widget, fg=STATUS_COLORS.get(kind, 'text_secondary'))


def setup_styles(root):
    """Configure ttk styles for the current theme ('clam' honours custom colors)."""
    style = ttk.Style(root)
    if style.theme_use() != 'clam':
        style.theme_use('clam')

    # Row height from real font metrics -> no clipped rows on 125%/150% Windows scaling
    row_height = tkfont.Font(root=root, font=FONT_BODY).metrics('linespace') + 10
    style.configure('Themed.Treeview', background=t('surface'), fieldbackground=t('surface'),
                    foreground=t('text_main'), bordercolor=t('border'), lightcolor=t('surface'),
                    darkcolor=t('surface'), rowheight=row_height, font=FONT_BODY)
    style.map('Themed.Treeview', background=[('selected', t('primary_light'))],
              foreground=[('selected', t('text_main'))])
    style.configure('Themed.Treeview.Heading', background=t('surface_hover'), foreground=t('text_main'),
                    bordercolor=t('border'), lightcolor=t('surface_hover'), darkcolor=t('surface_hover'),
                    relief='flat', font=FONT_BODY_BOLD, padding=(6, 4))
    style.map('Themed.Treeview.Heading', background=[('active', t('primary_light'))])

    style.configure('Themed.TCombobox', fieldbackground=t('input_bg'), background=t('surface_hover'),
                    foreground=t('text_main'), arrowcolor=t('text_main'), bordercolor=t('border'),
                    lightcolor=t('input_bg'), darkcolor=t('input_bg'), insertcolor=t('text_main'),
                    selectbackground=t('primary_light'), selectforeground=t('text_main'), padding=4)
    style.map('Themed.TCombobox',
              fieldbackground=[('disabled', t('surface_hover')), ('readonly', t('input_bg'))],
              foreground=[('disabled', t('text_muted'))],
              bordercolor=[('focus', t('border_focus'))],
              selectbackground=[('readonly', t('input_bg'))],
              selectforeground=[('readonly', t('text_main'))])
    root.option_add('*TCombobox*Listbox.background', t('input_bg'))
    root.option_add('*TCombobox*Listbox.foreground', t('text_main'))
    root.option_add('*TCombobox*Listbox.selectBackground', t('primary_light'))
    root.option_add('*TCombobox*Listbox.selectForeground', t('text_main'))
    root.option_add('*TCombobox*Listbox.font', FONT_BODY)

    for orient in ('Vertical', 'Horizontal'):
        name = f'Themed.{orient}.TScrollbar'
        style.configure(name, background=t('surface_hover'), troughcolor=t('bg'), bordercolor=t('bg'),
                        arrowcolor=t('text_muted'), lightcolor=t('surface_hover'),
                        darkcolor=t('surface_hover'), gripcount=0)
        style.map(name, background=[('active', t('primary_light')), ('pressed', t('primary_light'))])

    style.configure('Settings.TNotebook', background=t('bg'), bordercolor=t('border'),
                    lightcolor=t('bg'), darkcolor=t('bg'), tabmargins=(0, 0, 0, 0))
    style.configure('Settings.TNotebook.Tab', background=t('bg'), foreground=t('text_secondary'),
                    bordercolor=t('border'), lightcolor=t('bg'), darkcolor=t('bg'),
                    padding=(16, 8), font=FONT_BODY)
    style.map('Settings.TNotebook.Tab',
              background=[('selected', t('surface')), ('active', t('surface_hover'))],
              foreground=[('selected', t('primary'))],
              lightcolor=[('selected', t('surface'))])

    style.configure('Themed.Horizontal.TProgressbar', troughcolor=t('surface_hover'), background=t('primary'),
                    bordercolor=t('surface_hover'), lightcolor=t('primary'), darkcolor=t('primary'))

# ============================================================
# THEMED WIDGET FACTORIES
# ============================================================
def frame(master, bg='bg', **kwargs):
    return THEME.add(tk.Frame(master, **kwargs), bg=bg)


def card(master, **kwargs):
    """Surface panel with a 1px border."""
    widget = tk.Frame(master, highlightthickness=1, bd=0, **kwargs)
    return THEME.add(widget, bg='surface', highlightbackground='border', highlightcolor='border')


def label(master, text='', style='main', bg='surface', font=FONT_BODY, wrap=False, **kwargs):
    colors = {'main': 'text_main', 'secondary': 'text_secondary', 'muted': 'text_muted',
              'primary': 'primary', 'success': 'success', 'warning': 'warning', 'danger': 'danger'}
    widget = tk.Label(master, text=text, font=font, anchor=kwargs.pop('anchor', 'w'),
                      justify=kwargs.pop('justify', 'left'), **kwargs)
    THEME.add(widget, bg=bg, fg=colors.get(style, 'text_main'))
    if wrap:
        auto_wrap(widget)
    return widget


def section_title(master, title, hint='', bg='surface'):
    """Card header: bold title + optional muted hint."""
    box = frame(master, bg=bg)
    label(box, title, font=FONT_SUBTITLE, bg=bg).pack(fill='x')
    if hint:
        label(box, hint, style='muted', font=FONT_SMALL, bg=bg, wrap=True).pack(fill='x', pady=(2, 0))
    return box


class ThemedButton(tk.Button):
    """Flat button with hover effect that keeps working after theme switches."""

    STYLES = {
        # style: (bg, hover bg, fg)
        'primary': ('primary', 'primary_hover', 'on_accent'),
        'success': ('success', 'success_hover', 'on_accent'),
        'danger': ('danger', 'danger_hover', 'on_accent'),
        'secondary': ('surface_hover', 'border', 'text_main'),
        'outline': ('surface', 'surface_hover', 'primary'),
        'ghost': ('sidebar_bg', 'sidebar_item_hover', 'text_secondary'),
    }

    def __init__(self, master, style='primary', small=False, **kwargs):
        self.style_type = style
        super().__init__(master, font=FONT_BUTTON_SMALL if small else FONT_BUTTON, relief='flat', bd=0,
                         padx=10 if small else 14, pady=4 if small else 7, cursor='hand2',
                         highlightthickness=0, **kwargs)
        self._hover = False
        self.apply_theme()
        THEME.on_change(self.apply_theme)
        self.bind('<Enter>', lambda e: self._set_hover(True), add='+')
        self.bind('<Leave>', lambda e: self._set_hover(False), add='+')

    def _colors(self):
        bg_key, hover_key, fg_key = self.STYLES.get(self.style_type, self.STYLES['primary'])
        return t(bg_key), t(hover_key), t(fg_key)

    def _set_hover(self, hover):
        self._hover = hover
        if str(self.cget('state')) != 'disabled':
            bg, hover_bg, _ = self._colors()
            self.configure(bg=hover_bg if hover else bg)

    def apply_theme(self):
        bg, hover_bg, fg = self._colors()
        self.configure(bg=hover_bg if self._hover else bg, fg=fg, activebackground=hover_bg,
                       activeforeground=fg, disabledforeground=t('text_muted'))

    def set_busy(self, busy, text_busy='⏳ Зачекайте...'):
        if busy:
            if not hasattr(self, '_idle_text'):
                self._idle_text = self.cget('text')
            self.configure(state='disabled', text=text_busy, cursor='watch')
        else:
            self.configure(state='normal', text=getattr(self, '_idle_text', self.cget('text')), cursor='hand2')
            if hasattr(self, '_idle_text'):
                del self._idle_text


def entry(master, textvariable=None, readonly=False, width=None):
    widget = tk.Entry(master, textvariable=textvariable, font=FONT_BODY, relief='flat', bd=4,
                      highlightthickness=1, **({'width': width} if width else {}))
    THEME.add(widget, bg='input_bg', fg='text_main', insertbackground='text_main',
              readonlybackground='surface_hover', disabledbackground='surface_hover',
              disabledforeground='text_muted', highlightbackground='border', highlightcolor='border_focus',
              selectbackground='primary_light', selectforeground='text_main')
    if readonly:
        widget.configure(state='readonly')
    return widget


def combobox(master, textvariable=None, values=(), readonly=True, width=None):
    widget = ttk.Combobox(master, textvariable=textvariable, values=list(values), style='Themed.TCombobox',
                          font=FONT_BODY, state='readonly' if readonly else 'normal',
                          **({'width': width} if width else {}))
    # Mouse wheel over a closed combobox must NOT silently change the selected value:
    # scroll the page instead and stop the default combobox handler.
    widget.bind('<MouseWheel>', lambda e: (route_mousewheel(e, force_page=True), 'break')[1])
    _style_popdown(widget)
    THEME.on_change(lambda: _style_popdown(widget))
    return widget


def _style_popdown(combo):
    """Theme colors for the drop-down list of a combobox (option_add affects only new popdowns)."""
    try:
        popdown = combo.tk.call('ttk::combobox::PopdownWindow', str(combo))
        combo.tk.call(f'{popdown}.f.l', 'configure', '-background', t('input_bg'), '-foreground', t('text_main'),
                      '-selectbackground', t('primary_light'), '-selectforeground', t('text_main'))
    except tk.TclError:
        pass


def checkbutton(master, text, variable, bg='surface', command=None):
    widget = tk.Checkbutton(master, text=text, variable=variable, command=command, font=FONT_BODY,
                            anchor='w', bd=0, highlightthickness=0, cursor='hand2')
    return THEME.add(widget, bg=bg, fg='text_main', activebackground=bg, activeforeground='text_main',
                     selectcolor='input_bg')


# ============================================================
# SCROLLING
# ============================================================
class ScrollableFrame(tk.Frame):
    """Vertically scrollable container.

    Put content into `.body`. The body always has the canvas width (no horizontal
    clipping); the scrollbar is shown only when the content is taller than the view.
    """

    def __init__(self, master, bg='bg'):
        super().__init__(master, bd=0, highlightthickness=0)
        THEME.add(self, bg=bg)
        self.canvas = tk.Canvas(self, bd=0, highlightthickness=0)
        THEME.add(self.canvas, bg=bg)
        self.vsb = ttk.Scrollbar(self, orient='vertical', command=self.canvas.yview,
                                 style='Themed.Vertical.TScrollbar')
        self.body = frame(self.canvas, bg=bg)
        self._window = self.canvas.create_window((0, 0), window=self.body, anchor='nw')
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.grid(row=0, column=0, sticky='nsew')
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        self._vsb_visible = False
        self.body.bind('<Configure>', self._update_region, add='+')
        self.canvas.bind('<Configure>', self._on_canvas_resize, add='+')
        self.canvas.is_page_scroller = self

    def _on_canvas_resize(self, event):
        self.canvas.itemconfigure(self._window, width=event.width)
        self._update_region()

    def _update_region(self, _event=None):
        self.canvas.configure(scrollregion=(0, 0, self.body.winfo_reqwidth(), self.body.winfo_reqheight()))
        need = self.body.winfo_reqheight() > self.canvas.winfo_height() > 1
        if need and not self._vsb_visible:
            self.vsb.grid(row=0, column=1, sticky='ns')
            self._vsb_visible = True
        elif not need and self._vsb_visible:
            self.vsb.grid_remove()
            self._vsb_visible = False
            self.canvas.yview_moveto(0)

    def can_scroll(self):
        first, last = self.canvas.yview()
        return first > 0.0 or last < 1.0

    def scroll(self, units):
        if self.can_scroll():
            self.canvas.yview_scroll(units, 'units')

    def scroll_to_top(self):
        self.canvas.yview_moveto(0)


def _wheel_units(event):
    if getattr(event, 'num', None) == 4:
        return -3
    if getattr(event, 'num', None) == 5:
        return 3
    delta = event.delta
    if abs(delta) >= 120:
        return int(-delta / 120) * 3
    return -1 if delta > 0 else 1  # macOS / precise touchpads


def _view_is_scrollable(widget):
    try:
        first, last = widget.yview()
        return first > 0.0 or last < 1.0
    except (tk.TclError, AttributeError, TypeError, ValueError):
        return False


def route_mousewheel(event, force_page=False):
    """Global wheel handler: tables/text scroll themselves, everything else scrolls the page."""
    try:
        widget = event.widget.winfo_containing(event.x_root, event.y_root)
    except (tk.TclError, AttributeError, KeyError):
        return
    page = None
    while widget is not None:
        if not force_page and getattr(widget, 'is_scroll_target', False) and _view_is_scrollable(widget):
            return  # Treeview/Text handles the wheel itself (class binding)
        page = getattr(widget, 'is_page_scroller', None)
        if page is not None:
            break
        widget = getattr(widget, 'master', None)
    if page is not None:
        page.scroll(_wheel_units(event))


def make_tree(master, columns, height=10, selectmode='extended'):
    """Treeview with vertical + horizontal scrollbars inside a bordered frame.

    columns: list of (id, heading, width, anchor, stretch)
    Returns (container, tree).
    """
    container = card(master)
    container.columnconfigure(0, weight=1)
    container.rowconfigure(0, weight=1)
    tree = ttk.Treeview(container, columns=[c[0] for c in columns], show='headings', height=height,
                        style='Themed.Treeview', selectmode=selectmode)
    for col_id, heading, width, anchor, stretch in columns:
        tree.heading(col_id, text=heading, anchor=anchor)
        tree.column(col_id, width=px(width), minwidth=px(50), anchor=anchor, stretch=stretch)
    vsb = ttk.Scrollbar(container, orient='vertical', command=tree.yview, style='Themed.Vertical.TScrollbar')
    hsb = ttk.Scrollbar(container, orient='horizontal', command=tree.xview,
                        style='Themed.Horizontal.TScrollbar')
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    tree.grid(row=0, column=0, sticky='nsew')
    vsb.grid(row=0, column=1, sticky='ns')
    hsb.grid(row=1, column=0, sticky='ew')
    tree.is_scroll_target = True
    configure_tree_tags(tree)
    return container, tree


def configure_tree_tags(tree):
    """Row colors that follow the theme."""
    def apply():
        tree.tag_configure('ok', background=t('success_light'), foreground=t('text_main'))
        tree.tag_configure('info', background=t('primary_light'), foreground=t('text_main'))
        tree.tag_configure('warn', background=t('warning_light'), foreground=t('text_main'))
        tree.tag_configure('total', font=FONT_BODY_BOLD)
    apply()
    THEME.on_change(apply)


def flow(container, gap_x=6, gap_y=6):
    """Turn a row of packed buttons into a wrapping row: buttons move to the next line
    when the window is narrow (instead of being clipped at the right edge)."""
    items = list(container.winfo_children())
    for widget in items:
        widget.pack_forget()
    if container.winfo_manager() == 'grid':
        container.grid_configure(sticky='ew')
    elif container.winfo_manager() == 'pack':
        container.pack_configure(fill='x')

    def relayout(_event=None):
        width = container.winfo_width()
        if width <= 1:
            width = sum(w.winfo_reqwidth() + gap_x for w in items)
        x = y = row_height = 0
        for widget in items:
            req_w, req_h = widget.winfo_reqwidth(), widget.winfo_reqheight()
            if x > 0 and x + req_w > width:
                x, y, row_height = 0, y + row_height + gap_y, 0
            widget.place(x=x, y=y)
            x += req_w + gap_x
            row_height = max(row_height, req_h)
        height = y + row_height
        if str(container.cget('height')) != str(height):
            container.configure(height=height)

    container.bind('<Configure>', relayout, add='+')
    for widget in items:  # button text changes (busy state) change its width
        widget.bind('<Configure>', lambda e: container.after_idle(relayout), add='+')
    relayout()
    return container


def button_row(parent):
    """Frame for a row of buttons that wraps to the next line on narrow windows."""
    row = frame(parent, bg='surface')
    row.after_idle(lambda: flow(row))  # after the caller has packed all buttons
    return row


def clicked_row(tree, event):
    """Row under the mouse for double-click handlers (None for header/empty area)."""
    if event is None:
        selection = tree.selection()
        return selection[0] if selection else None
    if tree.identify_region(event.x, event.y) not in ('cell', 'tree'):
        return None
    row = tree.identify_row(event.y)
    if row:
        tree.selection_set(row)
        tree.focus(row)
    return row or None

# ============================================================
# MODAL FORM DIALOG
# ============================================================
class FormDialog(tk.Toplevel):
    """Small modal form: centered on parent, Enter = save, Esc = cancel.

    fields: list of dicts {key, label, value, kind('entry'|'combo'|'readonly'), values, editable_combo}
    on_save(values_dict) -> error message (str) or None to close the dialog.
    """

    def __init__(self, parent, title, fields, on_save, hint='', save_text='Зберегти'):
        super().__init__(parent)
        self.withdraw()
        self.title(title)
        self.transient(parent.winfo_toplevel())
        self.resizable(True, False)
        THEME.add(self, bg='bg')
        self._on_save = on_save
        self._vars = {}

        body = card(self)
        body.pack(fill='both', expand=True, padx=12, pady=12)
        body.columnconfigure(1, weight=1)
        row = 0
        if hint:
            label(body, hint, style='muted', font=FONT_SMALL, wrap=True).grid(
                row=row, column=0, columnspan=2, sticky='ew', padx=14, pady=(12, 4))
            row += 1
        first_input = None
        for field in fields:
            label(body, field['label'], style='secondary').grid(row=row, column=0, sticky='w', padx=(14, 8), pady=6)
            var = tk.StringVar(value=field.get('value', ''))
            kind = field.get('kind', 'entry')
            if kind == 'combo':
                widget = combobox(body, var, field.get('values', ()), readonly=not field.get('editable_combo'))
            else:
                widget = entry(body, var, readonly=(kind == 'readonly'), width=34)
            widget.grid(row=row, column=1, sticky='ew', padx=(0, 14), pady=6)
            if first_input is None and kind != 'readonly':
                first_input = widget
            self._vars[field['key']] = var
            row += 1

        self.error_var = tk.StringVar()
        label(body, textvariable=self.error_var, style='danger', font=FONT_SMALL, wrap=True).grid(
            row=row, column=0, columnspan=2, sticky='ew', padx=14)
        buttons = frame(body, bg='surface')
        buttons.grid(row=row + 1, column=0, columnspan=2, sticky='e', padx=14, pady=(4, 12))
        ThemedButton(buttons, text='Скасувати', style='secondary', command=self.destroy).pack(side='right')
        ThemedButton(buttons, text=save_text, style='success', command=self._submit).pack(side='right', padx=(0, 8))

        self.bind('<Return>', lambda e: self._submit())
        self.bind('<KP_Enter>', lambda e: self._submit())
        self.bind('<Escape>', lambda e: self.destroy())
        self._center(parent)
        self.deiconify()
        self.grab_set()
        if first_input is not None:
            first_input.focus_set()
            if isinstance(first_input, tk.Entry):
                first_input.select_range(0, 'end')

    def _center(self, parent):
        self.update_idletasks()
        top = parent.winfo_toplevel()
        width = max(self.winfo_reqwidth(), px(440))
        height = self.winfo_reqheight()
        x = top.winfo_rootx() + (top.winfo_width() - width) // 2
        y = top.winfo_rooty() + (top.winfo_height() - height) // 3
        self.geometry(f'{width}x{height}+{max(x, 0)}+{max(y, 0)}')

    def _submit(self):
        values = {key: var.get().strip() for key, var in self._vars.items()}
        error = self._on_save(values)
        if error:
            self.error_var.set(error)
            self.bell()
        else:
            self.destroy()

# ============================================================
# SIDEBAR NAVIGATION
# ============================================================
class Sidebar(tk.Frame):
    """Left sidebar with navigation items and theme toggle."""

    NAV_ITEMS = [
        ('📊', 'Генератор звітів', 'generator'),
        ('⚙️', 'Налаштування', 'settings'),
    ]

    def __init__(self, master, on_navigate, on_toggle_theme):
        super().__init__(master, width=px(SIDEBAR_WIDTH), bd=0, highlightthickness=0)
        THEME.add(self, bg='sidebar_bg')
        self.on_navigate = on_navigate
        self.active_key = None
        self.items = {}
        self.pack_propagate(False)

        label(self, 'BAYER Reports', font=('Segoe UI', 14, 'bold'), bg='sidebar_bg').pack(
            fill='x', padx=16, pady=(16, 20))
        THEME.add(tk.Frame(self, height=1), bg='sidebar_border').pack(fill='x', padx=12, pady=(0, 8))
        for icon, text, key in self.NAV_ITEMS:
            self._create_item(icon, text, key)

        bottom = frame(self, bg='sidebar_bg')
        bottom.pack(side='bottom', fill='x', padx=12, pady=16)
        self.theme_btn = ThemedButton(bottom, text='🌙 Темна тема', style='ghost', command=on_toggle_theme)
        self.theme_btn.pack(fill='x')
        THEME.on_change(self._refresh_items)

    def _create_item(self, icon, text, key):
        item = tk.Frame(self, cursor='hand2', bd=0, highlightthickness=0)
        item.pack(fill='x', padx=8, pady=2)
        icon_lbl = tk.Label(item, text=icon, font=FONT_ICON, cursor='hand2')
        icon_lbl.pack(side='left', padx=(12, 8), pady=8)
        text_lbl = tk.Label(item, text=text, font=FONT_BODY, anchor='w', cursor='hand2')
        text_lbl.pack(side='left', fill='x', expand=True, padx=(0, 12), pady=8)
        self.items[key] = (item, icon_lbl, text_lbl)
        for widget in (item, icon_lbl, text_lbl):
            widget.bind('<Button-1>', lambda e, k=key: self.on_navigate(k))
            widget.bind('<Enter>', lambda e, k=key: self._paint(k, hover=True))
            widget.bind('<Leave>', lambda e, k=key: self._paint(k, hover=False))
        self._paint(key)

    def _paint(self, key, hover=False):
        item, icon_lbl, text_lbl = self.items[key]
        if key == self.active_key:
            bg, fg = t('sidebar_item_active'), t('primary')
        else:
            bg, fg = (t('sidebar_item_hover') if hover else t('sidebar_bg')), t('text_main')
        for widget in (item, icon_lbl, text_lbl):
            widget.configure(bg=bg)
        icon_lbl.configure(fg=fg)
        text_lbl.configure(fg=fg, font=FONT_BODY_BOLD if key == self.active_key else FONT_BODY)

    def _refresh_items(self):
        for key in self.items:
            self._paint(key)

    def set_active(self, key):
        self.active_key = key
        self._refresh_items()

    def set_theme_label(self, dark):
        self.theme_btn.configure(text='☀️ Світла тема' if dark else '🌙 Темна тема')

# ============================================================
# BUSINESS HELPERS (no UI)
# ============================================================
def compute_summary(pharmacy_df, mhl_df):
    """Preview of the report amounts per category (викладка + MHL purchased sum)."""
    summary = {}
    for category, brands in (('ЛІК', LIK_BRANDS_TEMPLATE), ('ДД', DD_BRANDS_TEMPLATE)):
        merch = 0.0
        if pharmacy_df is not None and not pharmacy_df.empty:
            pivot = build_pivot_for_report(pharmacy_df, brands)
            if pivot is not None and not pivot.empty:
                merch = safe_float(pivot['Загальна сума'].sum())
        mhl_raw = 0.0
        if mhl_df is not None and not mhl_df.empty:
            mhl_raw = safe_float(get_mhl_availability_sum(mhl_df, brands))
        summary[category] = {'merch': merch, 'mhl_raw': mhl_raw}
    return summary


def read_contract_file(path):
    """Read 'для договорів' file -> (items, skipped_count). Columns are matched case-insensitively.

    Accepts various column name variants:
      - SKU: sku_ukr, SKU_UA, sku, назва товару, продукт
      - Category: category, категорія, type, тип
      - Brand: brand, бренд, бренд_укр, trademark
    """
    path = Path(path)
    if path.suffix.lower() == '.csv':
        df = pd.read_csv(path, dtype=str, encoding='utf-8-sig', sep=None, engine='python')
    else:
        df = pd.read_excel(path, dtype=str)

    # Map lowercase column names to actual column names
    columns = {str(c).strip().lower(): c for c in df.columns}

    # Find SKU column (try multiple variants)
    sku_col = None
    for variant in ('sku_ukr', 'sku_ua', 'sku', 'назва товару', 'продукт', 'назва'):
        if variant in columns:
            sku_col = columns[variant]
            break

    # Find Category column
    cat_col = None
    for variant in ('category', 'категорія', 'type', 'тип'):
        if variant in columns:
            cat_col = columns[variant]
            break

    # Find Brand column (optional)
    brand_col = None
    for variant in ('brand', 'бренд', 'бренд_укр', 'trademark', 'торгова марка'):
        if variant in columns:
            brand_col = columns[variant]
            break

    if not sku_col or not cat_col:
        raise ValueError(
            f'Файл має містити колонку з SKU (sku_ukr, SKU_UA, sku, назва товару) '
            f'та колонку з категорією (category, категорія).\n'
            f'Знайдено колонки: {", ".join(map(str, df.columns))}'
        )

    items, skipped = [], 0
    for _, row in df.iterrows():
        sku = clean_text(row.get(sku_col))
        category = normalize_category(row.get(cat_col))
        brand = clean_text(row.get(brand_col)) if brand_col else ''
        if sku and category:
            items.append({'sku_ukr': sku, 'category': category, 'brand': brand})
        else:
            skipped += 1
    return items, skipped


def find_requisites_candidates(root):
    """Auto-detect requisites files in the project folder -> {'lik': Path|None, 'dd': Path|None}."""
    def first(patterns):
        for pattern in patterns:
            for match in sorted(root.glob(f'{pattern}.*')):
                if match.suffix.lower() in ('.xlsx', '.xls', '.csv') and not match.name.startswith('~$'):
                    return match
        return None

    lik = first(['реквізити*лік*', 'реквізити*лик*', 'requisites*lik*', 'requisites*lic*'])
    dd = first(['реквізити*дд*', 'реквізити*dd*', 'requisites*dd*'])
    if not lik and not dd:
        shared = first(['реквізити*', 'requisites*', 'requzity*', 'rekvizity*'])
        return {'lik': shared, 'dd': shared}
    return {'lik': lik, 'dd': dd}

# ============================================================
# BACKGROUND TASKS (DB / Excel work off the UI thread)
# ============================================================
class TaskRunner:
    """Runs work in a daemon thread; callbacks are executed in the Tk main thread.

    The old GUI called root.after() from a worker thread (not thread-safe) and
    generated Excel in the UI thread (window froze). Here results go through a
    queue that the main loop polls.
    """

    def __init__(self, root):
        self.root = root
        self._queue = queue.Queue()
        self._poll()

    def run(self, work, on_success, on_error):
        def target():
            try:
                result = work()
            except Exception as exc:  # noqa: BLE001 - reported to the user
                self._queue.put((on_error, exc))
            else:
                self._queue.put((on_success, result))
        threading.Thread(target=target, daemon=True).start()

    def _poll(self):
        try:
            while True:
                callback, payload = self._queue.get_nowait()
                try:
                    callback(payload)
                except Exception as exc:  # noqa: BLE001 - never kill the poll loop
                    messagebox.showerror('Помилка', f'{type(exc).__name__}: {exc}', parent=self.root)
        except queue.Empty:
            pass
        self.root.after(80, self._poll)

# ============================================================
# GENERATOR SCREEN
# ============================================================
class GeneratorScreen(tk.Frame):
    """Requisites -> chain & period -> load from DB -> generate Excel."""

    CATEGORIES = (('lik', 'ЛІК'), ('dd', 'ДД'))

    def __init__(self, master, app):
        super().__init__(master, bd=0, highlightthickness=0)
        THEME.add(self, bg='bg')
        self.app = app
        self.requisites = {'lik': None, 'dd': None}
        self.requisites_paths = {'lik': None, 'dd': None}
        self.data = None          # last loaded data (see _load_work)
        self.busy = False
        self.last_report = None

        prev_month = datetime.now().replace(day=1) - timedelta(days=1)  # reports are made for the past month
        self.chain_var = tk.StringVar()
        self.month_var = tk.StringVar(value=MONTH_OPTIONS[prev_month.month - 1])
        self.year_var = tk.StringVar(value=str(prev_month.year))
        self.req_name_vars = {key: tk.StringVar() for key, _ in self.CATEGORIES}

        self._build_ui()
        for var in (self.chain_var, self.month_var, self.year_var):
            var.trace_add('write', lambda *_: self._on_selection_change())

    # ---------- UI ----------
    def _build_ui(self):
        page = ScrollableFrame(self, bg='bg')
        page.pack(fill='both', expand=True)
        body = page.body
        body.columnconfigure(0, weight=1)

        head = frame(body)
        head.grid(row=0, column=0, sticky='ew', padx=PAD_X, pady=(PAD_Y, 10))
        label(head, 'Генератор звітів', font=FONT_TITLE, bg='bg').pack(fill='x')
        label(head, 'Оберіть реквізити, мережу й період → завантажте дані з БД → згенеруйте Excel '
                    '(акти, звіти викладки та MHL, звіти й акти ТМА).',
              style='muted', font=FONT_SMALL, bg='bg', wrap=True).pack(fill='x', pady=(2, 0))

        self._build_requisites_card(body, row=1)
        self._build_selection_card(body, row=2)
        self._build_actions_card(body, row=3)
        self._build_data_card(body, row=4)

    def _card(self, parent, row, title, hint=''):
        box = card(parent)
        box.grid(row=row, column=0, sticky='ew', padx=PAD_X, pady=(0, 12))
        box.columnconfigure(0, weight=1)
        section_title(box, title, hint).grid(row=0, column=0, sticky='ew', padx=16, pady=(12, 8))
        inner = frame(box, bg='surface')
        inner.grid(row=1, column=0, sticky='ew', padx=16, pady=(0, 14))
        return inner

    def _build_requisites_card(self, parent, row):
        inner = self._card(parent, row, '1. Реквізити',
                           'Excel/CSV з реквізитами мереж. Можна один спільний файл для ЛІК і ДД.')
        inner.columnconfigure(1, weight=1)
        self.req_status = {}
        for idx, (key, title) in enumerate(self.CATEGORIES):
            label(inner, f'{title}:', font=FONT_BODY_BOLD).grid(row=idx, column=0, sticky='w', padx=(0, 10), pady=4)
            entry(inner, self.req_name_vars[key], readonly=True).grid(row=idx, column=1, sticky='ew', pady=4)
            ThemedButton(inner, text='Вибрати…', style='secondary', small=True,
                         command=lambda k=key: self.select_requisites(k)).grid(row=idx, column=2, padx=(8, 4), pady=4)
            ThemedButton(inner, text='✕', style='secondary', small=True,
                         command=lambda k=key: self.clear_requisites(k)).grid(row=idx, column=3, pady=4)
            status = label(inner, 'не завантажено', style='muted', font=FONT_SMALL, width=26)
            status.grid(row=idx, column=4, sticky='w', padx=(10, 0), pady=4)
            self.req_status[key] = status

    def _build_selection_card(self, parent, row):
        inner = self._card(parent, row, '2. Мережа та період')
        inner.columnconfigure(0, weight=1)
        label(inner, 'Мережа', style='secondary', font=FONT_SMALL).grid(row=0, column=0, sticky='w')
        label(inner, 'Місяць', style='secondary', font=FONT_SMALL).grid(row=0, column=1, sticky='w', padx=(12, 0))
        label(inner, 'Рік', style='secondary', font=FONT_SMALL).grid(row=0, column=2, sticky='w', padx=(12, 0))
        self.chain_combo = combobox(inner, self.chain_var)
        self.chain_combo.configure(state='disabled')
        self.chain_combo.grid(row=1, column=0, sticky='ew', pady=(2, 0))
        combobox(inner, self.month_var, MONTH_OPTIONS, width=15).grid(row=1, column=1, padx=(12, 0), pady=(2, 0))
        years = [str(y) for y in range(2024, datetime.now().year + 2)]
        if self.year_var.get() not in years:
            years.insert(0, self.year_var.get())
        combobox(inner, self.year_var, years, width=7).grid(row=1, column=2, padx=(12, 0), pady=(2, 0))
        self.chain_info = label(inner, 'Спочатку оберіть файл реквізитів — список мереж береться з нього.',
                                style='muted', font=FONT_SMALL, wrap=True)
        self.chain_info.grid(row=2, column=0, columnspan=3, sticky='ew', pady=(8, 0))

    def _build_actions_card(self, parent, row):
        inner = self._card(parent, row, '3. Дані та звіт')
        inner.columnconfigure(0, weight=1)
        buttons = button_row(inner)
        buttons.grid(row=0, column=0, sticky='w')
        self.load_btn = ThemedButton(buttons, text='🔄 Завантажити з БД', style='primary', command=self.load_data)
        self.load_btn.pack(side='left', padx=(0, 8), pady=2)
        self.generate_btn = ThemedButton(buttons, text='📥 Згенерувати Excel', style='success',
                                         command=self.generate)
        self.generate_btn.pack(side='left', padx=(0, 8), pady=2)
        self.open_btn = ThemedButton(buttons, text='📂 Відкрити файл', style='secondary', command=self.open_report)
        self.open_btn.pack(side='left', padx=(0, 8), pady=2)
        self.folder_btn = ThemedButton(buttons, text='📁 Папка', style='secondary', command=self.open_report_folder)
        self.folder_btn.pack(side='left', pady=2)

        self.progress = ttk.Progressbar(inner, mode='indeterminate', style='Themed.Horizontal.TProgressbar')
        self.progress.grid(row=1, column=0, sticky='ew', pady=(10, 0))
        self.progress.grid_remove()
        self.action_status = label(inner, '', style='muted', font=FONT_SMALL, wrap=True)
        self.action_status.grid(row=2, column=0, sticky='ew', pady=(8, 0))

    def _build_data_card(self, parent, row):
        inner = self._card(parent, row, '4. Завантажені дані',
                           'Зведення за обрану мережу. Суми попередні (без ПДВ) — остаточні у файлі Excel.')
        inner.columnconfigure(0, weight=1)
        self.data_header = label(inner, 'Дані ще не завантажено.', style='muted', wrap=True)
        self.data_header.grid(row=0, column=0, sticky='ew')
        container, self.summary_tree = make_tree(inner, [
            ('item', 'Показник', 300, 'w', True),
            ('lik', 'ЛІК', 140, 'e', False),
            ('dd', 'ДД', 140, 'e', False),
        ], height=6, selectmode='none')
        container.grid(row=1, column=0, sticky='ew', pady=(8, 0))
        self.data_notes = label(inner, '', style='muted', font=FONT_SMALL, wrap=True)
        self.data_notes.grid(row=2, column=0, sticky='ew', pady=(8, 0))
        ThemedButton(inner, text='👁 Детальний перегляд викладки', style='outline', small=True,
                     command=self.preview).grid(row=3, column=0, sticky='w', pady=(8, 0))

    # ---------- state helpers ----------
    def period(self):
        """Selected period as ('YYYY-MM-01', 'YYYY-MM-<last day>')."""
        year = int(self.year_var.get())
        month = int(self.month_var.get()[:2])
        start = datetime(year, month, 1)
        end = (start.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
        return start.strftime('%Y-%m-%d'), end.strftime('%Y-%m-%d')

    def chain(self):
        return self.chain_var.get().strip() if str(self.chain_combo.cget('state')) != 'disabled' else ''

    def data_matches_selection(self):
        return (self.data is not None and self.data['period'] == self.period()
                and normalize_chain_name(self.data['chain']) == normalize_chain_name(self.chain()))

    def _set_busy(self, busy, button=None, text=''):
        self.busy = busy
        for btn in (self.load_btn, self.generate_btn):
            if busy:
                btn.set_busy(True, text if btn is button else btn.cget('text'))
            else:
                btn.set_busy(False)
        if busy:
            self.progress.grid()
            self.progress.start(12)
            self.app.set_status(text, 'info')
        else:
            self.progress.stop()
            self.progress.grid_remove()

    # ---------- requisites ----------
    def auto_detect_requisites(self):
        """Restore last used requisites files, otherwise look for files in the project folder."""
        settings = load_user_settings()
        detected = find_requisites_candidates(Path(__file__).resolve().parent)
        for key, _ in self.CATEGORIES:
            saved = settings.get(f'requisites_{key}_file')
            path = Path(saved) if saved and Path(saved).is_file() else detected.get(key)
            if path:
                self._load_requisites(key, path, quiet=True)
        self._update_chain_list()

    def select_requisites(self, key):
        title = dict(self.CATEGORIES)[key]
        filename = filedialog.askopenfilename(
            parent=self, title=f'Файл реквізитів для {title}',
            initialdir=initial_dir(self.requisites_paths[key] or self.requisites_paths['lik' if key == 'dd' else 'dd']),
            filetypes=[('Таблиці', '*.xlsx *.xls *.csv'), ('Excel', '*.xlsx *.xls'), ('CSV', '*.csv')])
        if not filename:
            return
        if self._load_requisites(key, Path(filename)):
            other = 'dd' if key == 'lik' else 'lik'
            if self.requisites[other] is None and messagebox.askyesno(
                    'Реквізити', f'Використати цей файл також для {dict(self.CATEGORIES)[other]}?', parent=self):
                self._load_requisites(other, Path(filename))
            self._update_chain_list()

    def _load_requisites(self, key, path, quiet=False):
        try:
            df = load_requisites_file(path)
            if df.empty:
                raise ValueError('Файл порожній.')
            if get_chain_column(df) is None:
                raise ValueError('Не знайдено колонку з назвою мережі. Очікується одна з: '
                                 + ', '.join(CHAIN_COL_CANDIDATES))
        except Exception as exc:  # noqa: BLE001 - shown to the user
            if not quiet:
                messagebox.showerror('Помилка реквізитів', f'{path.name}:\n{exc}', parent=self)
            set_status_label(self.req_status[key], 'помилка файлу', 'error')
            return False
        self.requisites[key] = df
        self.requisites_paths[key] = path
        self.req_name_vars[key].set(f'{path.name}   ({path.parent})')  # file name first: always visible
        set_status_label(self.req_status[key], f'✓ {len(df)} рядків', 'ok')
        save_user_settings({f'requisites_{key}_file': str(path)})
        return True

    def clear_requisites(self, key):
        self.requisites[key] = None
        self.requisites_paths[key] = None
        self.req_name_vars[key].set('')
        set_status_label(self.req_status[key], 'не завантажено', 'muted')
        save_user_settings({f'requisites_{key}_file': ''})
        self._update_chain_list()

    def _update_chain_list(self):
        """Chains = union of both requisites files (deduplicated case/space-insensitively)."""
        chains = {}
        for key, _ in self.CATEGORIES:
            df = self.requisites[key]
            col = get_chain_column(df) if df is not None else None
            if col is None:
                continue
            for value in df[col]:
                name = clean_text(value)
                if name:
                    chains.setdefault(normalize_chain_name(name), name)
        values = sorted(chains.values(), key=str.casefold)
        current = self.chain_var.get().strip()
        self.chain_combo.configure(values=values)
        if values:
            self.chain_combo.configure(state='readonly')
            keep = next((v for v in values if normalize_chain_name(v) == normalize_chain_name(current)), None)
            saved = load_user_settings().get('last_chain', '')
            restore = next((v for v in values if normalize_chain_name(v) == normalize_chain_name(saved)), None)
            self.chain_var.set(keep or restore or values[0])
        else:
            self.chain_var.set('')
            self.chain_combo.configure(state='disabled')
        self._on_selection_change()

    def _on_selection_change(self):
        """Refresh chain info (requisites + TMA auth) and data state for the current selection."""
        if not hasattr(self, 'chain_info'):
            return
        chain = self.chain()
        if not chain:
            has_files = any(df is not None for df in self.requisites.values())
            set_status_label(self.chain_info, 'У файлах реквізитів не знайдено мереж.' if has_files else
                             'Спочатку оберіть файл реквізитів — список мереж береться з нього.', 'muted')
        else:
            save_user_settings({'last_chain': chain})
            parts, kind = [], 'info'
            for key, title in self.CATEGORIES:
                info = extract_requisites(self.requisites[key], chain)
                if self.requisites[key] is None:
                    parts.append(f'{title}: файл не обрано')
                    kind = 'warn'
                elif info['found']:
                    parts.append(f'{title}: договір № {info["contract_no"]} від {info["contract_date"]}')
                else:
                    parts.append(f'{title}: мережі немає у реквізитах (поля в акті будуть порожні)')
                    kind = 'warn'
            lik, dd = get_tma_auth_amount(chain, True), get_tma_auth_amount(chain, False)
            parts.append(f'Авторизація ТМА: ЛІК {fmt_money(lik)} / ДД {fmt_money(dd)} грн')
            set_status_label(self.chain_info, '   •   '.join(parts), kind)
        self._refresh_data_state()

    def refresh_chain_info(self):
        """Called after TMA auth changes in settings."""
        self._on_selection_change()

    # ---------- loading ----------
    def load_data(self):
        if self.busy:
            return
        chain = self.chain()
        if not chain:
            messagebox.showwarning('Мережа', 'Спочатку оберіть файл реквізитів і мережу.', parent=self)
            return
        period = self.period()
        self._set_busy(True, self.load_btn, '⏳ Завантаження…')
        set_status_label(self.action_status, f'Завантаження даних «{chain}» за {period_label(period)}…', 'info')
        self.app.tasks.run(lambda: self._load_work(chain, period), self._on_loaded, self._on_load_failed)

    @staticmethod
    def _load_work(chain, period):
        """Runs in a worker thread: three independent queries + summary calculation."""
        result = {'chain': chain, 'period': period, 'errors': {}, 'loaded_at': datetime.now()}
        loaders = {'pharmacy': get_pharmacy_data, 'mhl': get_mhl_data, 'offtake': get_tma_offtake_data}
        for key, loader in loaders.items():
            try:
                result[key] = loader(*period, chain_name=chain)
            except Exception as exc:  # noqa: BLE001 - per-source error is shown in UI
                result[key] = None
                result['errors'][key] = str(exc)
        result['summary'] = compute_summary(result['pharmacy'], result['mhl'])
        result['mhl_counts'] = mhl_brand_counts(result['mhl'])
        result['mhl_unknown'] = mhl_unknown_samples(result['mhl'])
        return result

    def _on_loaded(self, result):
        self._set_busy(False)
        self.data = result
        errors = result['errors']
        has_any = df_len(result['pharmacy']) or df_len(result['mhl'])
        if len(errors) == len(DATA_SOURCES):
            self.app.set_status('Помилка завантаження з БД', 'error')
            messagebox.showerror('Помилка БД', '\n\n'.join(f'{DATA_SOURCES[k]}: {v}' for k, v in errors.items()),
                                 parent=self)
        elif errors:
            self.app.set_status('Дані завантажено частково — див. попередження', 'warn')
        elif not has_any:
            self.app.set_status('За цей період даних немає', 'warn')
        else:
            self.app.set_status(f'Дані завантажено: {result["chain"]}, {period_label(result["period"])}', 'ok')
        self._refresh_data_state()

    def _on_load_failed(self, exc):
        self._set_busy(False)
        set_status_label(self.action_status, f'Помилка: {exc}', 'error')
        self.app.set_status('Помилка завантаження', 'error')
        messagebox.showerror('Помилка', f'{type(exc).__name__}: {exc}', parent=self)

    def _refresh_data_state(self):
        """Summary table + hints; marks data as outdated when chain/period changed."""
        if not hasattr(self, 'summary_tree'):
            return
        tree = self.summary_tree
        tree.delete(*tree.get_children())
        data = self.data
        if data is None:
            set_status_label(self.data_header, 'Дані ще не завантажено.', 'muted')
            set_status_label(self.data_notes, '', 'muted')
            set_status_label(self.action_status, 'Натисніть «Завантажити з БД».', 'muted')
            return

        loaded_for = f'«{data["chain"]}», {period_label(data["period"])}'
        if self.data_matches_selection():
            set_status_label(self.data_header, f'Дані: {loaded_for} (завантажено {data["loaded_at"]:%H:%M:%S})',
                             'main')
            set_status_label(self.action_status, 'Дані актуальні — можна генерувати Excel.', 'ok')
        else:
            set_status_label(self.data_header, f'Дані завантажено для {loaded_for}, а обрано інше — '
                                               'завантажте дані повторно.', 'warn')
            set_status_label(self.action_status, 'Мережу або період змінено — потрібне повторне завантаження.',
                             'warn')

        reward = safe_float(_config.MHL_REWARD_MULTIPLIER)
        summary = data['summary']
        lik_c, dd_c, unknown_c = data['mhl_counts']
        rows = [
            ('Рядків викладки (усього)', str(df_len(data['pharmacy'])), ''),
            ('Рядків MHL (за категорією)', str(lik_c), str(dd_c)),
            ('Рядків продажів ТМА (усього)', str(df_len(data['offtake'])), ''),
            ('Викладка, грн без ПДВ', fmt_money(summary['ЛІК']['merch']), fmt_money(summary['ДД']['merch'])),
            ('MHL: закуплено товару, грн', fmt_money(summary['ЛІК']['mhl_raw']), fmt_money(summary['ДД']['mhl_raw'])),
            (f'MHL: винагорода ({reward * 100:g}%), грн', fmt_money(summary['ЛІК']['mhl_raw'] * reward),
             fmt_money(summary['ДД']['mhl_raw'] * reward)),
        ]
        for idx, values in enumerate(rows):
            tree.insert('', 'end', values=values, tags=('total',) if idx >= 3 else ())

        notes = [f'⚠ {DATA_SOURCES[k]}: {v}' for k, v in data['errors'].items()]
        if unknown_c:
            sample = ' | '.join(data['mhl_unknown'][:5])
            notes.append(f'MHL: {unknown_c} рядків з брендами без категорії (див. Налаштування → Кваліфікація)'
                         + (f': {sample}' if sample else ''))
        if not df_len(data['pharmacy']) and not df_len(data['mhl']):
            notes.append('Немає ні викладки, ні MHL за цей період — звіт буде порожнім.')
        set_status_label(self.data_notes, '\n'.join(notes), 'warn' if notes else 'muted')

    # ---------- generation ----------
    def _confirm_generation(self, chain, data):
        """All pre-generation checks. Returns True if generation may continue."""
        if not df_len(data['pharmacy']) and not df_len(data['mhl']):
            messagebox.showwarning('Немає даних', 'За обраний період немає ні викладки, ні MHL — звіт не створено.',
                                   parent=self)
            return False
        if 'offtake' in data['errors'] and not messagebox.askyesno(
                'Продажі ТМА', 'Не вдалося завантажити продажі ТМА — кількість у звітах ТМА буде 0.\nПродовжити?',
                parent=self):
            return False
        warnings_list = []
        for key, title in self.CATEGORIES:
            if self.requisites[key] is None:
                warnings_list.append(f'{title}: файл реквізитів не обрано')
            elif not extract_requisites(self.requisites[key], chain)['found']:
                warnings_list.append(f'{title}: мережу «{chain}» не знайдено у реквізитах')
        if get_tma_auth_amount(chain, True) == 0 and get_tma_auth_amount(chain, False) == 0:
            warnings_list.append('Авторизація ТМА = 0 для ЛІК і ДД (Налаштування → MHL і ТМА)')
        if warnings_list:
            return messagebox.askyesno(
                'Перевірте дані', '\n'.join(f'• {w}' for w in warnings_list) +
                '\n\nПоля реквізитів без даних у актах будуть порожні (________).\nПродовжити?', parent=self)
        return True

    def generate(self):
        if self.busy:
            return
        chain = self.chain()
        if not chain:
            messagebox.showwarning('Мережа', 'Спочатку оберіть файл реквізитів і мережу.', parent=self)
            return
        if not self.data_matches_selection():
            if self.data is None or messagebox.askyesno(
                    'Дані', 'Дані завантажено для іншої мережі або періоду.\nЗавантажити дані для поточного вибору?',
                    parent=self):
                self.load_data()
            return
        data = self.data
        if not self._confirm_generation(chain, data):
            return

        last_dir = load_user_settings().get('last_output_dir', '')
        start = datetime.strptime(data['period'][0], '%Y-%m-%d')
        filename = filedialog.asksaveasfilename(
            parent=self, title='Зберегти звіт', defaultextension='.xlsx', filetypes=[('Excel', '*.xlsx')],
            initialdir=last_dir if last_dir and Path(last_dir).is_dir() else str(Path.cwd()),
            initialfile=f'{safe_filename(chain)}_{start:%Y-%m}_ЗВІТ+АКТ.xlsx')
        if not filename:
            return
        if not is_file_writable(filename):
            messagebox.showerror('Файл зайнятий', f'Файл відкрито в іншій програмі (Excel?). Закрийте його:\n{filename}',
                                 parent=self)
            return
        save_user_settings({'last_output_dir': str(Path(filename).parent)})

        empty_req = pd.DataFrame()
        df_lik = self.requisites['lik'] if self.requisites['lik'] is not None else empty_req
        df_dd = self.requisites['dd'] if self.requisites['dd'] is not None else empty_req

        def work():
            return generate_excel_report(
                data['pharmacy'], df_lik, df_dd, filename,
                period_start=data['period'][0], period_end=data['period'][1], selected_pharmacy=chain,
                mhl_df=data['mhl'], full_mhl_df=data['mhl'], offtake_df=data['offtake'])

        self._set_busy(True, self.generate_btn, '⏳ Генерація…')
        set_status_label(self.action_status, 'Генерація Excel…', 'info')
        self.app.tasks.run(work, lambda result: self._on_generated(result or filename), self._on_generate_failed)

    def _on_generated(self, filename):
        self._set_busy(False)
        if not Path(filename).exists():
            self._on_generate_failed(RuntimeError('Файл не створено (немає даних для звіту).'))
            return
        self.last_report = Path(filename)
        set_status_label(self.action_status, f'✓ Звіт збережено: {filename}', 'ok')
        self.app.set_status(f'Звіт збережено: {Path(filename).name}', 'ok')
        if messagebox.askyesno('Готово', f'Файл збережено:\n{filename}\n\nВідкрити його зараз?', parent=self):
            self.open_report()

    def _on_generate_failed(self, exc):
        self._set_busy(False)
        set_status_label(self.action_status, f'Помилка генерації: {exc}', 'error')
        self.app.set_status('Помилка генерації звіту', 'error')
        messagebox.showerror('Помилка генерації', f'{type(exc).__name__}: {exc}', parent=self)

    def open_report(self):
        if not self.last_report or not self.last_report.exists():
            messagebox.showinfo('Файл', 'Спочатку згенеруйте звіт.', parent=self)
            return
        try:
            open_path(self.last_report)
        except OSError as exc:
            messagebox.showerror('Помилка', f'Не вдалося відкрити файл: {exc}', parent=self)

    def open_report_folder(self):
        if self.last_report:
            folder = self.last_report.parent
        else:
            folder = Path(load_user_settings().get('last_output_dir') or Path.cwd())
        try:
            open_path(folder if folder.is_dir() else Path.cwd())
        except OSError as exc:
            messagebox.showerror('Помилка', f'Не вдалося відкрити папку: {exc}', parent=self)

    # ---------- preview ----------
    def preview(self):
        if self.data is None or not df_len(self.data['pharmacy']):
            messagebox.showinfo('Перегляд', 'Немає завантажених даних викладки.', parent=self)
            return
        report = build_report_dataframe(self.data['pharmacy'])
        if report is None or report.empty:
            messagebox.showinfo('Перегляд', 'Немає рядків викладки для брендів зі шаблону.', parent=self)
            return
        win = tk.Toplevel(self)
        win.title(f'Викладка — {self.data["chain"]}, {period_label(self.data["period"])}')
        win.geometry(f'{px(980)}x{px(560)}')
        win.transient(self.winfo_toplevel())
        THEME.add(win, bg='bg')
        text_cols = ('Тип', 'Аптека', 'Бренд')
        columns = [(str(col), str(col), 320 if col == 'Аптека' else 110,
                    'w' if col in text_cols else 'e', col == 'Аптека') for col in report.columns]
        container, tree = make_tree(win, columns, height=20, selectmode='browse')
        container.pack(fill='both', expand=True, padx=12, pady=(12, 6))
        for row in report.itertuples(index=False):
            tree.insert('', 'end', values=[fmt_money(v) if isinstance(v, float) else v for v in row])
        total = safe_float(report['Сума'].sum()) if 'Сума' in report.columns else 0.0
        label(win, f'Рядків: {len(report)}   •   Сума: {fmt_money(total)} грн без ПДВ', style='secondary',
              bg='bg').pack(fill='x', padx=12, pady=(0, 10))
        win.bind('<Escape>', lambda e: win.destroy())

# ============================================================
# SETTINGS SCREEN
# ============================================================
class SettingsTab(ScrollableFrame):
    """Base for a settings tab: scrollable page with cards."""

    def __init__(self, notebook, app):
        super().__init__(notebook, bg='bg')
        self.app = app
        self.body.columnconfigure(0, weight=1)
        self._row = 0

    def add_card(self, title, hint=''):
        box = card(self.body)
        box.grid(row=self._row, column=0, sticky='ew', padx=(0, 12), pady=(12 if self._row == 0 else 0, 12))
        self._row += 1
        box.columnconfigure(0, weight=1)
        section_title(box, title, hint).grid(row=0, column=0, sticky='ew', padx=16, pady=(12, 8))
        inner = frame(box, bg='surface')
        inner.grid(row=1, column=0, sticky='ew', padx=16, pady=(0, 14))
        inner.columnconfigure(0, weight=1)
        return inner

    def on_show(self):
        """Called when the tab becomes visible."""


def file_picker_row(parent, row, title, var, on_change, filetypes):
    """Label + readonly path + 'Змінити…' + 'Відкрити' + status label. Returns status label."""
    label(parent, title, style='secondary').grid(row=row, column=0, sticky='w', pady=(4, 0))
    line = frame(parent, bg='surface')
    line.grid(row=row + 1, column=0, sticky='ew', pady=(2, 0))
    line.columnconfigure(0, weight=1)
    entry(line, var, readonly=True).grid(row=0, column=0, sticky='ew')

    def choose():
        filename = filedialog.askopenfilename(parent=parent, title=title, initialdir=initial_dir(var.get()),
                                              filetypes=filetypes)
        if filename:
            on_change(filename)

    def open_file():
        path = Path(var.get())
        if path.is_file():
            open_path(path)
        else:
            messagebox.showinfo('Файл', f'Файл не знайдено:\n{path}', parent=parent)

    ThemedButton(line, text='Змінити…', style='secondary', small=True, command=choose).grid(row=0, column=1,
                                                                                           padx=(8, 4))
    ThemedButton(line, text='Відкрити', style='secondary', small=True, command=open_file).grid(row=0, column=2)
    status = label(parent, '', style='muted', font=FONT_SMALL, wrap=True)
    status.grid(row=row + 2, column=0, sticky='ew', pady=(2, 6))
    return status


class PricesTab(SettingsTab):
    """Service prices (LA_Price) — file + manual overrides persisted in user_settings.json."""

    def __init__(self, notebook, app):
        super().__init__(notebook, app)
        self.file_var = tk.StringVar(value=get_settings_file_paths()['la_price_file'])

        inner = self.add_card('Файл прайсу (LA_Price)',
                              'Колонки: Brand / Бренд та Price / Ціна. Якщо файлу немає — ціни беруться з config.py.')
        self.file_status = file_picker_row(inner, 0, 'Файл', self.file_var, self._set_file,
                                           [('Excel', '*.xlsx *.xls')])
        ThemedButton(inner, text='🔄 Перечитати файл', style='outline', small=True,
                     command=self._reload).grid(row=3, column=0, sticky='w')

        inner = self.add_card('Ціни послуг викладки',
                              'Ціна за одну викладку бренду (грн без ПДВ). Ручні зміни зберігаються автоматично '
                              'і застосовуються поверх файлу. Подвійний клік — редагувати.')
        container, self.tree = make_tree(inner, [
            ('brand', 'Бренд', 280, 'w', True),
            ('price', 'Ціна, грн без ПДВ', 160, 'e', False),
            ('source', 'Джерело', 160, 'w', False),
        ], height=12)
        container.grid(row=0, column=0, sticky='ew')
        self.tree.bind('<Double-1>', lambda e: self._edit(clicked_row(self.tree, e)))
        self.tree.bind('<Delete>', lambda e: self._delete())
        buttons = button_row(inner)
        buttons.grid(row=1, column=0, sticky='w', pady=(10, 0))
        ThemedButton(buttons, text='➕ Додати', style='secondary', small=True,
                     command=lambda: self._edit(None, new=True)).pack(side='left', padx=(0, 6))
        ThemedButton(buttons, text='✏️ Змінити', style='secondary', small=True,
                     command=lambda: self._edit(clicked_row(self.tree, None))).pack(side='left', padx=(0, 6))
        ThemedButton(buttons, text='🗑 Видалити', style='danger', small=True,
                     command=self._delete).pack(side='left', padx=(0, 6))
        ThemedButton(buttons, text='↩ Скинути ручні зміни', style='outline', small=True,
                     command=self._reset_overrides).pack(side='left')
        self.refresh()

    def _set_file(self, filename):
        set_la_price_file(filename)
        self.file_var.set(filename)
        self.refresh()
        self.app.set_status(f'Файл прайсу: {Path(filename).name}', 'ok')

    def _reload(self):
        reload_la_price()
        self.refresh()
        self.app.set_status('Прайс перечитано з файлу', 'ok')

    def refresh(self):
        settings = load_user_settings()
        overrides = settings.get('la_price_overrides', {})
        path = Path(self.file_var.get())
        if path.is_file():
            set_status_label(self.file_status, f'✓ Файл знайдено ({fmt_date(datetime.fromtimestamp(path.stat().st_mtime))})',
                             'ok')
        else:
            set_status_label(self.file_status, 'Файл не знайдено — використовуються ціни з config.py', 'warn')
        self.tree.delete(*self.tree.get_children())
        for brand, price in sorted(get_all_la_prices().items(), key=lambda kv: kv[0].casefold()):
            source = 'вручну' if brand in overrides else ('файл' if path.is_file() else 'config.py')
            self.tree.insert('', 'end', iid=f'p::{brand}', values=(brand, fmt_money(price), source),
                             tags=('info',) if brand in overrides else ())

    @staticmethod
    def _brand_of(iid):
        return iid.split('::', 1)[1] if iid and '::' in iid else None

    def _edit(self, iid, new=False):
        brand = None if new else self._brand_of(iid)
        if not new and brand is None:
            messagebox.showinfo('Ціни', 'Оберіть рядок у таблиці.', parent=self)
            return
        prices = get_all_la_prices()

        def save(values):
            name = values['brand'].strip()
            if not name:
                return 'Вкажіть бренд.'
            if new and name in prices and not messagebox.askyesno(
                    'Ціни', f'Ціна для «{name}» вже є. Замінити?', parent=self):
                return 'Скасовано.'
            try:
                price = parse_number(values['price'])
            except ValueError:
                return 'Ціна має бути числом, наприклад 800 або 800,50.'
            if price < 0:
                return 'Ціна не може бути відʼємною.'
            if not set_la_price(name, price):
                return 'Не вдалося записати user_settings.json.'
            self.refresh()
            self.app.set_status(f'Ціну «{name}» збережено: {fmt_money(price)} грн', 'ok')
            return None

        FormDialog(self, 'Нова ціна послуги' if new else f'Ціна: {brand}', [
            {'key': 'brand', 'label': 'Бренд', 'value': '' if new else brand,
             'kind': 'combo' if new else 'readonly', 'values': template_brand_names(), 'editable_combo': True},
            {'key': 'price', 'label': 'Ціна, грн без ПДВ',
             'value': '' if new else f'{prices.get(brand, 0):.2f}'},
        ], save)

    def _delete(self):
        brands = [self._brand_of(iid) for iid in self.tree.selection()]
        brands = [b for b in brands if b]
        if not brands:
            messagebox.showinfo('Ціни', 'Оберіть рядки для видалення.', parent=self)
            return
        if not messagebox.askyesno('Підтвердження', 'Видалити ціни для:\n' + '\n'.join(brands) +
                                   '\n\nБез ціни викладка цього бренду рахується за ціною з config.py або 0.',
                                   parent=self):
            return
        for brand in brands:
            remove_la_price(brand)
        self.refresh()
        self.app.set_status(f'Видалено цін: {len(brands)}', 'ok')

    def _reset_overrides(self):
        if not messagebox.askyesno('Скинути', 'Скинути всі ручні зміни та видалення цін і перечитати файл?',
                                   parent=self):
            return
        save_user_settings({'la_price_overrides': {}, 'la_price_removed': []})
        self._reload()


class MhlTmaTab(SettingsTab):
    """MHL reward + penetration targets, TMA files and authorization amounts."""

    def __init__(self, notebook, app):
        super().__init__(notebook, app)
        paths = get_settings_file_paths()
        self.mult_var = tk.StringVar(value=f'{safe_float(_config.MHL_REWARD_MULTIPLIER) * 100:g}')
        self.text_var = tk.StringVar(value=_config.MHL_REWARD_TEXT_TEMPLATE)
        self.tma_file_var = tk.StringVar(value=paths['tma_action_percent_file'])
        self.mhl_file_var = tk.StringVar(value=paths['mhl_action_percent_file'])
        self._build_reward_card()
        self._build_targets_card()
        self._build_tma_files_card()
        self._build_auth_card()
        self.refresh()

    # ---- MHL reward ----
    def _build_reward_card(self):
        inner = self.add_card('MHL — винагорода',
                              'Винагорода = сума закупленого товару (де проникнення ≥ цілі) × відсоток. '
                              'У тексті доступні {contract_no} та {contract_date}.')
        line = frame(inner, bg='surface')
        line.grid(row=0, column=0, sticky='w')
        label(line, 'Відсоток винагороди:', style='secondary').pack(side='left')
        entry(line, self.mult_var, width=8).pack(side='left', padx=(8, 4))
        label(line, '%', style='secondary').pack(side='left')
        label(inner, 'Текст рядка «Винагорода…» у звіті:', style='secondary').grid(row=1, column=0, sticky='w',
                                                                                   pady=(10, 2))
        entry(inner, self.text_var).grid(row=2, column=0, sticky='ew')
        self.reward_preview = label(inner, '', style='muted', font=FONT_SMALL, wrap=True)
        self.reward_preview.grid(row=3, column=0, sticky='ew', pady=(6, 0))
        buttons = button_row(inner)
        buttons.grid(row=4, column=0, sticky='w', pady=(8, 0))
        ThemedButton(buttons, text='💾 Зберегти', style='success', small=True,
                     command=self._save_reward).pack(side='left', padx=(0, 6))
        ThemedButton(buttons, text='↩ Значення з config.py', style='outline', small=True,
                     command=self._reset_reward).pack(side='left')
        self.text_var.trace_add('write', lambda *_: self._update_reward_preview())
        self.mult_var.trace_add('write', lambda *_: self._update_reward_preview())
        self._update_reward_preview()

    def _parse_multiplier(self):
        """User enters percent (10 = 10%); stored as fraction 0.1."""
        return parse_reward_multiplier(parse_number(self.mult_var.get()) / 100)

    def _update_reward_preview(self):
        error = validate_reward_text_template(self.text_var.get())
        if error:
            set_status_label(self.reward_preview, error, 'error')
            return
        try:
            self._parse_multiplier()
        except ValueError:
            set_status_label(self.reward_preview, 'Відсоток має бути числом від 0 до 100.', 'error')
            return
        sample = self.text_var.get().format(contract_no='260326', contract_date='01 березня 2026 року')
        set_status_label(self.reward_preview, f'Приклад: {sample}', 'muted')

    def _save_reward(self):
        try:
            multiplier = self._parse_multiplier()
        except ValueError:
            messagebox.showerror('MHL', 'Відсоток винагороди має бути числом від 0 до 100.', parent=self)
            return
        try:
            saved = set_mhl_reward_settings(multiplier, self.text_var.get())
        except ValueError as exc:
            messagebox.showerror('MHL', str(exc), parent=self)
            return
        if saved:
            self.app.set_status(f'Налаштування MHL збережено ({multiplier * 100:g}%)', 'ok')
            self.app.generator.refresh_chain_info()  # summary shows reward with the new percent
        else:
            messagebox.showerror('MHL', 'Застосовано, але не вдалося записати user_settings.json.', parent=self)

    def _reset_reward(self):
        self.mult_var.set(f'{safe_float(CONFIG_DEFAULTS["mhl_reward_multiplier"]) * 100:g}')
        self.text_var.set(CONFIG_DEFAULTS['mhl_reward_text_template'])
        self._save_reward()

    # ---- penetration targets ----
    def _build_targets_card(self):
        inner = self.add_card('MHL — локальні цілі проникнення',
                              'Замінюють ціль з БД (KA_Penetration_plan) для конкретного SKU. '
                              'Вводьте 80 або 0.8 — це 80%. Подвійний клік — редагувати.')
        container, self.targets_tree = make_tree(inner, [
            ('sku', 'SKU (назва товару)', 420, 'w', True),
            ('target', 'Ціль', 120, 'e', False),
        ], height=8)
        container.grid(row=0, column=0, sticky='ew')
        self.targets_tree.bind('<Double-1>', lambda e: self._edit_target(clicked_row(self.targets_tree, e)))
        self.targets_tree.bind('<Delete>', lambda e: self._delete_targets())
        buttons = button_row(inner)
        buttons.grid(row=1, column=0, sticky='w', pady=(10, 0))
        ThemedButton(buttons, text='➕ Додати', style='secondary', small=True,
                     command=lambda: self._edit_target(None, new=True)).pack(side='left', padx=(0, 6))
        ThemedButton(buttons, text='✏️ Змінити', style='secondary', small=True,
                     command=lambda: self._edit_target(clicked_row(self.targets_tree, None))).pack(side='left',
                                                                                                    padx=(0, 6))
        ThemedButton(buttons, text='🗑 Видалити', style='danger', small=True,
                     command=self._delete_targets).pack(side='left', padx=(0, 6))
        ThemedButton(buttons, text='🔄 Перечитати', style='outline', small=True,
                     command=self._reload_targets).pack(side='left')

    def _edit_target(self, iid, new=False):
        sku = None if new else (iid.split('::', 1)[1] if iid and '::' in iid else None)
        if not new and sku is None:
            messagebox.showinfo('Цілі', 'Оберіть рядок у таблиці.', parent=self)
            return
        current = dict(zip(*[get_all_penetration_targets()[c].tolist() for c in ('SKU_UA', 'TARGET')])) \
            if not new else {}

        def save(values):
            name = values['sku'].strip()
            if not name:
                return 'Вкажіть назву SKU (як у БД, регістр не важливий).'
            try:
                target = parse_percent_target(values['target'])
            except ValueError:
                return 'Ціль: число від 0 до 100 (%) або від 0 до 1.'
            if not set_penetration_target(name, target):
                return 'Не вдалося записати penetration_targets.json.'
            self._refresh_targets()
            self.app.set_status(f'Ціль для «{name}»: {fmt_percent(target)}', 'ok')
            return None

        FormDialog(self, 'Нова ціль проникнення' if new else 'Ціль проникнення', [
            {'key': 'sku', 'label': 'SKU', 'value': '' if new else sku, 'kind': 'entry' if new else 'readonly'},
            {'key': 'target', 'label': 'Ціль, %', 'value': '' if new else f'{safe_float(current.get(sku)) * 100:g}'},
        ], save, hint='Назва SKU має збігатися з SKU_UA у даних MHL.')

    def _delete_targets(self):
        skus = [iid.split('::', 1)[1] for iid in self.targets_tree.selection() if '::' in iid]
        if not skus:
            messagebox.showinfo('Цілі', 'Оберіть рядки для видалення.', parent=self)
            return
        if messagebox.askyesno('Підтвердження', f'Видалити локальні цілі ({len(skus)})? '
                                                'Для цих SKU знову діятиме ціль з БД.', parent=self):
            for sku in skus:
                set_penetration_target(sku, None)
            self._refresh_targets()

    def _reload_targets(self):
        reload_penetration_targets()
        self._refresh_targets()
        self.app.set_status('Цілі проникнення перечитано', 'ok')

    def _refresh_targets(self):
        tree = self.targets_tree
        tree.delete(*tree.get_children())
        targets = get_all_penetration_targets()
        for sku, target in zip(targets['SKU_UA'].tolist(), targets['TARGET'].tolist()):
            tree.insert('', 'end', iid=f't::{sku}', values=(sku, fmt_percent(target)))

    # ---- TMA / MHL files ----
    def _build_tma_files_card(self):
        inner = self.add_card('ТМА — файл знижок акцій',
                              'Колонки: Назва мережі, Назва СКЮ, Початок промо, Кінець промо, знижка. '
                              'Знижка застосовується, лише якщо період акції перетинається з періодом звіту.')
        self.tma_file_status = file_picker_row(inner, 0, 'Файл знижок ТМА', self.tma_file_var,
                                               self._set_tma_file, [('Excel', '*.xlsx *.xls')])
        container, self.promo_tree = make_tree(inner, [
            ('chain', 'Мережа', 180, 'w', True),
            ('sku', 'SKU', 280, 'w', True),
            ('start', 'Початок', 95, 'center', False),
            ('end', 'Кінець', 95, 'center', False),
            ('discount', 'Знижка', 80, 'e', False),
        ], height=6, selectmode='browse')
        container.grid(row=3, column=0, sticky='ew', pady=(4, 0))
        ThemedButton(inner, text='🔄 Перечитати файл', style='outline', small=True,
                     command=self._reload_tma_file).grid(row=4, column=0, sticky='w', pady=(8, 0))

        inner = self.add_card('MHL — файл відсотків «для договору» (довідково)',
                              'Зберігається для довідки; у розрахунку звіту зараз не використовується.')
        self.mhl_file_status = file_picker_row(inner, 0, 'Файл MHL %', self.mhl_file_var, self._set_mhl_file,
                                               [('Excel', '*.xlsx *.xls')])

    def _set_tma_file(self, filename):
        set_tma_action_percent_file(filename)
        self.tma_file_var.set(filename)
        self._refresh_files()
        self.app.set_status(f'Файл знижок ТМА: {Path(filename).name}', 'ok')

    def _reload_tma_file(self):
        reload_tma_action_percents()
        self._refresh_files()
        self.app.set_status('Файл знижок ТМА перечитано', 'ok')

    def _set_mhl_file(self, filename):
        percents = set_mhl_action_percent_file(filename)
        self.mhl_file_var.set(filename)
        self._refresh_files()
        self.app.set_status(f'Файл MHL %: {Path(filename).name} ({len(percents)} SKU)', 'ok')

    def _refresh_files(self):
        tma_path = Path(self.tma_file_var.get())
        records = load_tma_action_percents() if tma_path.is_file() else []
        if not tma_path.is_file():
            set_status_label(self.tma_file_status, 'Файл не знайдено — знижки ТМА = 0%', 'warn')
        elif not records:
            set_status_label(self.tma_file_status, 'Файл прочитано, але записів немає (перевірте колонки та дати)',
                             'warn')
        else:
            set_status_label(self.tma_file_status, f'✓ Записів акцій: {len(records)}', 'ok')
        tree = self.promo_tree
        tree.delete(*tree.get_children())
        for rec in records[:500]:
            tree.insert('', 'end', values=(rec['chain'], rec['sku'], fmt_date(rec['promo_start']),
                                           fmt_date(rec['promo_end']), f'{safe_float(rec["discount_pct"]):g}%'))
        mhl_path = Path(self.mhl_file_var.get())
        set_status_label(self.mhl_file_status, '✓ Файл знайдено' if mhl_path.is_file() else 'Файл не знайдено',
                         'ok' if mhl_path.is_file() else 'muted')

    # ---- TMA authorization ----
    def _build_auth_card(self):
        inner = self.add_card('ТМА — вартість авторизації по мережах',
                              'Сума без ПДВ, що додається до звіту ТМА окремо для ЛІК і ДД. Подвійний клік — редагувати.')
        container, self.auth_tree = make_tree(inner, [
            ('chain', 'Мережа', 320, 'w', True),
            ('lik', 'ЛІК, грн', 140, 'e', False),
            ('dd', 'ДД, грн', 140, 'e', False),
        ], height=8)
        container.grid(row=0, column=0, sticky='ew')
        self.auth_tree.bind('<Double-1>', lambda e: self._edit_auth(clicked_row(self.auth_tree, e)))
        self.auth_tree.bind('<Delete>', lambda e: self._delete_auth())
        buttons = button_row(inner)
        buttons.grid(row=1, column=0, sticky='w', pady=(10, 0))
        ThemedButton(buttons, text='➕ Додати', style='secondary', small=True,
                     command=lambda: self._edit_auth(None, new=True)).pack(side='left', padx=(0, 6))
        ThemedButton(buttons, text='✏️ Змінити', style='secondary', small=True,
                     command=lambda: self._edit_auth(clicked_row(self.auth_tree, None))).pack(side='left',
                                                                                               padx=(0, 6))
        ThemedButton(buttons, text='🗑 Видалити', style='danger', small=True,
                     command=self._delete_auth).pack(side='left')

    def _edit_auth(self, iid, new=False):
        chain = None if new else (iid.split('::', 1)[1] if iid and '::' in iid else None)
        if not new and chain is None:
            messagebox.showinfo('Авторизація', 'Оберіть рядок у таблиці.', parent=self)
            return
        chains = list(self.app.generator.chain_combo.cget('values') or ())

        def save(values):
            name = values['chain'].strip()
            if not name:
                return 'Вкажіть мережу.'
            try:
                lik = parse_number(values['lik'] or 0)
                dd = parse_number(values['dd'] or 0)
            except ValueError:
                return 'Суми мають бути числами, наприклад 1500 або 1500,50.'
            if lik < 0 or dd < 0:
                return 'Суми не можуть бути відʼємними.'
            if new and find_tma_auth_key(name) is not None and not messagebox.askyesno(
                    'Авторизація', f'Для «{name}» вже є запис. Замінити суми?', parent=self):
                return 'Скасовано.'
            if not (set_tma_auth_amount(name, True, lik) and set_tma_auth_amount(name, False, dd)):
                return 'Не вдалося записати tma_auth.json.'
            self._refresh_auth()
            self.app.generator.refresh_chain_info()
            self.app.set_status(f'Авторизацію ТМА для «{name}» збережено', 'ok')
            return None

        FormDialog(self, 'Нова авторизація ТМА' if new else f'Авторизація: {chain}', [
            {'key': 'chain', 'label': 'Мережа', 'value': self.app.generator.chain() if new else chain,
             'kind': 'combo' if new else 'readonly', 'values': chains, 'editable_combo': True},
            {'key': 'lik', 'label': 'ЛІК, грн без ПДВ',
             'value': '' if new else f'{get_tma_auth_amount(chain, True):.2f}'},
            {'key': 'dd', 'label': 'ДД, грн без ПДВ',
             'value': '' if new else f'{get_tma_auth_amount(chain, False):.2f}'},
        ], save)

    def _delete_auth(self):
        chains = [iid.split('::', 1)[1] for iid in self.auth_tree.selection() if '::' in iid]
        if not chains:
            messagebox.showinfo('Авторизація', 'Оберіть рядки для видалення.', parent=self)
            return
        if not messagebox.askyesno('Підтвердження', 'Видалити авторизацію ТМА для:\n' + '\n'.join(chains),
                                   parent=self):
            return
        data = dict(load_tma_auth())
        for chain in chains:
            data.pop(chain, None)
        if not save_tma_auth(data):
            messagebox.showerror('Авторизація', 'Не вдалося записати tma_auth.json.', parent=self)
        self._refresh_auth()
        self.app.generator.refresh_chain_info()

    def _refresh_auth(self):
        tree = self.auth_tree
        tree.delete(*tree.get_children())
        for chain, amounts in sorted(load_tma_auth().items(), key=lambda kv: str(kv[0]).casefold()):
            amounts = amounts if isinstance(amounts, dict) else {}
            tree.insert('', 'end', iid=f'a::{chain}',
                        values=(chain, fmt_money(amounts.get('ЛІК', 0)), fmt_money(amounts.get('ДД', 0))))

    def refresh(self):
        self._refresh_targets()
        self._refresh_files()
        self._refresh_auth()

    def on_show(self):
        self._refresh_auth()

class QualificationTab(SettingsTab):
    """SKU → category (ЛІК/ДД) qualification: local JSON + DB table contract_skus + active SKUs from DB."""

    FILTERS = ['Усі', 'Потребують кваліфікації', 'Змінені локально (не в БД)', 'В БД', 'Конфлікт категорій']

    def __init__(self, notebook, app):
        super().__init__(notebook, app)
        self.rows = {}          # key (casefold sku) -> row dict
        self.loaded = False
        self.loading = False
        self.search_var = tk.StringVar()
        self.filter_var = tk.StringVar(value=self.FILTERS[0])

        inner = self.add_card('Кваліфікація продуктів (ЛІК / ДД)',
                              'Категорія SKU визначає, у який звіт (ЛІК чи ДД) потрапляє товар у MHL. '
                              'Зміни зберігаються локально одразу; «Зберегти в БД» записує їх у таблицю contract_skus.')
        toolbar = frame(inner, bg='surface')
        toolbar.grid(row=0, column=0, sticky='ew')
        toolbar.columnconfigure(1, weight=1)
        label(toolbar, 'Пошук:', style='secondary').grid(row=0, column=0, sticky='w')
        entry(toolbar, self.search_var).grid(row=0, column=1, sticky='ew', padx=(6, 10))
        combobox(toolbar, self.filter_var, self.FILTERS, width=28).grid(row=0, column=2)
        self.search_var.trace_add('write', lambda *_: self._render())
        self.filter_var.trace_add('write', lambda *_: self._render())

        container, self.tree = make_tree(inner, [
            ('sku', 'SKU / продукт', 330, 'w', True),
            ('brand', 'Бренд', 170, 'w', False),
            ('category', 'Категорія', 90, 'center', False),
            ('brand_cat', 'Категорія бренду', 120, 'center', False),
            ('source', 'Джерело', 190, 'w', False),
        ], height=16)
        container.grid(row=1, column=0, sticky='ew', pady=(10, 0))
        self.tree.bind('<Double-1>', lambda e: self._edit(clicked_row(self.tree, e)))
        self.tree.bind('<Delete>', lambda e: self._delete())
        self.tree.bind('<Control-a>', lambda e: (self.tree.selection_set(self.tree.get_children()), 'break')[1])

        self.summary = label(inner, 'Дані завантажаться при відкритті вкладки.', style='muted', font=FONT_SMALL,
                             wrap=True)
        self.summary.grid(row=2, column=0, sticky='ew', pady=(8, 0))

        buttons = button_row(inner)
        buttons.grid(row=3, column=0, sticky='w', pady=(8, 0))
        ThemedButton(buttons, text='ЛІК для обраних', style='primary', small=True,
                     command=lambda: self._bulk_assign('ЛІК')).pack(side='left', padx=(0, 6), pady=2)
        ThemedButton(buttons, text='ДД для обраних', style='primary', small=True,
                     command=lambda: self._bulk_assign('ДД')).pack(side='left', padx=(0, 6), pady=2)
        ThemedButton(buttons, text='✏️ Змінити', style='secondary', small=True,
                     command=lambda: self._edit(clicked_row(self.tree, None))).pack(side='left', padx=(0, 6), pady=2)
        ThemedButton(buttons, text='🗑 Видалити', style='danger', small=True,
                     command=self._delete).pack(side='left', pady=2)

        db_buttons = button_row(inner)
        db_buttons.grid(row=4, column=0, sticky='w', pady=(6, 0))
        self.reload_btn = ThemedButton(db_buttons, text='🔄 Оновити з БД', style='outline', small=True,
                                       command=self.reload)
        self.reload_btn.pack(side='left', padx=(0, 6), pady=2)
        self.save_db_btn = ThemedButton(db_buttons, text='💾 Зберегти зміни в БД', style='success', small=True,
                                        command=self._save_to_db)
        self.save_db_btn.pack(side='left', padx=(0, 6), pady=2)
        self.import_btn = ThemedButton(db_buttons, text='📥 Імпорт файлу в БД', style='secondary', small=True,
                                       command=self._import_file)
        self.import_btn.pack(side='left', padx=(0, 6), pady=2)
        self.sync_btn = ThemedButton(db_buttons, text='⤓ БД → локальний JSON', style='secondary', small=True,
                                     command=self._sync_db_to_local)
        self.sync_btn.pack(side='left', pady=2)
        self.db_buttons = (self.reload_btn, self.save_db_btn, self.import_btn, self.sync_btn)

    def on_show(self):
        if not self.loaded and not self.loading:
            self.reload()

    # ---- loading ----
    def _set_db_busy(self, busy, text=''):
        self.loading = busy
        for btn in self.db_buttons:
            btn.set_busy(busy, '⏳' if btn is not self.reload_btn else '⏳ Завантаження…')
        if busy and text:
            set_status_label(self.summary, text, 'info')

    def reload(self):
        if self.loading:
            return
        self._set_db_busy(True, 'Завантаження продуктів з БД…')

        def work():
            result = {'db': {}, 'active': {}, 'errors': []}
            try:
                active = get_all_active_skus()
                for sku, brand in zip(active['SKU_UA'].tolist(), active['BRAND'].tolist()):
                    name = clean_text(sku)
                    if name:
                        result['active'].setdefault(name.casefold(), {'sku': name, 'brand': clean_text(brand)})
            except Exception as exc:  # noqa: BLE001
                result['errors'].append(f'активні продукти: {exc}')
            try:
                contract = load_contract_skus()
                for sku, cat, brand in zip(contract['sku_ukr'].tolist(), contract['category'].tolist(),
                                           contract['brand'].tolist()):
                    name = clean_text(sku)
                    if name:
                        result['db'][name.casefold()] = {'sku': name, 'category': normalize_category(cat),
                                                         'brand': clean_text(brand)}
            except Exception as exc:  # noqa: BLE001
                result['errors'].append(f'contract_skus: {exc}')
            return result

        self.app.tasks.run(work, self._on_loaded, self._on_failed)

    def _on_loaded(self, result):
        self._set_db_busy(False)
        self.loaded = True
        self.db_rows = result['db']
        self.active_rows = result['active']
        self.load_errors = result['errors']
        self._rebuild_rows()

    def _on_failed(self, exc):
        self._set_db_busy(False)
        set_status_label(self.summary, f'Помилка: {exc}', 'error')

    def _rebuild_rows(self):
        """Merge DB table, active SKUs and local JSON. Local JSON overrides DB category (pending change)."""
        local = {}
        classifications = get_all_sku_classifications()
        for sku, brand, cat in zip(classifications['SKU'].tolist(), classifications['BRAND'].tolist(),
                                   classifications['CATEGORY'].tolist()):
            local[str(sku).casefold()] = {'brand': clean_text(brand), 'category': normalize_category(cat)}

        db_rows = getattr(self, 'db_rows', {})
        active_rows = getattr(self, 'active_rows', {})
        self.rows = {}
        for key in set(db_rows) | set(active_rows) | set(local):
            db, active, loc = db_rows.get(key), active_rows.get(key), local.get(key)
            name = (active or db or {}).get('sku') or key
            brand = (loc or {}).get('brand') or (db or {}).get('brand') or (active or {}).get('brand', '')
            category = (loc or {}).get('category') or (db or {}).get('category', '')
            if not category:
                status, tag = 'Потребує кваліфікації', 'warn'
            elif db and db.get('category') == category:
                status, tag = 'БД', 'ok'
            else:
                status, tag = 'Локально (не в БД)', 'info'
            brand_cat = get_brand_category(brand) or ''
            self.rows[key] = {
                'sku': name, 'brand': brand, 'category': category, 'brand_cat': brand_cat,
                'status': status, 'tag': tag, 'in_db': db is not None, 'active': active is not None,
                'conflict': bool(category and brand_cat and category != brand_cat),
            }
        self._render()

    def _render(self):
        tree = self.tree
        selected = set(tree.selection())
        tree.delete(*tree.get_children())
        search = self.search_var.get().strip().casefold()
        mode = self.filter_var.get()
        shown = 0
        for key, row in sorted(self.rows.items(), key=lambda kv: (kv[1]['brand'].casefold(), kv[1]['sku'].casefold())):
            if search and search not in row['sku'].casefold() and search not in row['brand'].casefold():
                continue
            if mode == self.FILTERS[1] and row['category']:
                continue
            if mode == self.FILTERS[2] and row['status'] != 'Локально (не в БД)':
                continue
            if mode == self.FILTERS[3] and not row['in_db']:
                continue
            if mode == self.FILTERS[4] and not row['conflict']:
                continue
            source = row['status'] + ('' if row['active'] else ' • неактивний')
            iid = f'q::{key}'
            tree.insert('', 'end', iid=iid, tags=('warn',) if row['conflict'] else (row['tag'],),
                        values=(row['sku'], row['brand'], row['category'] or '—',
                                row['brand_cat'] or '—', source))
            shown += 1
        keep = [iid for iid in selected if tree.exists(iid)]
        if keep:
            tree.selection_set(keep)
        self._update_summary(shown)

    def _update_summary(self, shown):
        rows = self.rows.values()
        need = sum(1 for r in rows if not r['category'])
        pending = sum(1 for r in rows if r['status'] == 'Локально (не в БД)')
        conflicts = sum(1 for r in rows if r['conflict'])
        text = (f'Показано {shown} з {len(self.rows)}   •   потребують кваліфікації: {need}   •   '
                f'не збережено в БД: {pending}   •   конфлікт з категорією бренду: {conflicts}')
        errors = getattr(self, 'load_errors', [])
        if errors:
            text += '\n⚠ БД недоступна або помилка: ' + '; '.join(errors)
        set_status_label(self.summary, text, 'warn' if errors or need else 'muted')

    # ---- editing (local JSON) ----
    def _selected_keys(self):
        return [iid.split('::', 1)[1] for iid in self.tree.selection() if iid.startswith('q::')]

    def _edit(self, iid):
        key = iid.split('::', 1)[1] if iid and '::' in iid else None
        if key not in self.rows:
            messagebox.showinfo('Кваліфікація', 'Оберіть рядок у таблиці.', parent=self)
            return
        row = self.rows[key]

        def save(values):
            category = normalize_category(values['category'])
            if not category:
                return 'Оберіть категорію ЛІК або ДД.'
            set_sku_classification(row['sku'], category, values['brand'])
            self._rebuild_rows()
            self.app.set_status(f'«{row["sku"]}» → {category} (локально)', 'ok')
            return None

        FormDialog(self, 'Кваліфікація SKU', [
            {'key': 'sku', 'label': 'SKU', 'value': row['sku'], 'kind': 'readonly'},
            {'key': 'brand', 'label': 'Бренд', 'value': row['brand'], 'kind': 'combo',
             'values': template_brand_names(), 'editable_combo': True},
            {'key': 'category', 'label': 'Категорія', 'value': row['category'] or row['brand_cat'],
             'kind': 'combo', 'values': ['ЛІК', 'ДД']},
        ], save, hint=f'Категорія бренду за config.py: {row["brand_cat"] or "невідома"}.')

    def _bulk_assign(self, category):
        keys = self._selected_keys()
        if not keys:
            messagebox.showinfo('Кваліфікація', 'Оберіть рядки (Ctrl/Shift + клік, Ctrl+A — усі видимі).',
                                parent=self)
            return
        for key in keys:
            row = self.rows[key]
            set_sku_classification(row['sku'], category, row['brand'])
        self._rebuild_rows()
        self.app.set_status(f'{category} призначено для {len(keys)} продукт(ів) (локально)', 'ok')

    def _delete(self):
        keys = self._selected_keys()
        if not keys:
            messagebox.showinfo('Кваліфікація', 'Оберіть рядки для видалення.', parent=self)
            return
        in_db = [k for k in keys if self.rows[k]['in_db']]
        message = f'Видалити локальну кваліфікацію для {len(keys)} продукт(ів)?'
        if in_db:
            answer = messagebox.askyesnocancel(
                'Підтвердження', message + f'\n\n{len(in_db)} з них є в таблиці БД contract_skus.\n'
                                           'Так — видалити і з БД, Ні — лише локально.', parent=self)
            if answer is None:
                return
        elif messagebox.askyesno('Підтвердження', message, parent=self):
            answer = False
        else:
            return
        for key in keys:
            remove_sku_classification(self.rows[key]['sku'])
        if not (answer and in_db):
            self._rebuild_rows()
            return
        names = [self.rows[k]['sku'] for k in in_db]
        self._set_db_busy(True, 'Видалення з БД…')

        def done(count):
            self._set_db_busy(False)
            self.app.set_status(f'Видалено з БД: {count}', 'ok')
            self.reload()

        self.app.tasks.run(lambda: sum(1 for name in names if delete_contract_sku(name)), done, self._on_failed)

    # ---- DB operations ----
    def _save_to_db(self):
        pending = [r for r in self.rows.values() if r['category'] and r['status'] == 'Локально (не в БД)']
        if not pending:
            messagebox.showinfo('БД', 'Немає змін для збереження в БД.', parent=self)
            return
        if messagebox.askyesno('БД', f'Записати в таблицю contract_skus {len(pending)} продукт(ів)?', parent=self):
            items = [{'sku_ukr': r['sku'], 'category': r['category'], 'brand': r['brand']} for r in pending]
            self._run_db_save(items, 'Збереження в БД…')

    def _import_file(self):
        filename = filedialog.askopenfilename(parent=self, title='Файл «для договорів» (sku_ukr, category, brand)',
                                              filetypes=[('Таблиці', '*.xlsx *.xls *.csv')])
        if not filename:
            return
        try:
            items, skipped = read_contract_file(filename)
        except Exception as exc:  # noqa: BLE001 - shown to the user
            messagebox.showerror('Імпорт', str(exc), parent=self)
            return
        if not items:
            messagebox.showinfo('Імпорт', f'Немає валідних рядків (пропущено: {skipped}).', parent=self)
            return
        extra = f'\nПропущено рядків без SKU/категорії: {skipped}' if skipped else ''
        if messagebox.askyesno('Імпорт', f'Записати в БД {len(items)} продукт(ів)?{extra}', parent=self):
            self._run_db_save(items, 'Імпорт у БД…')

    def _run_db_save(self, items, text):
        self._set_db_busy(True, text)

        def work():
            if not create_contract_skus_table():
                raise RuntimeError('Не вдалося підключитися до БД або створити таблицю contract_skus.')
            saved, error = save_contract_skus(items)
            if error:
                raise RuntimeError(error)
            return saved

        def done(saved):
            self._set_db_busy(False)
            self.app.set_status(f'Збережено в БД: {saved} продукт(ів)', 'ok')
            messagebox.showinfo('БД', f'Збережено в БД: {saved} продукт(ів).', parent=self)
            self.reload()

        def failed(exc):
            self._on_failed(exc)
            messagebox.showerror('БД', str(exc), parent=self)

        self.app.tasks.run(work, done, failed)

    def _sync_db_to_local(self):
        db_rows = getattr(self, 'db_rows', {})
        if not db_rows:
            messagebox.showinfo('БД', 'Таблиця contract_skus порожня або ще не завантажена.', parent=self)
            return
        if not messagebox.askyesno('БД → JSON', 'Перезаписати локальну кваліфікацію даними з БД '
                                                f'({len(db_rows)} продуктів)?', parent=self):
            return
        count = 0
        for row in db_rows.values():
            if row['category']:
                set_sku_classification(row['sku'], row['category'], row['brand'])
                count += 1
        self._rebuild_rows()
        self.app.set_status(f'Локальний JSON оновлено з БД: {count}', 'ok')


class SettingsScreen(tk.Frame):
    """Settings: tabs with scrollable pages."""

    def __init__(self, master, app):
        super().__init__(master, bd=0, highlightthickness=0)
        THEME.add(self, bg='bg')
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        head = frame(self)
        head.grid(row=0, column=0, sticky='ew', padx=PAD_X, pady=(PAD_Y, 8))
        label(head, 'Налаштування', font=FONT_TITLE, bg='bg').pack(fill='x')
        label(head, 'Усі зміни зберігаються між запусками програми.', style='muted', font=FONT_SMALL,
              bg='bg').pack(fill='x', pady=(2, 0))

        self.notebook = ttk.Notebook(self, style='Settings.TNotebook')
        self.notebook.grid(row=1, column=0, sticky='nsew', padx=(PAD_X, 8), pady=(0, PAD_Y))
        self.tabs = [
            (PricesTab(self.notebook, app), '  Ціни послуг  '),
            (MhlTmaTab(self.notebook, app), '  MHL і ТМА  '),
            (QualificationTab(self.notebook, app), '  Кваліфікація  '),
        ]
        for tab, title in self.tabs:
            self.notebook.add(tab, text=title)
        self.notebook.bind('<<NotebookTabChanged>>', self._on_tab_changed)

    def current_tab(self):
        try:
            return self.notebook.nametowidget(self.notebook.select())
        except (tk.TclError, KeyError):
            return None

    def _on_tab_changed(self, _event=None):
        tab = self.current_tab()
        if tab is not None and self.winfo_ismapped():
            tab.on_show()

    def on_show(self):
        self._on_tab_changed()

# ============================================================
# MAIN APPLICATION
# ============================================================
class ReportApp:
    """Main window: sidebar + screens + status bar."""

    def __init__(self, root):
        global CURRENT_THEME, UI_SCALE
        self.root = root
        UI_SCALE = max(1.0, root.winfo_fpixels('1i') / 96.0)  # 1.25 / 1.5 on Windows display scaling
        root.title('BAYER Reports — Генератор звітів та актів')
        root.minsize(px(820), px(520))
        self._restore_geometry()
        if load_user_settings().get('theme') == 'dark':
            CURRENT_THEME = Theme.DARK
        setup_styles(root)
        THEME.add(root, bg='bg')
        self.tasks = TaskRunner(root)

        root.columnconfigure(1, weight=1)
        root.rowconfigure(0, weight=1)
        self.sidebar = Sidebar(root, self.navigate, self.toggle_theme)
        self.sidebar.grid(row=0, column=0, rowspan=2, sticky='ns')
        self.sidebar.set_theme_label(CURRENT_THEME is Theme.DARK)

        content = frame(root)
        content.grid(row=0, column=1, sticky='nsew')
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        self.generator = GeneratorScreen(content, self)
        self.settings = SettingsScreen(content, self)
        self.screens = {'generator': self.generator, 'settings': self.settings}
        for screen in self.screens.values():
            screen.grid(row=0, column=0, sticky='nsew')

        status_bar = frame(root, bg='surface')
        status_bar.grid(row=1, column=1, sticky='ew')
        THEME.add(tk.Frame(status_bar, height=1), bg='border').pack(fill='x', side='top')
        self.status_label = label(status_bar, 'Готово до роботи', style='secondary', font=FONT_SMALL,
                                  padx=PAD_X, pady=6)
        self.status_label.pack(fill='x')

        root.bind_all('<MouseWheel>', route_mousewheel, add='+')
        root.bind_all('<Button-4>', route_mousewheel, add='+')
        root.bind_all('<Button-5>', route_mousewheel, add='+')
        root.bind('<Control-l>', lambda e: self.generator.load_data())
        root.bind('<Control-g>', lambda e: self.generator.generate())
        root.bind('<F5>', lambda e: self.generator.load_data())
        root.protocol('WM_DELETE_WINDOW', self.on_close)

        self.navigate('generator')
        self.generator.auto_detect_requisites()

    # ---- window ----
    def _restore_geometry(self):
        geometry = load_user_settings().get('window_geometry', '')
        match = re.fullmatch(r'(\d+)x(\d+)([+-]-?\d+)([+-]-?\d+)', str(geometry))
        screen_w, screen_h = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        width, height = min(px(1180), screen_w - 40), min(px(800), screen_h - 80)
        if match:
            width, height = int(match.group(1)), int(match.group(2))
            x, y = int(match.group(3)), int(match.group(4))
            if 0 <= x < screen_w - 100 and 0 <= y < screen_h - 100:  # still on screen
                self.root.geometry(f'{min(width, screen_w)}x{min(height, screen_h)}+{x}+{y}')
                return
        self.root.geometry(f'{width}x{height}')

    def on_close(self):
        if self.generator.busy and not messagebox.askyesno(
                'Вихід', 'Триває завантаження або генерація. Все одно закрити програму?', parent=self.root):
            return
        if self.root.state() == 'normal':
            save_user_settings({'window_geometry': self.root.geometry()})
        self.root.destroy()

    # ---- navigation / theme / status ----
    def navigate(self, key):
        self.screens[key].tkraise()
        self.sidebar.set_active(key)
        self.current_screen = key
        if key == 'settings':
            self.root.after_idle(self.settings.on_show)

    def toggle_theme(self):
        global CURRENT_THEME
        CURRENT_THEME = Theme.DARK if CURRENT_THEME is Theme.LIGHT else Theme.LIGHT
        setup_styles(self.root)
        THEME.apply_all()
        self.sidebar.set_theme_label(CURRENT_THEME is Theme.DARK)
        save_user_settings({'theme': 'dark' if CURRENT_THEME is Theme.DARK else 'light'})

    def set_status(self, text, kind='info'):
        stamp = datetime.now().strftime('%H:%M:%S')
        set_status_label(self.status_label, f'{stamp}  {text}' if text else '', kind)


# ============================================================
# ENTRY POINT
# ============================================================
def enable_dpi_awareness():
    """Sharp fonts on Windows with display scaling (125%/150%)."""
    if sys.platform != 'win32':
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError):
        pass


def main():
    enable_dpi_awareness()
    root = tk.Tk()
    ReportApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
