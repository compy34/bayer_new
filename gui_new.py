#!/usr/bin/env python3
"""
Мінімалістичний GUI для генерації маркетингових звітів та актів.
PyCharm-style sidebar navigation, light/dark themes, clean UX.
"""

import threading
import tkinter as tk
import warnings
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import pandas as pd

# Suppress pandas SQLAlchemy warnings (we use pyodbc directly)
warnings.filterwarnings('ignore', message='pandas only supports SQLAlchemy connectable')
from config import (
    SERVICE_PRICES,
    DEFAULT_CONTRACT_NO,
    DEFAULT_CONTRACT_DATE,
    DEFAULT_TMA_CONTRACT_DATE,
    DEFAULT_EXECUTOR_NAME,
    DB_BRAND_TO_TEMPLATE,
    LIK_BRANDS_TEMPLATE,
    DD_BRANDS_TEMPLATE,
    MHL_REWARD_MULTIPLIER,
    MHL_REWARD_TEXT_TEMPLATE,
    TMA_ACTION_PERCENT_FILE,
    MHL_ACTION_PERCENT_FILE,
    LA_PRICE_FILE,
)
from convertor import (
    build_report_dataframe,
    generate_excel_report,
    mhl_brand_counts,
    mhl_unknown_samples,
    get_mhl_lik_sku,
    get_mhl_dd_sku,
    get_mhl_lik_brands,
    get_mhl_dd_brands,
    get_tma_auth_amount,
    set_tma_auth_amount,
    get_all_penetration_targets,
    set_penetration_target,
    load_mhl_action_percents,
    set_mhl_action_percent_file,
    set_tma_action_percent_file,
    load_la_price,
    set_la_price_file,
    get_all_la_prices,
    set_la_price,
    remove_la_price,
    get_mhl_unique_brands,
    get_all_sku_classifications,
    set_sku_classification,
    remove_sku_classification,
    get_sku_category_local,
    get_combined_lik_skus,
    get_combined_dd_skus,
    load_tma_auth,
    save_tma_auth,
)
from Data.Controller import (
    get_mhl_data,
    get_pharmacy_data,
    load_requisites_file,
    get_tma_offtake_data,
    get_all_active_skus,
    DataLoadError,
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
        'bg': '#f8f9fa',
        'surface': '#ffffff',
        'surface_hover': '#f1f3f5',
        'primary': '#2563eb',
        'primary_hover': '#1d4ed8',
        'primary_light': '#dbeafe',
        'success': '#16a34a',
        'success_hover': '#15803d',
        'success_light': '#dcfce7',
        'warning': '#f59e0b',
        'danger': '#dc2626',
        'text_main': '#111827',
        'text_secondary': '#4b5563',
        'text_muted': '#9ca3af',
        'border': '#e5e7eb',
        'border_focus': '#2563eb',
        'sidebar_bg': '#ffffff',
        'sidebar_item_hover': '#f3f4f6',
        'sidebar_item_active': '#eff6ff',
        'sidebar_border': '#e5e7eb',
    }
    DARK = {
        'bg': '#18181b',
        'surface': '#1f1f23',
        'surface_hover': '#27272a',
        'primary': '#3b82f6',
        'primary_hover': '#60a5fa',
        'primary_light': '#1e3a5f',
        'success': '#22c55e',
        'success_hover': '#4ade80',
        'success_light': '#14532d',
        'warning': '#fbbf24',
        'danger': '#ef4444',
        'text_main': '#fafafa',
        'text_secondary': '#d4d4d8',
        'text_muted': '#71717a',
        'border': '#3f3f46',
        'border_focus': '#3b82f6',
        'sidebar_bg': '#1f1f23',
        'sidebar_item_hover': '#27272a',
        'sidebar_item_active': '#1e3a5f',
        'sidebar_border': '#3f3f46',
    }

# Current theme (will be switched at runtime)
CURRENT_THEME = Theme.LIGHT

def t(key):
    """Get current theme color."""
    return CURRENT_THEME[key]

# Fonts
FONT_TITLE = ('Segoe UI', 16, 'bold')
FONT_SUBTITLE = ('Segoe UI', 11, 'bold')
FONT_BODY = ('Segoe UI', 10)
FONT_SMALL = ('Segoe UI', 9)
FONT_MONO = ('Consolas', 9)
FONT_BUTTON = ('Segoe UI', 10, 'bold')
FONT_BUTTON_SMALL = ('Segoe UI', 9)

PAD_X = 20
PAD_Y = 16
SIDEBAR_WIDTH = 220
SIDEBAR_COLLAPSED_WIDTH = 56

# ============================================================
# THEME-AWARE WIDGET HELPERS
# ============================================================
class ThemedFrame(tk.Frame):
    def __init__(self, master, surface=False, **kwargs):
        bg = t('surface') if surface else t('bg')
        super().__init__(master, bg=bg, **kwargs)
        self._surface = surface

    def apply_theme(self):
        bg = t('surface') if self._surface else t('bg')
        self.config(bg=bg)
        for child in self.winfo_children():
            if hasattr(child, 'apply_theme'):
                child.apply_theme()


class ThemedLabel(tk.Label):
    def __init__(self, master, style='main', **kwargs):
        colors = {'main': 'text_main', 'secondary': 'text_secondary', 'muted': 'text_muted',
                  'success': 'success', 'warning': 'warning', 'danger': 'danger'}
        is_surface = kwargs.pop('surface', False)
        fg = t(colors.get(style, 'text_main'))
        bg = t('surface') if is_surface else t('bg')
        super().__init__(master, fg=fg, bg=bg, **kwargs)
        self._style = style
        self._surface = is_surface

    def apply_theme(self):
        colors = {'main': 'text_main', 'secondary': 'text_secondary', 'muted': 'text_muted',
                  'success': 'success', 'warning': 'warning', 'danger': 'danger'}
        fg = t(colors.get(self._style, 'text_main'))
        bg = t('surface') if self._surface else t('bg')
        self.config(fg=fg, bg=bg)


class ThemedButton(tk.Button):
    """Clean button with theme support and hover effects."""
    STYLES = {
        'primary': ('primary', 'primary_hover', 'text_main'),
        'secondary': ('surface', 'surface_hover', 'text_main'),
        'success': ('success', 'success_hover', 'text_main'),
        'danger': ('danger', 'danger', 'text_main'),
        'outline': ('surface', 'surface_hover', 'primary'),
        'ghost': ('bg', 'surface_hover', 'text_secondary'),
    }

    def __init__(self, master, style='primary', **kwargs):
        self.style_type = style
        bg_key, hover_key, fg_key = self.STYLES.get(style, self.STYLES['primary'])
        bg, hover_bg, fg = t(bg_key), t(hover_key), t(fg_key)

        super().__init__(
            master,
            bg=bg,
            fg=fg,
            activebackground=hover_bg,
            activeforeground=fg,
            font=FONT_BUTTON if 'height' not in kwargs else FONT_BUTTON_SMALL,
            relief='flat',
            bd=0,
            padx=16,
            pady=8,
            cursor='hand2',
            **kwargs
        )
        self.default_bg = bg
        self.hover_bg = hover_bg
        self.default_fg = fg
        self.bind('<Enter>', lambda e: self.config(bg=self.hover_bg))
        self.bind('<Leave>', lambda e: self.config(bg=self.default_bg))

    def apply_theme(self):
        bg_key, hover_key, fg_key = self.STYLES.get(self.style_type, self.STYLES['primary'])
        bg, hover_bg, fg = t(bg_key), t(hover_key), t(fg_key)
        self.default_bg = bg
        self.hover_bg = hover_bg
        self.default_fg = fg
        self.config(bg=bg, fg=fg, activebackground=hover_bg, activeforeground=fg)

    def set_loading(self, loading: bool, text_loading='⏳ Завантаження...'):
        if loading:
            self._original_text = self.cget('text')
            self.config(state='disabled', text=text_loading)
        else:
            self.config(state='normal', text=getattr(self, '_original_text', self.cget('text')))


class ThemedEntry(tk.Entry):
    def __init__(self, master, readonly=False, **kwargs):
        super().__init__(
            master,
            font=FONT_BODY,
            relief='solid',
            bd=1,
            highlightthickness=1,
            highlightcolor=t('border_focus'),
            highlightbackground=t('border'),
            readonlybackground=t('surface'),
            **kwargs
        )
        self._readonly = readonly
        if readonly:
            self.config(state='readonly')

    def apply_theme(self):
        self.config(
            highlightcolor=t('border_focus'),
            highlightbackground=t('border'),
            readonlybackground=t('surface'),
            bg=t('surface'),
            fg=t('text_main'),
        )


class ThemedCheckbutton(tk.Checkbutton):
    """Theme-aware checkbutton for indicating file selection status."""
    def __init__(self, master, **kwargs):
        super().__init__(
            master,
            bg=t('surface'),
            fg=t('text_main'),
            activebackground=t('surface'),
            activeforeground=t('primary'),
            selectcolor=t('primary'),
            font=FONT_BODY,
            relief='flat',
            bd=0,
            **kwargs
        )

    def apply_theme(self):
        self.config(
            bg=t('surface'),
            fg=t('text_main'),
            activebackground=t('surface'),
            activeforeground=t('primary'),
            selectcolor=t('primary'),
        )


class ThemedCombobox(ttk.Combobox):
    def __init__(self, master, **kwargs):
        style = ttk.Style()
        style.theme_use('default')
        style.configure('Themed.TCombobox',
            fieldbackground=t('surface'),
            background=t('surface'),
            foreground=t('text_main'),
            bordercolor=t('border'),
            lightcolor=t('border'),
            darkcolor=t('border'),
            arrowcolor=t('text_main'),
            selectbackground=t('primary_light'),
            selectforeground=t('text_main'),
        )
        style.map('Themed.TCombobox',
            fieldbackground=[('readonly', t('surface'))],
            selectbackground=[('readonly', t('primary_light'))],
            selectforeground=[('readonly', t('text_main'))],
        )
        super().__init__(master, style='Themed.TCombobox', **kwargs)

    def apply_theme(self):
        style = ttk.Style()
        style.configure('Themed.TCombobox',
            fieldbackground=t('surface'),
            background=t('surface'),
            foreground=t('text_main'),
            bordercolor=t('border'),
            arrowcolor=t('text_main'),
            selectbackground=t('primary_light'),
            selectforeground=t('text_main'),
        )
        style.map('Themed.TCombobox',
            fieldbackground=[('readonly', t('surface'))],
            selectbackground=[('readonly', t('primary_light'))],
            selectforeground=[('readonly', t('text_main'))],
        )


class ThemedTreeview(ttk.Treeview):
    def __init__(self, master, **kwargs):
        style = ttk.Style()
        style.theme_use('default')
        style.configure('Themed.Treeview',
            background=t('surface'),
            foreground=t('text_main'),
            fieldbackground=t('surface'),
            bordercolor=t('border'),
            rowheight=28,
            font=FONT_BODY,
        )
        style.configure('Themed.Treeview.Heading',
            background=t('surface'),
            foreground=t('text_main'),
            font=FONT_SUBTITLE,
            borderwidth=1,
            relief='flat',
        )
        style.map('Themed.Treeview',
            background=[('selected', t('primary_light'))],
            foreground=[('selected', t('text_main'))],
        )
        super().__init__(master, style='Themed.Treeview', **kwargs)

    def apply_theme(self):
        style = ttk.Style()
        style.configure('Themed.Treeview',
            background=t('surface'),
            foreground=t('text_main'),
            fieldbackground=t('surface'),
            bordercolor=t('border'),
        )
        style.configure('Themed.Treeview.Heading',
            background=t('surface'),
            foreground=t('text_main'),
        )
        style.map('Themed.Treeview',
            background=[('selected', t('primary_light'))],
            foreground=[('selected', t('text_main'))],
        )


class ThemedScrollbar(ttk.Scrollbar):
    def __init__(self, master, **kwargs):
        style = ttk.Style()
        style.theme_use('default')
        style.configure('Themed.Vertical.TScrollbar',
            background=t('surface'),
            troughcolor=t('bg'),
            bordercolor=t('border'),
            arrowcolor=t('text_muted'),
            darkcolor=t('border'),
            lightcolor=t('border'),
        )
        style.map('Themed.Vertical.TScrollbar',
            background=[('active', t('surface_hover')), ('pressed', t('primary_light'))],
        )
        super().__init__(master, style='Themed.Vertical.TScrollbar', **kwargs)


# ============================================================
# SIDEBAR NAVIGATION (PyCharm-style)
# ============================================================
class Sidebar(tk.Frame):
    """Left sidebar with navigation items (icons + labels)."""

    def __init__(self, master, on_navigate, **kwargs):
        super().__init__(master, bg=t('sidebar_bg'), width=SIDEBAR_WIDTH, **kwargs)
        self.on_navigate = on_navigate
        self.collapsed = False
        self.nav_items = [
            ('📊', 'Генератор звітів', 'generator'),
            ('⚙️', 'Налаштування', 'settings'),
        ]
        self.buttons = []
        self._build_ui()

    def _build_ui(self):
        self.pack_propagate(False)
        self.config(width=SIDEBAR_WIDTH)

        # Top: App title
        header = tk.Frame(self, bg=t('sidebar_bg'))
        header.pack(fill='x', padx=12, pady=(16, 24))

        self.title_label = tk.Label(
            header, text='  BAYER Reports',
            font=FONT_TITLE, bg=t('sidebar_bg'), fg=t('text_main'), anchor='w'
        )
        self.title_label.pack(fill='x')

        # Separator
        sep = tk.Frame(self, height=1, bg=t('sidebar_border'))
        sep.pack(fill='x', padx=12, pady=(0, 8))

        # Navigation items
        self.nav_frame = tk.Frame(self, bg=t('sidebar_bg'))
        self.nav_frame.pack(fill='x', padx=8)

        for idx, (icon, label, key) in enumerate(self.nav_items):
            btn = self._create_nav_button(idx, icon, label, key)
            btn.pack(fill='x', pady=2)
            self.buttons.append((btn, key))

        # Bottom: Theme toggle
        bottom = tk.Frame(self, bg=t('sidebar_bg'))
        bottom.pack(side='bottom', fill='x', padx=12, pady=16)

        self.theme_btn = ThemedButton(
            bottom, text='🌙 Темна тема', style='ghost',
            command=self._toggle_theme
        )
        self.theme_btn.pack(fill='x')

    def _create_nav_button(self, idx, icon, label, key):
        btn_frame = tk.Frame(self.nav_frame, bg=t('sidebar_bg'), cursor='hand2')
        btn_frame.key = key

        icon_lbl = tk.Label(btn_frame, text=icon, font=('Segoe UI', 16),
                           bg=t('sidebar_bg'), fg=t('text_main'))
        icon_lbl.pack(side='left', padx=(12, 8), pady=10)

        text_lbl = tk.Label(btn_frame, text=label, font=FONT_BODY,
                           bg=t('sidebar_bg'), fg=t('text_main'), anchor='w')
        text_lbl.pack(side='left', fill='x', expand=True, padx=(0, 12), pady=10)

        btn_frame.icon_lbl = icon_lbl
        btn_frame.text_lbl = text_lbl

        for widget in (btn_frame, icon_lbl, text_lbl):
            widget.bind('<Button-1>', lambda e, k=key: self.on_navigate(k))
            widget.bind('<Enter>', lambda e, b=btn_frame: self._on_hover(b, True))
            widget.bind('<Leave>', lambda e, b=btn_frame: self._on_hover(b, False))

        return btn_frame

    def _on_hover(self, btn_frame, entering):
        if self._get_active_key() == btn_frame.key:
            return
        bg = t('sidebar_item_hover') if entering else t('sidebar_bg')
        fg = t('text_main')
        btn_frame.config(bg=bg)
        btn_frame.icon_lbl.config(bg=bg, fg=fg)
        btn_frame.text_lbl.config(bg=bg, fg=fg)

    def _get_active_key(self):
        for btn, key in self.buttons:
            if getattr(btn, '_active', False):
                return key
        return None

    def set_active(self, key):
        for btn, k in self.buttons:
            is_active = (k == key)
            btn._active = is_active
            bg = t('sidebar_item_active') if is_active else t('sidebar_bg')
            fg = t('primary') if is_active else t('text_main')
            btn.config(bg=bg)
            btn.icon_lbl.config(bg=bg, fg=fg)
            btn.text_lbl.config(bg=bg, fg=fg)

    def _toggle_theme(self):
        self.on_navigate('__toggle_theme__')

    def apply_theme(self):
        self.config(bg=t('sidebar_bg'))
        self.title_label.config(bg=t('sidebar_bg'), fg=t('text_main'))
        for child in self.winfo_children():
            if isinstance(child, tk.Frame):
                child.config(bg=t('sidebar_bg'))
                for w in child.winfo_children():
                    if isinstance(w, tk.Label):
                        w.config(bg=t('sidebar_bg'), fg=t('text_main'))
                    elif isinstance(w, tk.Frame):
                        w.config(bg=t('sidebar_bg'))
        self.theme_btn.apply_theme()


# ============================================================
# MAIN CONTENT AREA — SCREENS
# ============================================================
class GeneratorScreen(ThemedFrame):
    """Main report generator screen — minimalistic workspace."""

    def __init__(self, master, app, **kwargs):
        self.app = app
        super().__init__(master, surface=False, **kwargs)
        self.columnconfigure(0, weight=1)
        self._build_ui()

    def _build_ui(self):
        # Title
        title_bar = ThemedFrame(self, surface=False)
        title_bar.grid(row=0, column=0, sticky='ew', padx=PAD_X, pady=(PAD_Y, 8))
        ThemedLabel(title_bar, text='Генератор звітів', style='main', font=FONT_TITLE).pack(side='left')

        # Main content area - single compact card
        card = ThemedFrame(self, surface=True)
        card.grid(row=1, column=0, sticky='ew', padx=PAD_X, pady=(0, PAD_Y))
        # Column layout:
        # 0: Category label (ЛИК:/ДД:)
        # 1: File entry (expandable)
        # 2: Select button
        # 3: Check indicator
        # 4: Pharmacy section
        # 5: Period section
        card.columnconfigure(1, weight=1)
        card.columnconfigure(4, weight=1)
        card.columnconfigure(5, weight=1)

        # Row 0: Section headers
        ThemedLabel(card, text='Реквізити', style='secondary', font=FONT_SMALL).grid(row=0, column=0, columnspan=4, sticky='w', padx=16, pady=(12, 2))
        ThemedLabel(card, text='Мережа', style='secondary', font=FONT_SMALL).grid(row=0, column=4, sticky='w', padx=16, pady=(12, 2))
        ThemedLabel(card, text='Період', style='secondary', font=FONT_SMALL).grid(row=0, column=5, sticky='w', padx=16, pady=(12, 2))

        # Row 1: ЛИК requisites
        ThemedLabel(card, text='ЛІК:', style='main', font=FONT_BODY).grid(row=1, column=0, sticky='w', padx=16, pady=2)
        self.req_lik_entry = ThemedEntry(card, readonly=True, textvariable=self.app.requisites_lik_var)
        self.req_lik_entry.grid(row=1, column=1, sticky='ew', padx=(4, 8), pady=2)
        self.req_lik_btn = ThemedButton(card, text='Вибрати', style='secondary',
                                         command=lambda: self.app.select_requisites_file('lik'))
        self.req_lik_btn.grid(row=1, column=2, sticky='w', padx=(0, 8), pady=2)
        self.req_lik_check_var = tk.BooleanVar(value=False)
        self.req_lik_check = ThemedCheckbutton(card, variable=self.req_lik_check_var, state='disabled')
        self.req_lik_check.grid(row=1, column=3, sticky='w', padx=(0, 16), pady=2)

        # Row 2: ДД requisites
        ThemedLabel(card, text='ДД:', style='main', font=FONT_BODY).grid(row=2, column=0, sticky='w', padx=16, pady=2)
        self.req_dd_entry = ThemedEntry(card, readonly=True, textvariable=self.app.requisites_dd_var)
        self.req_dd_entry.grid(row=2, column=1, sticky='ew', padx=(4, 8), pady=2)
        self.req_dd_btn = ThemedButton(card, text='Вибрати', style='secondary',
                                        command=lambda: self.app.select_requisites_file('dd'))
        self.req_dd_btn.grid(row=2, column=2, sticky='w', padx=(0, 8), pady=2)
        self.req_dd_check_var = tk.BooleanVar(value=False)
        self.req_dd_check = ThemedCheckbutton(card, variable=self.req_dd_check_var, state='disabled')
        self.req_dd_check.grid(row=2, column=3, sticky='w', padx=(0, 16), pady=2)

        # Pharmacy section (rows 1-2, column 4)
        self.pharmacy_combo = ThemedCombobox(
            card, textvariable=self.app.pharmacy_name_var, state='disabled', font=FONT_BODY
        )
        self.pharmacy_combo.grid(row=1, column=4, rowspan=2, sticky='ew', padx=16, pady=(4, 4))
        self.pharmacy_combo.bind('<<ComboboxSelected>>', lambda e: self.app._on_pharmacy_change())
        # Placeholder text when disabled
        self.app.pharmacy_name_var.set('Спочатку оберіть реквізити')

        # TMA auth preview (row 3, column 4)
        self.tma_auth_var = tk.StringVar(value='')
        ThemedLabel(card, textvariable=self.tma_auth_var, style='muted', font=FONT_SMALL).grid(
            row=3, column=4, sticky='w', padx=16, pady=(0, 4)
        )

        # Period: Month + Year (rows 1-3, column 5)
        months = [f'{m:02d} — {n}' for m, n in zip(range(1, 13), [
            'Січень', 'Лютий', 'Березень', 'Квітень', 'Травень', 'Червень',
            'Липень', 'Серпень', 'Вересень', 'Жовтень', 'Листопад', 'Грудень'
        ])]
        years = [str(y) for y in range(2024, datetime.now().year + 2)]

        period_frame = ThemedFrame(card, surface=True)
        period_frame.grid(row=1, column=5, rowspan=3, sticky='ew', padx=16, pady=(0, 4))
        period_frame.columnconfigure(0, weight=1)

        ThemedLabel(period_frame, text='Місяць', style='secondary', font=FONT_SMALL, surface=True).grid(row=0, column=0, sticky='w', pady=(0, 2))
        ThemedLabel(period_frame, text='Рік', style='secondary', font=FONT_SMALL, surface=True).grid(row=0, column=1, sticky='w', padx=(8, 0), pady=(0, 2))

        self.month_combo = ThemedCombobox(
            period_frame, textvariable=self.app.month_var, values=months, state='readonly', font=FONT_BODY, width=18
        )
        self.month_combo.grid(row=1, column=0, sticky='ew', pady=(0, 4))

        self.year_combo = ThemedCombobox(
            period_frame, textvariable=self.app.year_var, values=years, state='readonly', font=FONT_BODY, width=8
        )
        self.year_combo.grid(row=1, column=1, sticky='ew', padx=(8, 0), pady=(0, 4))

        # --- Action Buttons ---
        btn_frame = ThemedFrame(self, surface=True)
        btn_frame.grid(row=2, column=0, sticky='ew', padx=PAD_X, pady=(8, 0))

        self.load_btn = ThemedButton(btn_frame, text='🔄 Завантажити з БД', style='primary',
                                     command=self.app.load_data)
        self.load_btn.pack(side='left', padx=(0, 10))

        self.generate_btn = ThemedButton(btn_frame, text='📥 Згенерувати Excel', style='success',
                                         command=self.app.download)
        self.generate_btn.pack(side='left', padx=(0, 10))

        self.open_btn = ThemedButton(btn_frame, text='📂 Відкрити файл', style='secondary',
                                     command=self.app.open_last_report)
        self.open_btn.pack(side='left')

        # --- Status Bar ---
        status_frame = ThemedFrame(self, surface=True)
        status_frame.grid(row=3, column=0, sticky='ew', padx=PAD_X, pady=(8, PAD_Y))
        status_frame.columnconfigure(0, weight=1)

        self.status_label = ThemedLabel(
            status_frame, textvariable=self.app.status_var, style='muted',
            font=FONT_MONO, anchor='w', padx=12, pady=8
        )
        self.status_label.grid(row=0, column=0, sticky='ew')

    def apply_theme(self):
        """Apply theme to all themed widgets in GeneratorScreen."""
        super().apply_theme()
        if hasattr(self, 'pharmacy_combo') and hasattr(self.pharmacy_combo, 'apply_theme'):
            self.pharmacy_combo.apply_theme()
        if hasattr(self, 'month_combo') and hasattr(self.month_combo, 'apply_theme'):
            self.month_combo.apply_theme()
        if hasattr(self, 'year_combo') and hasattr(self.year_combo, 'apply_theme'):
            self.year_combo.apply_theme()


class SettingsScreen(ThemedFrame):
    """Settings screen with 3 tabs: Prices, MHL & TMA, Qualification."""

    def __init__(self, master, app, **kwargs):
        self.app = app
        super().__init__(master, surface=False, **kwargs)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self._build_ui()

    def _build_ui(self):
        # Title
        title_bar = tk.Frame(self, bg=t('bg'))
        title_bar.grid(row=0, column=0, sticky='ew', padx=PAD_X, pady=(PAD_Y, 8))
        ThemedLabel(title_bar, text='Налаштування', style='main', font=FONT_TITLE).pack(side='left')

        # Notebook for tabs
        style = ttk.Style()
        style.theme_use('default')
        style.configure('Settings.TNotebook', background=t('bg'), borderwidth=0)
        style.configure('Settings.TNotebook.Tab', padding=[24, 10], font=FONT_BODY)
        style.map('Settings.TNotebook.Tab',
            background=[('selected', t('surface')), ('!selected', t('bg'))],
            foreground=[('selected', t('primary')), ('!selected', t('text_secondary'))],
        )

        self.notebook = ttk.Notebook(self, style='Settings.TNotebook')
        self.notebook.grid(row=1, column=0, sticky='nsew', padx=PAD_X, pady=(0, PAD_Y))
        # Bind tab change event for lazy loading of qualification data
        self.notebook.bind('<<NotebookTabChanged>>', self._on_tab_changed)

        # Tab 1: Service Prices
        self.prices_frame = ThemedFrame(self.notebook, surface=True)
        self.notebook.add(self.prices_frame, text='  Ціни послуг  ')
        self._build_prices_tab(self.prices_frame)

        # Tab 2: MHL & TMA
        self.mhl_tma_frame = ThemedFrame(self.notebook, surface=True)
        self.notebook.add(self.mhl_tma_frame, text='  MHL & TMA  ')
        self._build_mhl_tma_tab(self.mhl_tma_frame)

        # Tab 3: Qualification
        self.qual_frame = ThemedFrame(self.notebook, surface=True)
        self.notebook.add(self.qual_frame, text='  Кваліфікація  ')
        self._build_qualification_tab(self.qual_frame)

    def apply_theme(self):
        super().apply_theme()
        style = ttk.Style()
        style.configure('Settings.TNotebook', background=t('bg'), borderwidth=0)
        style.map('Settings.TNotebook.Tab',
            background=[('selected', t('surface')), ('!selected', t('bg'))],
            foreground=[('selected', t('primary')), ('!selected', t('text_secondary'))],
        )
        if hasattr(self, 'qual_tree'):
            self.qual_tree.tag_configure('active', background=t('success_light'))
            self.qual_tree.tag_configure('local', background=t('primary_light'))
            self.qual_tree.tag_configure('needs_qual', background=t('bg'))

    def _on_tab_changed(self, event):
        """Handle tab change - lazy load qualification data when tab is first shown."""
        if not hasattr(self, '_qual_loaded'):
            return
        # Get the currently selected tab
        current_tab = self.notebook.select()
        if current_tab == str(self.qual_frame) and not self._qual_loaded:
            self._load_qualification_data()
            self._qual_loaded = True

    # ---- Tab 1: Service Prices ----
    def _build_prices_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        # Toolbar
        toolbar = tk.Frame(parent, bg=t('surface'))
        toolbar.grid(row=0, column=0, sticky='ew', padx=16, pady=12)
        toolbar.columnconfigure(1, weight=1)

        ThemedLabel(toolbar, text='Файл прайсу (LA_PRICE.xlsx):', style='secondary').grid(row=0, column=0, sticky='w')
        self.price_file_var = tk.StringVar(value=str(LA_PRICE_FILE))
        ThemedEntry(toolbar, textvariable=self.price_file_var, readonly=True).grid(row=0, column=1, sticky='ew', padx=8)
        ThemedButton(toolbar, text='Змінити...', style='outline', command=self._select_price_file).grid(row=0, column=2, padx=4)
        ThemedButton(toolbar, text='Перезавантажити', style='secondary', command=self._reload_prices).grid(row=0, column=3, padx=4)

        # Table
        table_frame = tk.Frame(parent, bg=t('surface'), highlightbackground=t('border'), highlightthickness=1)
        table_frame.grid(row=1, column=0, sticky='nsew', padx=16, pady=(0, 16))
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.price_tree = ThemedTreeview(table_frame, columns=('brand', 'price'), show='headings')
        self.price_tree.heading('brand', text='Бренд')
        self.price_tree.heading('price', text='Ціна послуги (грн., без ПДВ)')
        self.price_tree.column('brand', width=300, anchor='w')
        self.price_tree.column('price', width=200, anchor='e')

        vsb = ThemedScrollbar(table_frame, orient='vertical', command=self.price_tree.yview)
        self.price_tree.configure(yscrollcommand=vsb.set)

        self.price_tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')

        self.price_tree.bind('<Double-1>', self._edit_price)

        # Action buttons
        btn_frame = tk.Frame(parent, bg=t('surface'))
        btn_frame.grid(row=2, column=0, sticky='ew', padx=16, pady=(0, 16))
        ThemedButton(btn_frame, text='➕ Додати', style='secondary', command=self._add_price).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='🗑 Видалити', style='danger', command=self._delete_price).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='💾 Зберегти', style='success', command=self._save_prices).pack(side='right', padx=4)

        self._refresh_price_table()

    def _select_price_file(self):
        filename = filedialog.askopenfilename(
            title='Виберіть файл прайсу', initialdir=str(Path.cwd()),
            filetypes=[('Excel', '*.xlsx *.xls'), ('CSV', '*.csv')]
        )
        if filename:
            set_la_price_file(filename)
            self.price_file_var.set(filename)
            self._reload_prices()

    def _reload_prices(self):
        load_la_price()
        self._refresh_price_table()
        self.app.status_var.set('Прайс перезавантажено')

    def _refresh_price_table(self):
        for item in self.price_tree.get_children():
            self.price_tree.delete(item)
        prices = get_all_la_prices()
        for brand, price in sorted(prices.items()):
            self.price_tree.insert('', 'end', values=(
                brand, f'{price:.2f}'
            ))

    def _edit_price(self, event):
        item = self.price_tree.selection()[0] if self.price_tree.selection() else None
        if not item:
            # Add new
            values = ('', 0.0)
        else:
            values = self.price_tree.item(item, 'values')
        brand = values[0]
        price = float(values[1]) if values[1] else 0

        dialog = tk.Toplevel(self)
        dialog.title(f'Ціна послуги: {brand}' if brand else 'Нова ціна послуги')
        dialog.geometry('350x180')
        dialog.configure(bg=t('bg'))
        dialog.transient(self)
        dialog.grab_set()

        ThemedLabel(dialog, text='Ціна послуги (грн., без ПДВ):').grid(row=0, column=0, sticky='w', padx=PAD_X, pady=(PAD_Y, 4))
        price_entry = ThemedEntry(dialog)
        price_entry.insert(0, f'{price:.2f}')
        price_entry.grid(row=0, column=1, sticky='ew', padx=PAD_X, pady=(PAD_Y, 4))
        dialog.grid_columnconfigure(1, weight=1)

        ThemedLabel(dialog, text='Бренд:').grid(row=1, column=0, sticky='w', padx=PAD_X, pady=(PAD_Y, 4))
        brand_var = tk.StringVar(value=brand)
        brand_entry = ThemedEntry(dialog, textvariable=brand_var)
        brand_entry.grid(row=1, column=1, sticky='ew', padx=PAD_X, pady=(PAD_Y, 4))

        def save():
            try:
                b = brand if brand else brand_entry.get().strip()
                if not b:
                    messagebox.showerror('Помилка', 'Введіть бренд', parent=dialog)
                    return
                set_la_price(b, float(price_entry.get()))
                self._refresh_price_table()
                dialog.destroy()
            except ValueError:
                messagebox.showerror('Помилка', 'Введіть коректне число', parent=dialog)

        btn_frame = tk.Frame(dialog, bg=t('bg'))
        btn_frame.grid(row=2, column=0, columnspan=2, sticky='ew', padx=PAD_X, pady=PAD_Y)
        ThemedButton(btn_frame, text='Скасувати', style='secondary', command=dialog.destroy).pack(side='right', padx=4)
        ThemedButton(btn_frame, text='Зберегти', style='success', command=save).pack(side='right')

    def _add_price(self):
        self._edit_price(None)

    def _delete_price(self):
        item = self.price_tree.selection()[0] if self.price_tree.selection() else None
        if not item:
            return
        brand = self.price_tree.item(item, 'values')[0]
        if messagebox.askyesno('Підтвердження', f'Видалити ціну для "{brand}" (у поточній сесії)?', parent=self):
            if remove_la_price(brand):
                self._refresh_price_table()
                self.app.status_var.set(f'Ціну для "{brand}" видалено (у поточній сесії)')

    def _save_prices(self):
        self.app.status_var.set('Ціни збережено (автоматично при редагуванні)')

    # ---- Tab 2: MHL & TMA ----
    def _build_mhl_tma_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

        # Two sections: MHL and TMA
        paned = ttk.PanedWindow(parent, orient='vertical')
        paned.grid(row=0, column=0, sticky='nsew', padx=16, pady=16)

        # --- MHL Section ---
        mhl_frame = ThemedFrame(paned, surface=True)
        paned.add(mhl_frame, weight=1)
        self._build_mhl_section(mhl_frame)

        # --- TMA Section ---
        tma_frame = ThemedFrame(paned, surface=True)
        paned.add(tma_frame, weight=1)
        self._build_tma_section(tma_frame)

    def _build_mhl_section(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(2, weight=1)

        # Header
        header = tk.Frame(parent, bg=t('surface'))
        header.grid(row=0, column=0, sticky='ew', padx=16, pady=12)
        ThemedLabel(header, text='MHL — Налаштування проникнення', style='main', font=FONT_SUBTITLE).pack(side='left')
        ThemedButton(header, text='🔄 Перезавантажити', style='outline', command=self._reload_mhl).pack(side='right')

        # Settings: reward multiplier & text template
        settings = tk.Frame(parent, bg=t('surface'))
        settings.grid(row=1, column=0, sticky='ew', padx=16, pady=(0, 8))
        settings.columnconfigure(1, weight=1)

        ThemedLabel(settings, text='Множник винагороди (MHL_REWARD_MULTIPLIER):', style='secondary').grid(row=0, column=0, sticky='w', pady=4)
        self.mhl_mult_var = tk.StringVar(value=str(MHL_REWARD_MULTIPLIER))
        ThemedEntry(settings, textvariable=self.mhl_mult_var, width=10).grid(row=0, column=1, sticky='w', padx=8, pady=4)

        ThemedLabel(settings, text='Шаблон тексту винагороди:', style='secondary').grid(row=1, column=0, sticky='w', pady=4)
        self.mhl_text_var = tk.StringVar(value=MHL_REWARD_TEXT_TEMPLATE)
        ThemedEntry(settings, textvariable=self.mhl_text_var, width=60).grid(row=1, column=1, sticky='ew', padx=8, pady=4)
        ThemedLabel(settings, text='Доступно: {contract_no}, {contract_date}', style='muted', font=FONT_SMALL).grid(row=2, column=1, sticky='w', padx=8)

        # Targets table
        table_frame = tk.Frame(parent, bg=t('surface'), highlightbackground=t('border'), highlightthickness=1)
        table_frame.grid(row=2, column=0, sticky='nsew', padx=16, pady=8)
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.mhl_tree = ThemedTreeview(table_frame, columns=('brand', 'target'), show='headings')
        self.mhl_tree.heading('brand', text='Бренд')
        self.mhl_tree.heading('target', text='Ціль проникнення (%)')
        self.mhl_tree.column('brand', width=300, anchor='w')
        self.mhl_tree.column('target', width=150, anchor='e')

        vsb = ThemedScrollbar(table_frame, orient='vertical', command=self.mhl_tree.yview)
        self.mhl_tree.configure(yscrollcommand=vsb.set)
        self.mhl_tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')

        self.mhl_tree.bind('<Double-1>', self._edit_mhl_target)

        btn_frame = tk.Frame(parent, bg=t('surface'))
        btn_frame.grid(row=3, column=0, sticky='ew', padx=16, pady=8)
        ThemedButton(btn_frame, text='➕ Додати', style='secondary', command=self._add_mhl_target).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='🗑 Видалити', style='danger', command=self._delete_mhl_target).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='💾 Зберегти налаштування MHL', style='success', command=self._save_mhl_settings).pack(side='right', padx=4)

        self._refresh_mhl_table()

    def _build_tma_section(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(2, weight=1)

        # Header
        header = tk.Frame(parent, bg=t('surface'))
        header.grid(row=0, column=0, sticky='ew', padx=16, pady=(12, 6))
        ThemedLabel(header, text='TMA — Авторизація та налаштування', style='main', font=FONT_SUBTITLE, surface=True).pack(side='left')

        # TMA action percent file
        settings = tk.Frame(parent, bg=t('surface'))
        settings.grid(row=1, column=0, sticky='ew', padx=16, pady=(0, 8))
        settings.columnconfigure(1, weight=1)

        ThemedLabel(settings, text='Файл % TMA дій:', style='secondary', surface=True).grid(row=0, column=0, sticky='w')
        self.tma_percent_file_var = tk.StringVar(value=str(TMA_ACTION_PERCENT_FILE))
        ThemedEntry(settings, textvariable=self.tma_percent_file_var, readonly=True).grid(row=0, column=1, sticky='ew', padx=8)
        ThemedButton(settings, text='Змінити...', style='outline', command=self._select_tma_percent_file).grid(row=0, column=2, padx=4)

        # MHL action percent file
        ThemedLabel(settings, text='Файл % MHL дій:', style='secondary', surface=True).grid(row=1, column=0, sticky='w', pady=8)
        self.mhl_percent_file_var = tk.StringVar(value=str(MHL_ACTION_PERCENT_FILE))
        ThemedEntry(settings, textvariable=self.mhl_percent_file_var, readonly=True).grid(row=1, column=1, sticky='ew', padx=8)
        ThemedButton(settings, text='Змінити...', style='outline', command=self._select_mhl_percent_file).grid(row=1, column=2, padx=4)

        # TMA Auth table
        table_frame = tk.Frame(parent, bg=t('surface'), highlightbackground=t('border'), highlightthickness=1)
        table_frame.grid(row=2, column=0, sticky='nsew', padx=16, pady=8)
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.tma_tree = ThemedTreeview(table_frame, columns=('pharmacy', 'lik', 'dd'), show='headings')
        self.tma_tree.heading('pharmacy', text='Мережа / Клієнт')
        self.tma_tree.heading('lik', text='ЛІК (грн., без ПДВ)')
        self.tma_tree.heading('dd', text='ДД (грн., без ПДВ)')
        self.tma_tree.column('pharmacy', width=300, anchor='w')
        self.tma_tree.column('lik', width=150, anchor='e')
        self.tma_tree.column('dd', width=150, anchor='e')

        vsb = ThemedScrollbar(table_frame, orient='vertical', command=self.tma_tree.yview)
        self.tma_tree.configure(yscrollcommand=vsb.set)
        self.tma_tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')

        self.tma_tree.bind('<Double-1>', self._edit_tma_auth)

        btn_frame = tk.Frame(parent, bg=t('surface'))
        btn_frame.grid(row=3, column=0, sticky='ew', padx=16, pady=8)
        ThemedButton(btn_frame, text='➕ Додати', style='secondary', command=self._add_tma_auth).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='🗑 Видалити', style='danger', command=self._delete_tma_auth).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='💾 Зберегти TMA', style='success', command=self._save_tma_settings).pack(side='right', padx=4)

        self._refresh_tma_table()

    # MHL methods
    def _reload_mhl(self):
        load_mhl_action_percents()
        self._refresh_mhl_table()
        self.app.status_var.set('MHL цілі перезавантажено')

    def _refresh_mhl_table(self):
        for item in self.mhl_tree.get_children():
            self.mhl_tree.delete(item)
        targets_df = get_all_penetration_targets()
        if not targets_df.empty:
            for _, row in targets_df.iterrows():
                self.mhl_tree.insert('', 'end', values=(row['SKU_UA'], f'{row["TARGET"]:.2f}'))

    def _open_mhl_target_dialog(self, sku='', target=0.0, is_new=False):
        dialog = tk.Toplevel(self)
        dialog.title('Нова ціль проникнення' if is_new else f'Ціль проникнення: {sku}')
        dialog.geometry('400x180')
        dialog.configure(bg=t('bg'))
        dialog.transient(self)
        dialog.grab_set()

        ThemedLabel(dialog, text='SKU / Бренд:').grid(row=0, column=0, sticky='w', padx=PAD_X, pady=(PAD_Y, 4))
        sku_entry = ThemedEntry(dialog, readonly=not is_new)
        if not is_new:
            sku_entry.config(state='normal')
            sku_entry.insert(0, sku)
            sku_entry.config(state='readonly')
        sku_entry.grid(row=0, column=1, sticky='ew', padx=PAD_X, pady=(PAD_Y, 4))

        ThemedLabel(dialog, text='Ціль проникнення (0..1 або %):').grid(row=1, column=0, sticky='w', padx=PAD_X, pady=4)
        entry = ThemedEntry(dialog)
        entry.insert(0, str(target))
        entry.grid(row=1, column=1, sticky='ew', padx=PAD_X, pady=4)
        dialog.grid_columnconfigure(1, weight=1)

        def save():
            sku_val = sku_entry.get().strip()
            if not sku_val:
                messagebox.showerror('Помилка', 'Введіть SKU / бренд', parent=dialog)
                return
            try:
                set_penetration_target(sku_val, float(entry.get().replace(',', '.')))
                self._refresh_mhl_table()
                dialog.destroy()
            except ValueError:
                messagebox.showerror('Помилка', 'Введіть коректне число', parent=dialog)

        btn_frame = tk.Frame(dialog, bg=t('bg'))
        btn_frame.grid(row=2, column=0, columnspan=2, sticky='ew', padx=PAD_X, pady=PAD_Y)
        ThemedButton(btn_frame, text='Скасувати', style='secondary', command=dialog.destroy).pack(side='right', padx=4)
        ThemedButton(btn_frame, text='Зберегти', style='success', command=save).pack(side='right')

    def _edit_mhl_target(self, event):
        item = self.mhl_tree.selection()[0] if self.mhl_tree.selection() else None
        if not item:
            return
        values = self.mhl_tree.item(item, 'values')
        sku = values[0]
        target = float(values[1]) if values[1] else 0.0
        self._open_mhl_target_dialog(sku=sku, target=target, is_new=False)

    def _add_mhl_target(self):
        self._open_mhl_target_dialog(is_new=True)

    def _delete_mhl_target(self):
        item = self.mhl_tree.selection()[0] if self.mhl_tree.selection() else None
        if not item:
            return
        brand = self.mhl_tree.item(item, 'values')[0]
        if messagebox.askyesno('Підтвердження', f'Видалити ціль для "{brand}"?', parent=self):
            from convertor import set_penetration_target
            set_penetration_target(brand, None)
            self._refresh_mhl_table()

    def _save_mhl_settings(self):
        # Save multiplier and text template to config
        import config as cfg
        try:
            cfg.MHL_REWARD_MULTIPLIER = float(self.mhl_mult_var.get())
            cfg.MHL_REWARD_TEXT_TEMPLATE = self.mhl_text_var.get()
            self.app.status_var.set('Налаштування MHL збережено')
        except ValueError:
            messagebox.showerror('Помилка', 'Невірний множник', parent=self)

    # TMA methods
    def _select_tma_percent_file(self):
        filename = filedialog.askopenfilename(title='Виберіть файл % TMA', filetypes=[('Excel', '*.xlsx *.xls')])
        if filename:
            set_tma_action_percent_file(filename)
            self.tma_percent_file_var.set(filename)
            self.app.status_var.set(f'Файл % TMA завантажено: {Path(filename).name}')

    def _select_mhl_percent_file(self):
        filename = filedialog.askopenfilename(title='Виберіть файл % MHL', filetypes=[('Excel', '*.xlsx *.xls')])
        if filename:
            set_mhl_action_percent_file(filename)
            self.mhl_percent_file_var.set(filename)
            self.app.status_var.set(f'Файл % MHL завантажено: {Path(filename).name}')

    def _refresh_tma_table(self):
        for item in self.tma_tree.get_children():
            self.tma_tree.delete(item)
        auth_data = load_tma_auth()
        for pharmacy, cats in sorted(auth_data.items()):
            self.tma_tree.insert('', 'end', values=(
                pharmacy, f'{cats.get("ЛІК", 0):.2f}', f'{cats.get("ДД", 0):.2f}'
            ))

    def _edit_tma_auth(self, event):
        item = self.tma_tree.selection()[0] if self.tma_tree.selection() else None
        if not item:
            return
        values = self.tma_tree.item(item, 'values')
        pharmacy = values[0]
        lik = float(values[1]) if values[1] else 0
        dd = float(values[2]) if values[2] else 0

        dialog = tk.Toplevel(self)
        dialog.title(f'TMA Авторизація: {pharmacy}')
        dialog.geometry('350x200')
        dialog.configure(bg=t('bg'))
        dialog.transient(self)
        dialog.grab_set()

        entries = {}
        for i, (label, val) in enumerate([('ЛІК (грн., без ПДВ)', lik), ('ДД (грн., без ПДВ)', dd)]):
            ThemedLabel(dialog, text=label).grid(row=i, column=0, sticky='w', padx=PAD_X, pady=(PAD_Y, 4))
            entry = ThemedEntry(dialog)
            entry.insert(0, f'{val:.2f}')
            entry.grid(row=i, column=1, sticky='ew', padx=PAD_X, pady=(PAD_Y, 4))
            dialog.grid_columnconfigure(1, weight=1)
            entries[label] = entry

        def save():
            try:
                lik_val = float(entries['ЛІК (грн., без ПДВ)'].get().replace(',', '.'))
                dd_val = float(entries['ДД (грн., без ПДВ)'].get().replace(',', '.'))
            except ValueError:
                messagebox.showerror('Помилка', 'Введіть коректне число', parent=dialog)
                return
            set_tma_auth_amount(pharmacy, True, lik_val)
            set_tma_auth_amount(pharmacy, False, dd_val)
            self._refresh_tma_table()
            self.app._on_pharmacy_change()
            dialog.destroy()

        btn_frame = tk.Frame(dialog, bg=t('bg'))
        btn_frame.grid(row=2, column=0, columnspan=2, sticky='ew', padx=PAD_X, pady=PAD_Y)
        ThemedButton(btn_frame, text='Скасувати', style='secondary', command=dialog.destroy).pack(side='right', padx=4)
        ThemedButton(btn_frame, text='Зберегти', style='success', command=save).pack(side='right')

    def _add_tma_auth(self):
        dialog = tk.Toplevel(self)
        dialog.title('Нова TMA авторизація')
        dialog.geometry('400x250')
        dialog.configure(bg=t('bg'))
        dialog.transient(self)
        dialog.grab_set()

        ThemedLabel(dialog, text='Мережа / Клієнт:').grid(row=0, column=0, sticky='w', padx=PAD_X, pady=PAD_Y)
        pharmacy_entry = ThemedEntry(dialog)
        pharmacy_entry.grid(row=0, column=1, sticky='ew', padx=PAD_X, pady=PAD_Y)

        entries = {}
        for i, (label, val) in enumerate([('ЛІК (грн., без ПДВ)', 0), ('ДД (грн., без ПДВ)', 0)]):
            ThemedLabel(dialog, text=label).grid(row=i+1, column=0, sticky='w', padx=PAD_X, pady=4)
            entry = ThemedEntry(dialog)
            entry.insert(0, '0.00')
            entry.grid(row=i+1, column=1, sticky='ew', padx=PAD_X, pady=4)
            entries[label] = entry

        dialog.grid_columnconfigure(1, weight=1)

        def save():
            ph = pharmacy_entry.get().strip()
            if not ph:
                messagebox.showerror('Помилка', 'Вкажіть мережу', parent=dialog)
                return
            try:
                lik_val = float(entries['ЛІК (грн., без ПДВ)'].get().replace(',', '.'))
                dd_val = float(entries['ДД (грн., без ПДВ)'].get().replace(',', '.'))
            except ValueError:
                messagebox.showerror('Помилка', 'Введіть коректне число', parent=dialog)
                return
            set_tma_auth_amount(ph, True, lik_val)
            set_tma_auth_amount(ph, False, dd_val)
            self._refresh_tma_table()
            self.app._on_pharmacy_change()
            dialog.destroy()

        btn_frame = tk.Frame(dialog, bg=t('bg'))
        btn_frame.grid(row=3, column=0, columnspan=2, sticky='ew', padx=PAD_X, pady=PAD_Y)
        ThemedButton(btn_frame, text='Скасувати', style='secondary', command=dialog.destroy).pack(side='right', padx=4)
        ThemedButton(btn_frame, text='Додати', style='success', command=save).pack(side='right')

    def _delete_tma_auth(self):
        item = self.tma_tree.selection()[0] if self.tma_tree.selection() else None
        if not item:
            return
        pharmacy = self.tma_tree.item(item, 'values')[0]
        if messagebox.askyesno('Підтвердження', f'Видалити TMA авторизацію для "{pharmacy}"?', parent=self):
            auth_data = load_tma_auth()
            if pharmacy in auth_data:
                del auth_data[pharmacy]
                save_tma_auth(auth_data)
                self._refresh_tma_table()

    def _save_tma_settings(self):
        self.app.status_var.set('Налаштування TMA збережено')

    # ---- Tab 3: Qualification ----
    def _build_qualification_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        # Toolbar
        toolbar = tk.Frame(parent, bg=t('surface'))
        toolbar.grid(row=0, column=0, sticky='ew', padx=16, pady=12)
        toolbar.columnconfigure(1, weight=1)

        ThemedLabel(toolbar, text='Пошук:', style='secondary').pack(side='left', padx=(0, 8))
        self.qual_search_var = tk.StringVar()
        search_entry = ThemedEntry(toolbar, textvariable=self.qual_search_var, width=30)
        search_entry.pack(side='left', padx=4)
        self.qual_search_var.trace_add('write', self._filter_qual_table)

        ThemedButton(toolbar, text='🔄 Оновити JSON з БД', style='primary',
                     command=self._update_json_from_db).pack(side='right', padx=4)
        ThemedButton(toolbar, text='📥 Завантажити файл в БД', style='secondary',
                     command=self._load_file_to_db).pack(side='right', padx=4)

        # Main table
        table_frame = tk.Frame(parent, bg=t('surface'), highlightbackground=t('border'), highlightthickness=1)
        table_frame.grid(row=1, column=0, sticky='nsew', padx=16, pady=(0, 16))
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        columns = ('sku', 'brand', 'category', 'status', 'in_db', 'matched')
        self.qual_tree = ThemedTreeview(table_frame, columns=columns, show='headings')
        self.qual_tree.heading('sku', text='SKU / Продукт')
        self.qual_tree.heading('brand', text='Бренд (з БД)')
        self.qual_tree.heading('category', text='Категорія')
        self.qual_tree.heading('status', text='Статус')
        self.qual_tree.heading('in_db', text='В БД')
        self.qual_tree.heading('matched', text='Знайдено бренд')
        self.qual_tree.column('sku', width=280, anchor='w')
        self.qual_tree.column('brand', width=180, anchor='w')
        self.qual_tree.column('category', width=100, anchor='center')
        self.qual_tree.column('status', width=140, anchor='center')
        self.qual_tree.column('in_db', width=80, anchor='center')
        self.qual_tree.column('matched', width=120, anchor='center')

        vsb = ThemedScrollbar(table_frame, orient='vertical', command=self.qual_tree.yview)
        hsb = ThemedScrollbar(table_frame, orient='horizontal', command=self.qual_tree.xview)
        self.qual_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.qual_tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')

        self.qual_tree.bind('<Double-1>', self._edit_qual_row)

        # Configure tags for status colors
        self.qual_tree.tag_configure('active', background=t('success_light'))
        self.qual_tree.tag_configure('local', background=t('primary_light'))
        self.qual_tree.tag_configure('needs_qual', background=t('bg'))

        # Action buttons
        btn_frame = tk.Frame(parent, bg=t('surface'))
        btn_frame.grid(row=2, column=0, sticky='ew', padx=16, pady=(0, 16))

        ThemedButton(btn_frame, text='✅ Призначити ЛІК', style='success',
                     command=lambda: self._bulk_assign_category('ЛІК')).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='✅ Призначити ДД', style='primary',
                     command=lambda: self._bulk_assign_category('ДД')).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='🗑 Видалити обране', style='danger',
                     command=self._delete_selected_qual).pack(side='left', padx=4)
        ThemedButton(btn_frame, text='💾 Зберегти зміни в БД', style='outline',
                     command=self._save_qual_changes).pack(side='right', padx=4)

        self.qual_data = {}  # sku -> {brand, category, status, in_db, matched, vars}
        self._qual_loaded = False
        # Data will be loaded lazily when tab is first shown

    def _load_qualification_data(self):
        """Load all SKUs with their qualification status into one unified table."""
        self.qual_data.clear()
        for item in self.qual_tree.get_children():
            self.qual_tree.delete(item)

        canonical_names = {}

        # Get active SKUs from contract_skus (in DB)
        db_sku_map = {}
        try:
            db_skus = load_contract_skus()
            if db_skus is not None and not db_skus.empty:
                for _, row in db_skus.iterrows():
                    sku = str(row.get('sku_ukr', '')).strip()
                    if not sku:
                        continue
                    key = sku.casefold()
                    canonical_names.setdefault(key, sku)
                    brand = '' if pd.isna(row.get('brand')) else str(row.get('brand', '')).strip()
                    cat = '' if pd.isna(row.get('category')) else str(row.get('category', '')).strip().upper()
                    db_sku_map[key] = {'brand': brand, 'category': cat}
        except Exception:
            db_sku_map = {}

        # Get local classifications (JSON)
        local_map = {}
        local_classifications = get_all_sku_classifications()
        if local_classifications is not None and not local_classifications.empty:
            for _, row in local_classifications.iterrows():
                sku = str(row.get('SKU', '')).strip()
                if not sku:
                    continue
                key = sku.casefold()
                canonical_names.setdefault(key, sku)
                brand = '' if pd.isna(row.get('BRAND')) else str(row.get('BRAND', '')).strip()
                cat = '' if pd.isna(row.get('CATEGORY')) else str(row.get('CATEGORY', '')).strip().upper()
                local_map[key] = {'brand': brand, 'category': cat}

        # Get active products from DB (calc_KA)
        active_map = {}
        try:
            active_db = get_all_active_skus()
            if active_db is not None and not active_db.empty:
                for _, row in active_db.iterrows():
                    sku = str(row.get('SKU_UA', '')).strip()
                    if not sku:
                        continue
                    key = sku.casefold()
                    canonical_names[key] = sku  # prefer original DB casing
                    brand = '' if pd.isna(row.get('BRAND')) else str(row.get('BRAND', '')).strip()
                    active_map[key] = brand
        except Exception:
            active_map = {}

        # Combine all SKUs by normalized key
        all_keys = set(active_map) | set(db_sku_map) | set(local_map)
        lik_brands = {b.lower() for b in LIK_BRANDS_TEMPLATE}
        dd_brands = {b.lower() for b in DD_BRANDS_TEMPLATE}

        for key in sorted(all_keys, key=lambda k: canonical_names[k].casefold()):
            sku = canonical_names[key]
            in_db = key in db_sku_map
            in_local = key in local_map

            if in_db:
                brand = db_sku_map[key].get('brand', '') or active_map.get(key, '')
                category = db_sku_map[key].get('category', '')
                status = 'Активний (БД)'
                status_tag = 'active'
            elif in_local:
                brand = local_map[key].get('brand', '') or active_map.get(key, '')
                category = local_map[key].get('category', '')
                status = 'Локальний JSON'
                status_tag = 'local'
            else:
                brand = active_map.get(key, '')
                category = ''
                status = 'Потребує кваліфікації'
                status_tag = 'needs_qual'

            # Check if brand is matched to known template brands
            brand_lower = brand.lower() if brand else ''
            matched = 'Так' if (brand_lower in lik_brands or brand_lower in dd_brands) else 'Ні'

            item_id = self.qual_tree.insert('', 'end', values=(
                sku, brand, category, status, 'Так' if in_db else 'Ні', matched
            ), tags=(status_tag,))

            self.qual_data[sku] = {
                'brand': brand,
                'category': category,
                'status': status,
                'in_db': in_db,
                'matched': matched,
                'item_id': item_id,
            }

        # Update summary
        needs_count = sum(1 for d in self.qual_data.values() if d['status'] == 'Потребує кваліфікації')
        if needs_count > 0:
            self.app.status_var.set(f'Кваліфікація: {needs_count} продукт(ів) потребують призначення категорії')
        else:
            self.app.status_var.set('Кваліфікація: всі продукти мають категорію ✓')

    def _filter_qual_table(self, *args):
        search = self.qual_search_var.get().strip().casefold()
        for sku, data in self.qual_data.items():
            item_id = data['item_id']
            if search in sku.casefold() or search in data['brand'].casefold():
                self.qual_tree.reattach(item_id, '', 'end')
            else:
                self.qual_tree.detach(item_id)

    def _edit_qual_row(self, event):
        item = self.qual_tree.selection()[0] if self.qual_tree.selection() else None
        if not item:
            return
        sku = self.qual_tree.item(item, 'values')[0]
        self._show_qual_edit_dialog(sku)

    def _show_qual_edit_dialog(self, sku):
        data = self.qual_data.get(sku, {})
        dialog = tk.Toplevel(self)
        dialog.title(f'Кваліфікація: {sku}')
        dialog.geometry('450x250')
        dialog.configure(bg=t('bg'))
        dialog.transient(self)
        dialog.grab_set()

        ThemedLabel(dialog, text='SKU:', style='secondary').grid(row=0, column=0, sticky='w', padx=PAD_X, pady=PAD_Y)
        ThemedLabel(dialog, text=sku, style='main').grid(row=0, column=1, sticky='w', padx=PAD_X, pady=PAD_Y)

        ThemedLabel(dialog, text='Бренд:').grid(row=1, column=0, sticky='w', padx=PAD_X, pady=4)
        brand_var = tk.StringVar(value=data.get('brand', ''))
        brand_entry = ThemedEntry(dialog, textvariable=brand_var)
        brand_entry.grid(row=1, column=1, sticky='ew', padx=PAD_X, pady=4)

        ThemedLabel(dialog, text='Категорія:').grid(row=2, column=0, sticky='w', padx=PAD_X, pady=4)
        cat_var = tk.StringVar(value=data.get('category', ''))
        cat_combo = ThemedCombobox(dialog, textvariable=cat_var, values=['ЛІК', 'ДД'], state='readonly', width=10)
        cat_combo.grid(row=2, column=1, sticky='w', padx=PAD_X, pady=4)

        dialog.grid_columnconfigure(1, weight=1)

        def save():
            new_brand = brand_var.get().strip()
            new_cat = cat_var.get().strip()
            if new_cat not in ('ЛІК', 'ДД'):
                messagebox.showerror('Помилка', 'Оберіть категорію ЛІК або ДД', parent=dialog)
                return
            set_sku_classification(sku, new_cat, new_brand)
            self._load_qualification_data()
            dialog.destroy()

        btn_frame = tk.Frame(dialog, bg=t('bg'))
        btn_frame.grid(row=3, column=0, columnspan=2, sticky='ew', padx=PAD_X, pady=PAD_Y)
        ThemedButton(btn_frame, text='Скасувати', style='secondary', command=dialog.destroy).pack(side='right', padx=4)
        ThemedButton(btn_frame, text='Зберегти', style='success', command=save).pack(side='right')

    def _bulk_assign_category(self, category):
        selected = self.qual_tree.selection()
        if not selected:
            messagebox.showinfo('Інфо', 'Оберіть рядки для призначення', parent=self)
            return
        for item in selected:
            sku = self.qual_tree.item(item, 'values')[0]
            current_brand = self.qual_data.get(sku, {}).get('brand', '')
            set_sku_classification(sku, category, current_brand)
        self._load_qualification_data()
        self.app.status_var.set(f'Призначено {category} для {len(selected)} продукт(ів)')

    def _delete_selected_qual(self):
        selected = self.qual_tree.selection()
        if not selected:
            return
        if messagebox.askyesno('Підтвердження', f'Видалити кваліфікацію для {len(selected)} продукт(ів)?', parent=self):
            for item in selected:
                sku = self.qual_tree.item(item, 'values')[0]
                remove_sku_classification(sku)
            self._load_qualification_data()

    def _save_qual_changes(self):
        """Save all qualification data to DB contract_skus table."""
        db_items = []
        for sku, data in self.qual_data.items():
            if data['category']:
                db_items.append({'sku_ukr': sku, 'category': data['category'], 'brand': data['brand']})
        if db_items:
            try:
                create_contract_skus_table()
                saved, err = save_contract_skus(db_items)
                if err:
                    messagebox.showerror('Помилка БД', err, parent=self)
                else:
                    self.app.status_var.set(f'Збережено в БД: {saved} продукт(ів)')
                    messagebox.showinfo('Готово', f'Збережено в БД: {saved} продукт(ів)', parent=self)
            except Exception as e:
                messagebox.showerror('Помилка', f'Помилка збереження в БД: {e}', parent=self)
        else:
            self.app.status_var.set('Немає даних для збереження')

    def _update_json_from_db(self):
        """Regenerate local JSON from DB contract_skus table."""
        try:
            create_contract_skus_table()
            db_skus = load_contract_skus()
            if db_skus is None or db_skus.empty:
                messagebox.showinfo('Інфо', 'Таблиця contract_skus порожня', parent=self)
                return
            updated = 0
            for _, row in db_skus.iterrows():
                sku = str(row.get('sku_ukr', '')).strip()
                cat = str(row.get('category', '')).strip().upper()
                brand = '' if pd.isna(row.get('brand')) else str(row.get('brand', '')).strip()
                if sku and cat in ('ЛІК', 'ДД'):
                    set_sku_classification(sku, cat, brand)
                    updated += 1
            self._load_qualification_data()
            self.app.status_var.set(f'JSON оновлено з БД: {updated} продукт(ів)')
            messagebox.showinfo('Готово', f'Локальний JSON оновлено з БД ({updated} продуктів)', parent=self)
        except Exception as e:
            messagebox.showerror('Помилка', f'Не вдалося оновити JSON: {e}', parent=self)

    def _load_file_to_db(self):
        """Load contract SKUs from Excel file into DB."""
        filename = filedialog.askopenfilename(
            title='Виберіть файл договорів для завантаження в БД',
            filetypes=[('Excel', '*.xlsx *.xls'), ('CSV', '*.csv')]
        )
        if not filename:
            return
        try:
            if filename.lower().endswith('.csv'):
                df = pd.read_csv(filename, dtype=str)
            else:
                df = pd.read_excel(filename, dtype=str)
            df.columns = df.columns.astype(str).str.strip()
            # Expected columns: sku_ukr, category, brand
            required = ['sku_ukr', 'category']
            if not all(c in df.columns for c in required):
                messagebox.showerror('Помилка', f'Файл має містити колонки: {required}', parent=self)
                return
            items = []
            for _, row in df.iterrows():
                sku = str(row.get('sku_ukr', '')).strip()
                cat = str(row.get('category', '')).strip().upper()
                brand = str(row.get('brand', '')).strip()
                if sku and cat in ('ЛІК', 'ДД'):
                    items.append({'sku_ukr': sku, 'category': cat, 'brand': brand})
            if items:
                create_contract_skus_table()
                saved, err = save_contract_skus(items)
                if err:
                    messagebox.showerror('Помилка БД', err, parent=self)
                else:
                    self.app.status_var.set(f'Завантажено в БД: {saved} продукт(ів)')
                    messagebox.showinfo('Готово', f'Завантажено в БД: {saved} продукт(ів)', parent=self)
                    self._load_qualification_data()
            else:
                messagebox.showinfo('Інфо', 'Немає валідних даних у файлі', parent=self)
        except Exception as e:
            messagebox.showerror('Помилка', f'Не вдалося завантажити файл: {e}', parent=self)


# ============================================================
# MAIN APPLICATION
# ============================================================
class ReportApp:
    """Main application with sidebar navigation and theme support."""

    def __init__(self, root):
        self.root = root
        self.root.title('BAYER Reports — Генератор звітів та актів')
        self.root.geometry('1100x750')
        self.root.minsize(950, 600)
        self.root.configure(bg=t('bg'))

        # Data
        self.df = None
        self.df_mhl = None
        self.df_tma_offtake = None
        self.df_req_lik = None
        self.df_req_dd = None
        self.loaded_period = None
        self.loading = False
        self.last_report_file = None

        # UI variables
        self.requisites_lik_var = tk.StringVar(value='')
        self.requisites_dd_var = tk.StringVar(value='')
        self.pharmacy_name_var = tk.StringVar(value='')
        self.year_var = tk.StringVar(value=str(datetime.now().year))
        self.month_var = tk.StringVar(value=f'{datetime.now().month:02d} — {["Січень","Лютий","Березень","Квітень","Травень","Червень","Липень","Серпень","Вересень","Жовтень","Листопад","Грудень"][datetime.now().month-1]}')

        # Status variable (shared across screens)
        self.status_var = tk.StringVar(value='Готово до роботи')

        # Build UI first so widgets/vars exist for auto-detected requisites
        self._build_ui()

        # Auto-detect requisites and populate pharmacy combo if found
        self._auto_detect_requisites()
        if self.df_req_lik is not None or self.df_req_dd is not None:
            self._update_pharmacy_combo()

    def _build_ui(self):
        self.root.columnconfigure(1, weight=1)
        self.root.rowconfigure(0, weight=1)

        # Sidebar
        self.sidebar = Sidebar(self.root, on_navigate=self._on_navigate)
        self.sidebar.grid(row=0, column=0, sticky='ns')

        # Content area
        self.content_area = tk.Frame(self.root, bg=t('bg'))
        self.content_area.grid(row=0, column=1, sticky='nsew')
        self.content_area.columnconfigure(0, weight=1)
        self.content_area.rowconfigure(0, weight=1)

        # Screens
        self.generator_screen = GeneratorScreen(self.content_area, self)
        self.settings_screen = SettingsScreen(self.content_area, self)

        self.generator_screen.grid(row=0, column=0, sticky='nsew')
        self.settings_screen.grid(row=0, column=0, sticky='nsew')

        # Show generator by default
        self.current_screen = 'generator'
        self.generator_screen.tkraise()
        self.sidebar.set_active('generator')

        # Bind theme change
        self.root.bind('<<ThemeChanged>>', lambda e: self._apply_theme())

    def _on_navigate(self, key):
        if key == '__toggle_theme__':
            self._toggle_theme()
            return

        if key == 'generator':
            self.generator_screen.tkraise()
            self.current_screen = 'generator'
        elif key == 'settings':
            self.settings_screen.tkraise()
            self.current_screen = 'settings'

        self.sidebar.set_active(key)

    def _toggle_theme(self):
        global CURRENT_THEME
        CURRENT_THEME = Theme.DARK if CURRENT_THEME is Theme.LIGHT else Theme.LIGHT
        self._apply_theme()
        # Update theme button text
        self.sidebar.theme_btn.config(text='☀️ Світла тема' if CURRENT_THEME is Theme.DARK else '🌙 Темна тема')

    def _apply_theme(self):
        self.root.config(bg=t('bg'))
        self.content_area.config(bg=t('bg'))
        self.sidebar.apply_theme()
        self.generator_screen.apply_theme()
        self.settings_screen.apply_theme()

        # Update all themed widgets recursively
        self._update_all_widgets(self.root)

        # Refresh tables
        if hasattr(self.settings_screen, '_refresh_price_table'):
            self.settings_screen._refresh_price_table()
            self.settings_screen._refresh_mhl_table()
            self.settings_screen._refresh_tma_table()
            if getattr(self.settings_screen, '_qual_loaded', False):
                self.settings_screen._load_qualification_data()

    def _update_all_widgets(self, widget):
        for child in widget.winfo_children():
            if hasattr(child, 'apply_theme'):
                child.apply_theme()
            self._update_all_widgets(child)

    # ---- Requisites & Pharmacy ----
    def _auto_detect_requisites(self):
        root = Path(__file__).resolve().parent
        lik_patterns = ['реквізити*лік*', 'реквізити*лик*', 'requisites*lik*', 'requisites*lic*']
        dd_patterns = ['реквізити*дд*', 'реквізити*dd*', 'requisites*dd*']

        def find_file(patterns):
            for pattern in patterns:
                matches = list(root.glob(f'{pattern}.*'))
                for m in matches:
                    if m.suffix.lower() in ('.xlsx', '.xls', '.csv'):
                        return m
            return None

        lik_file = find_file(lik_patterns)
        if lik_file:
            try:
                self.df_req_lik = load_requisites_file(lik_file)
                self.requisites_lik_var.set(lik_file.name)
                self.generator_screen.req_lik_check_var.set(True)
            except Exception:
                pass

        dd_file = find_file(dd_patterns)
        if dd_file:
            try:
                self.df_req_dd = load_requisites_file(dd_file)
                self.requisites_dd_var.set(dd_file.name)
                self.generator_screen.req_dd_check_var.set(True)
            except Exception:
                pass

        if not lik_file and not dd_file:
            found = self._find_requisites_file()
            if found:
                try:
                    df_req = load_requisites_file(found)
                    self.df_req_lik = df_req
                    self.df_req_dd = df_req
                    self.requisites_lik_var.set(found.name + ' (спільний)')
                    self.requisites_dd_var.set(found.name + ' (спільний)')
                    self.generator_screen.req_lik_check_var.set(True)
                    self.generator_screen.req_dd_check_var.set(True)
                except Exception:
                    pass

    def _find_requisites_file(self):
        root = Path(__file__).resolve().parent
        patterns = ['реквізити*', 'requisites*', 'requzity*']
        for pattern in patterns:
            matches = list(root.glob(f'{pattern}.*'))
            for m in matches:
                if m.suffix.lower() in ('.xlsx', '.xls', '.csv'):
                    return m
        return None

    def select_requisites_file(self, category):
        title = 'Виберіть файл реквізитів для ЛІК' if category == 'lik' else 'Виберіть файл реквізитів для ДД'
        filename = filedialog.askopenfilename(
            title=title, initialdir=str(Path.cwd()),
            filetypes=[('Усі таблиці', '*.csv *.xlsx *.xls'), ('CSV', '*.csv'), ('Excel', '*.xlsx *.xls')]
        )
        if not filename:
            return
        try:
            df_req = load_requisites_file(filename)
            if df_req.empty:
                raise ValueError('Файл реквізитів порожній.')
        except (OSError, ValueError, UnicodeError) as e:
            messagebox.showerror('Помилка', str(e))
            return

        if category == 'lik':
            self.df_req_lik = df_req
            self.requisites_lik_var.set(Path(filename).name)
            self.generator_screen.req_lik_check_var.set(True)
        else:
            self.df_req_dd = df_req
            self.requisites_dd_var.set(Path(filename).name)
            self.generator_screen.req_dd_check_var.set(True)

        self._update_pharmacy_combo()

    def _update_pharmacy_combo(self):
        """Update pharmacy combo with chains from loaded requisites files.
        Enables the combo only when at least one requisites file is loaded."""
        all_chains = set()
        has_requisites = False
        for df_req in [self.df_req_lik, self.df_req_dd]:
            if df_req is not None and not df_req.empty:
                has_requisites = True
                target_col = None
                for col in ['chain_name', 'Клиент из базы данных', 'Мережа', 'Назва']:
                    if col in df_req.columns:
                        target_col = col
                        break
                if target_col:
                    chains = df_req[target_col].dropna().astype(str).str.strip()
                    all_chains.update(c for c in chains.unique() if c and c.lower() != 'nan')

        combo = self.generator_screen.pharmacy_combo
        if has_requisites and all_chains:
            unique = sorted(all_chains)
            combo['values'] = tuple(unique)
            combo.config(state='readonly')
            combo.current(0)
            self._on_pharmacy_change()
            self.status_var.set(f'Завантажено мереж: {len(unique)}')
        elif has_requisites:
            # Requisites loaded but no chains found
            combo['values'] = ()
            combo.config(state='disabled')
            self.pharmacy_name_var.set('Мережі не знайдено в реквізитах')
            self.status_var.set('Реквізити завантажено, але мережі не знайдено')
        else:
            # No requisites loaded
            combo['values'] = ()
            combo.config(state='disabled')
            self.pharmacy_name_var.set('Спочатку оберіть реквізити')
            self.status_var.set('Реквізити не завантажені')

    def _on_pharmacy_change(self):
        pharmacy = self.pharmacy_name_var.get().strip()
        if pharmacy:
            lik = get_tma_auth_amount(pharmacy, True)
            dd = get_tma_auth_amount(pharmacy, False)
            self.generator_screen.tma_auth_var.set(f'ТМА: ЛІК {lik:.2f} / ДД {dd:.2f}')
        else:
            self.generator_screen.tma_auth_var.set('ТМА: виберіть мережу')

    # ---- Data Loading ----
    def _get_period_range(self):
        year = int(self.year_var.get())
        month = int(self.month_var.get()[:2])
        start = f'{year}-{month:02d}-01'
        if month == 12:
            end = f'{year + 1}-01-01'
        else:
            end = f'{year}-{month + 1:02d}-01'
        from datetime import timedelta
        end_date = datetime.strptime(end, '%Y-%m-%d') - timedelta(days=1)
        return start, end_date.strftime('%Y-%m-%d')

    def load_data(self):
        try:
            period = self._get_period_range()
        except ValueError as e:
            messagebox.showwarning('Попередження', str(e))
            return

        if self.loading:
            return

        if str(self.generator_screen.pharmacy_combo.cget('state')) == 'disabled':
            messagebox.showwarning('Попередження', 'Спочатку оберіть файли реквізитів та мережу.')
            return

        self.loading = True
        self.generator_screen.load_btn.set_loading(True)
        self.status_var.set(f'Завантаження даних за {period[0]} — {period[1]}...')

        selected = self.pharmacy_name_var.get().strip()

        def load():
            data = mhl_df = offtake_data = None
            data_error = mhl_error = offtake_error = None
            try:
                data = get_pharmacy_data(*period, chain_name=selected if selected else None)
            except DataLoadError as e:
                data_error = e
            except Exception as e:
                data_error = DataLoadError(f'Несподівана помилка: {e}')
            try:
                mhl_df = get_mhl_data(*period, chain_name=selected if selected else None)
            except DataLoadError as e:
                mhl_error = e
            except Exception as e:
                mhl_error = DataLoadError(f'Несподівана помилка MHL: {e}')
            try:
                offtake_data = get_tma_offtake_data(*period, chain_name=selected if selected else None)
            except DataLoadError as e:
                offtake_error = e
            except Exception as e:
                offtake_error = DataLoadError(f'Несподівана помилка offtake: {e}')

            self.root.after(0, lambda: self._data_loaded(data, mhl_df, offtake_data, period,
                                                          data_error, mhl_error, offtake_error))

        threading.Thread(target=load, daemon=True).start()

    def _data_loaded(self, data, mhl_df, offtake_data, period, data_error=None, mhl_error=None, offtake_error=None):
        self.loading = False
        self.generator_screen.load_btn.set_loading(False)
        self.df = data
        self.df_mhl = mhl_df
        self.df_tma_offtake = offtake_data

        has_pharm = data is not None and not data.empty
        has_mhl = mhl_df is not None and not mhl_df.empty

        if data_error:
            self.loaded_period = None
            self.status_var.set(f'Помилка: {data_error}')
        elif not has_pharm and not has_mhl:
            self.loaded_period = None
            self.status_var.set('Дані відсутні за цей період.')
        else:
            self.loaded_period = period
            lik_c, dd_c, unk_c = mhl_brand_counts(mhl_df)
            status = f'Звіт: {len(data) if has_pharm else 0} рядків'
            if mhl_error:
                status += f'; помилка MHL: {mhl_error}'
            else:
                unk_s = mhl_unknown_samples(mhl_df)
                status += f'; MHL: {len(mhl_df) if has_mhl else 0} рядків; ЛІК: {lik_c}; ДД: {dd_c}; невідомі: {unk_c}'
                if unk_s:
                    status += f'; приклади: {" | ".join(unk_s)}'
            self.status_var.set(status)

    # ---- Report Generation ----
    def _filtered_pharmacy_data(self):
        if self.df is None or self.df.empty:
            return pd.DataFrame(columns=['CHAIN_NAME', 'PHARMACY_NAME', 'BRAND', 'MERCH', 'Price'])
        selected = self.pharmacy_name_var.get().strip()
        if not selected:
            raise ValueError('Оберіть мережу.')
        if 'CHAIN_NAME' in self.df.columns:
            filtered = self.df[
                self.df['CHAIN_NAME'].fillna('').astype(str).str.strip().str.lower() == selected.lower()
            ]
        else:
            filtered = self.df[
                self.df['PHARMACY_NAME'].fillna('').astype(str).str.lower().str.contains(selected.lower())
            ]
        return filtered if not filtered.empty else self.df.iloc[0:0]

    def _filtered_mhl_data(self):
        if self.df_mhl is None or self.df_mhl.empty:
            return self.df_mhl
        selected = self.pharmacy_name_var.get().strip()
        if not selected:
            return self.df_mhl
        if 'CHAIN_NAME' in self.df_mhl.columns:
            filtered = self.df_mhl[
                self.df_mhl['CHAIN_NAME'].fillna('').astype(str).str.strip().str.lower() == selected.lower()
            ]
        else:
            return self.df_mhl.iloc[0:0]
        return filtered if not filtered.empty else self.df_mhl.iloc[0:0]

    def _selected_requisites(self):
        if (self.df_req_lik is None or self.df_req_lik.empty) and (self.df_req_dd is None or self.df_req_dd.empty):
            raise ValueError('Оберіть файли реквізитів для ЛІК та/або ДД!')
        return self.df_req_lik, self.df_req_dd

    def _get_preview_data(self):
        self._selected_requisites()
        period = self._get_period_range()
        if self.loaded_period != period:
            raise ValueError('Спочатку завантажте дані для вказаного періоду.')
        pharmacy_df = self._filtered_pharmacy_data()
        mhl_df = self._filtered_mhl_data()
        if (pharmacy_df is None or pharmacy_df.empty) and (mhl_df is None or mhl_df.empty):
            raise ValueError('Немає даних для цієї мережі.')
        report = build_report_dataframe(pharmacy_df)
        if (report is None or report.empty) and mhl_df is not None and not mhl_df.empty:
            report = pd.DataFrame({'Повідомлення': [f'Дані викладки відсутні. MHL: {len(mhl_df)} рядків']})
        return report

    def preview(self):
        try:
            report = self._get_preview_data()
        except (ValueError, KeyError) as e:
            messagebox.showwarning('Попередження', str(e))
            return

        win = tk.Toplevel(self.root)
        win.title('Попередній перегляд')
        win.geometry('900x500')
        win.configure(bg=t('bg'))

        tree = ThemedTreeview(win, show='headings')
        tree['columns'] = list(report.columns)
        for col in report.columns:
            tree.heading(col, text=col)
            tree.column(col, width=120, anchor='center')
        for row in report.head(200).itertuples(index=False):
            tree.insert('', 'end', values=[str(v) for v in row])

        vsb = ThemedScrollbar(win, orient='vertical', command=tree.yview)
        hsb = ThemedScrollbar(win, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        win.grid_rowconfigure(0, weight=1)
        win.grid_columnconfigure(0, weight=1)

        ThemedLabel(win, text=f'Показано {min(len(report), 200)} з {len(report)} рядків',
                    style='muted', font=FONT_SMALL).grid(row=2, column=0, sticky='w', padx=PAD_X, pady=8)

    def download(self):
        try:
            self._get_preview_data()
        except (ValueError, KeyError) as e:
            messagebox.showwarning('Попередження', str(e))
            return

        # Validate TMA auth
        pharmacy = self.pharmacy_name_var.get().strip()
        if pharmacy:
            lik = get_tma_auth_amount(pharmacy, True)
            dd = get_tma_auth_amount(pharmacy, False)
            if lik == 0 and dd == 0:
                if not messagebox.askyesno('Увага', f'Для "{pharmacy}" ТМА авторизація = 0.\nПродовжити?'):
                    return

        # Filename
        name = pharmacy or 'Мережа'
        safe = ''.join(c for c in name if c.isalnum() or c in ' _-').strip()
        default = f'{safe}_ЗВІТ+АКТ.xlsx'

        filename = filedialog.asksaveasfilename(
            title='Зберегти звіт як',
            initialdir=str(Path.cwd()),
            initialfile=default,
            defaultextension='.xlsx',
            filetypes=[('Excel', '*.xlsx')]
        )
        if not filename:
            return

        try:
            start, end = self._validate_period()
            df_req_lik, df_req_dd = self._selected_requisites()
            generate_excel_report(
                self._filtered_pharmacy_data(),
                df_req_lik, df_req_dd,
                filename,
                period_start=start, period_end=end,
                selected_pharmacy=pharmacy,
                mhl_df=self._filtered_mhl_data(),
                full_mhl_df=self.df_mhl,
                offtake_df=self.df_tma_offtake,
            )
            self.last_report_file = filename
            self.status_var.set(f'Звіт збережено: {Path(filename).name}')
            messagebox.showinfo('Успіх', f'Файл збережено:\n{filename}')
        except DataLoadError as e:
            messagebox.showerror('Помилка даних', str(e))
        except Exception as e:
            messagebox.showerror('Несподівана помилка', f'{type(e).__name__}: {e}')

    def open_last_report(self):
        if self.last_report_file and Path(self.last_report_file).exists():
            import subprocess, sys, os
            try:
                if sys.platform == 'win32':
                    os.startfile(self.last_report_file)
                elif sys.platform == 'darwin':
                    subprocess.run(['open', self.last_report_file])
                else:
                    subprocess.run(['xdg-open', self.last_report_file])
            except Exception as e:
                messagebox.showerror('Помилка', f'Не вдалося відкрити файл: {e}')
        else:
            messagebox.showinfo('Інфо', 'Файл звіту не знайдено. Спочатку згенеруйте звіт.')

    def _validate_period(self):
        """Validate and return period start/end strings."""
        year = int(self.year_var.get())
        month = int(self.month_var.get()[:2])
        start = f'{year}-{month:02d}-01'
        if month == 12:
            end = f'{year + 1}-01-01'
        else:
            end = f'{year}-{month + 1:02d}-01'
        from datetime import timedelta
        end_date = datetime.strptime(end, '%Y-%m-%d') - timedelta(days=1)
        return start, end_date.strftime('%Y-%m-%d')


# ============================================================
# ENTRY POINT
# ============================================================
def main():
    root = tk.Tk()
    app = ReportApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()