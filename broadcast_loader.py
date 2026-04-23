# ==============================================================================
# BROADCAST LOADER UTILITY — CONSOLIDATED
# ==============================================================================
#
#  Category → Script mapping:
#    1. SUCB & TCOMM / OPR STIFFNER / REACH LBR  →  broadcast_data
#    2. MUSCATINE BACKRESTS (Item# 1137862/63)    →  broadcast_data_mu
#    3. REACH OHG (Over Head Guards)              →  broadcast_data_reach_ohg
#
# ==============================================================================


# ==============================================================================
# SECTION 1 — DEPENDENCY CHECK & IMPORTS
# ==============================================================================

import importlib
import sys

import sys as _sys
_libraries = ['pandas', 'pymysql', 'logging', 'sqlalchemy', 'cryptography', 'tkinter', 'openpyxl']
if not getattr(_sys, 'frozen', False):   # skip auto-install when running as .exe
    for _lib in _libraries:
        try:
            importlib.import_module(_lib)
        except ImportError:
            import subprocess
            print(f"{_lib} not found — installing...")
            subprocess.check_call(['pip', 'install', _lib])

import tkinter as tk
from tkinter import ttk, filedialog
import pandas as pd
from sqlalchemy import create_engine, text


# ==============================================================================
# SECTION 2 — DATABASE CONFIGURATION
# ==============================================================================

_DB = {
    'username': 'nkondapally',
    'password': 'Limeade8CrispedEnhance!',
    'host':     '10.10.1.98',
    'port':     '3306',
    'database': 'Production',
}


def _get_engine():
    return create_engine(
        f"mysql+pymysql://{_DB['username']}:{_DB['password']}"
        f"@{_DB['host']}:{_DB['port']}/{_DB['database']}"
    )


def _read_file(path):
    """Read a CSV or Excel file into a DataFrame."""
    if path.endswith('.csv'):
        return pd.read_csv(path)
    elif path.endswith(('.xlsx', '.xls')):
        return pd.read_excel(path)
    raise ValueError("Unsupported file format. Please provide a CSV or Excel file.")


def _normalize_columns(data, replace_sequence_to_seq=False):
    """Apply standard column-name normalization."""
    data.columns = data.columns.str.strip()
    data.columns = data.columns.str.replace('#', '', regex=False)
    data.columns = data.columns.str.replace(' ', '_', regex=False)
    data.columns = data.columns.str.lower()
    if replace_sequence_to_seq:
        data.columns = data.columns.str.replace('sequence', 'seq', regex=False)
    data = data.dropna(how='all')
    data = data.map(lambda x: x.strip() if isinstance(x, str) else x)
    return data


# ==============================================================================
# SECTION 3 — SUCB & TCOMM / OPR STIFFNER / REACH LBR LOADER
#              Target table : broadcast_data
# ==============================================================================

def load_sucb_tcomm_reach_lbr(file_path):
    """
    Load broadcast data for SUCB & TCOMM, OPR STIFFNER, and REACH LBR
    into the 'broadcast_data' table.
    Deduplication key : work_order + item + raymond_po  (uniqid)
    """
    data = _read_file(file_path)
    data = _normalize_columns(data, replace_sequence_to_seq=True)

    selected_columns = [
        'cart_qty', 'broadcast_date', 'delivery_date', 'prime_location',
        'work_order', 'item', 'planner_family', 'seq', 'zero_level_item',
        'qty', 'raymond_po',
    ]
    selectedData = data[selected_columns].copy()
    selectedData['work_order']   = selectedData['work_order'].astype(int).astype(str)
    selectedData['raymond_po']   = selectedData['raymond_po'].astype(int).astype(str)
    selectedData['uniqid']       = (
        selectedData['work_order'] + '-' +
        selectedData['item'].astype(str) + '-' +
        selectedData['raymond_po']
    )

    engine = _get_engine()
    try:
        existing_ids = pd.read_sql('SELECT uniqid FROM broadcast_data', engine)['uniqid']
        selectedData = selectedData[~selectedData['uniqid'].isin(existing_ids)]
        if selectedData.empty:
            raise ValueError("No new records to load — all entries already exist in broadcast_data.")
        selectedData.to_sql('broadcast_data', engine, if_exists='append', index=False)
        print("\n*************************")
        print("  Load Successful !!!")
        print("*************************\n")
    finally:
        engine.dispose()


# ==============================================================================
# SECTION 4 — MUSCATINE BACKRESTS LOADER  (Item# 1137862 / 1137863)
#              Target table : broadcast_data_mu
# ==============================================================================

def load_muscatine_backrests(file_path):
    """
    Load broadcast data for Muscatine Backrests (Item# 1137862/63)
    into the 'broadcast_data_mu' table.
    Deduplication key : work_order + item + po  (uniqid)
    Note: uniqueness is checked against the broadcast_data table (source-of-record).
    """
    data = _read_file(file_path)
    data = _normalize_columns(data, replace_sequence_to_seq=False)

    selected_columns = [
        'supplier', 'delivery_date', 'prime_location', 'work_order',
        'item', 'planner_family', 'sequence', 'zero_level_item',
        'order_qty', 'rack', 'fas_build_date', 'po',
    ]
    selectedData = data[selected_columns].copy()
    selectedData['uniqid'] = (
        selectedData['work_order'].astype(str) + '-' +
        selectedData['item'].astype(str) + '-' +
        selectedData['po'].astype(str)
    )

    engine = _get_engine()
    try:
        existing_ids = pd.read_sql('SELECT uniqid FROM broadcast_data', engine)['uniqid']
        selectedData = selectedData[~selectedData['uniqid'].isin(existing_ids)]
        if selectedData.empty:
            raise ValueError("No new records to load — all entries already exist in broadcast_data.")
        selectedData.to_sql('broadcast_data_mu', engine, if_exists='append', index=False)
        print("\n*************************")
        print("  Load Successful !!!")
        print("*************************\n")
    finally:
        engine.dispose()


# ==============================================================================
# SECTION 5 — REACH OHG LOADER  (Reach Over Head Guards)
#              Target table : broadcast_data_reach_ohg
# ==============================================================================

def load_reach_ohg(file_path):
    """
    Load broadcast data for Reach Over Head Guards (OHG)
    into the 'broadcast_data_reach_ohg' table.

    Special processing applied:
      - Broadcast date set to the minimum date per raymond_po group
      - Parts classified as base / alteration / mesh based on description
      - Orders consolidated (1 base, up to 3 alteration, 1 mesh part per work_order)
      - Color assigned from base_part number
      - Validates each raymond_po has exactly 6 guards
    Deduplication key : work_order
    """
    data = _read_file(file_path)
    data = _normalize_columns(data, replace_sequence_to_seq=True)

    selected_columns = [
        'broadcast_date', 'delivery_date', 'prime_location', 'work_order',
        'item', 'description', 'planner_family', 'seq', 'zero_level_item',
        'qty', 'raymond_po',
    ]
    selectedData = data[selected_columns].copy()

    # -- Broadcast date → minimum date per raymond_po group --
    selectedData['broadcast_date'] = pd.to_datetime(selectedData['broadcast_date']).dt.date
    min_dates = selectedData.groupby('raymond_po')['broadcast_date'].min().reset_index()
    min_dates.rename(columns={'broadcast_date': 'min_broadcast_date'}, inplace=True)
    selectedData = selectedData.merge(min_dates, on='raymond_po', how='left')
    selectedData['broadcast_date'] = selectedData['min_broadcast_date']
    selectedData.drop(columns=['min_broadcast_date'], inplace=True)

    # -- Part classification --
    def classify_part(description):
        if 'screen' in description.lower():
            return 'mesh part'
        elif any(c.islower() for c in description):
            return 'alteration part'
        return 'base part'

    selectedData['part_type'] = selectedData['description'].apply(classify_part)

    # -- Order consolidation (1 base, 3 alteration, 1 mesh per work_order) --
    def consolidate_orders(group):
        def join_items(items, max_items=1):
            items = items.reset_index(drop=True)
            return [items.iloc[i] if i < len(items) else '' for i in range(max_items)]

        base_parts       = join_items(group.loc[group['part_type'] == 'base part',       'item'])
        alteration_parts = join_items(group.loc[group['part_type'] == 'alteration part', 'item'], max_items=3)
        mesh_parts       = join_items(group.loc[group['part_type'] == 'mesh part',       'item'])

        return pd.Series({
            'base_part':         base_parts[0]       if base_parts       else '',
            'alteration_part_1': alteration_parts[0],
            'alteration_part_2': alteration_parts[1],
            'alteration_part_3': alteration_parts[2],
            'mesh_part':         mesh_parts[0]       if mesh_parts       else '',
        })

    consolidated_data = selectedData.groupby('work_order').apply(consolidate_orders).reset_index()
    final_df = pd.merge(
        selectedData.drop(columns=['item', 'description', 'part_type']),
        consolidated_data, on='work_order', how='left'
    ).drop_duplicates('work_order')
    final_df['work_order'] = final_df['work_order'].astype(int).astype(str)

    # -- Color assignment based on base_part number --
    def assign_color(base_part):
        try:
            if '1068036' in base_part or '1187447' in base_part:
                if base_part[-3] != 'V':
                    return 'Raymond Black' if base_part[-3] == '0' else 'Toyota Gray'
                return 'Raymond Black'
            elif '1256912' in base_part:
                if base_part[-3] in ['0', '1']:
                    return 'Raymond Black'
                elif base_part[-3] in ['2', '3']:
                    return 'Toyota Gray'
        except Exception as e:
            raise Exception(f"Error processing base_part: {base_part}, Error: {e}")

    final_df['color'] = final_df['base_part'].apply(assign_color)

    # -- Validate each raymond_po has exactly 6 guards --
    def check_raymond_po_count(df):
        counts = df.groupby('raymond_po').size()
        bad_pos = counts[counts != 6]
        if not bad_pos.empty:
            raise Exception(
                f"The following PO#s do not have exactly 6 guards: {bad_pos.index.tolist()}"
            )

    check_raymond_po_count(final_df)

    engine = _get_engine()
    try:
        existing_ids = pd.read_sql(
            'SELECT work_order FROM broadcast_data_reach_ohg', engine
        )['work_order']
        final_df = final_df[~final_df['work_order'].isin(existing_ids)]
        if final_df.empty:
            raise ValueError("No new records to load — all work orders already exist in broadcast_data_reach_ohg.")
        final_df.to_sql('broadcast_data_reach_ohg', engine, if_exists='append', index=False)
        print("\n*************************")
        print("  Load Successful !!!")
        print("*************************\n")
    finally:
        engine.dispose()


# ==============================================================================
# SECTION 6 — USER INTERFACE
# ==============================================================================

class _ConsoleRedirector:
    """Forwards write calls to a tkinter Text widget with optional color tag."""

    def __init__(self, text_widget, tag=None):
        self._widget = text_widget
        self._tag    = tag

    def write(self, message):
        self._widget.config(state='normal')
        if self._tag:
            self._widget.insert(tk.END, message, self._tag)
        else:
            self._widget.insert(tk.END, message)
        self._widget.see(tk.END)
        self._widget.config(state='disabled')

    def flush(self):
        pass


def _build_ui():
    from datetime import datetime

    # ------------------------------------------------------------------ root
    root = tk.Tk()
    root.title("Broadcast Loader Utility")
    root.geometry("1020x900")
    root.configure(bg='#f0f2f5')
    root.resizable(True, True)

    # Vars — must be after Tk()
    loader_file = tk.StringVar()
    loader_cat  = tk.IntVar(value=1)
    editor_cat  = tk.IntVar(value=1)
    editor_po   = tk.StringVar()

    # ------------------------------------------------------------------ ttk styles
    style = ttk.Style()
    style.theme_use('clam')
    style.configure("BL.Treeview",
                    background='#ffffff', foreground='#333333',
                    fieldbackground='#ffffff', rowheight=24,
                    font=("Segoe UI", 9))
    style.configure("BL.Treeview.Heading",
                    background='#e8eaf0', foreground='#333333',
                    font=("Segoe UI", 9, "bold"))
    style.map("BL.Treeview", background=[('selected', '#cce0ff')])
    style.configure("TNotebook", background='#f0f2f5', borderwidth=0)
    style.configure("TNotebook.Tab",
                    font=("Segoe UI", 10), padding=[18, 8],
                    background='#d0d5e8', foreground='#555555')
    style.map("TNotebook.Tab",
              background=[('selected', '#0d3b6e'), ('active', '#b0b8d8')],
              foreground=[('selected', '#ffffff'), ('active', '#222222')],
              font=[('selected', ("Segoe UI", 10, "bold"))])

    # ------------------------------------------------------------------ helpers
    def _ts():
        return datetime.now().strftime("%H:%M:%S")

    def _log(msg, tag=None):
        console.config(state='normal')
        console.insert(tk.END, f"[{_ts()}] {msg}\n", tag or '')
        console.see(tk.END)
        console.config(state='disabled')

    # ------------------------------------------------------------------ shared: category card builder
    _CATEGORIES = [
        (1, "SUCB & TCOMM / OPR STIFFNER / REACH LBR",
            "Standard broadcast format\n(table: broadcast_data)"),
        (2, "MUSCATINE BACKRESTS  (1137862/63)",
            "Muscatine backrests format\n(table: broadcast_data_mu)"),
        (3, "REACH OHG",
            "Reach Over Head Guards format\n(table: broadcast_data_reach_ohg)"),
    ]

    def _build_category_cards(parent, cat_var, store):
        tk.Label(parent, text="Category",
                 font=("Segoe UI", 10, "bold"), bg='#ffffff', fg='#222222'
                 ).pack(anchor='w', padx=20, pady=(18, 10))

        row_frame = tk.Frame(parent, bg='#ffffff')
        row_frame.pack(fill='x', padx=20, pady=(0, 4))

        def _refresh():
            sel = cat_var.get()
            for v, (o, inn, rb, dl) in store.items():
                if v == sel:
                    o.config(highlightbackground='#0078d4', highlightthickness=2)
                    inn.config(bg='#e8f2ff'); rb.config(bg='#e8f2ff'); dl.config(bg='#e8f2ff')
                else:
                    o.config(highlightbackground='#cccccc', highlightthickness=1)
                    inn.config(bg='#ffffff'); rb.config(bg='#ffffff'); dl.config(bg='#ffffff')

        for col_idx, (val, title, desc_text) in enumerate(_CATEGORIES):
            outer = tk.Frame(row_frame, bg='#ffffff', cursor='hand2',
                             highlightbackground='#cccccc', highlightthickness=1)
            outer.grid(row=0, column=col_idx, padx=(0, 10), sticky='nsew')
            row_frame.columnconfigure(col_idx, weight=1)

            inner = tk.Frame(outer, bg='#ffffff')
            inner.pack(fill='both', padx=10, pady=10)

            rb = tk.Radiobutton(inner, text=f"  {title}", variable=cat_var, value=val,
                                font=("Segoe UI", 9, "bold"), bg='#ffffff', fg='#222222',
                                selectcolor='#e8f2ff', activebackground='#ffffff',
                                relief='flat', bd=0, anchor='w', command=_refresh)
            rb.pack(anchor='w', fill='x')

            dl = tk.Label(inner, text=desc_text, font=("Segoe UI", 8),
                          bg='#ffffff', fg='#666666', justify='left')
            dl.pack(anchor='w', padx=(22, 0), pady=(2, 0))

            store[val] = (outer, inner, rb, dl)

            def _make_sel(v, ref=_refresh):
                def _sel(e=None):
                    cat_var.set(v); ref()
                return _sel
            for w in (outer, inner, dl):
                w.bind('<Button-1>', _make_sel(val))

        _refresh()

    # ------------------------------------------------------------------ header
    header = tk.Frame(root, bg='#0d3b6e')
    header.pack(fill='x')
    tk.Label(header, text="Broadcast Loader Utility",
             font=("Segoe UI", 17, "bold"), bg='#0d3b6e', fg='#ffffff'
             ).pack(anchor='w', padx=22, pady=(14, 2))
    tk.Label(header, text="Broadcast Data Management System",
             font=("Segoe UI", 9), bg='#0d3b6e', fg='#7fb3d3'
             ).pack(anchor='w', padx=22, pady=(0, 12))

    # ------------------------------------------------------------------ notebook
    nb = ttk.Notebook(root)
    nb.pack(fill='both', expand=True, padx=20, pady=(12, 0))

    tab_loader    = tk.Frame(nb, bg='#f0f2f5')
    tab_editor    = tk.Frame(nb, bg='#f0f2f5')
    tab_converter = tk.Frame(nb, bg='#f0f2f5')
    nb.add(tab_loader,    text='   Loader   ')
    nb.add(tab_editor,    text='   Editor   ')
    nb.add(tab_converter, text='   Converter   ')

    # ==================================================================
    # TAB 1 — LOADER
    # ==================================================================

    l_card = tk.Frame(tab_loader, bg='#ffffff', bd=1, relief='solid')
    l_card.pack(fill='x', pady=(12, 0))

    l_card_store = {}
    _build_category_cards(l_card, loader_cat, l_card_store)

    tk.Frame(l_card, height=1, bg='#e8e8e8').pack(fill='x', padx=20, pady=(14, 0))

    tk.Label(l_card, text="Select Broadcast File",
             font=("Segoe UI", 10, "bold"), bg='#ffffff', fg='#222222'
             ).pack(anchor='w', padx=20, pady=(14, 6))

    file_row = tk.Frame(l_card, bg='#ffffff')
    file_row.pack(fill='x', padx=20, pady=(0, 18))

    tk.Entry(file_row, textvariable=loader_file,
             font=("Segoe UI", 10), bg='#f4f4f4', fg='#333333',
             relief='solid', bd=1, readonlybackground='#f4f4f4', state='readonly'
             ).pack(side='left', fill='x', expand=True, ipady=5)

    def browse_file():
        path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx"), ("CSV Files", "*.csv")])
        if path:
            loader_file.set(path)
            _load_preview(path)

    def _load_preview(path):
        try:
            df = pd.read_excel(path) if path.endswith('.xlsx') else pd.read_csv(path)
        except Exception as exc:
            _log(f"Preview error: {exc}", 'error'); return
        preview_tree.config(columns=list(df.columns), show='headings')
        col_w = max(80, 900 // max(len(df.columns), 1))
        for col in df.columns:
            preview_tree.heading(col, text=col)
            preview_tree.column(col, width=col_w, minwidth=60)
        for r in preview_tree.get_children():
            preview_tree.delete(r)
        for _, row in df.iterrows():
            preview_tree.insert('', tk.END, values=tuple(row))

    def loader_clear():
        for r in preview_tree.get_children():
            preview_tree.delete(r)
        loader_file.set('')
        preview_tree.config(columns=[], show='headings')
        console.config(state='normal')
        console.delete('1.0', tk.END)
        console.config(state='disabled')
        _log("Cleared.")

    def do_load():
        path = loader_file.get()
        if not path:
            _log("No file selected — browse and select a file first.", 'error'); return
        cat = loader_cat.get()
        LOADERS = {
            1: ("SUCB & TCOMM / OPR STIFFNER / REACH LBR", load_sucb_tcomm_reach_lbr),
            2: ("MUSCATINE BACKRESTS (1137862/63)",          load_muscatine_backrests),
            3: ("REACH OHG (Over Head Guards)",              load_reach_ohg),
        }
        label, fn = LOADERS[cat]
        _log(f"Starting load — {label}")
        _log(f"File: {path}")
        try:
            fn(path)
        except Exception as exc:
            _log(f"Load failed: {exc}", 'error')

    tk.Button(file_row, text="  Browse...  ", font=("Segoe UI", 10),
              bg='#0078d4', fg='#ffffff', activebackground='#106ebe',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=browse_file).pack(side='left', padx=(8, 0))
    tk.Button(file_row, text="  Load Data  ", font=("Segoe UI", 10, "bold"),
              bg='#2e7d32', fg='#ffffff', activebackground='#388e3c',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=do_load).pack(side='left', padx=(8, 0))
    tk.Button(file_row, text="  Clear  ", font=("Segoe UI", 10),
              bg='#e0e0e0', fg='#333333', activebackground='#cccccc',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=loader_clear).pack(side='left', padx=(8, 0))

    # Loader — file preview treeview
    prev_outer = tk.Frame(tab_loader, bg='#ffffff', bd=1, relief='solid')
    prev_outer.pack(fill='both', expand=True, pady=(10, 0))

    prev_hdr = tk.Frame(prev_outer, bg='#f0f2f5')
    prev_hdr.pack(fill='x')
    tk.Label(prev_hdr, text="File Preview",
             font=("Segoe UI", 9, "bold"), bg='#f0f2f5', fg='#555555'
             ).pack(anchor='w', padx=12, pady=(6, 4))

    p_vsb = ttk.Scrollbar(prev_outer, orient='vertical')
    p_vsb.pack(side='right', fill='y')
    p_hsb = ttk.Scrollbar(prev_outer, orient='horizontal')
    p_hsb.pack(side='bottom', fill='x')
    preview_tree = ttk.Treeview(prev_outer, style="BL.Treeview",
                                yscrollcommand=p_vsb.set, xscrollcommand=p_hsb.set)
    preview_tree.pack(fill='both', expand=True)
    p_vsb.config(command=preview_tree.yview)
    p_hsb.config(command=preview_tree.xview)

    # ==================================================================
    # TAB 2 — EDITOR
    # ==================================================================

    _TABLE_MAP = {
        1: ('broadcast_data',           'raymond_po'),
        2: ('broadcast_data_mu',        'po'),
        3: ('broadcast_data_reach_ohg', 'raymond_po'),
    }
    _edit_cols     = []          # column names for current result set
    _edit_original = {}          # iid -> dict of original values
    _active_entry  = [None]      # holds the floating entry widget

    e_card = tk.Frame(tab_editor, bg='#ffffff', bd=1, relief='solid')
    e_card.pack(fill='x', pady=(12, 0))

    e_card_store = {}
    _build_category_cards(e_card, editor_cat, e_card_store)

    tk.Frame(e_card, height=1, bg='#e8e8e8').pack(fill='x', padx=20, pady=(14, 0))

    tk.Label(e_card, text="Search by PO Number",
             font=("Segoe UI", 10, "bold"), bg='#ffffff', fg='#222222'
             ).pack(anchor='w', padx=20, pady=(14, 6))

    po_row = tk.Frame(e_card, bg='#ffffff')
    po_row.pack(fill='x', padx=20, pady=(0, 18))

    tk.Entry(po_row, textvariable=editor_po,
             font=("Segoe UI", 10), bg='#f4f4f4', fg='#333333',
             relief='solid', bd=1
             ).pack(side='left', fill='x', expand=True, ipady=5)

    def do_search():
        po_val = editor_po.get().strip()
        if not po_val:
            _log("Enter a PO number to search.", 'error'); return
        cat = editor_cat.get()
        table, po_col = _TABLE_MAP[cat]
        try:
            engine = _get_engine()
            df = pd.read_sql(
                text(f"SELECT * FROM `{table}` WHERE `{po_col}` = :po"),
                engine, params={'po': po_val})
            engine.dispose()
        except Exception as exc:
            _log(f"Search failed: {exc}", 'error'); return
        if df.empty:
            _log(f"No records found in {table} where {po_col} = '{po_val}'", 'error'); return
        _log(f"Found {len(df)} record(s) in {table} for {po_col} = '{po_val}'")

        _edit_cols.clear(); _edit_cols.extend(df.columns.tolist())
        _edit_original.clear()
        edit_tree.config(columns=_edit_cols, show='headings')
        col_w = max(90, 950 // max(len(_edit_cols), 1))
        for col in _edit_cols:
            edit_tree.heading(col, text=col)
            edit_tree.column(col, width=col_w, minwidth=60)
        for r in edit_tree.get_children():
            edit_tree.delete(r)
        for _, row in df.iterrows():
            vals = tuple('' if v is None else str(v) for v in row)
            iid = edit_tree.insert('', tk.END, values=vals)
            _edit_original[iid] = dict(zip(_edit_cols, vals))

    def do_save():
        cat = editor_cat.get()
        table, _ = _TABLE_MAP[cat]
        pk_col = next((c for c in ('id', 'uniqid', 'work_order') if c in _edit_cols), None)
        if not pk_col:
            _log("Cannot find a primary key column to update — aborting.", 'error'); return

        engine = _get_engine()
        updated = 0
        try:
            with engine.begin() as conn:
                for iid in edit_tree.get_children():
                    cur  = dict(zip(_edit_cols, edit_tree.item(iid, 'values')))
                    orig = _edit_original.get(iid, {})
                    diff = {k: v for k, v in cur.items()
                            if v != orig.get(k) and k != pk_col}
                    if not diff:
                        continue
                    params = {f"v{i}": v for i, v in enumerate(diff.values())}
                    params['pk'] = cur[pk_col]
                    set_clause = ', '.join(
                        f"`{k}` = :v{i}" for i, k in enumerate(diff))
                    conn.execute(
                        text(f"UPDATE `{table}` SET {set_clause} WHERE `{pk_col}` = :pk"),
                        params)
                    _edit_original[iid] = cur   # refresh baseline
                    updated += 1
        except Exception as exc:
            _log(f"Save error: {exc}", 'error')
        finally:
            engine.dispose()
        _log(f"Saved {updated} changed row(s) to `{table}`." if updated
             else "No changes detected — nothing saved.")

    def _on_double_click(event):
        region = edit_tree.identify_region(event.x, event.y)
        if region != 'cell':
            return
        col_id = edit_tree.identify_column(event.x)
        row_id = edit_tree.identify_row(event.y)
        if not row_id or not _edit_cols:
            return
        col_index = int(col_id.lstrip('#')) - 1
        if _edit_cols[col_index] in ('id', 'uniqid'):
            return   # PK columns are read-only
        bbox = edit_tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, w, h = bbox
        cur_val = edit_tree.item(row_id, 'values')[col_index]

        if _active_entry[0]:
            _active_entry[0].destroy()

        evar = tk.StringVar(value=cur_val)
        entry = tk.Entry(edit_tree, textvariable=evar,
                         font=("Segoe UI", 9), relief='solid', bd=1,
                         bg='#fffde7', fg='#333333')
        entry.place(x=x, y=y, width=w, height=h)
        entry.focus_set()
        entry.select_range(0, tk.END)
        _active_entry[0] = entry

        def _commit(e=None):
            vals = list(edit_tree.item(row_id, 'values'))
            vals[col_index] = evar.get()
            edit_tree.item(row_id, values=vals)
            entry.destroy(); _active_entry[0] = None

        def _cancel(e=None):
            entry.destroy(); _active_entry[0] = None

        entry.bind('<Return>', _commit)
        entry.bind('<Tab>',    _commit)
        entry.bind('<Escape>', _cancel)
        entry.bind('<FocusOut>', _commit)

    tk.Button(po_row, text="  Search  ", font=("Segoe UI", 10),
              bg='#0078d4', fg='#ffffff', activebackground='#106ebe',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=do_search).pack(side='left', padx=(8, 0))
    tk.Button(po_row, text="  Save Changes  ", font=("Segoe UI", 10, "bold"),
              bg='#2e7d32', fg='#ffffff', activebackground='#388e3c',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=do_save).pack(side='left', padx=(8, 0))

    # Editor — results treeview
    edit_outer = tk.Frame(tab_editor, bg='#ffffff', bd=1, relief='solid')
    edit_outer.pack(fill='both', expand=True, pady=(10, 0))

    e_hdr = tk.Frame(edit_outer, bg='#f0f2f5')
    e_hdr.pack(fill='x')
    tk.Label(e_hdr, text="Query Results   (double-click any cell to edit)",
             font=("Segoe UI", 9, "bold"), bg='#f0f2f5', fg='#555555'
             ).pack(anchor='w', padx=12, pady=(6, 4))

    e_vsb = ttk.Scrollbar(edit_outer, orient='vertical')
    e_vsb.pack(side='right', fill='y')
    e_hsb = ttk.Scrollbar(edit_outer, orient='horizontal')
    e_hsb.pack(side='bottom', fill='x')
    edit_tree = ttk.Treeview(edit_outer, style="BL.Treeview",
                             yscrollcommand=e_vsb.set, xscrollcommand=e_hsb.set)
    edit_tree.pack(fill='both', expand=True)
    e_vsb.config(command=edit_tree.yview)
    e_hsb.config(command=edit_tree.xview)
    edit_tree.bind('<Double-1>', _on_double_click)

    # ==================================================================
    # TAB 3 — CONVERTER
    # ==================================================================

    conv_file   = tk.StringVar()
    _conv_df    = [None]   # holds the processed DataFrame

    conv_card = tk.Frame(tab_converter, bg='#ffffff', bd=1, relief='solid')
    conv_card.pack(fill='x', pady=(12, 0))

    tk.Label(conv_card, text="Select Input File",
             font=("Segoe UI", 10, "bold"), bg='#ffffff', fg='#222222'
             ).pack(anchor='w', padx=20, pady=(18, 6))

    conv_file_row = tk.Frame(conv_card, bg='#ffffff')
    conv_file_row.pack(fill='x', padx=20, pady=(0, 18))

    tk.Entry(conv_file_row, textvariable=conv_file,
             font=("Segoe UI", 10), bg='#f4f4f4', fg='#333333',
             relief='solid', bd=1, readonlybackground='#f4f4f4', state='readonly'
             ).pack(side='left', fill='x', expand=True, ipady=5)

    def _conv_process(path):
        df = pd.read_excel(path) if path.endswith(('.xlsx', '.xls')) else pd.read_csv(path)

        df.columns = df.columns.str.strip()
        df.columns = df.columns.str.replace('#', '', regex=False)
        df.columns = df.columns.str.replace(' ', '_', regex=False)
        df.columns = df.columns.str.lower()
        df.columns = df.columns.str.replace('sequence', 'seq', regex=False)
        df = df.dropna(how='all')
        df = df.map(lambda x: x.strip() if isinstance(x, str) else x)

        df_required = df[['delivery_date', 'item', 'qty', 'raymond_po']]
        aggregated_df = (
            df_required
            .groupby(['delivery_date', 'raymond_po', 'item'], as_index=False)
            .agg({'qty': 'sum'})
        )
        aggregated_df['delivery_date'] = pd.to_datetime(aggregated_df['delivery_date']).dt.date
        result1 = aggregated_df.copy()
        result1['Processed_For'] = 'SO Utility'
        return result1

    def conv_browse():
        path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("CSV Files", "*.csv"),
                       ("All supported", "*.xlsx *.xls *.csv")])
        if not path:
            return
        conv_file.set(path)
        try:
            result = _conv_process(path)
            _conv_df[0] = result
            # populate preview
            conv_tree.config(columns=list(result.columns), show='headings')
            col_w = max(80, 900 // max(len(result.columns), 1))
            for col in result.columns:
                conv_tree.heading(col, text=col)
                conv_tree.column(col, width=col_w, minwidth=60)
            for r in conv_tree.get_children():
                conv_tree.delete(r)
            for _, row in result.iterrows():
                conv_tree.insert('', tk.END, values=tuple(row))

            # populate summary panel
            for r in summ_tree.get_children():
                summ_tree.delete(r)
            summary = result.groupby('item', as_index=False)['qty'].sum().sort_values('qty', ascending=False)
            for _, row in summary.iterrows():
                summ_tree.insert('', tk.END, values=(row['item'], int(row['qty'])))
            grand_total = int(result['qty'].sum())
            summ_total_lbl.config(text=f"Grand Total: {grand_total:,}")

            _log(f"Converter: loaded and processed '{path.split('/')[-1]}' — {len(result)} rows, {len(summary)} unique items.")
        except Exception as exc:
            _conv_df[0] = None
            _log(f"Converter error: {exc}", 'error')

    def conv_save():
        if _conv_df[0] is None:
            _log("No converted data to save — browse and load a file first.", 'error')
            return
        import os
        src = conv_file.get()
        stem = os.path.splitext(os.path.basename(src))[0]
        init_dir = os.path.dirname(src)
        save_path = filedialog.asksaveasfilename(
            initialdir=init_dir,
            initialfile=f"{stem}_converted",
            defaultextension='.xlsx',
            filetypes=[("Excel File", "*.xlsx"), ("CSV File", "*.csv")])
        if not save_path:
            return
        try:
            if save_path.endswith('.csv'):
                _conv_df[0].to_csv(save_path, index=False)
            else:
                _conv_df[0].to_excel(save_path, index=False)
            _log(f"Converter: file saved → {save_path}")
        except Exception as exc:
            _log(f"Converter save error: {exc}", 'error')

    def conv_clear():
        conv_file.set('')
        _conv_df[0] = None
        conv_tree.config(columns=[], show='headings')
        for r in conv_tree.get_children():
            conv_tree.delete(r)
        for r in summ_tree.get_children():
            summ_tree.delete(r)
        summ_total_lbl.config(text="")
        _log("Converter: cleared.")

    tk.Button(conv_file_row, text="  Browse...  ", font=("Segoe UI", 10),
              bg='#0078d4', fg='#ffffff', activebackground='#106ebe',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=conv_browse).pack(side='left', padx=(8, 0))
    tk.Button(conv_file_row, text="  Save  ", font=("Segoe UI", 10, "bold"),
              bg='#2e7d32', fg='#ffffff', activebackground='#388e3c',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=conv_save).pack(side='left', padx=(8, 0))
    tk.Button(conv_file_row, text="  Clear  ", font=("Segoe UI", 10),
              bg='#e0e0e0', fg='#333333', activebackground='#cccccc',
              relief='flat', bd=0, cursor='hand2', padx=10, pady=6,
              command=conv_clear).pack(side='left', padx=(8, 0))

    # Converter — side-by-side: full preview (left) + item summary (right)
    conv_paned = ttk.PanedWindow(tab_converter, orient='horizontal')
    conv_paned.pack(fill='both', expand=True, pady=(10, 0))

    # ── Left pane: full converted output ──
    conv_outer = tk.Frame(conv_paned, bg='#ffffff', bd=1, relief='solid')
    conv_paned.add(conv_outer, weight=3)

    conv_hdr = tk.Frame(conv_outer, bg='#f0f2f5')
    conv_hdr.pack(fill='x')
    tk.Label(conv_hdr, text="Converted Output Preview",
             font=("Segoe UI", 9, "bold"), bg='#f0f2f5', fg='#555555'
             ).pack(anchor='w', padx=12, pady=(6, 4))

    c_vsb = ttk.Scrollbar(conv_outer, orient='vertical')
    c_vsb.pack(side='right', fill='y')
    c_hsb = ttk.Scrollbar(conv_outer, orient='horizontal')
    c_hsb.pack(side='bottom', fill='x')
    conv_tree = ttk.Treeview(conv_outer, style="BL.Treeview",
                             yscrollcommand=c_vsb.set, xscrollcommand=c_hsb.set)
    conv_tree.pack(fill='both', expand=True)
    c_vsb.config(command=conv_tree.yview)
    c_hsb.config(command=conv_tree.xview)

    # ── Right pane: summary grouped by item ──
    summ_outer = tk.Frame(conv_paned, bg='#ffffff', bd=1, relief='solid')
    conv_paned.add(summ_outer, weight=1)

    summ_hdr = tk.Frame(summ_outer, bg='#f0f2f5')
    summ_hdr.pack(fill='x')
    tk.Label(summ_hdr, text="Summary by Item",
             font=("Segoe UI", 9, "bold"), bg='#f0f2f5', fg='#555555'
             ).pack(side='left', padx=12, pady=(6, 4))
    summ_total_lbl = tk.Label(summ_hdr, text="",
                              font=("Segoe UI", 9), bg='#f0f2f5', fg='#0d3b6e')
    summ_total_lbl.pack(side='right', padx=12, pady=(6, 4))

    s_vsb = ttk.Scrollbar(summ_outer, orient='vertical')
    s_vsb.pack(side='right', fill='y')
    summ_tree = ttk.Treeview(summ_outer, style="BL.Treeview",
                             columns=('item', 'qty'), show='headings',
                             yscrollcommand=s_vsb.set)
    _summ_sort = {'col': 'qty', 'asc': False}   # default: qty descending

    def _sort_summary(col):
        if _summ_sort['col'] == col:
            _summ_sort['asc'] = not _summ_sort['asc']
        else:
            _summ_sort['col'] = col
            _summ_sort['asc'] = True
        asc = _summ_sort['asc']
        arrow = ' ▲' if asc else ' ▼'
        summ_tree.heading('item', text='Item'      + (arrow if col == 'item' else ''))
        summ_tree.heading('qty',  text='Total Qty' + (arrow if col == 'qty'  else ''))
        rows = [(summ_tree.set(iid, 'item'), int(summ_tree.set(iid, 'qty')), iid)
                for iid in summ_tree.get_children()]
        rows.sort(key=lambda r: r[0] if col == 'item' else r[1], reverse=not asc)
        for i, (_, _, iid) in enumerate(rows):
            summ_tree.move(iid, '', i)

    summ_tree.heading('item', text='Item',      command=lambda: _sort_summary('item'))
    summ_tree.heading('qty',  text='Total Qty ▼', command=lambda: _sort_summary('qty'))
    summ_tree.column('item', width=140, minwidth=100)
    summ_tree.column('qty',  width=80,  minwidth=60, anchor='e')
    summ_tree.pack(fill='both', expand=True)
    s_vsb.config(command=summ_tree.yview)

    # ==================================================================
    # SHARED OUTPUT LOG  (below notebook, always visible)
    # ==================================================================

    log_outer = tk.Frame(root, bg='#1e1e1e')
    log_outer.pack(fill='x', padx=20, pady=(8, 0))

    log_titlebar = tk.Frame(log_outer, bg='#2d2d2d')
    log_titlebar.pack(fill='x')
    tk.Label(log_titlebar, text="• Output Log",
             font=("Segoe UI", 9, "bold"), bg='#2d2d2d', fg='#aaaaaa'
             ).pack(anchor='w', padx=10, pady=5)

    console = tk.Text(log_outer, height=7, font=("Consolas", 10),
                      bg='#1e1e1e', fg='#d4d4d4', insertbackground='white',
                      relief='flat', state='disabled', wrap='word',
                      padx=10, pady=8)
    console.tag_configure('error', foreground='#f48771')
    console.pack(fill='x')

    # ------------------------------------------------------------------ footer
    tk.Label(root, text="Broadcast Loader Utility  ·  Internal Tool",
             font=("Segoe UI", 8), bg='#f0f2f5', fg='#999999'
             ).pack(pady=(6, 8))

    # ------------------------------------------------------------------ redirect stdout/stderr
    sys.stdout = _ConsoleRedirector(console)
    sys.stderr = _ConsoleRedirector(console, tag='error')

    _log("Ready — select a category and a file, then click Load Data.")

    root.mainloop()


# ==============================================================================
# ENTRY POINT
# ==============================================================================

if __name__ == '__main__':
    try:
        _build_ui()
    except Exception as _e:
        # Restore real stderr before printing so the message is always visible
        sys.stderr = sys.__stderr__
        print(f"Fatal error: {_e}", file=sys.stderr)
