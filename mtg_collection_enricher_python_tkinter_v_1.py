#!/usr/bin/env python3
"""
MTG Collection Enricher — v1.0
Cross‑platform, lightweight GUI app to load a table (CSV/Excel/Google Sheets),
fetch missing card info from public sources (Scryfall now; pluggable providers),
highlight proposed changes, and save back to CSV/Excel/Google Sheets.

Design choices based on user requirements:
- Cross‑platform: Python 3.9+ with Tkinter (stdlib), ttk for GUI, no heavy frameworks.
- Fast/light: Tkinter + virtualized table loading (paged viewport) for up to ~50k rows.
- Sources: Scryfall public API implemented; provider interface for LigaMagic/others.
  NOTE: LigaMagic connector left as a stub pending a public API endpoint.
- Identity key for lookups: name + set (set code). No extras/variants handling.
- Never overwrite existing cell values automatically. The app only proposes updates
  and lets the user apply per‑row or bulk.
- Name column is protected (cannot be edited/overwritten by enrichment).
- No persistent cache across sessions (cleared on exit). In‑memory request cache
  speeds up a single run.
- English UI with system theme option.
- Autosave backups (timestamped) on each manual save.

Install deps:
    pip install pandas requests gspread google-auth

Run:
    python mtg_collection_enricher.py

Google Sheets setup (optional, for read/write):
- Create a Service Account in Google Cloud; download JSON key.
- Share your target spreadsheet with the service account email (Editor access).
- In the app, choose "Google Sheets" as source/destination, paste Sheet ID,
  Worksheet name, and select the JSON key file.

Limitations / TODOs:
- LigaMagic/MTGGoldfish: add only if/when public APIs are available or if
  website ToS explicitly allows programmatic access.
- Very large sheets (>50k): table view is paged but filtering/sorting on massive
  dataframes may still be slow; consider arrow/pyarrow for future versions.
- Multi‑faced/variants are intentionally out of scope per requirements.
"""

from __future__ import annotations
import os
import sys
import csv
import io
import json
import time
import math
import queue
import threading
from datetime import datetime
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Any, Tuple, Callable

import pandas as pd
import requests

# Google Sheets (optional)
try:
    import gspread
    from google.oauth2.service_account import Credentials
except Exception:  # keep app runnable without GS deps
    gspread = None
    Credentials = None

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

APP_TITLE = "MTG Collection Enricher"
VERSION = "1.0"

# --------------------------- Providers ---------------------------

class Provider:
    name: str = "provider"
    def fetch(self, card_name: str, set_code: Optional[str]) -> Dict[str, Any]:
        raise NotImplementedError

class ScryfallProvider(Provider):
    name = "Scryfall"
    BASE = "https://api.scryfall.com/cards/named"

    COMMON_FIELDS = [
        "name", "set", "set_name", "collector_number", "rarity",
        "type_line", "oracle_text", "mana_cost", "cmc", "colors",
        "color_identity", "edhrec_rank", "released_at",
        # nested mappings
        "image_uris.normal", "legalities.modern", "legalities.commander",
    ]

    def __init__(self, session: Optional[requests.Session] = None):
        self.sess = session or requests.Session()

    def _named(self, exact: str, set_code: Optional[str]) -> Optional[Dict[str, Any]]:
        params = {"exact": exact}
        if set_code:
            params["set"] = set_code
        r = self.sess.get(self.BASE, params=params, timeout=15)
        if r.status_code != 200:
            return None
        return r.json()

    def fetch(self, card_name: str, set_code: Optional[str]) -> Dict[str, Any]:
        data = self._named(card_name, set_code)
        if not data:
            return {}
        def pick(path: str, obj: Dict[str, Any]):
            cur = obj
            for p in path.split('.'):
                if not isinstance(cur, dict) or p not in cur:
                    return None
                cur = cur[p]
            return cur
        out: Dict[str, Any] = {}
        for f in self.COMMON_FIELDS:
            out[f] = pick(f, data) if "." in f else data.get(f)
        # normalize some values
        if isinstance(out.get("colors"), list):
            out["colors"] = ",".join(out["colors"])  # e.g., "G,R"
        if isinstance(out.get("color_identity"), list):
            out["color_identity"] = ",".join(out["color_identity"])  # e.g., "G,R"
        return out

class LigaMagicProvider(Provider):
    name = "LigaMagic (priority)"
    def fetch(self, card_name: str, set_code: Optional[str]) -> Dict[str, Any]:
        # Placeholder: implement only if a public API endpoint is available.
        # Returning empty keeps pipeline legal & non-scraping by default.
        return {}

# --------------------------- Data I/O ---------------------------

@dataclass
class SourceConfig:
    kind: str  # 'csv', 'excel', 'gsheets'
    path: Optional[str] = None
    excel_sheet: Optional[str] = None
    gsheets_id: Optional[str] = None
    gsheets_worksheet: Optional[str] = None
    gsheets_keyfile: Optional[str] = None

@dataclass
class DestinationConfig:
    kind: str  # 'csv', 'excel', 'gsheets'
    path: Optional[str] = None
    excel_sheet: Optional[str] = None
    gsheets_id: Optional[str] = None
    gsheets_worksheet: Optional[str] = None
    gsheets_keyfile: Optional[str] = None

# Simple Google Sheets helpers

def _gs_client(keyfile: str):
    scopes = [
        'https://www.googleapis.com/auth/spreadsheets',
        'https://www.googleapis.com/auth/drive'
    ]
    creds = Credentials.from_service_account_file(keyfile, scopes=scopes)
    return gspread.authorize(creds)


def read_table(src: SourceConfig) -> pd.DataFrame:
    if src.kind == 'csv':
        return pd.read_csv(src.path)
    elif src.kind == 'excel':
        return pd.read_excel(src.path, sheet_name=src.excel_sheet or 0)
    elif src.kind == 'gsheets':
        if gspread is None:
            raise RuntimeError("gspread/google-auth not installed")
        gc = _gs_client(src.gsheets_keyfile)
        sh = gc.open_by_key(src.gsheets_id)
        ws = sh.worksheet(src.gsheets_worksheet or sh.sheet1.title)
        rows = ws.get_all_values()
        if not rows:
            return pd.DataFrame()
        header, *data = rows
        return pd.DataFrame(data, columns=header)
    else:
        raise ValueError("Unknown source kind")


def backup_path(path: str) -> str:
    base, ext = os.path.splitext(path)
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    return f"{base}.backup-{ts}{ext}"


def save_table(df: pd.DataFrame, dst: DestinationConfig):
    # Autosave backup if writing over an existing local file
    if dst.kind in ('csv', 'excel') and dst.path and os.path.exists(dst.path):
        bkp = backup_path(dst.path)
        try:
            if dst.kind == 'csv':
                df.to_csv(bkp, index=False)
            else:
                with pd.ExcelWriter(bkp) as w:
                    df.to_excel(w, index=False, sheet_name=dst.excel_sheet or 'Sheet1')
        except Exception:
            pass  # best effort backup

    if dst.kind == 'csv':
        df.to_csv(dst.path, index=False)
    elif dst.kind == 'excel':
        with pd.ExcelWriter(dst.path) as writer:
            df.to_excel(writer, index=False, sheet_name=dst.excel_sheet or 'Sheet1')
    elif dst.kind == 'gsheets':
        if gspread is None:
            raise RuntimeError("gspread/google-auth not installed")
        gc = _gs_client(dst.gsheets_keyfile)
        sh = gc.open_by_key(dst.gsheets_id)
        ws = sh.worksheet(dst.gsheets_worksheet or sh.sheet1.title)
        # overwrite in place
        values = [list(df.columns)] + df.fillna("").astype(str).values.tolist()
        ws.clear()
        ws.update('A1', values)
    else:
        raise ValueError("Unknown destination kind")

# --------------------------- Enrichment Engine ---------------------------

@dataclass
class ProposedChange:
    row_idx: int
    field: str
    old: Any
    new: Any

@dataclass
class EnrichmentConfig:
    provider_order: List[str]  # e.g., ["LigaMagic (priority)", "Scryfall"]
    fields_selected: List[str]
    name_col: str
    set_col: Optional[str]

class EnrichmentEngine:
    def __init__(self, providers: Dict[str, Provider]):
        self.providers = providers
        self.req_cache: Dict[Tuple[str, Optional[str], str], Dict[str, Any]] = {}
        self.lock = threading.Lock()

    def _fetch_from(self, prov: Provider, name: str, set_code: Optional[str]) -> Dict[str, Any]:
        key = (prov.name, name.lower().strip(), (set_code or '').lower().strip())
        with self.lock:
            if key in self.req_cache:
                return self.req_cache[key]
        try:
            data = prov.fetch(name, set_code)
        except Exception:
            data = {}
        with self.lock:
            self.req_cache[key] = data or {}
        return data or {}

    def propose(self, df: pd.DataFrame, cfg: EnrichmentConfig) -> List[ProposedChange]:
        changes: List[ProposedChange] = []
        name_col = cfg.name_col
        set_col = cfg.set_col

        for idx, row in df.iterrows():
            name = str(row.get(name_col, "")).strip()
            if not name:
                continue
            set_code = None
            if set_col and pd.notna(row.get(set_col)):
                set_code = str(row.get(set_col)).strip().lower()

            merged: Dict[str, Any] = {}
            for prov_name in cfg.provider_order:
                prov = self.providers.get(prov_name)
                if not prov:
                    continue
                data = self._fetch_from(prov, name, set_code)
                if not data:
                    continue
                for f in cfg.fields_selected:
                    if f in data and data[f] is not None and data[f] != "":
                        # priority order: first provider wins, unless not set yet
                        merged.setdefault(f, data[f])

            # emit proposals that differ from current values & do not touch name column
            for f, new_val in merged.items():
                if f == name_col:
                    continue
                old_val = row.get(f) if f in df.columns else None
                # Only propose if the cell is empty/NA OR explicitly different
                if (f not in df.columns) or (pd.isna(old_val) or str(old_val).strip() == ""):
                    changes.append(ProposedChange(idx, f, old_val, new_val))
                else:
                    # respect: do not overwrite existing unless user chooses to
                    if str(old_val) != str(new_val):
                        changes.append(ProposedChange(idx, f, old_val, new_val))
        return changes

# --------------------------- GUI ---------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} — v{VERSION}")
        self.geometry("1220x720")
        self.minsize(980, 600)

        # Theme: use system (light/dark) if available
        try:
            self.call("tk", "scaling", 1.0)
        except Exception:
            pass

        self.df: pd.DataFrame = pd.DataFrame()
        self.source: Optional[SourceConfig] = None
        self.dest: Optional[DestinationConfig] = None

        self.providers: Dict[str, Provider] = {
            LigaMagicProvider().name: LigaMagicProvider(),
            ScryfallProvider().name: ScryfallProvider(),
        }
        self.provider_order = [LigaMagicProvider().name, ScryfallProvider().name]

        self.name_col = "name"  # protected
        self.set_col: Optional[str] = "set"  # can be None if not present

        self.fields_available = sorted(ScryfallProvider.COMMON_FIELDS)
        self.fields_selected: List[str] = [
            "type_line", "oracle_text", "mana_cost", "cmc", "color_identity",
            "set_name", "collector_number", "rarity", "released_at",
        ]

        self.proposals: List[ProposedChange] = []
        self.proposals_selected: Dict[Tuple[int, str], bool] = {}

        self._build_menu()
        self._build_toolbar()
        self._build_table()
        self._build_status()

    # ---------- UI Building ----------
    def _build_menu(self):
        menubar = tk.Menu(self)

        filem = tk.Menu(menubar, tearoff=0)
        filem.add_command(label="Open CSV…", command=self.open_csv)
        filem.add_command(label="Open Excel…", command=self.open_excel)
        filem.add_command(label="Open Google Sheets…", command=self.open_gsheets)
        filem.add_separator()
        filem.add_command(label="Set Output CSV…", command=self.set_output_csv)
        filem.add_command(label="Set Output Excel…", command=self.set_output_excel)
        filem.add_command(label="Set Output Google Sheets…", command=self.set_output_gsheets)
        filem.add_separator()
        filem.add_command(label="Save Now", command=self.save_now)
        filem.add_separator()
        filem.add_command(label="Quit", command=self.destroy)
        menubar.add_cascade(label="File", menu=filem)

        editm = tk.Menu(menubar, tearoff=0)
        editm.add_command(label="Edit Columns…", command=self.edit_columns)
        editm.add_command(label="Rename Column…", command=self.rename_column)
        editm.add_command(label="Add Column…", command=self.add_column)
        editm.add_command(label="Delete Column…", command=self.delete_column)
        menubar.add_cascade(label="Edit", menu=editm)

        enrichm = tk.Menu(menubar, tearoff=0)
        enrichm.add_command(label="Select Fields…", command=self.select_fields)
        enrichm.add_command(label="Provider Priority…", command=self.set_provider_priority)
        enrichm.add_command(label="Propose Updates", command=self.run_proposals)
        enrichm.add_command(label="Apply Selected Changes", command=self.apply_selected_changes)
        menubar.add_cascade(label="Enrich", menu=enrichm)

        self.config(menu=menubar)

    def _build_toolbar(self):
        bar = ttk.Frame(self)
        bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(bar, text="Open…", command=self.open_any).pack(side=tk.LEFT, padx=4, pady=4)
        ttk.Button(bar, text="Save", command=self.save_now).pack(side=tk.LEFT, padx=4, pady=4)
        ttk.Button(bar, text="Propose", command=self.run_proposals).pack(side=tk.LEFT, padx=4, pady=4)
        ttk.Button(bar, text="Apply", command=self.apply_selected_changes).pack(side=tk.LEFT, padx=4, pady=4)

        ttk.Label(bar, text="Rows per page:").pack(side=tk.LEFT, padx=(16,4))
        self.rows_per_page_var = tk.IntVar(value=500)
        ttk.Spinbox(bar, from_=100, to=5000, textvariable=self.rows_per_page_var, width=6, command=self.refresh_table).pack(side=tk.LEFT)

        self.page_var = tk.IntVar(value=1)
        ttk.Button(bar, text="◀", command=self.prev_page).pack(side=tk.LEFT, padx=2)
        ttk.Entry(bar, textvariable=self.page_var, width=4).pack(side=tk.LEFT)
        ttk.Button(bar, text="▶", command=self.next_page).pack(side=tk.LEFT, padx=2)

        ttk.Checkbutton(bar, text="System theme", command=self.toggle_theme).pack(side=tk.RIGHT, padx=8)

    def _build_table(self):
        container = ttk.Frame(self)
        container.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(container, columns=(), show='headings')
        vsb = ttk.Scrollbar(container, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)

        # tag styles
        style = ttk.Style(self)
        style.map('Treeview')
        self.tree.tag_configure('changed', background='#fff2cc')  # light highlight
        self.tree.tag_configure('proposed', background='#e6f7ff')

    def _build_status(self):
        self.status_var = tk.StringVar(value="Ready")
        bar = ttk.Frame(self)
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Label(bar, textvariable=self.status_var, anchor='w').pack(side=tk.LEFT, padx=8, pady=4)

    # ---------- Helpers ----------
    def set_status(self, msg: str):
        self.status_var.set(msg)
        self.update_idletasks()

    def _ensure_columns(self):
        self.tree.delete(*self.tree.get_children())
        self.tree['columns'] = list(self.df.columns)
        for c in self.df.columns:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=max(80, min(220, int(len(str(c)))*9)))

    def refresh_table(self):
        if self.df.empty:
            self.tree.delete(*self.tree.get_children())
            return
        self._ensure_columns()
        self.tree.delete(*self.tree.get_children())
        rpp = max(1, self.rows_per_page_var.get())
        total_pages = max(1, math.ceil(len(self.df)/rpp))
        cur_page = max(1, min(self.page_var.get(), total_pages))
        self.page_var.set(cur_page)
        start = (cur_page-1)*rpp
        end = min(len(self.df), start + rpp)
        view = self.df.iloc[start:end]
        for i, row in view.iterrows():
            values = [row.get(c, "") for c in self.df.columns]
            tags = []
            if any(pc.row_idx == i for pc in self.proposals):
                tags.append('proposed')
            self.tree.insert('', 'end', iid=str(i), values=values, tags=tags)
        self.set_status(f"Showing rows {start+1}-{end} of {len(self.df)} | Page {cur_page}/{total_pages}")

    def prev_page(self):
        self.page_var.set(max(1, self.page_var.get()-1))
        self.refresh_table()

    def next_page(self):
        rpp = max(1, self.rows_per_page_var.get())
        total_pages = max(1, math.ceil(len(self.df)/rpp))
        self.page_var.set(min(total_pages, self.page_var.get()+1))
        self.refresh_table()

    def toggle_theme(self):
        # Tk doesn't have true system theme; leaving as a placeholder.
        pass

    # ---------- File/Open ----------
    def open_any(self):
        choice = messagebox.askquestion("Open", "Open CSV? Click 'Yes' for CSV, 'No' for Excel. Cancel for Google Sheets.")
        if choice == 'yes':
            self.open_csv()
        elif choice == 'no':
            self.open_excel()
        else:
            self.open_gsheets()

    def open_csv(self):
        path = filedialog.askopenfilename(filetypes=[("CSV", "*.csv"), ("All", "*.*")])
        if not path:
            return
        try:
            df = pd.read_csv(path)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open CSV: {e}")
            return
        self.source = SourceConfig(kind='csv', path=path)
        self.df = df
        self.refresh_table()

    def open_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx;*.xlsm;*.xls"), ("All", "*.*")])
        if not path:
            return
        sheet = simpledialog.askstring("Excel Sheet", "Worksheet name (leave empty for first):", initialvalue="")
        try:
            df = pd.read_excel(path, sheet_name=sheet or 0)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open Excel: {e}")
            return
        self.source = SourceConfig(kind='excel', path=path, excel_sheet=sheet or None)
        self.df = df
        self.refresh_table()

    def open_gsheets(self):
        if gspread is None:
            messagebox.showinfo("Google Sheets", "Install gspread and google-auth to enable Google Sheets support.\n\n pip install gspread google-auth")
            return
        sheet_id = simpledialog.askstring("Google Sheets", "Spreadsheet ID (from the URL):")
        worksheet = simpledialog.askstring("Google Sheets", "Worksheet name (leave empty for first):", initialvalue="")
        keyfile = filedialog.askopenfilename(title="Select Service Account JSON key", filetypes=[("JSON", "*.json")])
        if not sheet_id or not keyfile:
            return
        try:
            df = read_table(SourceConfig(kind='gsheets', gsheets_id=sheet_id, gsheets_worksheet=worksheet or None, gsheets_keyfile=keyfile))
        except Exception as e:
            messagebox.showerror("Error", f"Failed to open Google Sheets: {e}")
            return
        self.source = SourceConfig(kind='gsheets', gsheets_id=sheet_id, gsheets_worksheet=worksheet or None, gsheets_keyfile=keyfile)
        self.df = df
        self.refresh_table()

    # ---------- Save ----------
    def set_output_csv(self):
        path = filedialog.asksaveasfilename(defaultextension='.csv', filetypes=[("CSV", "*.csv")])
        if not path:
            return
        self.dest = DestinationConfig(kind='csv', path=path)
        self.set_status(f"Output set: {path}")

    def set_output_excel(self):
        path = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        sheet = simpledialog.askstring("Excel Sheet", "Worksheet name:", initialvalue="Sheet1")
        self.dest = DestinationConfig(kind='excel', path=path, excel_sheet=sheet or 'Sheet1')
        self.set_status(f"Output set: {path} [{sheet}]")

    def set_output_gsheets(self):
        if gspread is None:
            messagebox.showinfo("Google Sheets", "Install gspread and google-auth to enable Google Sheets support.\n\n pip install gspread google-auth")
            return
        sheet_id = simpledialog.askstring("Google Sheets", "Spreadsheet ID (from the URL):")
        worksheet = simpledialog.askstring("Google Sheets", "Worksheet name (overwrite):", initialvalue="Sheet1")
        keyfile = filedialog.askopenfilename(title="Select Service Account JSON key", filetypes=[("JSON", "*.json")])
        if not sheet_id or not keyfile:
            return
        self.dest = DestinationConfig(kind='gsheets', gsheets_id=sheet_id, gsheets_worksheet=worksheet or 'Sheet1', gsheets_keyfile=keyfile)
        self.set_status(f"Output set: Google Sheets [{worksheet}]")

    def save_now(self):
        if self.dest is None:
            messagebox.showinfo("Save", "Please set an output destination (File → Set Output …)")
            return
        try:
            save_table(self.df, self.dest)
        except Exception as e:
            messagebox.showerror("Save error", str(e))
            return
        self.set_status("Saved (with backup if applicable)")

    # ---------- Column Editing ----------
    def edit_columns(self):
        if self.df.empty:
            messagebox.showinfo("Columns", "Load a table first.")
            return
        cols = list(self.df.columns)
        messagebox.showinfo("Columns", "Current columns:\n\n" + "\n".join(cols))

    def rename_column(self):
        if self.df.empty:
            return
        old = simpledialog.askstring("Rename Column", "Current column name:")
        if not old or old not in self.df.columns:
            return
        new = simpledialog.askstring("Rename Column", f"Rename '{old}' to:")
        if not new:
            return
        self.df = self.df.rename(columns={old: new})
        self.refresh_table()

    def add_column(self):
        if self.df.empty:
            return
        name = simpledialog.askstring("Add Column", "New column name:")
        if not name:
            return
        if name in self.df.columns:
            messagebox.showinfo("Add Column", "Column already exists.")
            return
        self.df[name] = ""
        self.refresh_table()

    def delete_column(self):
        if self.df.empty:
            return
        name = simpledialog.askstring("Delete Column", "Column to delete:")
        if not name or name not in self.df.columns:
            return
        if name == self.name_col:
            messagebox.showwarning("Protected", "'name' column is protected.")
            return
        self.df = self.df.drop(columns=[name])
        self.refresh_table()

    # ---------- Enrichment ----------
    def select_fields(self):
        win = tk.Toplevel(self)
        win.title("Select fields to fetch")
        win.geometry("380x480")
        lb = tk.Listbox(win, selectmode=tk.MULTIPLE)
        for f in self.fields_available:
            lb.insert(tk.END, f)
        lb.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        # preselect
        for i, f in enumerate(self.fields_available):
            if f in self.fields_selected:
                lb.selection_set(i)
        def ok():
            sel = [self.fields_available[i] for i in lb.curselection()]
            self.fields_selected = sel
            win.destroy()
        ttk.Button(win, text="OK", command=ok).pack(pady=8)

    def set_provider_priority(self):
        win = tk.Toplevel(self)
        win.title("Provider priority (top = highest)")
        lb = tk.Listbox(win)
        for p in self.provider_order:
            lb.insert(tk.END, p)
        lb.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        def up():
            i = lb.curselection()
            if not i:
                return
            i = i[0]
            if i == 0:
                return
            vals = list(self.provider_order)
            vals[i-1], vals[i] = vals[i], vals[i-1]
            self.provider_order = vals
            lb.delete(0, tk.END)
            for p in vals:
                lb.insert(tk.END, p)
            lb.selection_set(i-1)
        def down():
            i = lb.curselection()
            if not i:
                return
            i = i[0]
            if i == len(self.provider_order)-1:
                return
            vals = list(self.provider_order)
            vals[i+1], vals[i] = vals[i], vals[i+1]
            self.provider_order = vals
            lb.delete(0, tk.END)
            for p in vals:
                lb.insert(tk.END, p)
            lb.selection_set(i+1)
        btns = ttk.Frame(win)
        btns.pack(pady=6)
        ttk.Button(btns, text="▲", width=4, command=up).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="▼", width=4, command=down).pack(side=tk.LEFT, padx=4)
        ttk.Button(win, text="Close", command=win.destroy).pack(pady=6)

    def run_proposals(self):
        if self.df.empty:
            messagebox.showinfo("Propose", "Load a table first.")
            return
        if self.name_col not in self.df.columns:
            messagebox.showwarning("Missing column", "Table must include a 'name' column (card names in English).")
            return
        self.set_col = self.set_col if (self.set_col in self.df.columns) else None

        cfg = EnrichmentConfig(
            provider_order=self.provider_order,
            fields_selected=self.fields_selected,
            name_col=self.name_col,
            set_col=self.set_col,
        )
        eng = EnrichmentEngine(self.providers)
        self.set_status("Fetching proposals… (this can take a while)")
        self.update_idletasks()

        # Run in background thread to keep UI responsive
        def work():
            props = eng.propose(self.df, cfg)
            self.after(0, lambda: self._proposals_ready(props))
        threading.Thread(target=work, daemon=True).start()

    def _proposals_ready(self, props: List[ProposedChange]):
        self.proposals = props
        self.proposals_selected = { (p.row_idx, p.field): True for p in props }
        self.refresh_table()
        self.show_proposals_window()
        self.set_status(f"Proposals ready: {len(props)} changes found")

    def show_proposals_window(self):
        win = tk.Toplevel(self)
        win.title("Proposed changes (check to apply)")
        win.geometry("820x520")

        cols = ("Apply", "Row", "Field", "Old", "New")
        tv = ttk.Treeview(win, columns=cols, show='headings')
        for c in cols:
            tv.heading(c, text=c)
            tv.column(c, width=120 if c != "Old" and c != "New" else 240)
        tv.pack(fill=tk.BOTH, expand=True)

        # Populate
        for p in self.proposals:
            key = (p.row_idx, p.field)
            apply = "Yes" if self.proposals_selected.get(key, False) else "No"
            tv.insert('', 'end', iid=f"{p.row_idx}:{p.field}", values=(apply, p.row_idx, p.field, str(p.old), str(p.new)))

        def toggle_selected():
            for iid in tv.selection():
                vals = list(tv.item(iid, 'values'))
                key = (int(vals[1]), vals[2])
                cur = self.proposals_selected.get(key, False)
                self.proposals_selected[key] = not cur
                vals[0] = "Yes" if not cur else "No"
                tv.item(iid, values=vals)

        def set_all(v: bool):
            for p in self.proposals:
                self.proposals_selected[(p.row_idx, p.field)] = v
            for iid in tv.get_children():
                vals = list(tv.item(iid, 'values'))
                vals[0] = "Yes" if v else "No"
                tv.item(iid, values=vals)

        btns = ttk.Frame(win)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Toggle Selected", command=toggle_selected).pack(side=tk.LEFT, padx=4, pady=4)
        ttk.Button(btns, text="Select All", command=lambda: set_all(True)).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="Deselect All", command=lambda: set_all(False)).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="Apply", command=lambda: (self.apply_selected_changes(), win.destroy())).pack(side=tk.RIGHT, padx=4)

    def apply_selected_changes(self):
        if not self.proposals:
            messagebox.showinfo("Apply", "No proposals.")
            return
        applied = 0
        for p in self.proposals:
            key = (p.row_idx, p.field)
            if not self.proposals_selected.get(key, False):
                continue
            # Ensure column exists
            if p.field not in self.df.columns:
                self.df[p.field] = ""
            # Do not modify name column
            if p.field == self.name_col:
                continue
            # Respect user decision: overwrite only if selected
            self.df.at[p.row_idx, p.field] = p.new
            applied += 1
        self.set_status(f"Applied {applied} changes.")
        self.proposals = []
        self.proposals_selected.clear()
        self.refresh_table()

# --------------------------- main ---------------------------

def main():
    app = App()
    app.mainloop()

if __name__ == "__main__":
    main()
