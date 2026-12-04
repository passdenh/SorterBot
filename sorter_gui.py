"""Sorter Bot v1.5.2: desktop GUI, editable routing brain and reviewed corrections."""
import json
import os
import subprocess
import sys
import tkinter as tk
from datetime import date, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from sorter_core import (APP_ROOT, approve_review_item, downloads_folder, last_run_for, propose_correction,
                         execute, load_settings, preview, reject_review_item, resolve_path, save_preview,
                         source_folder_for)
from sorter_brain import COLUMNS, COLUMN_LABELS, load_brain_grid, read_last_sort, save_brain_grid
from sorter_inspector import inspect_brain
from sorter_routes import (read_routes, norm as route_norm, RULE_COLUMNS, RULE_LABELS, SEQUENCES)
from sorter_route_editor import load_route_grid, save_route_grid
import calendar

def configuration_file():
    if '--config' in sys.argv:
        pos = sys.argv.index('--config')
        if pos + 1 >= len(sys.argv):
            raise ValueError('--config must be followed by an approved local settings JSON')
        candidate = Path(sys.argv[pos+1])
        return (candidate if candidate.is_absolute() else APP_ROOT/candidate).resolve()
    return APP_ROOT / 'settings.json'

SETTINGS = configuration_file()


class SorterApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Sorter Bot')
        self.geometry('1280x800')
        self.minsize(940, 600)
        self.data = (json.loads(SETTINGS.read_text(encoding='utf-8'))
                     if SETTINGS.exists() else load_settings())
        self.approved_trust_rule_ids = set(self.data.get('trust_previous_month_approved_rule_ids', []))
        self.demo_mode = SETTINGS.name == 'settings_demo.json' 
        self.plan = None
        self.vars = {}
        self.brain_grid = None
        self.edit_rows = []
        self.brain_dirty = False
        self.route_grid = None
        self.route_dirty = False
        self.route_rules = []
        self.build()

    def build(self):
        ttk.Style(self).theme_use('clam')
        shell = ttk.Frame(self, padding=12)
        shell.pack(fill='both', expand=True)
        ttk.Label(shell, text='Sorter Bot', font=('Segoe UI', 19, 'bold')).pack(anchor='w')
        self.tabs = ttk.Notebook(shell)
        self.tabs.pack(fill='both', expand=True)
        self.sort_tab = ttk.Frame(self.tabs, padding=10)
        self.brain_tab = ttk.Frame(self.tabs, padding=10)
        self.history_tab = ttk.Frame(self.tabs, padding=10)
        self.routes_tab = ttk.Frame(self.tabs, padding=10)
        self.tabs.add(self.sort_tab, text='1  Sort Documents')
        self.tabs.add(self.brain_tab, text='2  Brain Editor')
        self.tabs.add(self.routes_tab, text='3  Routing Brain')
        self.tabs.add(self.history_tab, text='4  Last Sort')
        self.settings_tab = ttk.Frame(self.tabs, padding=10)
        self.tabs.add(self.settings_tab, text='5  Settings')
        self.tabs.bind('<<NotebookTabChanged>>', self.tab_changed)
        self.build_sort_tab()
        self.build_brain_tab()
        self.build_last_sort_tab()
        self.build_routes_tab()
        self.build_settings_tab()
        self.refresh_last_run_label()
        mainmenu = tk.Menu(self)
        settings_menu = tk.Menu(mainmenu, tearoff=False)
        settings_menu.add_command(label='Advanced Storage Settings...', command=self.advanced_settings)
        mainmenu.add_cascade(label='Settings', menu=settings_menu)
        self.configure(menu=mainmenu)
        self.status_bar = tk.StringVar(value=('FICTIONAL DEMO CONFIGURATION  |  ' if self.demo_mode else '')
                                                + 'Preview mode: documents remain unchanged until approval.')
        ttk.Label(shell, textvariable=self.status_bar).pack(anchor='w', pady=(8, 0))

    def build_sort_tab(self):
        pathframe = ttk.LabelFrame(self.sort_tab, text='Paths and settings', padding=10)
        pathframe.pack(fill='x')
        for index, (key, title, kind) in enumerate([
            ('brain_path', 'Sorter Brain (.xlsx) - SorterTbl + PathTbl', 'file'),
            ('source_override', 'Stomach override (blank = Excel named Source_Folder/source_file)', 'dir'),
            ('reports_folder', 'Reports output', 'dir'),
        ]):
            ttk.Label(pathframe, text=title).grid(row=index, column=0, sticky='w', pady=4)
            var = tk.StringVar(value=self.data.get(key, ''))
            self.vars[key] = var
            ttk.Entry(pathframe, textvariable=var).grid(row=index, column=1, sticky='ew', padx=8)
            ttk.Button(pathframe, text='Browse...', command=lambda v=var, k=kind, ky=key: self.browse(v, k, ky)).grid(row=index, column=2)
        pathframe.columnconfigure(1, weight=1)
        shortcuts = ttk.Frame(pathframe)
        shortcuts.grid(row=1, column=3, sticky='w', padx=(8, 0))
        ttk.Button(shortcuts, text='Use Downloads', command=self.use_downloads).pack(side='left')
        ttk.Button(shortcuts, text='Use Brain folder', command=self.use_brain_folder).pack(side='left', padx=(6, 0))
        self.build_filter_frame()
        self.month_style = tk.StringVar(value=self.data.get('default_month_style', '##-MMM'))
        actions = ttk.Frame(self.sort_tab)
        actions.pack(fill='x', pady=10)
        ttk.Button(actions, text='Save Paths', command=self.save).pack(side='left', padx=(0, 8))
        ttk.Button(actions, text='1. Preview Sort', command=self.run_preview).pack(side='left', padx=(0, 8))
        ttk.Button(actions, text='Review Selected...', command=self.review_selected).pack(side='left', padx=(0, 8))
        ttk.Button(actions, text='Correct Destination...', command=self.correct_selected).pack(side='left', padx=(0, 8))
        self.run_button = ttk.Button(actions, text='2. Finalize Decisions / Sort', command=self.run_sort,
                                     state='disabled')
        self.run_button.pack(side='left', padx=(0, 8))
        self.export_button = ttk.Button(actions, text='Export Preview CSV', command=self.export,
                                       state='disabled')
        self.export_button.pack(side='left', padx=(0, 8))
        ttk.Button(actions, text='Open Reports Folder', command=self.open_reports).pack(side='right')
        self.count = tk.StringVar(value='No preview yet. Load sample files to start.')
        ttk.Label(self.sort_tab, textvariable=self.count, font=('Segoe UI', 10, 'bold')).pack(anchor='w', pady=(0, 5))
        columns = ('status', 'filename', 'client', 'type', 'period', 'destination', 'reason')
        labels = ('Status', 'Incoming file', 'Client', 'Document type', 'Period', 'Proposed destination', 'Reason / evidence')
        self.table = self.make_table(self.sort_tab, columns, labels, (82, 155, 122, 135, 80, 430, 320))
        self.table.tag_configure('READY', background='#e5f5eb')
        self.table.tag_configure('ERROR', background='#fff0ef')
        self.table.tag_configure('REVIEW', background='#fff8e3')
        self.table.tag_configure('APPROVED', background='#dcecf7')
        self.table.tag_configure('REJECTED', background='#eeeeee')
        self.table.bind('<Double-1>', lambda _: self.review_selected())
        ttk.Label(self.sort_tab, text='Double-click to review. Select a REVIEW or READY file and click Correct Destination to choose client, type, year and month.',
                  foreground='#555555').pack(anchor='w', pady=5)

    def build_brain_tab(self):
        ttk.Label(self.brain_tab, text='Edit the Excel Brain here, or directly in Excel.',
                  font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(0, 5))
        ttk.Label(self.brain_tab,
                  text='Reload from Excel = Excel → app.  Save to Excel = app → Excel (creates a backup).  '
                       'Unsaved app edits never change Excel.',
                  foreground='#555555').pack(anchor='w', pady=(0, 8))
        toolbar = ttk.Frame(self.brain_tab)
        toolbar.pack(fill='x', pady=(0, 6))
        ttk.Button(toolbar, text='Reload from Excel', command=self.reload_brain).pack(side='left', padx=(0, 7))
        ttk.Button(toolbar, text='Check Brain Structure', command=self.inspect_brain_structure).pack(side='left', padx=(0, 7))
        ttk.Button(toolbar, text='Edit selected rule', command=self.edit_selected).pack(side='left', padx=(0, 7))
        ttk.Button(toolbar, text='Add rule', command=self.add_rule).pack(side='left', padx=(0, 7))
        ttk.Button(toolbar, text='Delete selected', command=self.delete_rule).pack(side='left', padx=(0, 7))
        ttk.Button(toolbar, text='Save to Excel Brain', command=self.save_brain).pack(side='right')
        self.brain_status = tk.StringVar(value='Click Reload from Excel to view rules.')
        ttk.Label(self.brain_tab, textvariable=self.brain_status, font=('Segoe UI', 10)).pack(anchor='w', pady=(0, 6))
        labels = tuple(COLUMN_LABELS[k] for k in COLUMNS)
        sizes = (150, 150, 85, 165, 160, 170, 215, 190, 170)
        self.brain_table = self.make_table(self.brain_tab, COLUMNS, labels, sizes)
        self.brain_table.bind('<Double-1>', lambda _: self.edit_selected())
        ttk.Label(self.brain_tab,
                  text='File Type narrows matches. Optional Additional Identifiers accepts phrases separated by | or ;. Optional File Name Identifier is a code that appears in the FILE NAME (6+ characters; blank = the file name is ignored for that row). Add optional columns inside SorterTbl in Excel before editing them here.',
                  wraplength=1050, foreground='#555555').pack(anchor='w', pady=8)

    def inspect_brain_structure(self):
        """Read-only diagnosis; display/copy structural details, never client rows."""
        try:
            report = inspect_brain(self.brain_path())
        except Exception as exc:
            messagebox.showerror('Brain inspection failed', str(exc))
            return
        dialog = tk.Toplevel(self)
        dialog.title('Brain Structure — Redacted, Read-Only Check')
        dialog.geometry('800x700')
        dialog.transient(self)
        pane = ttk.Frame(dialog, padding=12)
        pane.pack(fill='both', expand=True)
        ttk.Label(pane, text='This report contains only structural metadata. Verify company policy before sharing.',
                  wraplength=740).pack(anchor='w', pady=(0, 8))
        content = tk.Text(pane, wrap='none', font=('Consolas', 10))
        content.insert('1.0', report)
        content.configure(state='disabled')
        ys = ttk.Scrollbar(pane, orient='vertical', command=content.yview)
        content.configure(yscrollcommand=ys.set)
        content.pack(side='left', fill='both', expand=True)
        ys.pack(side='left', fill='y')
        buttons = ttk.Frame(dialog, padding=(12, 0, 12, 12))
        buttons.pack(fill='x')
        def copy_report():
            self.clipboard_clear()
            self.clipboard_append(report)
            messagebox.showinfo('Copied', 'Redacted structure report copied to clipboard.', parent=dialog)
        ttk.Button(buttons, text='Copy redacted report', command=copy_report).pack(side='left')
        ttk.Button(buttons, text='Close', command=dialog.destroy).pack(side='right')

    def build_last_sort_tab(self):
        row = ttk.Frame(self.history_tab)
        row.pack(fill='x', pady=(0, 8))
        ttk.Label(row, text='Last completed sorting batch', font=('Segoe UI', 12, 'bold')).pack(side='left')
        ttk.Button(row, text='Refresh Last Sort', command=self.refresh_history).pack(side='right')
        self.history_status = tk.StringVar(value='No report loaded yet.')
        ttk.Label(self.history_tab, textvariable=self.history_status).pack(anchor='w', pady=(0, 8))
        columns = ('timestamp', 'status', 'source_filename', 'client', 'document_period', 'target_path', 'reason')
        labels = ('Date / time', 'Status', 'Incoming file', 'Client', 'Period', 'Actual / proposed destination', 'Reason')
        self.history_table = self.make_table(self.history_tab, columns, labels, (145, 82, 155, 135, 80, 440, 320))
        self.history_table.tag_configure('SORTED', background='#e5f5eb')
        self.history_table.tag_configure('ERROR', background='#fff0ef')
        self.history_table.tag_configure('REVIEW', background='#fff8e3')
        self.history_table.tag_configure('REJECTED', background='#eeeeee')
        ttk.Label(self.history_tab, text='This is the most recent SORT_REPORT CSV, not the current preview or entire history.',
                  foreground='#555555').pack(anchor='w', pady=7)

    def build_routes_tab(self):
        ttk.Label(self.routes_tab, text='Pathfinder 3e / PathTbl — routing rules',
                  font=('Segoe UI', 12, 'bold')).pack(anchor='w', pady=(0, 6))
        ttk.Label(self.routes_tab,
                  text='Same Sorter Brain workbook. Pathway points to the existing base folder. '
                       'Choose subfolder/year/month or year/subfolder/month. Missing folders are created only during sorting.',
                  foreground='#555555', wraplength=1040).pack(anchor='w', pady=(0, 8))
        bar = ttk.Frame(self.routes_tab)
        bar.pack(fill='x', pady=(0, 8))
        ttk.Button(bar, text='Reload from Excel', command=self.reload_routes).pack(side='left', padx=(0, 7))
        ttk.Button(bar, text='Add', command=lambda: self.route_edit(None)).pack(side='left', padx=(0, 7))
        ttk.Button(bar, text='Edit selected', command=self.route_edit_selected).pack(side='left', padx=(0, 7))
        ttk.Button(bar, text='Delete selected', command=self.route_delete).pack(side='left', padx=(0, 7))
        ttk.Button(bar, text='Open Brain in Excel', command=self.open_routing_brain).pack(side='left', padx=(0, 7))
        ttk.Button(bar, text='Save PathTbl to Excel', command=self.save_routes).pack(side='right')
        self.routes_status = tk.StringVar(value='Click Reload from Excel to view PathTbl.')
        ttk.Label(self.routes_tab, textvariable=self.routes_status).pack(anchor='w', pady=(0, 8))
        self.routes_table = self.make_table(self.routes_tab, RULE_COLUMNS,
                                            tuple(RULE_LABELS[k] for k in RULE_COLUMNS),
                                            (190, 200, 390, 185, 160))
        self.routes_table.bind('<Double-1>', lambda _: self.route_edit_selected())
        ttk.Label(self.routes_tab,
                  text='Path Sequence none places files directly into Pathway without a date. For year/subfolder/month, the subfolder name comes from Document Type. '
                       'For subfolder/year/month, Pathway already includes the document subfolder.',
                  foreground='#555555', wraplength=1040).pack(anchor='w', pady=7)

    def routing_path(self):
        return self.brain_path()

    def refresh_routes(self):
        self.reload_routes()

    def reload_routes(self):
        if self.route_dirty and not messagebox.askyesno('Discard edits?',
                              'Discard unsaved PathTbl changes and reload from Excel?'):
            return
        try:
            grid = load_route_grid(self.brain_path())
            self.route_grid = grid
            self.route_rules = [dict(r) for r in grid.rows]
            self.route_dirty = False
            self.paint_routes()
        except Exception as exc:
            messagebox.showerror('PathTbl reload failed', str(exc))

    def paint_routes(self):
        self.clear_table(self.routes_table)
        for index, row in enumerate(self.route_rules):
            self.routes_table.insert('', 'end', iid=str(index),
                                     values=tuple(row.get(k, '') for k in RULE_COLUMNS))
        self.routes_status.set(f'{len(self.route_rules)} routes | '
                               + ('UNSAVED EDITS' if self.route_dirty else 'Synced with Excel'))
        self.invalidate()

    def route_edit_selected(self):
        if self.route_grid is None:
            self.reload_routes()
            return
        selected = self.routes_table.selection()
        if not selected:
            messagebox.showinfo('Select a route', 'Select a PathTbl row to edit.')
            return
        self.route_edit(int(selected[0]))

    def route_edit(self, index):
        if self.route_grid is None:
            self.reload_routes()
            if self.route_grid is None:
                return
        existing = self.route_rules[index] if index is not None else {}
        dialog = tk.Toplevel(self)
        dialog.title('Edit PathTbl route' if index is not None else 'Add PathTbl route')
        dialog.geometry('830x410')
        dialog.transient(self)
        dialog.grab_set()
        frame = ttk.Frame(dialog, padding=18)
        frame.pack(fill='both', expand=True)
        vars_ = {}
        for i, field in enumerate(RULE_COLUMNS):
            ttk.Label(frame, text=field).grid(row=i, column=0, sticky='w', pady=8)
            var = tk.StringVar(value=existing.get(field, ''))
            vars_[field] = var
            if field == 'Path Sequence':
                widget = ttk.Combobox(frame, textvariable=var, values=sorted(SEQUENCES),
                                      width=57, state='readonly')
            else:
                widget = ttk.Entry(frame, textvariable=var, width=60)
            widget.grid(row=i, column=1, sticky='ew', padx=(12, 0), pady=6)
        frame.columnconfigure(1, weight=1)
        def commit():
            entry = {k:v.get().strip() for k,v in vars_.items()}
            if not any(entry.values()):
                messagebox.showwarning('Blank rule', 'Enter a route or Cancel.', parent=dialog)
                return
            try:
                from sorter_routes import validate_routes
                validate_routes([entry])
            except Exception as exc:
                messagebox.showerror('Invalid route', str(exc), parent=dialog)
                return
            if index is not None:
                entry['_excel_row'] = existing.get('_excel_row')
                self.route_rules[index] = entry
            else:
                self.route_rules.append(entry)
            self.route_dirty = True
            self.paint_routes()
            dialog.destroy()
        buttons = ttk.Frame(frame)
        buttons.grid(row=len(RULE_COLUMNS), column=1, sticky='e', pady=16)
        ttk.Button(buttons, text='Cancel', command=dialog.destroy).pack(side='right', padx=4)
        ttk.Button(buttons, text='Apply to editor', command=commit).pack(side='right', padx=4)
        dialog.wait_window()

    def route_delete(self):
        selected = self.routes_table.selection()
        if not selected:
            messagebox.showinfo('Select route', 'Select the PathTbl rule to delete.')
            return
        if messagebox.askyesno('Delete route?', 'Remove selected route from editor? Excel is unchanged until Save.'):
            self.route_rules.pop(int(selected[0]))
            self.route_dirty = True
            self.paint_routes()

    def save_routes(self):
        if self.route_grid is None:
            self.reload_routes()
            return
        if self.brain_path() != self.route_grid.path:
            messagebox.showwarning('Brain changed', 'Reload PathTbl before saving.')
            return
        if self.brain_dirty:
            messagebox.showwarning('Unsaved edits', 'Save or discard your SorterTbl edits first; both tables share a workbook.')
            return
        if not self.route_dirty:
            messagebox.showinfo('No changes', 'No unsaved PathTbl edits.')
            return
        if not messagebox.askyesno('Save PathTbl?', 'Save changes to Sorter Brain? A backup will be created.'):
            return
        try:
            backup = save_route_grid(self.route_grid, self.route_rules)
            self.route_dirty = False
            self.route_grid = None
            self.brain_grid = None
            self.reload_routes()
            self.invalidate()
            messagebox.showinfo('Saved', f'PathTbl updated. Backup:\n{backup}')
        except Exception as exc:
            messagebox.showerror('PathTbl NOT saved', str(exc))

    def open_routing_brain(self):
        path = self.brain_path()
        if not path.is_file():
            messagebox.showwarning('Missing workbook', 'Choose a Sorter Brain workbook first.')
            return
        if sys.platform.startswith('win'):
            os.startfile(str(path))
        else:
            messagebox.showinfo('Workbook path', str(path))

    def build_settings_tab(self):
        ttk.Label(self.settings_tab, text='Automation settings',
                  font=('Segoe UI', 13, 'bold')).pack(anchor='w', pady=(0, 12))
        root_frame = ttk.LabelFrame(self.settings_tab, text='Approved client storage base', padding=10)
        root_frame.pack(fill='x', pady=(0, 12))
        ttk.Label(root_frame, text='Use the existing parent of your clients folders (e.g. your OneDrive company root).\n'
                                   'PathTbl destinations must be beneath it. The Brain, Stomach and Reports can also live '
                                   'beneath this root, but PathTbl must never point into those operating folders.',
                  wraplength=900).pack(anchor='w', pady=(0, 7))
        root_row = ttk.Frame(root_frame)
        root_row.pack(fill='x')
        self.approved_root = tk.StringVar(value=self.data.get('destination_root', ''))
        ttk.Entry(root_row, textvariable=self.approved_root).pack(side='left', fill='x', expand=True, padx=(0, 8))
        ttk.Button(root_row, text='Browse...', command=lambda: self.browse(self.approved_root, 'dir', 'destination_root')).pack(side='right')
        month_frame = ttk.LabelFrame(self.settings_tab, text='Month folder preference', padding=10)
        month_frame.pack(fill='x', pady=(0, 12))
        ttk.Label(month_frame, text='Reuse a uniquely matching month; this setting controls newly created folders.').pack(anchor='w')
        ttk.Combobox(month_frame, textvariable=self.month_style, values=('##-MMM', '##-month'),
                     state='readonly', width=18).pack(anchor='w', pady=(7, 0))
        ttk.Label(self.settings_tab, text='PDF reading', font=('Segoe UI', 11, 'bold')).pack(anchor='w', pady=(6, 6))
        self.enable_ocr = tk.BooleanVar(value=bool(self.data.get('enable_ocr', False)))
        ocr_row = ttk.Frame(self.settings_tab)
        ocr_row.pack(anchor='w', pady=(0, 10))
        ttk.Checkbutton(ocr_row, text='Enable optional local OCR fallback (requires Tesseract English data)',
                        variable=self.enable_ocr).pack(side='left')
        ttk.Button(ocr_row, text='Check OCR on this computer...', command=self.check_ocr
                   ).pack(side='left', padx=(12, 0))
        self.default_trust = tk.BooleanVar(value=bool(self.data.get('default_trust_mode', False)))
        ttk.Checkbutton(self.settings_tab, text='Default Trust Mode for Power Automate launches',
                        variable=self.default_trust).pack(anchor='w', pady=(0, 8))
        trust_frame=ttk.LabelFrame(self.settings_tab,text='Trust Mode safety policies',padding=10)
        trust_frame.pack(fill='x',pady=(0,12))
        ttk.Label(trust_frame,
                  text='Missing statement date: previous-month filing is allowed ONLY in unattended Trust Mode '
                       'for explicitly approved Brain rules. Filename and audit report say INFERRED; '
                       'ordinary Preview Sort holds the document for review.',
                  wraplength=850).pack(anchor='w',pady=(0,7))
        ttk.Button(trust_frame,text='Manage approved statement rules...',
                   command=self.manage_trust_rules).pack(anchor='w',pady=(0,9))
        self.payroll_suffixes = tk.BooleanVar(value=bool(self.data.get('payroll_numbered_suffixes_enabled', True)))
        ttk.Checkbutton(trust_frame,
                        text='Give distinct payroll reports numbered filenames when dates/prefixes collide',
                        variable=self.payroll_suffixes).pack(anchor='w')
        ttk.Label(self.settings_tab,
                  text='Trust Mode moves only confidently identified READY documents. Unapproved missing-date '
                       'statements, conflicting dates and identical duplicates stay in Stomach. '
                       'Test with supervision before enabling unattended sorting.',
                  wraplength=850).pack(anchor='w',pady=(0,14))
        ttk.Button(self.settings_tab, text='Save Settings', command=self.save).pack(anchor='w')
        ttk.Label(self.settings_tab,
                  text='Trust Mode runs real file moves, not a dry run. Test with fictional documents first. '
                       'Company-controlled folders and permissions still apply.',
                  wraplength=850, foreground='#555555').pack(anchor='w', pady=(18, 0))

    def manage_trust_rules(self):
        """Explicitly approve individual Brain statement rules for inference.

        The stored fingerprint is tied to material rule fields, not Excel row
        position, so changing an identifier invalidates earlier approval.
        """
        try:
            from sorter_core import read_rules, trust_rule_fingerprint, is_statement_type
            brain=self.brain_path()
            rules,_=read_rules(brain)
            candidates=[r for r in rules if is_statement_type(r.document_type) and r.identifier.strip()]
            if not candidates:
                messagebox.showinfo('No eligible rules',
                    'No statement rules with configured identifiers were found in SorterTbl.')
                return
        except Exception as exc:
            messagebox.showerror('Brain not available',str(exc))
            return
        dialog=tk.Toplevel(self)
        dialog.title('Approved Trust Mode previous-month rules')
        dialog.geometry('980x540')
        dialog.transient(self)
        dialog.grab_set()
        pane=ttk.Frame(dialog,padding=14)
        pane.pack(fill='both',expand=True)
        ttk.Label(pane,text='Select the exact statement rules allowed to file to the PREVIOUS month '
                            'only when the date is missing. Other missing-date documents remain in Stomach.',
                  wraplength=920).pack(anchor='w',pady=(0,8))
        pane_list=ttk.Frame(pane);pane_list.pack(fill='both',expand=True)
        box=tk.Listbox(pane_list,selectmode='multiple',height=17,
                       exportselection=False,font=('Consolas',10))
        bar=ttk.Scrollbar(pane_list,orient='vertical',command=box.yview)
        box.configure(yscrollcommand=bar.set)
        box.pack(side='left',fill='both',expand=True)
        bar.pack(side='right',fill='y')
        for i,r in enumerate(candidates):
            identifier=(r.identifier[:35]+'...' if len(r.identifier)>35 else r.identifier)
            box.insert('end',f'{r.rule_row:18} | {r.client[:29]:29} | {r.document_type[:22]:22} | {identifier}')
            if trust_rule_fingerprint(r) in self.approved_trust_rule_ids:
                box.selection_set(i)
        status=ttk.Label(pane,text='Approval applies only in Trust Mode, and only if the exact Brain rule is unchanged.')
        status.pack(anchor='w',pady=(9,3))
        buttons=ttk.Frame(pane);buttons.pack(fill='x',pady=(6,0))
        def save_selection():
            self.approved_trust_rule_ids={trust_rule_fingerprint(candidates[i]) for i in box.curselection()}
            self.save()  # persist alongside the other settings
            dialog.destroy()
        ttk.Button(buttons,text='Save approved rules',command=save_selection).pack(side='right')
        ttk.Button(buttons,text='Cancel',command=dialog.destroy).pack(side='right',padx=(0,8))
        dialog.protocol('WM_DELETE_WINDOW',dialog.destroy)

    def advanced_settings(self):
        """IT-managed security boundary; routing rules never override this location."""
        dialog = tk.Toplevel(self)
        dialog.title('Advanced Storage Settings')
        dialog.geometry('860x270')
        dialog.transient(self)
        dialog.grab_set()
        frame = ttk.Frame(dialog,padding=18)
        frame.pack(fill='both',expand=True)
        ttk.Label(frame,text='Approved client storage base',font=('Segoe UI',12,'bold')).pack(anchor='w',pady=(0,9))
        ttk.Label(frame,text='All routed client folders MUST remain inside this location. '
                            'For a company installation, have IT choose the OneDrive client-folder parent. '
                            'These settings do not grant Windows file permissions.',
                  wraplength=790).pack(anchor='w',pady=(0,9))
        row = ttk.Frame(frame)
        row.pack(fill='x',pady=6)
        var = tk.StringVar(value=self.data.get('destination_root',''))
        ttk.Entry(row,textvariable=var).pack(side='left',fill='x',expand=True,padx=(0,9))
        ttk.Button(row,text='Browse...',command=lambda: self.browse(var,'dir','destination_root')).pack(side='right')
        def commit():
            try:
                folder = resolve_path(APP_ROOT,var.get().strip())
                if not folder.is_dir():
                    raise ValueError('Approved storage base must already exist and be a directory.')
                self.data['destination_root'] = var.get().strip()
                self.approved_root.set(var.get().strip())
                self.data['allow_absolute_paths'] = True
                self.save()
                dialog.destroy()
            except Exception as exc:
                messagebox.showerror('Invalid approved base',str(exc),parent=dialog)
        ttk.Button(frame,text='Save Advanced Settings',command=commit).pack(side='right',pady=12)
        ttk.Button(frame,text='Cancel',command=dialog.destroy).pack(side='right',pady=12,padx=7)

    @staticmethod
    def make_table(parent, columns, labels, widths):
        frame = ttk.Frame(parent)
        frame.pack(fill='both', expand=True)
        tree = ttk.Treeview(frame, columns=columns, show='headings', selectmode='browse')
        for col, label, width in zip(columns, labels, widths):
            tree.heading(col, text=label)
            tree.column(col, width=width, anchor='w', minwidth=55)
        ys = ttk.Scrollbar(frame, orient='vertical', command=tree.yview)
        xs = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tree.grid(row=0, column=0, sticky='nsew')
        ys.grid(row=0, column=1, sticky='ns')
        xs.grid(row=1, column=0, sticky='ew')
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        return tree

    # ---- v1.4: choose which files in the folder get scanned ------------------
    def build_filter_frame(self):
        frame = ttk.LabelFrame(self.sort_tab, padding=10,
                               text='Which files to scan (by the date each file was saved or created)')
        frame.pack(fill='x', pady=(10, 0))
        self.filter_mode = tk.StringVar(value=(self.data.get('date_filter_mode') or 'all'))
        self.filter_since = tk.StringVar(value=self.data.get('date_filter_since', ''))
        try:
            lookback = int(self.data.get('first_run_lookback_days', 30))
        except (TypeError, ValueError):
            lookback = 30
        self.filter_lookback = tk.IntVar(value=lookback)
        self.ignore_unsupported = tk.BooleanVar(value=bool(self.data.get('ignore_unsupported_types', False)))
        self.last_run_text = tk.StringVar(value='')

        ttk.Radiobutton(frame, text='Every file in the folder', value='all', variable=self.filter_mode,
                        command=self.filter_changed).grid(row=0, column=0, columnspan=3, sticky='w')

        ttk.Radiobutton(frame, text='Only files newer than this date:', value='since_date',
                        variable=self.filter_mode, command=self.filter_changed
                        ).grid(row=1, column=0, sticky='w', pady=(6, 0))
        since_row = ttk.Frame(frame)
        since_row.grid(row=1, column=1, columnspan=2, sticky='w', padx=(8, 0), pady=(6, 0))
        entry = ttk.Entry(since_row, textvariable=self.filter_since, width=12)
        entry.pack(side='left')
        entry.bind('<KeyRelease>', lambda _e: (self.filter_mode.set('since_date'), self.invalidate()))
        for label, kwargs in (('7 days ago', {'days': 7}), ('30 days ago', {'days': 30}),
                              ('Start of this month', {'month_offset': 0}),
                              ('Start of last month', {'month_offset': 1})):
            ttk.Button(since_row, text=label, command=lambda k=kwargs: self.set_since(**k)
                       ).pack(side='left', padx=(6, 0))
        ttk.Label(since_row, text='  (YYYY-MM-DD or MM/DD/YYYY)', foreground='#555555').pack(side='left')

        ttk.Radiobutton(frame, text='Only files new since the last finalized sort', value='since_last_run',
                        variable=self.filter_mode, command=self.filter_changed
                        ).grid(row=2, column=0, sticky='w', pady=(6, 0))
        ttk.Label(frame, textvariable=self.last_run_text, foreground='#555555'
                  ).grid(row=2, column=1, columnspan=2, sticky='w', padx=(8, 0), pady=(6, 0))
        lookback_row = ttk.Frame(frame)
        lookback_row.grid(row=3, column=0, columnspan=3, sticky='w', padx=(24, 0))
        ttk.Label(lookback_row, text='If no sort is recorded for this folder yet, look back').pack(side='left')
        ttk.Spinbox(lookback_row, from_=1, to=365, width=5, textvariable=self.filter_lookback,
                    command=self.invalidate).pack(side='left', padx=6)
        ttk.Label(lookback_row, text='days').pack(side='left')

        ttk.Checkbutton(frame, variable=self.ignore_unsupported, command=self.invalidate,
                        text="Hide files the sorter can't read (installers, images, etc.). Recommended for Downloads."
                        ).grid(row=4, column=0, columnspan=3, sticky='w', pady=(8, 0))

    def set_since(self, days=None, month_offset=None):
        today = date.today()
        if days is not None:
            chosen = today - timedelta(days=days)
        else:
            first = today.replace(day=1)
            chosen = first if month_offset == 0 else (first - timedelta(days=1)).replace(day=1)
        self.filter_since.set(chosen.isoformat())
        self.filter_mode.set('since_date')
        self.filter_changed()

    def filter_changed(self):
        self.invalidate()
        self.refresh_last_run_label()

    def refresh_last_run_label(self):
        try:
            last = last_run_for(source_folder_for(self.collect()))
            text = (f'Last finalized sort of this folder: {last:%a %b %d, %Y %I:%M %p}' if last
                    else 'No finalized sort recorded for this folder yet.')
        except Exception:
            text = '(Shown once the Brain and folder settings are valid.)'
        self.last_run_text.set(text)

    def use_downloads(self):
        self.vars['source_override'].set(str(downloads_folder()))
        self.filter_changed()

    def use_brain_folder(self):
        self.vars['source_override'].set('')
        self.filter_changed()

    def check_ocr(self):
        from sorter_ocr import ocr_report
        self.config(cursor='watch')
        self.update_idletasks()
        try:
            _ok, lines = ocr_report()
        finally:
            self.config(cursor='')
        win = tk.Toplevel(self)
        win.title('OCR check')
        win.geometry('820x480')
        box = tk.Text(win, wrap='word', font=('Consolas', 10))
        box.pack(fill='both', expand=True, padx=10, pady=10)
        box.insert('1.0', '\n'.join(lines))
        box.configure(state='disabled')
        ttk.Button(win, text='Close', command=win.destroy).pack(pady=(0, 10))

    def tab_changed(self, _event=None):
        chosen = self.tabs.select()
        if chosen == str(self.brain_tab) and self.brain_grid is None:
            self.reload_brain()
        elif chosen == str(self.history_tab):
            self.refresh_history()
        elif chosen == str(self.routes_tab) and self.route_grid is None:
            self.reload_routes()

    def browse(self, var, kind, key):
        name = filedialog.askopenfilename(filetypes=[('Excel workbook', '*.xlsx'), ('All files', '*.*')]) \
               if kind == 'file' else filedialog.askdirectory()
        if name:
            if key == 'brain_path' and (self.brain_dirty or self.route_dirty) and not messagebox.askyesno(
                    'Unsaved edits', 'Discard unsaved SorterTbl and PathTbl edits and select a new workbook?'):
                return
            var.set(name)
            self.invalidate()
            if key == 'brain_path':
                self.brain_grid = None
                self.brain_dirty = False
                self.route_grid = None
                self.route_dirty = False

    def invalidate(self):
        self.plan = None
        self.run_button.configure(state='disabled')
        self.export_button.configure(state='disabled')

    def collect(self):
        d = dict(self.data)
        for key, var in self.vars.items():
            d[key] = var.get().strip()
        d['allow_absolute_paths'] = True  # Only within IT-approved storage base.
        d['default_month_style'] = self.month_style.get()
        d['default_trust_mode'] = bool(self.default_trust.get())
        d['trust_previous_month_approved_rule_ids'] = sorted(self.approved_trust_rule_ids)
        d['payroll_numbered_suffixes_enabled'] = bool(self.payroll_suffixes.get())
        d['destination_root'] = self.approved_root.get().strip()
        d['enable_ocr'] = bool(self.enable_ocr.get())
        d['date_filter_mode'] = self.filter_mode.get()
        d['date_filter_since'] = self.filter_since.get().strip()
        try:
            d['first_run_lookback_days'] = max(1, int(self.filter_lookback.get()))
        except (tk.TclError, ValueError):
            d['first_run_lookback_days'] = 30
        d['ignore_unsupported_types'] = bool(self.ignore_unsupported.get())
        return d

    def save(self):
        self.data = self.collect()
        SETTINGS.write_text(json.dumps(self.data, indent=2), encoding='utf-8')
        self.invalidate()
        self.status_bar.set('Saved settings.json. Preview to load changes.')

    def run_preview(self):
        if self.brain_dirty or self.route_dirty:
            messagebox.showwarning('Unsaved rules', 'Save or discard changes in either Brain Editor before previewing.')
            return
        try:
            self.data = self.collect()
            self.status_bar.set('Scanning documents... (big folders and scanned PDFs can take a minute)')
            self.config(cursor='watch')
            self.update_idletasks()
            self.plan = preview(self.data)
            self.clear_table(self.table)
            for i, it in enumerate(self.plan.items):
                self.paint_item(i)
            self.update_counts()
            self.export_button.configure(state='normal')
            note = (self.plan.filter_note + ' ') if self.plan.filter_note else ''
            self.status_bar.set('Read-only preview complete. ' + note
                                + 'Year/month folders will be created only upon approval.')
        except Exception as exc:
            self.invalidate()
            messagebox.showerror('Preview failed', str(exc))
        finally:
            self.config(cursor='')

    def paint_item(self, index):
        """Keep Treeview rows mapped to Plan.items with stable numeric IDs."""
        it = self.plan.items[index]
        iid = str(index)
        values = (it.status, it.source_filename, it.client, it.document_type,
                  it.document_period, it.target_path, it.reason)
        if self.table.exists(iid):
            self.table.item(iid, values=values, tags=(it.status,))
        else:
            self.table.insert('', 'end', iid=iid, values=values, tags=(it.status,))

    def update_counts(self):
        if not self.plan:
            return
        from collections import Counter
        c = Counter(it.status for it in self.plan.items)
        self.count.set(f'{len(self.plan.items)} files  |  {self.plan.rules_count} Brain rules  |  '
                       f'{c["READY"]} READY  |  {c["APPROVED"]} MANUALLY APPROVED  |  '
                       f'{c["REVIEW"]} REVIEW  |  {c["REJECTED"]} REJECTED  |  {c["ERROR"]} ERROR')
        extra = ''
        if self.plan.skipped_by_date:
            extra += f'  |  {self.plan.skipped_by_date} older files skipped by date filter'
        if self.plan.skipped_unsupported:
            extra += f'  |  {self.plan.skipped_unsupported} unreadable-type files hidden'
        if extra:
            self.count.set(self.count.get() + extra)
        pending = c['READY'] + c['APPROVED'] + c['REJECTED']
        self.run_button.configure(state='normal' if pending else 'disabled')

    def review_selected(self):
        if not self.plan:
            messagebox.showinfo('Preview required', 'Click Preview Sort first.')
            return
        selected = self.table.selection()
        if not selected:
            messagebox.showinfo('Select a document', 'Select a preview row to inspect.')
            return
        index = int(selected[0])
        item = self.plan.items[index]
        dialog = tk.Toplevel(self)
        dialog.title('Document Review — ' + item.source_filename)
        dialog.geometry('860x580')
        dialog.transient(self)
        dialog.grab_set()
        body = ttk.Frame(dialog, padding=15)
        body.pack(fill='both', expand=True)
        ttk.Label(body, text='Review document and suggested destination',
                  font=('Segoe UI', 13, 'bold')).pack(anchor='w', pady=(0, 8))
        values = (
            ('File', item.source_filename),
            ('Status', item.status),
            ('Suggested Client', item.client or '(none)'),
            ('Document Type', item.document_type or '(none)'),
            ('Reporting Month', item.document_period or '(not reliably identified)'),
            ('Statement / Report Date', item.document_date or '(full date not identified)'),
            ('Brain Rule', item.rule_row or '(none)'),
            ('Evidence', item.match_evidence or '(no qualifying evidence)'),
            ('Reason for Hold', item.original_review_reason or item.reason),
            ('Proposed Destination', item.target_path or '(no complete destination suggestion)'),
        )
        for title, value in values:
            r = ttk.Frame(body)
            r.pack(fill='x', pady=4)
            ttk.Label(r, text=title + ':', width=24).pack(side='left', anchor='n')
            ttk.Label(r, text=value, wraplength=580, justify='left').pack(side='left', fill='x', expand=True)
        ttk.Label(body, text='Inspect the original document yourself before overriding a missing identifier. '
                  'Approving authorizes moving to the proposed path on Finalize; rejecting keeps it in Stomach.',
                  wraplength=780, foreground='#555555').pack(anchor='w', pady=(10, 5))
        bar = ttk.Frame(body)
        bar.pack(side='bottom', fill='x', pady=(12, 0))
        ttk.Button(bar, text='Close', command=dialog.destroy).pack(side='right', padx=(8, 0))
        if item.status in ('REVIEW', 'READY'):
            ttk.Button(bar, text='Inspect Date Clues...', command=lambda: self.inspect_date_clues(item, dialog)).pack(side='left', padx=(0, 7))
            ttk.Button(bar, text='Inspect Identification...', command=lambda: self.inspect_identification(item, dialog)).pack(side='left', padx=(0, 7))
            def show_correction():
                dialog.destroy()
                self.correct_selected()  # waits for the correction window to close
                if self.plan and self.table.selection():
                    self.review_selected()  # display corrected destination before finalization
            ttk.Button(bar, text='Correct Destination...', command=show_correction).pack(side='left')
        if item.status == 'REVIEW':
            def decide(approve):
                if approve:
                    if not item.target_path or (not item.document_period and item.path_sequence != 'none') or not item.rule_row:
                        messagebox.showwarning('Cannot approve',
                            'The bot has no complete dated destination. The item remains REVIEW. '
                            'Update its rule/date information and preview again.', parent=dialog)
                        return
                    if not messagebox.askyesno('Verify manual approval',
                        'Have you independently opened and verified the document, the client/account, '
                        'the reporting month (if required) and the EXACT proposed destination?\n\n'
                        f'{item.source_filename}\n→ {item.target_path}\n\n'
                        'This action bypasses automatic identity requirements. '
                        'The manual approval will be recorded in audit reports.', parent=dialog):
                        return
                    try:
                        approve_review_item(item)
                    except ValueError as exc:
                        messagebox.showerror('Cannot approve', str(exc), parent=dialog)
                        return
                else:
                    if not messagebox.askyesno('Reject proposed sort',
                        'Mark this document REJECTED? It will remain in Stomach and the decision will '
                        'be logged when you finalize the batch.', parent=dialog):
                        return
                    reject_review_item(item)
                self.paint_item(index)
                self.update_counts()
                self.status_bar.set('Manual review decision pending. Click Finalize Decisions / Sort to record it.')
                dialog.destroy()
            ttk.Button(bar, text='Reject / Leave Unsorted', command=lambda: decide(False)).pack(side='right', padx=6)
            ttk.Button(bar, text='Approve Suggested Destination',
                       state='normal' if item.target_path and (item.document_period or item.path_sequence == 'none') and item.rule_row else 'disabled',
                       command=lambda: decide(True)).pack(side='right', padx=6)

    @staticmethod
    def _prepare_inspection_grab(dialog, owner=None):
        """Nested modal inspectors must own the grab and return it on close."""
        if owner is not None:
            dialog.transient(owner)
        dialog.grab_set()
        dialog.focus_set()
        def finish():
            try:
                dialog.grab_release()
            except tk.TclError:
                pass
            dialog.destroy()
            if owner is not None and owner.winfo_exists():
                owner.grab_set()
                owner.focus_force()
        dialog._close_inspection=finish
        dialog.protocol('WM_DELETE_WINDOW', finish)

    def inspect_date_clues(self, item, owner=None):
        """Show short extracted date contexts locally; never write text to reports."""
        try:
            from sorter_core import extract_document
            from sorter_periods import date_diagnostics
            raw = extract_document(Path(item.source_path), enable_ocr=bool(self.enable_ocr.get()))
            clues = date_diagnostics(raw, item.document_type)
            dialog = tk.Toplevel(owner or self)
            dialog.title('Local date diagnostics — ' + item.source_filename)
            dialog.geometry('940x560')
            self._prepare_inspection_grab(dialog, owner)
            pane = ttk.Frame(dialog, padding=12)
            pane.pack(fill='both', expand=True)
            ttk.Label(pane, text='Read-only local date clues. No document text is uploaded or saved.').pack(anchor='w', pady=(0, 8))
            editor = tk.Text(pane, wrap='word', font=('Consolas', 10))
            editor.pack(fill='both', expand=True)
            date_text='\n'.join(clues) if clues else 'No date patterns extracted.'
            editor.insert('1.0', date_text)
            editor.configure(state='disabled')
            buttons=ttk.Frame(pane);buttons.pack(fill='x',pady=8)
            showing_raw=tk.BooleanVar(value=False)
            def toggle_text():
                showing_raw.set(not showing_raw.get())
                editor.configure(state='normal')
                editor.delete('1.0','end')
                if showing_raw.get():
                    # Local-only debugging. Never save employee/client text.
                    lines=raw.splitlines()
                    editor.insert('1.0','\n'.join(f'Line {i+1}: {t}' for i,t in enumerate(lines[:350])))
                    if len(lines)>350:
                        editor.insert('end',f'\n... {len(lines)-350} more lines omitted')
                    toggle_button.configure(text='Show Date Clues')
                else:
                    editor.insert('1.0',date_text)
                    toggle_button.configure(text='Show Extracted Text')
                editor.configure(state='disabled')
            toggle_button=ttk.Button(buttons,text='Show Extracted Text',command=toggle_text)
            toggle_button.pack(side='left')
            ttk.Button(buttons, text='Close', command=dialog._close_inspection).pack(side='right')
        except Exception as exc:
            messagebox.showerror('Date diagnostics unavailable', str(exc))

    def inspect_identification(self, item, owner=None):
        """Read-only on-device evidence behind competing Brain rule assessments."""
        try:
            from sorter_core import extract_document, read_rules, normalize, identification_diagnostics
            raw = extract_document(Path(item.source_path), enable_ocr=bool(self.enable_ocr.get()))
            rules, _ = read_rules(Path(self.plan.brain_path))
            aliases = {normalize(k): v for k,v in self.data.get('document_type_aliases', {}).items()}
            lines = identification_diagnostics(rules, Path(item.source_path).suffix.lower(), raw, aliases,
                                               Path(item.source_path).name, Path(item.source_path))
            dialog=tk.Toplevel(owner or self)
            dialog.title('Local identification diagnostics — '+item.source_filename)
            dialog.geometry('940x560')
            self._prepare_inspection_grab(dialog, owner)
            pane=ttk.Frame(dialog,padding=12);pane.pack(fill='both',expand=True)
            ttk.Label(pane,text='Read-only evidence. Does not change Brain or move files.').pack(anchor='w',pady=(0,8))
            editor=tk.Text(pane,wrap='word',font=('Consolas',10));editor.pack(fill='both',expand=True)
            editor.insert('1.0','\n'.join(lines));editor.configure(state='disabled')
            ttk.Button(pane,text='Close',command=dialog._close_inspection).pack(anchor='e',pady=8)
        except Exception as exc:
            messagebox.showerror('Identification diagnostics unavailable',str(exc))

    def correct_selected(self):
        """A human chooses named categories; no manual paths can be entered here."""
        if not self.plan:
            messagebox.showinfo('Preview required', 'Click Preview Sort first.')
            return
        selected = self.table.selection()
        if not selected:
            messagebox.showinfo('Select a document', 'Select a file in the preview table first.')
            return
        ix = int(selected[0])
        item = self.plan.items[ix]
        if item.status not in ('REVIEW', 'READY'):
            messagebox.showwarning('Correction unavailable', 'Correct a REVIEW or READY document. Preview again to revise a finalized decision.')
            return
        routes = self.plan.routes
        clients = sorted({r.client for r in routes}, key=str.casefold)
        if not clients:
            messagebox.showwarning('No usable routes', 'Add routes to the Routing Brain, then Preview Sort again.')
            return
        d = tk.Toplevel(self)
        d.title('Correct Destination — ' + item.source_filename)
        d.geometry('850x630')
        d.transient(self)
        d.grab_set()
        frame = ttk.Frame(d, padding=16)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text='Correct destination (human verification required)',
                  font=('Segoe UI', 14, 'bold')).grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 10))
        ttk.Label(frame, text='Original suggested destination:').grid(row=1, column=0, sticky='nw', pady=6)
        ttk.Label(frame, text=item.target_path or '(none)', wraplength=560).grid(row=1, column=1, sticky='w')
        ttk.Label(frame, text='Document / original hold reason:').grid(row=2, column=0, sticky='nw', pady=6)
        ttk.Label(frame, text=item.source_filename + ' — ' + item.reason, wraplength=560).grid(row=2, column=1, sticky='w')

        client_var = tk.StringVar(value=item.client if item.client in clients else '')
        type_var = tk.StringVar(value=item.document_type)
        year_var = tk.StringVar(value=item.document_period[:4] if item.document_period else '')
        month_var = tk.StringVar(value=calendar.month_name[int(item.document_period[5:7])]
                                if item.document_period else '')
        day_var = tk.StringVar(value=str(int(item.document_date[-2:])) if item.document_date else '')
        notes_var = tk.StringVar()
        fields = [('Verified client', client_var), ('Verified document type', type_var),
                  ('Verified reporting year', year_var), ('Verified reporting month', month_var),
                  ('Verified statement/report day', day_var), ('Why is this correction needed?', notes_var)]
        ttk.Label(frame, text=fields[0][0]).grid(row=3, column=0, sticky='w', pady=7)
        cb_client = ttk.Combobox(frame, textvariable=client_var, values=clients, state='readonly', width=55)
        cb_client.grid(row=3, column=1, sticky='w')
        ttk.Label(frame, text=fields[1][0]).grid(row=4, column=0, sticky='w', pady=7)
        cb_type = ttk.Combobox(frame, textvariable=type_var, state='readonly', width=55)
        cb_type.grid(row=4, column=1, sticky='w')

        def update_types(_=None):
            available = sorted({r.document_type for r in routes if route_norm(r.client) == route_norm(client_var.get())}, key=str.casefold)
            cb_type.configure(values=available)
            if type_var.get() not in available:
                type_var.set('')
        cb_client.bind('<<ComboboxSelected>>', update_types)
        update_types()
        ttk.Label(frame, text=fields[2][0]).grid(row=5, column=0, sticky='w', pady=7)
        ttk.Entry(frame, textvariable=year_var, width=12).grid(row=5, column=1, sticky='w')
        ttk.Label(frame, text=fields[3][0]).grid(row=6, column=0, sticky='w', pady=7)
        ttk.Combobox(frame, textvariable=month_var, values=list(calendar.month_name)[1:], state='readonly',
                     width=24).grid(row=6, column=1, sticky='w')
        ttk.Label(frame, text=fields[4][0]).grid(row=7, column=0, sticky='w', pady=7)
        ttk.Entry(frame, textvariable=day_var, width=12).grid(row=7, column=1, sticky='w')
        ttk.Label(frame, text=fields[5][0]).grid(row=8, column=0, sticky='w', pady=7)
        ttk.Entry(frame, textvariable=notes_var, width=70).grid(row=8, column=1, sticky='w')
        ttk.Label(frame, text='For Path Sequence none, date fields are ignored. Otherwise enter the exact date, not assumed month end. Check the full destination before approval. '
                  'This action bypasses automatic identity/date matching and is auditable.',
                  foreground='#555555', wraplength=770).grid(row=9, column=0, columnspan=2, sticky='w', pady=10)
        proposed_text = tk.StringVar(value='No corrected destination calculated yet.')
        ttk.Label(frame, textvariable=proposed_text, wraplength=600, foreground='#164e63').grid(row=10, column=0, columnspan=2, sticky='w', pady=8)
        frame.columnconfigure(1, weight=1)
        buttons = ttk.Frame(frame)
        buttons.grid(row=11, column=0, columnspan=2, sticky='e', pady=14)
        staged = {'item': None}
        approve_button = ttk.Button(buttons, text='Approve Corrected Destination', state='disabled')

        def check():
            staged['item'] = None
            approve_button.configure(state='disabled')
            try:
                from sorter_routes import choose_route
                direct = choose_route(routes, client_var.get(), type_var.get()).path_sequence == 'none'
                if not direct and not year_var.get().strip().isdigit():
                    raise ValueError('Enter the four-digit reporting year')
                if not direct and month_var.get() not in list(calendar.month_name):
                    raise ValueError('Choose a reporting month')
                month = 1 if direct else list(calendar.month_name).index(month_var.get())
                choice = propose_correction(self.plan, item, client_var.get(), type_var.get(),
                                            2000 if direct else int(year_var.get()), month, notes_var.get(),
                                            int(day_var.get()) if day_var.get().strip().isdigit() and not direct else None)
                staged['item'] = choice
                proposed_text.set('Corrected destination:\n' + choice.target_path + '\n\n'
                                  'Note: original identification was NOT asserted correct; manual override is recorded.')
                approve_button.configure(state='normal')
            except Exception as exc:
                proposed_text.set('Cannot propose destination: ' + str(exc))

        def approve():
            choice = staged['item']
            if not choice:
                return
            # Ensure user did not edit any field after calculating proposal.
            try:
                from sorter_routes import choose_route
                direct = choose_route(routes, client_var.get(), type_var.get()).path_sequence == 'none'
                fresh = propose_correction(self.plan, item, client_var.get(), type_var.get(),
                                           2000 if direct else int(year_var.get()),
                                           1 if direct else list(calendar.month_name).index(month_var.get()),
                                           notes_var.get(), int(day_var.get()) if day_var.get().strip().isdigit() and not direct else None)
            except Exception as exc:
                messagebox.showerror('Correction invalid', str(exc), parent=d)
                return
            if fresh.target_path != choice.target_path or fresh.review_notes != choice.review_notes:
                messagebox.showwarning('Changed selection', 'Selections changed after calculation. Check the proposed destination again.', parent=d)
                return
            if not messagebox.askyesno('Authorize manual correction',
                'Have you verified client, document type, and date if required?\n\n'
                + choice.target_path + '\n\nThis file will move only after Finalize Decisions / Sort.', parent=d):
                return
            self.plan.items[ix] = fresh
            self.paint_item(ix)
            self.update_counts()
            self.status_bar.set('Manual correction approved, not moved. Click Finalize Decisions / Sort to complete.')
            d.destroy()

        ttk.Button(buttons, text='Cancel', command=d.destroy).pack(side='right', padx=6)
        approve_button.configure(command=approve)
        approve_button.pack(side='right', padx=6)
        ttk.Button(buttons, text='Check Proposed Destination', command=check).pack(side='right', padx=6)
        d.wait_window()

    def export(self):
        if self.plan:
            try:
                p = save_preview(self.plan)
                messagebox.showinfo('Preview saved', f'Saved CSV to:\n{p}')
            except Exception as exc:
                messagebox.showerror('Could not save preview', str(exc))

    def run_sort(self):
        if not self.plan:
            return
        ready = sum(it.status == 'READY' for it in self.plan.items)
        approved = sum(it.status == 'APPROVED' for it in self.plan.items)
        rejected = sum(it.status == 'REJECTED' for it in self.plan.items)
        if not messagebox.askyesno('Confirm file moves and review decisions',
                                   f'MOVE {ready} automatically qualified + {approved} manually approved documents?\n'
                                   f'LOG {rejected} manual rejection(s)?\n\n'
                                   'New year/month folders are created only where necessary. '
                                   'All other files stay in Stomach; existing files are never overwritten.'):
            return
        try:
            report, history, counts = execute(self.plan)
            self.invalidate()
            self.status_bar.set(f'Complete: {counts}. Report: {report.name}')
            self.refresh_history()
            self.refresh_last_run_label()
            self.tabs.select(self.history_tab)
            messagebox.showinfo('Sort complete', f'{counts}\n\nView destinations on the Last Sort tab.\nReport:\n{report}')
        except Exception as exc:
            self.invalidate()
            messagebox.showerror('Sort failed', str(exc))

    def brain_path(self):
        return resolve_path(APP_ROOT, self.vars['brain_path'].get().strip())

    @staticmethod
    def clear_table(table):
        for item in table.get_children():
            table.delete(item)

    def reload_brain(self):
        if self.brain_dirty and not messagebox.askyesno('Discard edits?',
                             'Discard unsaved app edits and reload from the Excel workbook?'):
            return
        try:
            grid = load_brain_grid(self.brain_path(), self.collect().get('rules_sheet', ''))
            self.brain_grid = grid
            self.edit_rows = [dict(row) for row in grid.rows]
            self.brain_dirty = False
            self.paint_brain()
        except Exception as exc:
            messagebox.showerror('Brain reload failed', str(exc))

    def paint_brain(self):
        self.clear_table(self.brain_table)
        for i, row in enumerate(self.edit_rows):
            self.brain_table.insert('', 'end', iid=str(i), values=tuple(row.get(k, '') for k in COLUMNS))
        name = self.brain_grid.sheet_name if self.brain_grid else '(not loaded)'
        self.brain_status.set(f'{len(self.edit_rows)} Brain rows  |  Sheet: {name}  |  '
                              f'{"UNSAVED EDITS" if self.brain_dirty else "Synced with loaded Excel version"}')
        self.invalidate()

    def edit_selected(self):
        if self.brain_grid is None:
            self.reload_brain()
            return
        selected = self.brain_table.selection()
        if not selected:
            messagebox.showinfo('Select a Brain rule', 'Click a row, then Edit selected rule.')
            return
        self.edit_dialog(int(selected[0]))

    def add_rule(self):
        if self.brain_grid is None:
            self.reload_brain()
            return
        self.edit_dialog(None)

    def edit_dialog(self, index):
        editing = index is not None
        existing = self.edit_rows[index] if editing else {key: '' for key in COLUMNS}
        dialog = tk.Toplevel(self)
        dialog.title('Edit Brain rule' if editing else 'Add Brain rule')
        dialog.transient(self)
        dialog.grab_set()
        dialog.geometry('820x660')
        body = ttk.Frame(dialog, padding=14)
        body.pack(fill='both', expand=True)
        widgets = {}
        for ix, key in enumerate(COLUMNS):
            ttk.Label(body, text=COLUMN_LABELS[key]).grid(row=ix, column=0, sticky='w', pady=7)
            var = tk.StringVar(value=existing.get(key, ''))
            widgets[key] = var
            ttk.Entry(body, textvariable=var, width=70).grid(row=ix, column=1, sticky='ew', pady=6, padx=(8, 0))
        body.columnconfigure(1, weight=1)

        def commit():
            updated = {k: var.get().strip() for k, var in widgets.items()}
            if not any(updated.values()):
                messagebox.showerror('Blank row', 'Enter at least one field, or cancel.', parent=dialog)
                return
            if not updated['Client'] or not updated['Document Type']:
                messagebox.showerror('Missing required fields', 'Client and Document Type are required. Rename may be blank for direct intake.', parent=dialog)
                return
            if editing:
                updated['_excel_row'] = existing.get('_excel_row')
                self.edit_rows[index] = updated
            else:
                self.edit_rows.append(updated)
            self.brain_dirty = True
            self.paint_brain()
            dialog.destroy()
        button_row = ttk.Frame(body)
        button_row.grid(row=len(COLUMNS), column=1, sticky='e', pady=12)
        ttk.Button(button_row, text='Cancel', command=dialog.destroy).pack(side='right', padx=4)
        ttk.Button(button_row, text='Apply to editor', command=commit).pack(side='right', padx=4)
        dialog.wait_window()

    def delete_rule(self):
        chosen = self.brain_table.selection()
        if not chosen:
            messagebox.showinfo('Select a rule', 'Click a rule to delete from the editor.')
            return
        if messagebox.askyesno('Delete Brain rule?',
                               'Remove the selected rule from the editor? Excel remains unchanged until Save to Excel Brain.\n'
                               'On save, only the mapped cells in this Excel row are cleared; other worksheets are untouched.'):
            self.edit_rows.pop(int(chosen[0]))
            self.brain_dirty = True
            self.paint_brain()

    def save_brain(self):
        if self.brain_grid is None:
            self.reload_brain()
            return
        if self.brain_path() != self.brain_grid.path:
            messagebox.showwarning('Brain path changed', 'The Excel Brain path has changed. Reload the Brain before saving.')
            return
        if self.route_dirty:
            messagebox.showwarning('Unsaved PathTbl edits', 'Save or discard PathTbl changes first.')
            return
        if not self.brain_dirty:
            messagebox.showinfo('No edits', 'The app has no unsaved Brain edits.')
            return
        if not messagebox.askyesno('Write to Excel?',
             'Save these edits to the Excel Brain?\nA timestamped backup will be created first.\n'
             'Close the Brain in Excel before saving. If someone else edited the workbook, saving will be blocked.'):
            return
        try:
            backup = save_brain_grid(self.brain_grid, self.edit_rows)
            self.brain_dirty = False
            self.brain_grid = None
            self.route_grid = None
            self.reload_brain()
            self.invalidate()
            self.status_bar.set(f'Brain saved. Backup: {backup.name}. Preview again before moving files.')
            messagebox.showinfo('Brain synchronized', f'Saved Excel Brain.\nBackup at:\n{backup}')
        except Exception as exc:
            messagebox.showerror('Brain NOT saved', str(exc))

    def refresh_history(self):
        try:
            folder = resolve_path(APP_ROOT, self.vars['reports_folder'].get().strip())
            timestamp, rows = read_last_sort(folder)
            self.clear_table(self.history_table)
            for row in rows:
                values = tuple(row.get(k, '') for k in ('timestamp', 'status', 'source_filename', 'client',
                                                      'document_period', 'target_path', 'reason'))
                self.history_table.insert('', 'end', values=values, tags=(row.get('status', ''),))
            sorted_num = sum(row.get('status') == 'SORTED' for row in rows)
            self.history_status.set(
                f'Last run: {timestamp}  |  {len(rows)} files  |  {sorted_num} sorted  |  '
                f'{len(rows)-sorted_num} held/rejected/error' if rows else 'No completed sorting report found.')
        except Exception as exc:
            messagebox.showerror('Last Sort not available', str(exc))

    def open_reports(self):
        folder = resolve_path(APP_ROOT, self.vars['reports_folder'].get().strip())
        folder.mkdir(parents=True, exist_ok=True)
        if sys.platform.startswith('win'):
            os.startfile(str(folder))
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', str(folder)])
        else:
            subprocess.Popen(['xdg-open', str(folder)])


if __name__ == '__main__':
    SorterApp().mainloop()
