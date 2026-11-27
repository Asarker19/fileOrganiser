"""FileOrganiser: local, conservative financial/legal document organiser."""
from __future__ import annotations
import csv
import json
import os
import re
import sys
import uuid
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

APP = 'FileOrganiser'
DATA_DIR = Path(os.getenv('LOCALAPPDATA') or Path.home()) / APP
MANIFEST = DATA_DIR / 'last_operation.json'
EXTENSIONS = {'.pdf', '.docx', '.xlsx', '.xlsm', '.xls', '.csv', '.txt', '.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp', '.tif', '.tiff'}
CATEGORIES = [
 '01_Legal/Contracts', '01_Legal/Trust_Deeds', '01_Legal/Other',
 '02_Financial/Banking', '02_Financial/Loans', '02_Financial/Statements', '02_Financial/Invoices',
 '03_Tax/Tax_Returns', '03_Tax/BAS', '03_Tax/ATO',
 '04_Property/Purchase_and_Sale', '04_Property/Mortgages', '04_Property/Rental', '04_Property/Other',
 '05_SMSF/Establishment', '05_SMSF/Trustees', '05_SMSF/Investments', '05_SMSF/Compliance',
 '06_Insurance/Policies', '06_Insurance/Claims',
 '07_Business/ASIC', '07_Business/Company_Records',
 '08_Images/Unclassified', '99_Needs_Review',
]
RULES = [
 ('05_SMSF/Establishment','SMSF_Trust_Deed', ['self managed superannuation fund', 'smsf'], ['trust deed', 'deed of establishment']),
 ('05_SMSF/Trustees','SMSF_Trustee', ['smsf', 'superannuation fund'], ['trustee', 'director consent']),
 ('05_SMSF/Investments','SMSF_Investment', ['smsf', 'superannuation fund'], ['investment', 'holding trust', 'bare trust']),
 ('05_SMSF/Compliance','SMSF_Compliance', ['smsf', 'superannuation fund'], ['audit', 'annual return', 'compliance']),
 ('03_Tax/Tax_Returns','Tax_Return', [], ['tax return', 'income tax return', 'notice of assessment']),
 ('03_Tax/BAS','Business_Activity_Statement', [], ['business activity statement', 'bas statement']),
 ('03_Tax/ATO','ATO_Correspondence', [], ['australian taxation office', 'ato correspondence']),
 ('06_Insurance/Claims','Insurance_Claim', [], ['insurance claim', 'claim number', 'claim reference']),
 ('06_Insurance/Policies','Insurance_Policy', [], ['certificate of insurance', 'insurance policy', 'product disclosure statement']),
 ('04_Property/Purchase_and_Sale','Property_Contract', [], ['contract of sale', 'contract for sale', 'property purchase contract']),
 ('04_Property/Mortgages','Mortgage_Document', [], ['mortgage statement', 'mortgage agreement', 'loan security']),
 ('04_Property/Rental','Tenancy_Document', [], ['residential tenancy agreement', 'rental agreement', 'lease agreement']),
 ('02_Financial/Loans','Loan_Statement', [], ['home loan statement', 'loan statement', 'loan agreement']),
 ('02_Financial/Banking','Bank_Statement', [], ['bank statement', 'account statement', 'transaction statement']),
 ('02_Financial/Invoices','Invoice', [], ['tax invoice', 'invoice number', 'invoice no']),
 ('02_Financial/Statements','Financial_Statement', [], ['financial statement', 'balance sheet', 'profit and loss']),
 ('07_Business/ASIC','ASIC_Document', [], ['australian securities and investments commission', 'asic', 'certificate of registration of a company']),
 ('07_Business/Company_Records','Company_Record', [], ['company constitution', 'minutes of meeting', 'director resolution']),
 ('01_Legal/Trust_Deeds','Trust_Deed', [], ['trust deed', 'deed of trust']),
 ('01_Legal/Contracts','Agreement', [], ['agreement between', 'service agreement', 'contract agreement']),
]

def safe_stem(value: str) -> str:
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', value).strip(' .')
    value = re.sub(r'\s+', '_', value)
    return value[:105] or 'Unnamed'

def extract_text(path: Path) -> str:
    """Text only; never OCR or upload content. Read at most early pages/cells."""
    ext = path.suffix.lower()
    try:
        if ext == '.pdf':
            from pypdf import PdfReader
            reader = PdfReader(str(path), strict=False)
            if reader.is_encrypted:
                return ''
            return '\n'.join((page.extract_text() or '') for page in list(reader.pages)[:4])[:14000]
        if ext == '.docx':
            from docx import Document
            d = Document(str(path))
            s = '\n'.join(p.text for p in d.paragraphs[:120])
            for t in d.tables[:4]:
                s += '\n' + '\n'.join(' '.join(c.text for c in r.cells) for r in t.rows[:20])
            return s[:14000]
        if ext in ('.xlsx', '.xlsm'):
            from openpyxl import load_workbook
            wb = load_workbook(str(path), read_only=True, data_only=True)
            chunks = []
            for ws in wb.worksheets[:3]:
                chunks.append(ws.title)
                for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 0, 35), max_col=min(ws.max_column or 0, 12), values_only=True):
                    chunks.append(' '.join(str(v) for v in row if v is not None))
            wb.close()
            return '\n'.join(chunks)[:14000]
        if ext in ('.csv', '.txt'):
            with open(path, encoding='utf-8-sig', errors='replace') as f:
                return f.read(12000)
    except Exception:
        return ''
    return ''

def classify(path: Path):
    name = path.stem.lower().replace('_', ' ').replace('-', ' ')
    content = extract_text(path).lower()
    haystack = name + '\n' + content
    for folder, label, context, keywords in RULES:
        if context and not any(x in haystack for x in context):
            continue
        if any(x in haystack for x in keywords):
            # Name-only matches are less reliable, but are still reviewable.
            confidence = 'Medium' if any(x in name for x in keywords) and not content else 'High'
            return folder, label, confidence, 'Matched document terms'
    if path.suffix.lower() in {'.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp', '.tif', '.tiff'}:
        return '08_Images/Unclassified', 'Image', 'Low', 'Image content not analysed (OCR not included)'
    return '99_Needs_Review', 'Document', 'Low', 'No reliable classification; original name retained'

def propose(path: Path):
    folder, label, confidence, reason = classify(path)
    # Only infer year when it is in the filename, never assume first date in the body is the document date.
    years = re.findall(r'(?<!\d)(20\d{2}|19\d{2})(?!\d)', path.stem)
    year = years[0] if len(set(years)) == 1 else ''
    if confidence == 'Low':
        new_name = path.name
    else:
        stem = safe_stem(path.stem)
        # Preserve original filename information rather than dropping identities or dates.
        new_name = safe_stem('_'.join(filter(None, [year, label, stem]))) + path.suffix
    return folder, new_name, confidence, reason

WINDOWS_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}

def valid_component(value: str) -> bool:
    if not value or value in ('.', '..') or value.endswith(('.', ' ')):
        return False
    if re.search(r'[<>:"/\\|?*\x00-\x1f]', value):
        return False
    if value.split('.')[0].upper() in WINDOWS_RESERVED:
        return False
    return True

def normalise_folder(value: str) -> str:
    # The destination is always relative to Organised_Documents.
    return value.strip().replace('\\', '/')

def valid_folder(value: str) -> bool:
    parts = value.split('/')
    return len(value) <= 240 and all(valid_component(part) for part in parts)

def valid_filename(value: str, original_extension: str) -> bool:
    return (len(value) <= 240 and valid_component(value)
            and Path(value).suffix.lower() == original_extension.lower())

def unique_path(folder: Path, name: str, reserved: set[str]):
    original = Path(name)
    base, suffix = original.stem, original.suffix
    n = 0
    while True:
        candidate = folder / (name if n == 0 else f'{base} ({n}){suffix}')
        if not candidate.exists() and str(candidate).casefold() not in reserved:
            reserved.add(str(candidate).casefold())
            return candidate
        n += 1

class Organiser(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('FileOrganiser | Legal & Financial Documents')
        self.geometry('1220x720')
        self.minsize(920, 550)
        self.path_var = tk.StringVar()
        self.recursive_var = tk.BooleanVar(value=True)
        self.status = tk.StringVar(value='Choose a folder to begin. No files will move during preview.')
        self.rows = []
        self.plan_valid = False
        self._build()

    def _build(self):
        bar = ttk.Frame(self, padding=12); bar.pack(fill='x')
        ttk.Label(bar, text='Folder to organise:').pack(side='left')
        ent = ttk.Entry(bar, textvariable=self.path_var); ent.pack(side='left', fill='x', expand=True, padx=8)
        self.path_var.trace_add('write', lambda *_: self._invalidate())
        ttk.Button(bar, text='Browse', command=self.browse).pack(side='left')
        ttk.Checkbutton(bar, text='Include child folders', variable=self.recursive_var, command=self._invalidate).pack(side='left', padx=(12,0))
        tools = ttk.Frame(self, padding=(12, 0, 12, 12)); tools.pack(fill='x')
        ttk.Button(tools, text='1. Preview', command=self.preview).pack(side='left', padx=(0, 8))
        self.organise_btn = ttk.Button(tools, text='2. Organise Approved Files', command=self.organise, state='disabled')
        self.organise_btn.pack(side='left', padx=(0,8))
        ttk.Button(tools, text='Undo Last Organise', command=self.undo).pack(side='left', padx=(0,8))
        ttk.Button(tools, text='Export Preview CSV', command=self.export).pack(side='left', padx=(0,8))
        self.edit_btn = ttk.Button(tools, text='Edit Selected Document', command=self.edit_selected, state='disabled')
        self.edit_btn.pack(side='left')
        ttk.Label(self, text='Double-click Keep original folder to toggle Yes/No (default: No). Yes leaves the file and its name untouched. Edit Selected Document changes destinations and filenames.', padding=(12,0,12,7)).pack(anchor='w')
        frame = ttk.Frame(self, padding=(12,0,12,4)); frame.pack(fill='both', expand=True)
        cols = ('include','source_folder','original','folder','keep_original','filename','confidence','reason')
        self.tree = ttk.Treeview(frame, columns=cols, show='headings', selectmode='browse')
        settings = {'include':(70,'Include'),'source_folder':(270,'Original subfolder'),'original':(220,'Original filename'),'folder':(240,'Destination folder'),
                    'keep_original':(145,'Keep original folder'),'filename':(300,'Suggested filename'),'confidence':(85,'Confidence'),'reason':(280,'Reason')}
        for k,(w,t) in settings.items():
            self.tree.heading(k, text=t); self.tree.column(k, width=w, minwidth=65)
        yscroll = ttk.Scrollbar(frame, orient='vertical', command=self.tree.yview)
        xscroll = ttk.Scrollbar(frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=0,column=0,sticky='nsew'); yscroll.grid(row=0,column=1,sticky='ns'); xscroll.grid(row=1,column=0,sticky='ew')
        frame.rowconfigure(0,weight=1); frame.columnconfigure(0,weight=1)
        self.tree.bind('<Double-1>',self.edit_cell)
        self.tree.bind('<<TreeviewSelect>>', lambda _e: self._update_edit_state())
        self.tree.bind('<Return>', lambda _e: self.edit_selected())
        ttk.Label(self, textvariable=self.status, padding=(12,8)).pack(anchor='w')
        self.progress = ttk.Progressbar(self, mode='determinate'); self.progress.pack(fill='x', padx=12)
        ttk.Label(self, text='Activity log (file names and status only; document contents are not saved):', padding=(12,9,0,2)).pack(anchor='w')
        self.logbox = tk.Text(self, height=7, state='disabled', wrap='word'); self.logbox.pack(fill='x', padx=12, pady=(0,12))

    def log(self, message):
        self.logbox.config(state='normal')
        self.logbox.insert('end', f'{datetime.now():%H:%M:%S}  {message}\n')
        self.logbox.see('end'); self.logbox.config(state='disabled'); self.update_idletasks()

    def _invalidate(self):
        self.plan_valid=False; self.organise_btn.config(state='disabled')
        if hasattr(self, 'edit_btn'): self.edit_btn.config(state='disabled')

    def _update_edit_state(self):
        if hasattr(self, 'edit_btn'):
            self.edit_btn.config(state='normal' if self.plan_valid and self.tree.selection() else 'disabled')

    def browse(self):
        chosen=filedialog.askdirectory(title='Choose a folder containing documents')
        if chosen: self.path_var.set(chosen)

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for i,r in enumerate(self.rows):
            self.tree.insert('', 'end', iid=str(i), values=(('Yes' if r['include'] else 'No'),r['source_folder'],r['source'].name,r['folder'],('Yes' if r['keep_original'] else 'No'),r['filename'],r['confidence'],r['reason']))

    def _source_files(self, base: Path):
        """Yield eligible files, safely excluding symlink directories and output tree."""
        ignored_names = {'Organised_Documents'}
        app_files = {Path(sys.executable).resolve(), Path(__file__).resolve()}
        if not self.recursive_var.get():
            iterator = ((base, [], [p.name for p in base.iterdir() if p.is_file()]) for _ in range(1))
        else:
            def walk():
                for root, dirs, files in os.walk(base, topdown=True, followlinks=False):
                    root_path = Path(root)
                    dirs[:] = [d for d in dirs if not (root_path == base and d in ignored_names)
                               and not (root_path / d).is_symlink()]
                    yield root_path, dirs, files
            iterator = walk()
        found = []
        for root, _dirs, filenames in iterator:
            for name in filenames:
                path = root / name
                if (path.suffix.lower() in EXTENSIONS and not path.is_symlink()
                        and path.is_file() and path.resolve() not in app_files):
                    found.append(path)
        return sorted(found, key=lambda x: str(x.relative_to(base)).casefold())

    def preview(self):
        base=Path(self.path_var.get()).expanduser()
        if not base.is_dir(): return messagebox.showerror(APP, 'Select an existing folder.')
        base=base.resolve()
        self._invalidate(); self.rows=[]
        try:
            files=self._source_files(base)
            self.progress['maximum']=max(1,len(files)); self.progress['value']=0
            for idx,f in enumerate(files):
                folder,filename,confidence,reason=propose(f)
                st=f.stat()
                parent=f.parent.relative_to(base).as_posix()
                self.rows.append(dict(source=f,source_folder=parent,folder=folder,filename=filename,
                                      confidence=confidence,reason=reason,include=True,keep_original=False,
                                      size=st.st_size,mtime=st.st_mtime_ns))
                self.progress['value']=idx+1
                if idx % 10 == 0: self.update_idletasks()
        except Exception as ex:
            self.rows=[]; self.refresh(); return messagebox.showerror(APP,f'Unable to scan folder: {ex}')
        self.refresh(); self.plan_valid=True; self.organise_btn.config(state='normal' if self.rows else 'disabled')
        self._update_edit_state()
        unknown=sum(r['confidence']=='Low' for r in self.rows)
        folders=len(set(r['source_folder'] for r in self.rows if r['source_folder'] != '.'))
        self.status.set(f'Preview only: {len(self.rows)} eligible files across {folders} child folders. '
                        f'{unknown} low-confidence suggestions. Nothing moved.')
        self.log(f'Preview complete: {len(self.rows)} files across {folders} child folders; {unknown} low confidence.')

    def edit_cell(self, event):
        if self.tree.identify('region', event.x, event.y) != 'cell':
            return
        rowid = self.tree.identify_row(event.y)
        if not rowid or not self.plan_valid:
            return
        col = self.tree.identify_column(event.x)
        if col == '#1':
            r = self.rows[int(rowid)]
            r['include'] = not r['include']
            self.tree.set(rowid, 'include', 'Yes' if r['include'] else 'No')
            self._update_plan_status()
            return
        if col == '#5':
            r = self.rows[int(rowid)]
            r['keep_original'] = not r['keep_original']
            self.tree.set(rowid, 'keep_original', 'Yes' if r['keep_original'] else 'No')
            self._update_plan_status()
            return
        if col in ('#4', '#6'):
            self.show_editor(int(rowid))

    def _update_plan_status(self):
        to_move = sum(r['include'] and not r['keep_original'] for r in self.rows)
        kept = sum(r['include'] and r['keep_original'] for r in self.rows)
        skipped = sum(not r['include'] for r in self.rows)
        self.status.set(f'Preview: {to_move} to organise, {kept} kept in original folder, {skipped} excluded. Nothing moved.')

    def edit_selected(self):
        selected = self.tree.selection()
        if selected and self.plan_valid:
            self.show_editor(int(selected[0]))
        else:
            messagebox.showinfo(APP, 'Preview a folder and select a document first.')

    def show_editor(self, index):
        r = self.rows[index]
        window = tk.Toplevel(self)
        window.title('Edit document destination and filename')
        window.transient(self)
        window.grab_set()
        window.geometry('740x405')
        window.minsize(630, 390)
        body = ttk.Frame(window, padding=16)
        body.pack(fill='both', expand=True)
        ttk.Label(body, text='Original file: ' + r['source'].name + '  |  From: ' + r['source_folder'], wraplength=680).pack(anchor='w', pady=(0, 12))
        keep_var = tk.BooleanVar(value=r['keep_original'])
        ttk.Checkbutton(body, text='Keep in original subfolder (do not move or rename this file)', variable=keep_var).pack(anchor='w', pady=(0, 12))
        ttk.Label(body, text='Destination folder (relative to Organised_Documents):').pack(anchor='w')
        folder_var = tk.StringVar(value=r['folder'])
        folder_box = ttk.Combobox(body, textvariable=folder_var, values=CATEGORIES)
        folder_box.pack(fill='x', pady=(4, 4))
        ttk.Label(body, text='Choose a category or type your own, e.g. 05_SMSF/Trustees/Signed_Documents.', foreground='#555').pack(anchor='w', pady=(0, 12))
        ttk.Label(body, text='Suggested filename (keep the original file extension):').pack(anchor='w')
        filename_var = tk.StringVar(value=r['filename'])
        filename_entry = ttk.Entry(body, textvariable=filename_var)
        filename_entry.pack(fill='x', pady=(4, 10))
        preview_var = tk.StringVar()
        def update_preview(*_):
            if keep_var.get():
                preview_var.set('Result: Keep unchanged at ' + str(r['source']))
            else:
                preview_var.set('Destination: Organised_Documents/' + normalise_folder(folder_var.get()) + '/' + filename_var.get().strip())
        folder_var.trace_add('write', update_preview)
        filename_var.trace_add('write', update_preview)
        keep_var.trace_add('write', update_preview)
        update_preview()
        ttk.Label(body, textvariable=preview_var, wraplength=690, foreground='#444').pack(anchor='w', pady=(0, 10))
        def save():
            folder = normalise_folder(folder_var.get())
            filename = filename_var.get().strip()
            if not valid_folder(folder):
                return messagebox.showerror(APP, 'Use a relative folder such as 05_SMSF/Trustees/Signed_Documents.\nAbsolute paths, .., empty sections, and invalid Windows folder names are not allowed.', parent=window)
            if not valid_filename(filename, r['source'].suffix):
                return messagebox.showerror(APP, 'Use a valid Windows filename with the same extension as the original (e.g. .pdf or .docx).', parent=window)
            r['folder'] = folder
            r['filename'] = filename
            r['keep_original'] = keep_var.get()
            r['reason'] = 'Manually edited'
            r['confidence'] = 'Reviewed'
            self.tree.item(str(index), values=('Yes' if r['include'] else 'No', r['source_folder'], r['source'].name, folder, ('Yes' if r['keep_original'] else 'No'), filename, r['confidence'], r['reason']))
            self.tree.selection_set(str(index))
            self._update_plan_status()
            self.log('Updated preview for ' + r['source'].name + ' (no files moved).')
            window.destroy()
        buttons = ttk.Frame(body)
        buttons.pack(fill='x', pady=(3, 0))
        ttk.Button(buttons, text='Save Changes', command=save).pack(side='right')
        ttk.Button(buttons, text='Cancel', command=window.destroy).pack(side='right', padx=(0, 10))
        filename_entry.focus_set()
        window.bind('<Escape>', lambda _e: window.destroy())

    def validate_plan(self,base):
        selected=[r for r in self.rows if r['include'] and not r['keep_original']]
        for r in selected:
            src=r['source']
            # Resolve containment, and prevent symlink source paths/ancestors.
            try:
                rel=src.relative_to(base)
            except ValueError:
                raise ValueError(f'Source is outside selected folder: {src}')
            if (not src.is_file() or src.is_symlink() or
                    any(p.is_symlink() for p in list(src.parents) if p != base and p.is_relative_to(base)) or
                    (len(rel.parts) > 1 and rel.parts[0] == 'Organised_Documents') or
                    (not self.recursive_var.get() and src.parent != base)):
                raise ValueError(f'Source is no longer an eligible regular file: {src}')
            st=src.stat()
            if st.st_size!=r['size'] or st.st_mtime_ns!=r['mtime']:
                raise ValueError(f'Source changed since preview: {src.name}. Preview again.')
            if not valid_folder(r['folder']) or not valid_filename(r['filename'], src.suffix):
                raise ValueError('Invalid proposed destination for '+src.name)
        return selected

    def organise(self):
        if not self.plan_valid: return
        base=Path(self.path_var.get()).resolve()
        try: selected=self.validate_plan(base)
        except Exception as e: return messagebox.showerror(APP,str(e))
        if not selected: return messagebox.showinfo(APP,'No files to move. Documents marked Keep original folder will stay unchanged.')
        if MANIFEST.exists():
            try:
                old=json.loads(MANIFEST.read_text(encoding='utf-8'))
                if old.get('moves'):
                    if not messagebox.askyesno(APP,'A previous Undo history exists. Continuing will replace it. Continue?'): return
            except Exception: pass
        reserved=set(); moves=[]
        for r in selected:
            dest=unique_path(base/'Organised_Documents'/r['folder'],r['filename'],reserved)
            moves.append((r['source'],dest))
        kept=sum(r['include'] and r['keep_original'] for r in self.rows)
        if not messagebox.askyesno(APP,f'Move {len(moves)} files into Organised_Documents?\nKeep {kept} files unchanged in their original folders?\n\nFiles in child folders will be moved, but source folders will be retained.\nExisting files will not be overwritten.'):return
        DATA_DIR.mkdir(parents=True,exist_ok=True)
        history={'id':uuid.uuid4().hex,'created':datetime.now().isoformat(),'root':str(base),'moves':[]}
        # Save progressively so interruption cannot wipe already completed operations.
        MANIFEST.write_text(json.dumps(history,indent=2),encoding='utf-8')
        completed=0; self.progress['maximum']=len(moves);self.progress['value']=0
        for source,dest in moves:
            try:
                dest.parent.mkdir(parents=True,exist_ok=True)
                if not source.exists() or dest.exists(): raise FileExistsError('Source missing or destination now exists')
                source.rename(dest)  # Same-volume rename; on Windows fails if target exists
                history['moves'].append({'from':str(source),'to':str(dest)})
                MANIFEST.write_text(json.dumps(history,indent=2),encoding='utf-8')
                completed+=1; self.log(f'MOVED: {source.relative_to(base)}  ->  {dest.relative_to(base)}')
            except Exception as e: self.log(f'SKIPPED: {source.relative_to(base)} ({e})')
            self.progress['value']+=1;self.update_idletasks()
        self._invalidate();self.status.set(f'Moved {completed}/{len(moves)} files. Undo is available for successfully moved files.')
        messagebox.showinfo(APP,f'Organised {completed} files. {len(moves)-completed} skipped.\nUse Undo Last Organise if necessary.')

    def undo(self):
        if not MANIFEST.exists(): return messagebox.showinfo(APP,'No previous operation to undo.')
        try: history=json.loads(MANIFEST.read_text(encoding='utf-8'))
        except Exception as e: return messagebox.showerror(APP,f'Cannot load Undo history: {e}')
        moves=history.get('moves',[])
        if not moves: return messagebox.showinfo(APP,'No moves available to undo.')
        if not messagebox.askyesno(APP,f'Undo {len(moves)} moved files?\nIf an original location is occupied, that file will be skipped.'):return
        remaining=[]; restored=0
        for item in reversed(moves):
            source=Path(item['to']); target=Path(item['from'])
            try:
                if not source.is_file() or source.is_symlink() or target.exists(): raise FileExistsError('File missing, changed, or original location occupied')
                target.parent.mkdir(parents=True,exist_ok=True)
                source.rename(target)
                restored+=1;self.log(f'UNDO: {source.name} -> {target.name}')
            except Exception as e:
                remaining.append(item);self.log(f'UNDO SKIPPED: {source.name} ({e})')
        history['moves']=list(reversed(remaining))
        MANIFEST.write_text(json.dumps(history,indent=2),encoding='utf-8')
        self.status.set(f'Undo restored {restored} files; {len(remaining)} could not be restored.')
        self._invalidate();messagebox.showinfo(APP,f'Restored {restored} files. {len(remaining)} unresolved.')

    def export(self):
        if not self.rows: return messagebox.showinfo(APP,'Preview first.')
        path=filedialog.asksaveasfilename(title='Save preview',defaultextension='.csv',filetypes=[('CSV','*.csv')])
        if not path:return
        with open(path,'w',newline='',encoding='utf-8-sig') as f:
            w=csv.writer(f);w.writerow(['Include','Original subfolder','Original relative path','Suggested Folder','Keep original folder','Suggested Filename','Effective action','Confidence','Reason'])
            for r in self.rows:
                action = 'Skip' if not r['include'] else ('Keep unchanged' if r['keep_original'] else 'Move and rename')
                w.writerow([r['include'],r['source_folder'],str(r['source'].relative_to(Path(self.path_var.get()).resolve())),r['folder'],r['keep_original'],r['filename'],action,r['confidence'],r['reason']])
        self.log('Preview CSV exported.')

if __name__=='__main__': Organiser().mainloop()
