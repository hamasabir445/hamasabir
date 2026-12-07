"""A small bilingual desktop tool for cleaning Excel worksheets."""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import pandas as pd

TEXT = {
    'English': ['Excel Cleaner', 'Open Excel', 'Remove duplicates', 'Trim text', 'Search:', 'Export result', 'Reset', 'Rows', 'Choose a worksheet', 'Open a workbook first.', 'Saved successfully.', 'No matching rows.'],
    'کوردی': ['پاککەرەوەی Excel', 'کردنەوەی Excel', 'سڕینەوەی دووبارە', 'سڕینەوەی بۆشایی', 'گەڕان:', 'هەناردەکردن', 'گەڕاندنەوە', 'ڕیز', 'شیت هەڵبژێرە', 'سەرەتا فایلێک بکەرەوە.', 'بە سەرکەوتوویی پاشەکەوت کرا.', 'هیچ ئەنجامێک نەدۆزرایەوە.']
}

def clean_frame(frame, trim=False, deduplicate=False):
    result = frame.copy()
    if trim:
        for column in result.columns:
            result[column] = result[column].map(lambda x: x.strip() if isinstance(x, str) else x)
    if deduplicate:
        result = result.drop_duplicates()
    return result.reset_index(drop=True)

def filter_frame(frame, query):
    query = query.strip()
    if not query:
        return frame.copy()
    mask = pd.Series(False, index=frame.index)
    for column in frame.columns:
        mask |= frame[column].astype('string').str.contains(query, case=False, regex=False, na=False)
    return frame.loc[mask].copy()

class App:
    def __init__(self, root):
        self.root = root
        root.geometry('950x560')
        root.minsize(700, 400)
        self.original = self.current = None
        self.source = None
        self.language = tk.StringVar(value='English')
        self.query = tk.StringVar()
        self.status = tk.StringVar()
        self.sheet = tk.StringVar()
        bar = ttk.Frame(root, padding=10)
        bar.pack(fill='x')
        self.buttons = []
        for index, action in [(1,self.open), (2,self.dedupe), (3,self.trim), (6,self.reset), (5,self.export)]:
            button = ttk.Button(bar, command=action)
            button.pack(side='left', padx=3)
            self.buttons.append((index,button))
        language = ttk.Combobox(bar, textvariable=self.language, values=list(TEXT), state='readonly', width=10)
        language.pack(side='right')
        language.bind('<<ComboboxSelected>>', lambda _: self.translate())
        filters = ttk.Frame(root, padding=10)
        filters.pack(fill='x')
        self.sheet_label = ttk.Label(filters)
        self.sheet_label.pack(side='left', padx=5)
        self.sheets = ttk.Combobox(filters, textvariable=self.sheet, state='readonly', width=20)
        self.sheets.pack(side='left')
        self.sheets.bind('<<ComboboxSelected>>', lambda _: self.load_sheet())
        self.search_label = ttk.Label(filters)
        self.search_label.pack(side='left', padx=8)
        ttk.Entry(filters, textvariable=self.query).pack(side='left', fill='x', expand=True)
        self.query.trace_add('write', lambda *_: self.refresh())
        table = ttk.Frame(root, padding=10)
        table.pack(fill='both', expand=True)
        table.rowconfigure(0, weight=1)
        table.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(table, show='headings')
        self.tree.grid(row=0, column=0, sticky='nsew')
        for orient, command, position in [('vertical', self.tree.yview, (0,1)), ('horizontal', self.tree.xview, (1,0))]:
            scroll = ttk.Scrollbar(table, orient=orient, command=command)
            scroll.grid(row=position[0], column=position[1], sticky='ns' if orient=='vertical' else 'ew')
            self.tree.configure(**{('yscrollcommand' if orient=='vertical' else 'xscrollcommand'):scroll.set})
        ttk.Label(root, textvariable=self.status, padding=10).pack(anchor='w')
        self.translate()

    def t(self, index): return TEXT[self.language.get()][index]
    def translate(self):
        self.root.title(self.t(0))
        for index, button in self.buttons: button.configure(text=self.t(index))
        self.search_label.configure(text=self.t(4))
        self.sheet_label.configure(text=self.t(8))
        self.refresh()
    def open(self):
        path = filedialog.askopenfilename(filetypes=[('Excel workbook', '*.xlsx')])
        if not path: return
        try:
            with pd.ExcelFile(path) as workbook: names = workbook.sheet_names
            self.source = path
            self.sheets.configure(values=names)
            self.sheet.set(names[0])
            self.load_sheet()
        except Exception as exc: messagebox.showerror(self.t(0), str(exc))
    def load_sheet(self):
        try:
            frame = pd.read_excel(self.source, sheet_name=self.sheet.get(), dtype=object)
            self.original = frame
            self.current = frame.copy()
            self.query.set('')
            self.refresh()
        except Exception as exc: messagebox.showerror(self.t(0), str(exc))
    def ready(self):
        if self.current is not None: return True
        messagebox.showinfo(self.t(0), self.t(9))
        return False
    def dedupe(self):
        if self.ready(): self.current = clean_frame(self.current, deduplicate=True); self.refresh()
    def trim(self):
        if self.ready(): self.current = clean_frame(self.current, trim=True); self.refresh()
    def reset(self):
        if self.ready(): self.current = self.original.copy(); self.query.set(''); self.refresh()
    def refresh(self):
        if self.current is None: return
        frame = filter_frame(self.current, self.query.get())
        children = self.tree.get_children()
        if children: self.tree.delete(*children)
        ids = [f'c{i}' for i in range(len(frame.columns))]
        self.tree.configure(columns=ids)
        for col, name in zip(ids, frame.columns):
            self.tree.heading(col, text=str(name)); self.tree.column(col, width=140, anchor='center')
        for row in frame.head(1000).itertuples(index=False, name=None):
            self.tree.insert('', 'end', values=['' if pd.isna(v) else str(v) for v in row])
        self.status.set(f'{self.t(7)}: {len(frame)} | Preview: {min(len(frame), 1000)}')
    def export(self):
        if not self.ready(): return
        path = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel workbook','*.xlsx')])
        if not path: return
        if Path(path).resolve() == Path(self.source).resolve():
            messagebox.showerror(self.t(0), 'Choose a different file to protect the original workbook.'); return
        try:
            filter_frame(self.current, self.query.get()).to_excel(path, index=False)
            messagebox.showinfo(self.t(0), self.t(10))
        except Exception as exc: messagebox.showerror(self.t(0), str(exc))

if __name__ == '__main__':
    root = tk.Tk()
    App(root)
    root.mainloop()
