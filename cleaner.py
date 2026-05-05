import os
import sys
import zipfile
import tempfile
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from lxml import etree

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False

# ---------------------------------------------------------------------------
# Document processing
# ---------------------------------------------------------------------------

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = f'{{{W_NS}}}'


def _remove_elements(root, tag):
    for elem in root.findall(f'.//{W}{tag}'):
        parent = elem.getparent()
        if parent is not None:
            parent.remove(elem)


def _unwrap_elements(root, tag):
    changed = True
    while changed:
        changed = False
        for elem in root.findall(f'.//{W}{tag}'):
            parent = elem.getparent()
            if parent is None:
                continue
            idx = list(parent).index(elem)
            for child in list(elem):
                parent.insert(idx, child)
                idx += 1
            parent.remove(elem)
            changed = True


def process_document_xml(xml_bytes):
    root = etree.fromstring(xml_bytes)

    for tag in ['del', 'moveFrom', 'moveFromRangeStart', 'moveFromRangeEnd']:
        _remove_elements(root, tag)

    for tag in ['ins', 'moveTo']:
        _unwrap_elements(root, tag)

    for tag in ['moveToRangeStart', 'moveToRangeEnd']:
        _remove_elements(root, tag)

    for tag in ['rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange',
                'trPrChange', 'tcPrChange', 'tblGridChange']:
        _remove_elements(root, tag)

    for tag in ['commentRangeStart', 'commentRangeEnd', 'commentReference']:
        _remove_elements(root, tag)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def make_empty_xml(root_tag, namespace, prefix='w'):
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<{prefix}:{root_tag} xmlns:{prefix}="{namespace}"></{prefix}:{root_tag}>'
    ).encode('utf-8')


def process_docx(input_path, output_docx_path):
    with tempfile.TemporaryDirectory() as tmpdir:
        with zipfile.ZipFile(input_path, 'r') as z:
            z.extractall(tmpdir)

        word_dir = os.path.join(tmpdir, 'word')

        doc_xml = os.path.join(word_dir, 'document.xml')
        if os.path.exists(doc_xml):
            with open(doc_xml, 'rb') as f:
                data = f.read()
            with open(doc_xml, 'wb') as f:
                f.write(process_document_xml(data))

        comment_defs = {
            'comments.xml': ('comments', W_NS, 'w'),
            'commentsExtended.xml': (
                'commentsEx',
                'http://schemas.microsoft.com/office/word/2012/wordml', 'w15'),
            'commentsIds.xml': (
                'commentsIds',
                'http://schemas.microsoft.com/office/word/2016/wordml/cid', 'w16cid'),
        }
        for fname, (root_tag, ns, prefix) in comment_defs.items():
            path = os.path.join(word_dir, fname)
            if os.path.exists(path):
                with open(path, 'wb') as f:
                    f.write(make_empty_xml(root_tag, ns, prefix))

        with zipfile.ZipFile(output_docx_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for dirpath, _, filenames in os.walk(tmpdir):
                for filename in filenames:
                    file_path = os.path.join(dirpath, filename)
                    arcname = os.path.relpath(file_path, tmpdir).replace('\\', '/')
                    zout.write(file_path, arcname)


def convert_to_pdf(docx_path, pdf_path):
    from docx2pdf import convert
    convert(docx_path, pdf_path)


def run_pipeline(input_path, pdf_path):
    tmp_docx_fd, tmp_docx = tempfile.mkstemp(suffix='.docx')
    os.close(tmp_docx_fd)
    try:
        process_docx(input_path, tmp_docx)
        convert_to_pdf(tmp_docx, pdf_path)
    finally:
        try:
            os.unlink(tmp_docx)
        except OSError:
            pass


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

BG       = '#f0f2f5'
CARD_BG  = '#ffffff'
ACCENT   = '#4f46e5'
ACCENT_H = '#4338ca'
GRAY     = '#6b7280'
LGRAY    = '#e5e7eb'
SUCCESS  = '#166534'
SUCCESS_BG = '#f0fdf4'
ERROR    = '#991b1b'
ERROR_BG = '#fef2f2'
FONT     = ('Segoe UI', 10)
FONT_SM  = ('Segoe UI', 9)
FONT_LG  = ('Segoe UI', 13, 'bold')


class App:
    def __init__(self, root):
        self.root = root
        self.root.title('DOCX → PDF Cleaner')
        self.root.configure(bg=BG)
        self.root.resizable(False, False)
        self._build_ui()
        self._center()

    # ------------------------------------------------------------------
    # Layout
    # ------------------------------------------------------------------

    def _build_ui(self):
        outer = tk.Frame(self.root, bg=BG)
        outer.pack(padx=24, pady=24)

        card = tk.Frame(outer, bg=CARD_BG, bd=0, relief='flat',
                        highlightbackground=LGRAY, highlightthickness=1)
        card.pack()

        inner = tk.Frame(card, bg=CARD_BG)
        inner.pack(padx=36, pady=32)

        # Title
        tk.Label(inner, text='DOCX → PDF Cleaner', font=FONT_LG,
                 bg=CARD_BG, fg='#1a1a2e').pack()
        tk.Label(inner,
                 text='Accepts all tracked changes, removes comments,\nand exports a clean PDF.',
                 font=FONT_SM, bg=CARD_BG, fg=GRAY, justify='center').pack(pady=(4, 20))

        # Drop zone
        self.drop_frame = tk.Frame(inner, bg=CARD_BG, bd=2, relief='groove',
                                   highlightbackground='#d1d5db', highlightthickness=2,
                                   cursor='hand2')
        self.drop_frame.pack(fill='x', ipadx=20, ipady=28)

        self.drop_icon  = tk.Label(self.drop_frame, text='📄', font=('Segoe UI', 28),
                                   bg=CARD_BG)
        self.drop_icon.pack()
        self.drop_label = tk.Label(self.drop_frame,
                                   text='Drag & drop a .docx file here\nor click Browse',
                                   font=FONT_SM, bg=CARD_BG, fg=GRAY, justify='center')
        self.drop_label.pack(pady=(6, 0))

        # Register drag-and-drop if available
        if HAS_DND:
            for widget in (self.drop_frame, self.drop_icon, self.drop_label):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind('<<Drop>>', self._on_drop)
                widget.dnd_bind('<<DragEnter>>', self._on_drag_enter)
                widget.dnd_bind('<<DragLeave>>', self._on_drag_leave)

        for widget in (self.drop_frame, self.drop_icon, self.drop_label):
            widget.bind('<Button-1>', lambda e: self._browse())

        # File info row (hidden initially)
        self.info_frame = tk.Frame(inner, bg='#f9fafb', bd=1, relief='solid',
                                   highlightbackground=LGRAY, highlightthickness=1)
        self.file_icon_lbl = tk.Label(self.info_frame, text='📝', font=('Segoe UI', 18),
                                      bg='#f9fafb')
        self.file_icon_lbl.pack(side='left', padx=(12, 8), pady=8)
        txt_frame = tk.Frame(self.info_frame, bg='#f9fafb')
        txt_frame.pack(side='left', fill='x', expand=True, pady=8)
        self.file_name_lbl = tk.Label(txt_frame, text='', font=('Segoe UI', 9, 'bold'),
                                      bg='#f9fafb', fg='#111827', anchor='w')
        self.file_name_lbl.pack(fill='x')
        self.file_size_lbl = tk.Label(txt_frame, text='', font=('Segoe UI', 8),
                                      bg='#f9fafb', fg='#9ca3af', anchor='w')
        self.file_size_lbl.pack(fill='x')

        # Convert button
        self.convert_btn = tk.Button(
            inner, text='Convert to PDF', font=('Segoe UI', 10, 'bold'),
            bg=ACCENT, fg='white', activebackground=ACCENT_H, activeforeground='white',
            relief='flat', bd=0, padx=0, pady=10, cursor='hand2',
            command=self._start_conversion)

        # Status label
        self.status_lbl = tk.Label(inner, text='', font=FONT_SM,
                                   bg=CARD_BG, fg=GRAY)

        # Steps row
        steps_frame = tk.Frame(inner, bg=CARD_BG)
        steps_frame.pack(fill='x', pady=(20, 0))
        steps = [
            ('✅', 'Accept changes', 'Insertions & deletions resolved'),
            ('🗑️', 'Remove comments', 'All annotations cleared'),
            ('📑', 'Export PDF', 'Via Microsoft Word'),
        ]
        for icon, title, desc in steps:
            f = tk.Frame(steps_frame, bg='#f9fafb', bd=1, relief='solid',
                         highlightbackground=LGRAY, highlightthickness=1)
            f.pack(side='left', fill='both', expand=True, padx=(0, 4) if icon != '📑' else 0)
            tk.Label(f, text=icon, font=('Segoe UI', 16), bg='#f9fafb').pack(pady=(10, 2))
            tk.Label(f, text=title, font=('Segoe UI', 8, 'bold'),
                     bg='#f9fafb', fg='#374151').pack()
            tk.Label(f, text=desc, font=('Segoe UI', 7),
                     bg='#f9fafb', fg=GRAY, wraplength=110, justify='center').pack(pady=(2, 10))

        self._input_path = None

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def _center(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f'+{(sw - w) // 2}+{(sh - h) // 2}')

    def _set_drop_style(self, active: bool):
        color = ACCENT if active else '#d1d5db'
        bg    = '#eef2ff' if active else CARD_BG
        self.drop_frame.config(highlightbackground=color)
        for w in (self.drop_frame, self.drop_icon, self.drop_label):
            w.config(bg=bg)

    def _show_file(self, path):
        self._input_path = path
        size = os.path.getsize(path)
        size_str = f'{size / 1024:.1f} KB' if size < 1_048_576 else f'{size / 1_048_576:.1f} MB'
        self.file_name_lbl.config(text=os.path.basename(path))
        self.file_size_lbl.config(text=size_str)
        self.info_frame.pack(fill='x', pady=(12, 0))
        self.convert_btn.pack(fill='x', pady=(12, 0))
        self.status_lbl.config(text='', fg=GRAY)
        self.status_lbl.pack(pady=(8, 0))

    def _set_status(self, msg, color=GRAY):
        self.status_lbl.config(text=msg, fg=color)
        self.root.update_idletasks()

    # ------------------------------------------------------------------
    # Event handlers
    # ------------------------------------------------------------------

    def _on_drop(self, event):
        self._set_drop_style(False)
        path = event.data.strip().strip('{}')
        if not path.lower().endswith('.docx'):
            messagebox.showerror('Unsupported file', 'Please drop a .docx file.')
            return
        self._show_file(path)

    def _on_drag_enter(self, event):
        self._set_drop_style(True)

    def _on_drag_leave(self, event):
        self._set_drop_style(False)

    def _browse(self):
        path = filedialog.askopenfilename(
            title='Select a Word document',
            filetypes=[('Word Documents', '*.docx'), ('All files', '*.*')]
        )
        if path:
            self._show_file(path)

    def _start_conversion(self):
        if not self._input_path:
            return

        base = os.path.splitext(self._input_path)[0]
        pdf_path = base + '_final.pdf'

        # Ask where to save
        save_path = filedialog.asksaveasfilename(
            title='Save PDF as',
            initialfile=os.path.basename(pdf_path),
            defaultextension='.pdf',
            filetypes=[('PDF files', '*.pdf')]
        )
        if not save_path:
            return

        self.convert_btn.config(state='disabled')
        self._set_status('⏳  Processing…')

        def worker():
            try:
                run_pipeline(self._input_path, save_path)
                self.root.after(0, self._on_success, save_path)
            except Exception as exc:
                self.root.after(0, self._on_error, str(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _on_success(self, pdf_path):
        self.convert_btn.config(state='normal')
        self._set_status('✅  Done! PDF saved.', SUCCESS)
        if messagebox.askyesno('Success',
                               f'PDF saved to:\n{pdf_path}\n\nOpen containing folder?'):
            subprocess.Popen(f'explorer /select,"{pdf_path}"')

    def _on_error(self, msg):
        self.convert_btn.config(state='normal')
        self._set_status('❌  Error — see details below.', ERROR)
        messagebox.showerror('Conversion failed', msg)


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == '__main__':
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
        # Warn once if tkinterdnd2 missing
        root.after(200, lambda: messagebox.showwarning(
            'Drag & drop unavailable',
            'Install tkinterdnd2 for drag-and-drop support:\n  pip install tkinterdnd2\n\nYou can still use the Browse button.'
        ))

    app = App(root)
    root.mainloop()
