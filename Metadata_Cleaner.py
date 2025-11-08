"""
Metadata Cleaner — Privacy Purifier
Single-file Python project with a simple Tkinter GUI + CLI to preview and remove metadata from common files:
- Images: JPEG, PNG (EXIF and basic info)
- PDFs: remove document info metadata
- DOCX: remove core properties
- XLSX: remove workbook properties

Features:
- Preview metadata (where supported)
- Clean (overwrite or create _cleaned copy)
- Log cleaned fields and a summary report

Requirements (install via pip):
pip install pillow piexif pypdf python-docx openpyxl exifread

Notes:
- PNG metadata removal is limited: some textual chunks may be removed by creating a new Image with no info.
- For PDF, we rewrite pages to a fresh PdfWriter and clear metadata.
- For DOCX/XLSX we clear core properties.
- For other file types, the tool will skip.

Usage:
- As GUI: run the script and use the buttons.
- As CLI: python metadata_cleaner.py --clean file1.jpg file2.pdf --overwrite

"""

import os
import sys
import argparse
import tempfile
import shutil
import logging
from pathlib import Path
from typing import List, Dict

# Image handling
from PIL import Image
import piexif
import exifread

# PDF
from pypdf import PdfReader, PdfWriter

# DOCX
from docx import Document

# XLSX
from openpyxl import load_workbook

# GUI
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')

SUPPORTED_IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.tif', '.tiff'}
SUPPORTED_PDF_EXTS = {'.pdf'}
SUPPORTED_DOCX_EXTS = {'.docx'}
SUPPORTED_XLSX_EXTS = {'.xlsx'}


def preview_image_metadata(path: Path) -> Dict:
    """Return EXIF metadata dict (human-friendly) for JPEG/TIFF. For PNG, returns info dict."""
    meta = {}
    try:
        with open(path, 'rb') as f:
            tags = exifread.process_file(f, stop_tag='UNDEF', details=False)
        if tags:
            for k, v in tags.items():
                meta[k] = str(v)
        else:
            # Try Pillow info (for PNG text chunks)
            img = Image.open(path)
            info = img.info
            for k, v in info.items():
                meta[k] = str(v)
    except Exception as e:
        logging.debug(f"preview_image_metadata error for {path}: {e}")
    return meta


def clean_image(path: Path, out_path: Path) -> Dict:
    """Remove EXIF/metadata from an image and save to out_path.
    Returns a dict of removed keys (best-effort reporting).
    """
    removed = {}
    suffix = path.suffix.lower()
    try:
        if suffix in {'.jpg', '.jpeg', '.tif', '.tiff'}:
            # Use piexif to remove exif
            try:
                piexif.remove(str(path))
                # piexif.remove overwrites the file — we'll instead load and save to out_path to be safe
            except Exception:
                # Continue — sometimes piexif.remove fails on certain files
                pass
            img = Image.open(path)
            data = list(img.getdata())
            img_no_exif = Image.new(img.mode, img.size)
            img_no_exif.putdata(data)
            # Save without exif
            img_no_exif.save(out_path, format=img.format)
            removed['exif'] = 'removed (jpeg/tiff)'
        elif suffix == '.png':
            img = Image.open(path)
            data = list(img.getdata())
            img_clean = Image.new(img.mode, img.size)
            img_clean.putdata(data)
            # Do not copy info dict — this drops textual metadata
            img_clean.save(out_path, format='PNG')
            removed['png_text_chunks'] = 'removed (best-effort)'
        else:
            logging.warning(f"Unsupported image type for cleaning: {path}")
    except Exception as e:
        logging.error(f"Failed to clean image {path}: {e}")
        raise
    return removed


def preview_pdf_metadata(path: Path) -> Dict:
    meta = {}
    try:
        reader = PdfReader(str(path))
        info = reader.metadata
        if info:
            for k, v in info.items():
                meta[str(k)] = str(v)
    except Exception as e:
        logging.debug(f"preview_pdf_metadata error for {path}: {e}")
    return meta


def clean_pdf(path: Path, out_path: Path) -> Dict:
    removed = {}
    try:
        reader = PdfReader(str(path))
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        # Clear metadata
        writer.add_metadata({})
        with open(out_path, 'wb') as f:
            writer.write(f)
        removed['pdf_metadata'] = 'cleared'
    except Exception as e:
        logging.error(f"Failed to clean pdf {path}: {e}")
        raise
    return removed


def preview_docx_metadata(path: Path) -> Dict:
    meta = {}
    try:
        doc = Document(str(path))
        cp = doc.core_properties
        fields = [
            'author', 'category', 'comments', 'content_status', 'created', 'identifier', 'keywords',
            'language', 'last_modified_by', 'last_printed', 'modified', 'revision', 'subject', 'title'
        ]
        for f in fields:
            val = getattr(cp, f, None)
            if val:
                meta[f] = str(val)
    except Exception as e:
        logging.debug(f"preview_docx_metadata error for {path}: {e}")
    return meta


def clean_docx(path: Path, out_path: Path) -> Dict:
    removed = {}
    try:
        doc = Document(str(path))
        cp = doc.core_properties
        # Set known core properties to empty
        cp.author = ''
        cp.category = ''
        cp.comments = ''
        cp.content_status = ''
        cp.identifier = ''
        cp.keywords = ''
        cp.language = ''
        cp.last_modified_by = ''
        cp.revision = ''
        cp.subject = ''
        cp.title = ''
        # Note: created/modified are read-only on some systems; we attempt but may be ignored
        try:
            cp.created = None
            cp.modified = None
        except Exception:
            pass
        doc.save(str(out_path))
        removed['docx_core_properties'] = 'cleared (best-effort)'
    except Exception as e:
        logging.error(f"Failed to clean docx {path}: {e}")
        raise
    return removed


def preview_xlsx_metadata(path: Path) -> Dict:
    meta = {}
    try:
        wb = load_workbook(filename=str(path), read_only=True)
        props = wb.properties
        for attr in ['title', 'subject', 'creator', 'keywords', 'description', 'lastModifiedBy']:
            val = getattr(props, attr, None)
            if val:
                meta[attr] = str(val)
        wb.close()
    except Exception as e:
        logging.debug(f"preview_xlsx_metadata error for {path}: {e}")
    return meta


def clean_xlsx(path: Path, out_path: Path) -> Dict:
    removed = {}
    try:
        wb = load_workbook(filename=str(path))
        props = wb.properties
        props.title = ''
        props.subject = ''
        props.creator = ''
        props.keywords = ''
        props.description = ''
        props.lastModifiedBy = ''
        wb.save(str(out_path))
        wb.close()
        removed['xlsx_properties'] = 'cleared (best-effort)'
    except Exception as e:
        logging.error(f"Failed to clean xlsx {path}: {e}")
        raise
    return removed


def process_file(path: Path, out_dir: Path, overwrite: bool = False) -> Dict:
    """Process a single file: preview -> clean -> report. Returns a report dict."""
    report = {'path': str(path), 'type': None, 'preview': {}, 'removed': {}, 'out_path': None}
    suffix = path.suffix.lower()
    try:
        if suffix in SUPPORTED_IMAGE_EXTS:
            report['type'] = 'image'
            report['preview'] = preview_image_metadata(path)
            out_name = path.name if overwrite else f"{path.stem}_cleaned{path.suffix}"
            out_path = out_dir / out_name
            removed = clean_image(path, out_path)
            report['removed'] = removed
            report['out_path'] = str(out_path)
        elif suffix in SUPPORTED_PDF_EXTS:
            report['type'] = 'pdf'
            report['preview'] = preview_pdf_metadata(path)
            out_name = path.name if overwrite else f"{path.stem}_cleaned{path.suffix}"
            out_path = out_dir / out_name
            removed = clean_pdf(path, out_path)
            report['removed'] = removed
            report['out_path'] = str(out_path)
        elif suffix in SUPPORTED_DOCX_EXTS:
            report['type'] = 'docx'
            report['preview'] = preview_docx_metadata(path)
            out_name = path.name if overwrite else f"{path.stem}_cleaned{path.suffix}"
            out_path = out_dir / out_name
            removed = clean_docx(path, out_path)
            report['removed'] = removed
            report['out_path'] = str(out_path)
        elif suffix in SUPPORTED_XLSX_EXTS:
            report['type'] = 'xlsx'
            report['preview'] = preview_xlsx_metadata(path)
            out_name = path.name if overwrite else f"{path.stem}_cleaned{path.suffix}"
            out_path = out_dir / out_name
            removed = clean_xlsx(path, out_path)
            report['removed'] = removed
            report['out_path'] = str(out_path)
        else:
            report['type'] = 'unsupported'
            logging.info(f"Skipping unsupported file type: {path}")
    except Exception as e:
        report['error'] = str(e)
    return report


# --------------------------
# CLI
# --------------------------

def cli_main(argv: List[str]):
    parser = argparse.ArgumentParser(description='Metadata Cleaner - Privacy Purifier')
    parser.add_argument('--preview', nargs='+', help='Preview metadata for files')
    parser.add_argument('--clean', nargs='+', help='Clean metadata for files')
    parser.add_argument('--out', help='Output directory (default: same folder)', default=None)
    parser.add_argument('--overwrite', action='store_true', help='Overwrite original files')
    args = parser.parse_args(argv)

    if args.preview:
        for f in args.preview:
            p = Path(f)
            if not p.exists():
                print(f"File not found: {f}")
                continue
            sfx = p.suffix.lower()
            if sfx in SUPPORTED_IMAGE_EXTS:
                meta = preview_image_metadata(p)
            elif sfx in SUPPORTED_PDF_EXTS:
                meta = preview_pdf_metadata(p)
            elif sfx in SUPPORTED_DOCX_EXTS:
                meta = preview_docx_metadata(p)
            elif sfx in SUPPORTED_XLSX_EXTS:
                meta = preview_xlsx_metadata(p)
            else:
                meta = {'note': 'unsupported file for preview'}
            print(f"Preview for {f}:")
            if meta:
                for k, v in meta.items():
                    print(f"  {k}: {v}")
            else:
                print("  (no metadata found)")
            print()
        return

    if args.clean:
        reports = []
        for f in args.clean:
            p = Path(f)
            if not p.exists():
                print(f"File not found: {f}")
                continue
            out_dir = Path(args.out) if args.out else p.parent
            out_dir.mkdir(parents=True, exist_ok=True)
            rep = process_file(p, out_dir, overwrite=args.overwrite)
            reports.append(rep)
            print_report(rep)
        # Optionally: write a combined report
        return

    parser.print_help()


def print_report(rep: Dict):
    print('---')
    print(f"File: {rep.get('path')}")
    print(f"Type: {rep.get('type')}")
    if rep.get('preview'):
        print('Preview metadata:')
        for k, v in rep['preview'].items():
            print(f"  {k}: {v}")
    if rep.get('removed'):
        print('Removed/cleared:')
        for k, v in rep['removed'].items():
            print(f"  {k}: {v}")
    if rep.get('out_path'):
        print(f"Output saved to: {rep.get('out_path')}")
    if rep.get('error'):
        print(f"Error: {rep.get('error')}")
    print('---')


# --------------------------
# Simple Tkinter GUI
# --------------------------

class MetadataCleanerGUI:
    def __init__(self, root):
        self.root = root
        root.title('Metadata Cleaner — Privacy Purifier')
        root.geometry('800x500')

        self.files = []  # list of Path

        frame = ttk.Frame(root, padding=10)
        frame.pack(fill='both', expand=True)

        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill='x')

        add_btn = ttk.Button(btn_frame, text='Add files', command=self.add_files)
        add_btn.pack(side='left')
        remove_btn = ttk.Button(btn_frame, text='Remove selected', command=self.remove_selected)
        remove_btn.pack(side='left', padx=(8, 0))
        preview_btn = ttk.Button(btn_frame, text='Preview metadata', command=self.preview_selected)
        preview_btn.pack(side='left', padx=(8, 0))
        clean_btn = ttk.Button(btn_frame, text='Clean metadata', command=self.clean_selected)
        clean_btn.pack(side='left', padx=(8, 0))
        overwrite_var = tk.BooleanVar(value=False)
        overwrite_cb = ttk.Checkbutton(btn_frame, text='Overwrite originals', variable=overwrite_var)
        overwrite_cb.pack(side='right')
        self.overwrite_var = overwrite_var

        # File list
        columns = ('#1', '#2')
        self.tree = ttk.Treeview(frame, columns=columns, show='headings')
        self.tree.heading('#1', text='Filename')
        self.tree.heading('#2', text='Type')
        self.tree.column('#1', width=500)
        self.tree.column('#2', width=100)
        self.tree.pack(fill='both', expand=True, pady=(8, 0))

        # Output / log
        self.log = tk.Text(frame, height=10)
        self.log.pack(fill='x', pady=(8, 0))

    def add_files(self):
        paths = filedialog.askopenfilenames(title='Select files to add')
        for p in paths:
            pth = Path(p)
            if pth not in self.files:
                self.files.append(pth)
                ftype = self._determine_type(pth)
                self.tree.insert('', 'end', values=(str(pth.name), ftype))
        self.log_insert(f'Added {len(paths)} files.')

    def remove_selected(self):
        sel = self.tree.selection()
        for s in sel:
            vals = self.tree.item(s, 'values')
            # find by name (first match)
            name = vals[0]
            for p in list(self.files):
                if p.name == name:
                    self.files.remove(p)
                    break
            self.tree.delete(s)
        self.log_insert('Removed selected files.')

    def preview_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo('Preview', 'Select one or more files first')
            return
        for s in sel:
            vals = self.tree.item(s, 'values')
            name = vals[0]
            p = next((x for x in self.files if x.name == name), None)
            if p:
                rep = process_file(p, p.parent, overwrite=False)
                self.log_insert_report(rep)

    def clean_selected(self):
        if not self.files:
            messagebox.showinfo('Clean', 'No files added')
            return
        out_dir = filedialog.askdirectory(title='Select output directory (Cancel to use same folder)')
        if not out_dir:
            out_dir = None
        for p in self.files:
            target_dir = Path(out_dir) if out_dir else p.parent
            rep = process_file(p, target_dir, overwrite=self.overwrite_var.get())
            self.log_insert_report(rep)
        messagebox.showinfo('Done', 'Cleaning completed (see log)')

    def _determine_type(self, p: Path) -> str:
        sfx = p.suffix.lower()
        if sfx in SUPPORTED_IMAGE_EXTS:
            return 'Image'
        if sfx in SUPPORTED_PDF_EXTS:
            return 'PDF'
        if sfx in SUPPORTED_DOCX_EXTS:
            return 'DOCX'
        if sfx in SUPPORTED_XLSX_EXTS:
            return 'XLSX'
        return 'Unsupported'

    def log_insert(self, text: str):
        self.log.insert('end', text + '\n')
        self.log.see('end')

    def log_insert_report(self, rep: Dict):
        self.log_insert('---')
        self.log_insert(f"File: {rep.get('path')}")
        self.log_insert(f"Type: {rep.get('type')}")
        if rep.get('preview'):
            self.log_insert('Preview metadata:')
            for k, v in rep['preview'].items():
                self.log_insert(f"  {k}: {v}")
        if rep.get('removed'):
            self.log_insert('Removed/cleared:')
            for k, v in rep['removed'].items():
                self.log_insert(f"  {k}: {v}")
        if rep.get('out_path'):
            self.log_insert(f"Output saved to: {rep.get('out_path')}")
        if rep.get('error'):
            self.log_insert(f"Error: {rep.get('error')}")
        self.log_insert('---')


if __name__ == '__main__':
    if len(sys.argv) > 1:
        cli_main(sys.argv[1:])
        sys.exit(0)

    # Launch GUI
    root = tk.Tk()
    app = MetadataCleanerGUI(root)
    root.mainloop()
