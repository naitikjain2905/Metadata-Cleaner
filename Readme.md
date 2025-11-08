# 🧹 Metadata Cleaner — Privacy Purifier

**Metadata Cleaner (Privacy Purifier)** is a lightweight, single-file Python tool designed to **preview and remove metadata** from common file formats to protect your privacy.  
It includes both a **Tkinter GUI** and a **Command-Line Interface (CLI)** — ideal for everyday users and power users alike.

---

## ✨ Features

- 🖼️ **Image Cleaning** — Removes EXIF and GPS metadata from JPEG and PNG files  
- 📄 **PDF Cleaning** — Rewrites pages into a fresh document and clears document info  
- 🧾 **DOCX Cleaning** — Strips author name, title, and other document core properties  
- 📊 **XLSX Cleaning** — Removes workbook creator and embedded metadata  
- 🔍 **Metadata Preview** — See metadata before removing it  
- 💾 **Safe Output** — Saves cleaned copies as `_cleaned` versions (no accidental overwriting)  
- 📋 **Logs & Reports** — Displays all detected and cleaned fields for review  

---

## 🖥️ GUI Overview

- **Select File:** Choose any supported file (`.jpg`, `.jpeg`, `.png`, `.pdf`, `.docx`, `.xlsx`)  
- **Preview Metadata:** Quickly inspect hidden data inside your file  
- **Clean Metadata:** One-click cleaning — removes all metadata and saves a new safe copy  

---

## ⚙️ Command-Line Usage

You can also use this tool directly from the terminal.

```bash
# Preview metadata
python metadata_cleaner.py --preview example.jpg

# Clean files and overwrite originals
python metadata_cleaner.py --clean file1.jpg file2.pdf --overwrite
