# Document Converter

A local desktop app that accepts a Word document (`.docx`), accepts all tracked changes, removes all comments, and exports a clean PDF.

## Features

- Drag & drop or browse for a `.docx` file
- Accepts all tracked insertions and deletions
- Removes all comments and annotations
- Exports a clean PDF via Microsoft Word

## Requirements

- Python 3.x
- Microsoft Word (used for PDF export)

## Setup

```bash
pip install -r requirements.txt
```

## Usage

Double-click `run.bat` or run:

```bash
python cleaner.py
```

Drop a `.docx` file onto the window, choose a save location, and the cleaned PDF will be exported.
