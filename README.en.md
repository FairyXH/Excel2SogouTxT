<div align="center">
  <h1>Excel2SogouTxT</h1>
  <p>A desktop utility that batch-converts a single Excel column into a Sogou IME-importable TXT dictionary</p>
  <img alt="Python" src="https://img.shields.io/badge/Python-3.x-3776AB?logo=python&logoColor=white"> <img alt="Tkinter" src="https://img.shields.io/badge/GUI-Tkinter-4B8BBE"> <img alt="Output" src="https://img.shields.io/badge/Output-GBK%20TXT-orange">
</div>

<p align="center">
🇨🇳 <a href="./README.md">简体中文</a> | 🇺🇸 <a href="./README.en.md">English</a>
</p>

## Table of Contents

- [Introduction](#introduction)
- [Features](#features)
- [Requirements](#requirements)
- [Installation](#installation)
- [Quick Start](#quick-start)
- [Usage](#usage)
- [Configuration](#configuration)
- [Project Structure](#project-structure)
- [FAQ](#faq)
- [Contributing](#contributing)
- [License](#license)

## Introduction

A Tkinter-based Excel batch converter: it reads every cell in a chosen column of an `.xlsx` file and writes one line per entry in the Sogou IME dictionary format.

Suited to name lists, company names, place names, jargon, custom vocabularies, and large-scale roster imports.

## Features

| Feature | Description |
|---|---|
| Single-column batch read | Pick any Excel column and read it row by row |
| Flexible column names | Accepts `A`, `B`, `AA`, etc.; converted to column numbers internally |
| Large-scale handling | `openpyxl` read-only mode (`read_only=True`) streams rows instead of loading the sheet |
| Background thread | Conversion runs off the UI thread; the window polls a `queue` every 100 ms |
| Blank filtering | Skips `None` and whitespace-only cells |
| Optional dedup | Tracks seen words in a `set`; enabled by default |
| Two output modes | Plain words / with pinyin (optionally also simple initials) |
| GBK output | Writes `gbk`, tolerating failures with `errors="replace"` |
| Packaged distribution | `构建.bat` builds a single-file EXE via PyInstaller `--onefile -w` |

## Requirements

- Python 3.x
- Third-party: `openpyxl` (xlsx reading), `pypinyin` (pinyin mode)
- `pyinstaller` for packaging

> [!NOTE]
> The repository ships no `requirements.txt`; dependencies are derived from `main.py` imports.

## Installation

```bash
pip install openpyxl pypinyin
```

Or run the bundled `main.exe` (Windows, no Python required).

## Quick Start

```bash
python main.py
```

Steps in the UI:

1. Click "Select file" and choose an `.xlsx`.
2. Enter the column letter under "Data column" (default `A`).
3. Choose a conversion mode: plain words / with pinyin.
4. Optionally check "Remove duplicate words" and "Also generate simple pinyin".
5. Click "Start conversion" and confirm the output path in the save dialog.

Default output name: `<excel-name>_搜狗词库.txt`.

## Usage

### Output Format

**Mode 1: plain words**

```text
Zhang San
Li Si
Example Technology Co., Ltd.
```

**Mode 2: with pinyin** (full pinyin plus optional simple initials)

```text
'zhang'san 张三
'zs 张三
```

Full pinyin is produced per character with `pypinyin.lazy_pinyin(word)`, joined by `'`, **with a leading `'` on the line**. Simple pinyin takes the first letter of each syllable, also joined by `'` with a leading `'`.

> [!NOTE]
> In pinyin mode a word produces two lines (full pinyin + initials). Dedup is based on the original word, so the pair is never split.

### Encoding

Output is always `gbk` (Windows Chinese ANSI) written with `errors="replace"`. Rare characters or emoji are replaced rather than aborting the conversion.

> [!WARNING]
> Opening the output in a UTF-8 editor shows mojibake; that is expected. Use Windows Notepad or any GBK-aware editor.

### Packaging

```bat
构建.bat
```

It runs `pyinstaller --onefile -w main.py`, moves `dist\main.exe` to the repo root, and cleans `build/`, `dist/`, and `*.spec`.

## Configuration

No config files. All knobs live in the UI:

| UI item | Values | Default | Description |
|---|---|---|---|
| Data column | Excel column letters | `A` | Case-insensitive; converted in base 26 |
| Conversion mode | 1 = plain; 2 = pinyin | `1` | Radio buttons |
| Remove duplicate words | checkbox | on | Dedup by original word |
| Also generate simple pinyin | checkbox | on | Mode 2 only |

## Project Structure

```text
.
├── main.py        # Everything: GUI + column conversion + background worker
├── main.exe       # PyInstaller artifact (Windows)
├── 构建.bat       # Build script
└── README.md
```

Key members of `main.py`:

| Member | Description |
|---|---|
| `ExcelToSogouApp` | Tkinter main window class |
| `ExcelToSogouApp.column_to_number(column)` | Static method: column letters → column number |
| `ExcelToSogouApp.select_file()` | Choose the Excel file |
| `ExcelToSogouApp.start_convert()` | Validate inputs, pick output path, start the thread |
| `ExcelToSogouApp.convert_worker(...)` | Background read and write |
| `ExcelToSogouApp.process_queue()` | Main-thread queue consumer |
| `main()` | Create `tk.Tk()` and enter the main loop |

## FAQ

- **Clicking "Start conversion" does nothing**: ensure a file is selected and the column letters are valid (A–Z only).
- **Garbled output**: the file is GBK; a UTF-8 editor will always show mojibake. Switch editors.
- **Only some words appear**: check whether dedup removed them, or the data is not in the selected column.
- **High memory usage**: `read_only=True` already avoids loading the whole sheet; if the workbook carries heavy styling, close other programs and retry.
- **Rare characters become `?`**: GBK cannot represent them and `errors="replace"` substitutes. Change the encoding to `utf-8` if full Unicode is required.

## Contributing

- Keep the single-file structure; organize `main.py` by comment blocks.
- Verify the actual Sogou dictionary import requirements before changing the output format.
- Run both mode 1 and mode 2 manually before submitting.

## License

No license declared.
