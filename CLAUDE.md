# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

This is a PySide6-based desktop application that adds pinyin (Chinese phonetic) annotations to Chinese text. It has two modes:
1. Real-time pinyin conversion as you type in the input field
2. Batch processing of Word (.docx) documents with ruby/rt annotations

## Running the Application

```bash
pip install -r requirements.txt
python main_window.py
```

## Architecture

Single-file application (`main_window.py`) with `PinyinApp` class (QMainWindow subclass).

Key components:
- `PinyinApp.update_pinyin()` - Converts input text to pinyin using `pypinyin.lazy_pinyin()` with `Style.TONE`
- `PinyinApp.add_pinyin_to_doc()` - Opens a .docx file, adds ruby annotations (w:ruby XML elements) over each Chinese character, and saves as a new file with "_带拼音" suffix

Dependencies: `pypinyin`, `python-docx`, `PySide6`
