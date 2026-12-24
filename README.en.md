# Word Batch Generator

[中文说明](README.md) · **English** · [Releases](https://github.com/Lee2277-t/word-batch-generator/releases/latest)

100% offline Windows desktop & CLI tool to batch-populate Word (`.docx`) templates from Excel rosters while preserving original XML formatting and stripping yellow highlights automatically.

> Contains source code, synthetic test fixtures, and public docs only — no real client templates or data.

## Key Features

- **Auto-detect + manual fallback**: Detects fields via yellow highlights → `{{placeholders}}` → sample-row reverse matching, with manual click-to-pick replacement rules as fallback.
- **Byte-faithful XML editing**: Handles cross-`<w:r>` replacements and preserves untouched headers, footers, and styles.
- **Audit & finance formatting**: Preserves leading zeros, supports thousand-separated amounts, **Chinese uppercase RMB words**, Chinese dates, ISO dates, and blank-to-`"无"`.
- **Optional enhancements (off by default)**: One-to-many merged detail table rows, merged print edition `.docx`, batch PDF export (via local Word/WPS), and Excel tracking control sheet export.

## Quick Start

- **Windows EXE**: Download the latest ZIP from [Releases](https://github.com/Lee2277-t/word-batch-generator/releases/latest) and run locally.
- **From source (Windows, Python 3.11+)**:

```powershell
python -m pip install -r requirements.txt
python gui.py
```

## License

[MIT](LICENSE) © 2026 LeeConstantine
