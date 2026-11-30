# STM Lineage UI

Live column-level lineage (Source API -> Landing JSON -> Bronze -> Silver -> Gold) read straight from the STM Excel workbook.

## Running

```bash
python serve.py                                # checks ~/OneDrive - Xebia/STM_MVP_SOURCES.xlsx, then ~/Downloads/STM_MVP_SOURCES.xlsx
python serve.py "C:\path\to\other.xlsx" --port 8765
```

Open http://127.0.0.1:8765/ . Save the Excel file and the page refreshes within ~2 s, flashing changed columns green. Needs `openpyxl` (`pip install openpyxl`).

## Features
- **Live Auto-Refresh**: Watches the workbook for file modifications.
- **Dynamic Columns & Stages**:
  - Automatically parses predefined columns: `#`, `Source Column`, `Source Type`, `Bronze Column`, `Bronze Type`, `Silver Column`, `Silver Type`, `PK`, `Excluded`, `Trim`, `Transformation Expression`.
  - Supports adding a **Gold** stage (`Gold Column`, `Gold Type`, and `Bronze: ... | Silver: ... | Gold: ...`).
  - Supports custom metadata columns (e.g. `Description`, `Notes`, `Data Owner`, etc.), displayed in the sidebar detail panel and searchable.
  - Flexible header and row parsing: columns can be reordered, custom columns can precede `#`, and rows without `#` are automatically numbered.

## Files
- `serve.py`: HTTP server + file watch + version polling API
- `stm_parse.py`: Excel workbook parser into lineage JSON
- `index.html`: Interactive lineage visualization UI
- `live.js`: Live polling & hot-reload connector
