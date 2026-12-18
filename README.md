# RTMAX

Lightweight Windows distribution auto-typer designed for low-RAM (1 GB) Windows 7+ systems.

## Features
- **Excel Streaming:** Reads `.xlsx` distribution workbooks via `openpyxl` (`read_only=True`) and closes immediately to keep memory usage low.
- **Single, Custom & All Codes Modes:**
  - **Single:** Select one seller from the searchable dropdown (with `▲`/`▼` scroll buttons) and type its rows.
  - **Custom:** Manually pick any combination of sellers via checkboxes and run them in sequence automatically.
  - **All:** Automatically switches through every non-empty code in RTLOT (`Date` → `Enter` → `Stockist Code` + `Enter` → `D.Date` → `Enter` → `From Date` → `Enter` → `Memo No` → 3× `Enter` → `Item`), types all rows, saves with `F10` → `Enter`, and continues to the next code.
- **Tabbed UI:** `Dashboard`, `Queue Preview`, and `Activity Log` with fluid progress bar and status indicator.
- **Low-Overhead Automation:** Uses hookless Win32 `SendInput` / `GetAsyncKeyState` and direct MTA `comtypes` UI Automation (`GetFocusedElement`).

## Requirements
- Python 3.8 (32-bit recommended for Windows 7 compatibility)
- Dependencies: `pip install -r requirements.txt`

## Usage
1. Run `rtmax.py` (or `RTMAX.exe`) as Administrator.
2. Click **Select Excel File** and choose your `.xlsx` workbook.
3. Choose **Single** (pick one seller), **Custom** (check specific sellers), or **All** (runs all codes in sequence).
4. Click **Start Auto-Typer**, focus the **`Item`** box (Single) or **`Date`** box (Custom / All) in RTLOT, and press **`CTRL + SHIFT`** (press **`ESC`** or click **Stop** to cancel).

## Build Windows 7 Executable (32-bit)
```bat
pip install pyinstaller -r requirements.txt
pyinstaller --noconfirm --clean RTMAX.spec
```
