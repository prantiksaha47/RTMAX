# RTMAX

Lightweight Windows distribution auto-typer designed for low-RAM (1 GB) Windows 7+ systems.

## Features
- **Excel Streaming:** Reads `.xlsx` distribution workbooks via `openpyxl` (`read_only=True`) and closes immediately to keep memory usage low.
- **Seller Selector:** Custom searchable dropdown with scroll buttons (`▲`/`▼`) and automatic `BL` (Offset Sweeper) tagging.
- **Tabbed UI:** `Dashboard`, `Queue Preview`, and `Activity Log` with fluid progress bar and status indicator.
- **Low-Overhead Automation:** Uses Win32 `SendInput` / `GetAsyncKeyState` and direct MTA `comtypes` UI Automation (`GetFocusedElement`) without global keyboard hooks.

## Requirements
- Python 3.8 (32-bit recommended for Windows 7 compatibility)
- Dependencies: `pip install -r requirements.txt`

## Usage
1. Run `rtmax.py` (or `RTMAX.exe`) as Administrator.
2. Click **Select Excel File** and choose your `.xlsx` workbook.
3. Choose a seller from the **Seller** dropdown.
4. Click **Start Auto-Typer**, focus the empty `Item` (`LotDrawSno`) box in RTLOT, and press **`CTRL + SHIFT`** (press **`ESC`** or click **Stop** to cancel).

## Build Windows 7 Executable (32-bit)
```bat
pip install pyinstaller -r requirements.txt
pyinstaller --noconfirm --clean RTMAX.spec
```
