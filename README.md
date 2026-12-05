# Legacy MS Access Data Extractor

A Windows-native tool for extracting data from legacy Microsoft Access (`.mdb` / `.accdb`) databases embedded in older Windows applications.

## What It Does

1. **Scans** a legacy application folder for embedded database connection strings inside `.exe` and `.dll` binaries (ASCII + UTF-16LE).
2. **Resolves** relative paths, Windows VirtualStore redirects, `.ini` / `.udl` / Registry references to locate the actual `.mdb` / `.accdb` file on disk.
3. **Verifies** the file header against known Jet / ACE database signatures.
4. **Exports** every table to individual `.xls` files (with 65,536-row sheet splitting), using `pyodbc` with a `win32com.client` DAO fallback.
5. **Produces** a human-readable summary (`extraction_summary.txt`) listing raw strings found, resolved paths, and export results.

---

## Quick Start (Windows 10)

### Option A — One-Click (Recommended)

1. Double-click **`run_extractor.bat`**.
2. If Python is not installed, the script will attempt to install Python 3.15 automatically via `winget` (with a direct-download fallback).
3. A virtual environment (`venv_extractor`) and all dependencies are installed automatically.
4. A folder picker dialog will appear — select the **legacy application folder** containing the `.exe` / `.dll` files.
5. Wait for the extraction to complete. Results are saved in `extraction_output/` inside the selected folder.

### Option B — Manual Setup

```powershell
# 1. Install Python 3.15+ (if not already installed)
winget install -e --id Python.Python.3.15 --scope machine --silent --accept-package-agreements --accept-source-agreements

# 2. Open PowerShell in this folder
#    (Shift + Right-click → "Open PowerShell window here")

# 3. Create and activate a virtual environment
python -m venv venv_extractor
call venv_extractor\Scripts\activate.bat

# 4. Install dependencies
pip install --upgrade pip
pip install -r requirements.txt

# 5. Run the extractor
python extract_legacy_access_to_xls.py
```

---

## Requirements

| Component | Version / Notes |
|---|---|
| **OS** | Windows 10 (1803+) or Windows 11 |
| **Python** | 3.15 (64-bit recommended) |
| **ODBC Driver** | `Microsoft Access ODBC Driver` (for `.mdb`) or `Microsoft Access Database Engine` (for `.accdb`) |
| **.NET Framework** | 4.5+ (required for DAO fallback) |

### ODBC / Database Engine Drivers

If you encounter "driver not found" errors, install the appropriate redistributable:

| For `.mdb` (Jet) | For `.accdb` (ACE) |
|---|---|
| [Microsoft Access Database Engine 2010 Redistributable](https://www.microsoft.com/en-us/download/details.aspx?id=13255) | [Microsoft Access Database Engine 2016 Redistributable](https://www.microsoft.com/en-us/download/details.aspx?id=54920) |

> **Important:** The driver architecture **must match** your Python installation (32-bit Python → 32-bit driver, 64-bit Python → 64-bit driver).

---

## File Structure

```
├── requirements.txt          # Python dependencies
├── run_extractor.bat         # Auto-installer + launcher
├── extract_legacy_access_to_xls.py   # Main script (1,017 lines)
└── README.md                 # This file
```

After extraction:

```
<selected_folder>/
└── extraction_output/
    ├── extraction_log.txt            ← Full session log (all details, timestamps)
    ├── extraction_summary.txt        ← Human-readable summary
    ├── Table1.xls
    ├── Table2.xls
    ├── ...
    └── temp_<original_db>.mdb        (read-only working copy)
```

---

## How It Works — Step by Step

| Step | Description |
|---|---|
| **1. Folder Selection** | Native Windows folder picker (ctypes), with tkinter fallback |
| **2. Binary Scanning** | Recursively scans all `.exe` / `.dll` files for connection strings in both ASCII and UTF-16LE encodings |
| **3. Config Scanning** | Scans `.ini` and `.udl` files in the folder tree, plus Windows Registry keys for OLE DB / Jet / ACE provider paths |
| **4. Path Resolution** | Tries 5 strategies: absolute path → relative to app folder → relative to CWD → Windows VirtualStore redirect → direct file search |
| **5. Header Verification** | Validates the first 32 bytes against known Jet 1.0–5.0 and ACE 12.0/14.0/15.0 signatures |
| **6. Safe Copy** | Creates a read-only copy in a temp directory to prevent file-locking issues |
| **7. Table Listing** | Queries `INFORMATION_SCHEMA.TABLES` via `pyodbc` (DAO fallback for `MSysObjects` hidden tables) |
| **8. Export** | Each table exported to an individual `.xls` file using `xlwt`, with automatic sheet splitting at 65,536 rows |
| **9. Summary** | Console output + `extraction_summary.txt` with raw strings, resolved paths, and per-table results |

---

## Troubleshooting

### "No valid Access database found"

- The connection strings found in binaries may point to a database outside the scanned folder. Try selecting the folder that **contains** the `.mdb` / `.accdb` file directly.
- Use Windows File Search to locate the database: `dir /s *.mdb *.accdb "C:\\Path\\To\\App"`

### "Driver not found" / "Data source name not found"

- Ensure the **Microsoft Access Database Engine** redistributable is installed.
- Match the driver architecture to your Python installation:
  ```powershell
  python -c "import struct; print('64-bit' if struct.calcsize('P')*8==64 else '32-bit')"
  ```
- Install the matching driver from the links above.

### "DAO also failed" / "win32com not found"

- Ensure `pywin32` is installed in your virtual environment: `pip install pywin32`
- Some Windows installations require registering `DAO` COM objects:
  ```cmd
  regsvr32 "%ProgramFiles%\Common Files\Microsoft Shared\DAO\dao360.dll"
  ```

### Script hangs during binary scanning

- Large `.exe` / `.dll` files (>50 MB) may take several seconds to scan. Be patient.
- You can limit scanning by placing the script in a subfolder closer to the target binaries.

### Permission denied errors

- Run `run_extractor.bat` or PowerShell **as Administrator**.
- Some legacy applications store databases in `C:\Program Files\` — VirtualStore redirects may be needed.

---

## Log File (`extraction_log.txt`)

Every execution generates a detailed log file in the output directory with:

- **Timestamps** for every operation
- **All raw connection strings** found in binaries, ini, udl, and registry
- **Path resolution attempts** (successful and failed) with file sizes
- **Header verification** results for each candidate database
- **Export details** per table (rows, sheets, method used)
- **Full stack traces** if any unexpected errors occur
- **Session duration** (start/end times)

Open `extraction_log.txt` to debug issues or audit what the tool found.

---

## Notes & Limitations

- **Sheet limit:** Each `.xls` file is limited to 65,536 rows per sheet. Tables exceeding this are split across multiple sheets (up to 10 sheets per file).
- **Excel 97-2003 format:** Exports use `.xls` (Biff8) format for maximum compatibility with legacy systems. For modern `.xlsx`, additional libraries (`openpyxl`) would be needed.
- **Read-only:** The tool never modifies the original database file.
- **Hidden tables:** Tables prefixed with `MSys` are excluded by default (system tables). Use DAO fallback to access some hidden tables.

---

## License

This tool is provided as-is for legacy data extraction purposes. No warranty is expressed or implied.

---

*Built for recovering data from aging Windows applications that bundle Microsoft Access databases.*
