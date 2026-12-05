#!/usr/bin/env python3
"""
Legacy MS Access Data Extractor — Part 1/2 (first half)
=======================================================
Scans a legacy application folder for embedded connection strings,
resolves relative paths and VirtualStore redirects, verifies database
headers, then exports every table to individual .xls files.

Dependencies: pandas, pyodbc, xlwt, pywin32
"""

# ──────────────────────────────────────────────────────────────────────
# Standard library
# ──────────────────────────────────────────────────────────────────────
import os
import re
import sys
import tempfile
import winreg
from pathlib import Path
from typing import Optional, List, Tuple

# ──────────────────────────────────────────────────────────────────────
# Third-party
# ──────────────────────────────────────────────────────────────────────
import logging
import shutil
import traceback
from datetime import datetime

# ──────────────────────────────────────────────────────────────────────
# Constants
# ──────────────────────────────────────────────────────────────────────
OUTPUT_DIR_NAME = "extraction_output"
SUMMARY_FILE = "extraction_summary.txt"

# Known Jet / ACE database magic bytes (little-endian)
JET_DB_SIGNATURES = [
    (b"\x00\x61\x64\x69\x76\x20\x34\x2e\x30", b"Jet 4.0"),      # " ad 4.0"  (Jet 4.x / ACE 12)
    (b"\x00\x61\x64\x69\x76\x20\x35\x2e\x30", b"Jet 5.0"),      # " ad 5.0"  (Jet 5.x)
    (b"\x00\x61\x64\x69\x76\x20\x33\x2e\x35", b"Jet 3.5"),      # " ad 3.5"  (legacy)
    (b"\x00\x61\x64\x69\x76\x20\x32\x2e\x30", b"Jet 2.0"),      # " ad 2.0"  (legacy)
    (b"\x00\x61\x64\x69\x76\x20\x31\x2e\x31", b"Jet 1.1"),      # " ad 1.1"  (legacy)
    (b"\x00\x61\x64\x69\x76\x20\x31\x2e\x30", b"Jet 1.0"),      # " ad 1.0"  (legacy)
]

# ACE-specific (ACE 12.x / 14.x / 15.x — stored as "Microsoft.ACE.OLEDB.12.0" etc.)
ACE_SIGNATURES = [
    (b"\x00\x4d\x69\x63\x72\x6f\x73\x6f\x66\x74\x2e\x41\x43\x45\x2e\x4f\x4c\x45\x44\x42\x2e\x31\x32", b"Microsoft.ACE.OLEDB.12.0"),
    (b"\x00\x4d\x69\x63\x72\x6f\x73\x6f\x66\x74\x2e\x41\x43\x45\x2e\x4f\x4c\x45\x44\x42\x2e\x31\x34", b"Microsoft.ACE.OLEDB.14.0"),
    (b"\x00\x4d\x69\x63\x72\x6f\x73\x6f\x66\x74\x2e\x41\x43\x45\x2e\x4f\x4c\x45\x44\x42\x2e\x31\x35", b"Microsoft.ACE.OLEDB.15.0"),
]

# OLE DB / ADO connection-string keywords
CONN_STRING_KEYWORDS = [
    r"(?:Data\s*Source|Initial\s*Catalog|Database)\s*=\s*['\"]?([^';,}\s]+)\.mdb['\"]?",
    r"(?:Data\s*Source|Initial\s*Catalog|Database)\s*=\s*['\"]?([^';,}\s]+)\.accdb['\"]?",
    r"(?:Data\s*Source|Initial\s*Catalog|Database)\s*=\s*['\"]?([^';,}\s]+)\.mde['\"]?",
    r"(?:Data\s*Source|Initial\s*Catalog|Database)\s*=\s*['\"]?([^';,}\s]+)\.adp['\"]?",
    r"(?:Data\s*Source|Initial\s*Catalog|Database)\s*=\s*['\"]?([^';,}\s]+)\.mdw['\"]?",
]

# Registry hive constants
HKCU = 0x80000001
HKLM = 0x80000002


# ──────────────────────────────────────────────────────────────────────
# Logging Configuration
# ──────────────────────────────────────────────────────────────────────
def setup_logging(log_path: str) -> logging.Logger:
    """Configure logging to both file and console with full details."""
    logger = logging.getLogger("AccessExtractor")
    logger.setLevel(logging.DEBUG)

    # File handler — full debug details
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_fmt = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )
    file_handler.setFormatter(file_fmt)

    # Console handler — INFO level for readability
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_fmt = logging.Formatter("[%(levelname)-7s] %(message)s")
    console_handler.setFormatter(console_fmt)

    logger.addHandler(file_handler)
    logger.addHandler(console_handler)

    # Write header to log file
    logger.info("=" * 70)
    logger.info("  LEGACY ACCESS DATA EXTRACTOR — SESSION LOG")
    logger.info("=" * 70)
    logger.info(f"Session started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    logger.info(f"Python version: {sys.version}")
    logger.info(f"Platform: {sys.platform}")
    logger.info(f"Log file: {log_path}")
    logger.info("-" * 70)

    return logger

# ──────────────────────────────────────────────────────────────────────
# 1. Folder Picker Dialogs
# ──────────────────────────────────────────────────────────────────────
def pick_folder(title: str = "Select Folder") -> Optional[str]:
    """Open a Windows-style folder picker dialog. Returns the path or None."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        path = filedialog.askdirectory(title=title)
        root.destroy()
        return path if path else None
    except Exception:
        return None


def pick_folder_gui(title: str = "Select Folder") -> Optional[str]:
    """Open a folder picker dialog using tkinter."""
    return pick_folder(title)


# ──────────────────────────────────────────────────────────────────────
# 2. Binary Scanner — extract connection strings from .exe / .dll
# ──────────────────────────────────────────────────────────────────────
def scan_binary_for_conn_strings(filepath: Path) -> List[Tuple[str, str]]:
    """
    Scan a single .exe or .dll for embedded connection strings.
    Returns list of (source, raw_string) tuples.
    Searches both ASCII and UTF-16LE encodings.
    """
    results: List[Tuple[str, str]] = []
    try:
        with open(filepath, "rb") as f:
            data = f.read()
    except (OSError, PermissionError):
        return results

    # ── ASCII scan ──
    ascii_strings = _extract_ascii_strings(data)
    for s in ascii_strings:
        for kw in CONN_STRING_KEYWORDS:
            m = re.search(kw, s, re.IGNORECASE)
            if m:
                results.append((str(filepath), m.group(1)))
                break  # one match per string

    # ── UTF-16LE scan ──
    try:
        text = data.decode("utf-16-le", errors="ignore")
        u16_strings = _extract_unicode_strings(text)
        for s in u16_strings:
            for kw in CONN_STRING_KEYWORDS:
                m = re.search(kw, s, re.IGNORECASE)
                if m:
                    results.append((str(filepath), m.group(1)))
                    break
    except Exception:
        pass

    return results


def _extract_ascii_strings(data: bytes, min_length: int = 8) -> List[str]:
    """Extract printable ASCII strings (>= min_length chars) from binary data."""
    strings = []
    current = []
    for b in data:
        if 32 <= b <= 126:
            current.append(chr(b))
        else:
            if len(current) >= min_length:
                strings.append("".join(current))
            current = []
    if len(current) >= min_length:
        strings.append("".join(current))
    return strings


def _extract_unicode_strings(text: str, min_length: int = 8) -> List[str]:
    """Extract printable UTF-16LE strings (>= min_length chars)."""
    strings = []
    current = []
    for ch in text:
        if ch.isprintable() or ch in ("\x00",):
            current.append(ch)
        else:
            if len(current) >= min_length:
                strings.append("".join(current))
            current = []
    if len(current) >= min_length:
        strings.append("".join(current))
    return strings


def scan_directory_for_binaries(folder: Path) -> List[Tuple[str, str]]:
    """Recursively scan all .exe and .dll files in *folder* for connection strings."""
    all_results: List[Tuple[str, str]] = []
    for ext in ("*.exe", "*.dll"):
        for fpath in folder.rglob(ext):
            res = scan_binary_for_conn_strings(fpath)
            all_results.extend(res)
    return all_results


# ──────────────────────────────────────────────────────────────────────
# 3. Relative Path & VirtualStore Resolver
# ──────────────────────────────────────────────────────────────────────
def resolve_path(candidate: str, base_folder: Path, user_profile: Optional[str] = None) -> Optional[str]:
    """
    Try multiple strategies to resolve a database path found in a binary / config file.

    Strategies (in order):
      1. Absolute path (exists on disk)
      2. Relative to the scanned application folder
      3. Relative to the current working directory
      4. Windows VirtualStore redirect (%LOCALAPPDATA%\\Microsoft\\Windows\\INetCache\\ or \\VirtualStore\\)
      5. Same directory as the base_folder
    """
    if not candidate:
        return None

    candidate = candidate.strip().strip("'\"")

    # Strategy 1 — absolute path
    abs_path = os.path.abspath(candidate)
    if os.path.isfile(abs_path):
        return abs_path

    # Strategy 2 — relative to the application folder
    rel_path = base_folder / candidate
    if os.path.isfile(rel_path):
        return str(rel_path)

    # Strategy 3 — relative to cwd
    rel_path_cwd = Path(candidate)
    if os.path.isfile(rel_path_cwd):
        return str(rel_path_cwd)

    # Strategy 4 — VirtualStore
    virtual_paths = _get_virtualstore_paths(base_folder, user_profile, candidate)
    for vp in virtual_paths:
        if os.path.isfile(vp):
            return str(vp)

    # Strategy 5 — same directory as base_folder (bare filename)
    if "\\" not in candidate and "/" not in candidate:
        same_dir = base_folder / candidate
        if os.path.isfile(same_dir):
            return str(same_dir)

    return None


def _get_virtualstore_paths(base_folder: Path, user_profile: Optional[str], candidate: str) -> List[str]:
    """Generate likely VirtualStore paths for a candidate filename."""
    paths = []
    profile = user_profile or os.path.expanduser("~")

    # VirtualStore lives under the user's profile
    virtualstore = Path(profile) / "AppData" / "Local" / "Microsoft" / "Windows" / "VirtualStore"
    if virtualstore.exists():
        try:
            rel = base_folder.relative_to(base_folder.anchor)
            p = virtualstore / rel / candidate
            paths.append(str(p))
        except ValueError:
            pass
        p = virtualstore / base_folder.name / candidate
        paths.append(str(p))

    # Also check INetCache (some installers place DBs there)
    inet_cache = Path(profile) / "AppData" / "Local" / "Microsoft" / "Windows" / "INetCache"
    if inet_cache.exists():
        try:
            for root_dir in inet_cache.rglob(candidate):
                if root_dir.is_file():
                    paths.append(str(root_dir))
        except Exception:
            pass

    return paths


# ──────────────────────────────────────────────────────────────────────
# 4. .ini / .udl / Registry Scanner
# ──────────────────────────────────────────────────────────────────────
def scan_ini_files(folder: Path) -> List[Tuple[str, str]]:
    """Scan all .ini files in *folder* for connection-string keywords."""
    results: List[Tuple[str, str]] = []
    for ini_path in folder.rglob("*.ini"):
        try:
            text = ini_path.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            continue
        for kw in CONN_STRING_KEYWORDS:
            for m in re.finditer(kw, text, re.IGNORECASE):
                results.append((str(ini_path), m.group(1)))
    return results


def scan_udl_files(folder: Path) -> List[Tuple[str, str]]:
    """Scan all .udl files for embedded database paths."""
    results: List[Tuple[str, str]] = []
    for udl_path in folder.rglob("*.udl"):
        try:
            text = udl_path.read_text(encoding="utf-8", errors="ignore")
            for kw in CONN_STRING_KEYWORDS:
                for m in re.finditer(kw, text, re.IGNORECASE):
                    results.append((str(udl_path), m.group(1)))
        except Exception:
            continue
    return results


def scan_registry() -> List[Tuple[str, str]]:
    """
    Scan common registry locations for Access database paths.
    Checks both HKCU and HKLM under OLE DB provider and application key paths.
    """
    results: List[Tuple[str, str]] = []
    office_versions = ["16.0", "15.0", "14.0", "12.0", "11.0"]
    search_paths = [
        (HKLM, r"SOFTWARE\Microsoft\Jet\4.0\Engines"),
        (HKCU, r"Software\Microsoft\Jet\4.0\Engines"),
        (HKLM, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"),
    ]
    for ver in office_versions:
        search_paths.append((HKLM, rf"SOFTWARE\Microsoft\Office\{ver}\Access\Connectivity"))
        search_paths.append((HKCU, rf"Software\Microsoft\Office\{ver}\Access\Connectivity"))

    for hive, path in search_paths:
        try:
            _scan_registry_key(hive, path, results)
        except Exception:
            continue
    return results


def _scan_registry_key(hive: int, path: str, results: List[Tuple[str, str]]):
    """Scan a single registry key tree for database paths."""
    try:
        key = winreg.OpenKey(hive, path, 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY)
    except Exception:
        try:
            key = winreg.OpenKey(hive, path, 0, winreg.KEY_READ)
        except Exception:
            return

    try:
        i = 0
        while True:
            try:
                subkey_name = winreg.EnumKey(key, i)
            except OSError:
                break
            try:
                subkey_path = path + "\\" + subkey_name
                subkey_handle = winreg.OpenKey(hive, subkey_path, 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY)
            except Exception:
                try:
                    subkey_handle = winreg.OpenKey(hive, subkey_path, 0, winreg.KEY_READ)
                except Exception:
                    continue

            try:
                _walk_registry_key(subkey_handle, subkey_path, results)
            except Exception:
                pass
            finally:
                winreg.CloseKey(subkey_handle)
            i += 1
    finally:
        winreg.CloseKey(key)


def _walk_registry_key(key_handle, current_path: str, results: List[Tuple[str, str]]):
    """Walk a registry key and look for values containing database paths."""
    try:
        i = 0
        while True:
            try:
                value_name, value_data, value_type = winreg.EnumValue(key_handle, i)
            except OSError:
                break
            if isinstance(value_data, str) and re.search(r"\.(mdb|accdb|mde|adp|mdw)", value_data, re.IGNORECASE):
                results.append((f"Registry: {current_path}\\{value_name}", value_data))
            elif isinstance(value_data, bytes):
                try:
                    text = value_data.decode("utf-16-le", errors="ignore")
                    if re.search(r"\.(mdb|accdb|mde|adp|mdw)", text, re.IGNORECASE):
                        results.append((f"Registry: {current_path}\\{value_name}", text))
                except Exception:
                    pass
            i += 1
    except Exception:
        pass


# ──────────────────────────────────────────────────────────────────────
# 5. Standard Jet DB / ACE DB Header Verifier
# ──────────────────────────────────────────────────────────────────────
def verify_access_header(filepath: str) -> Optional[str]:
    """
    Verify that *filepath* is a legitimate Microsoft Access database.
    Checks the first 32 bytes for known Jet/ACE signatures.
    Returns the database type string on success, or None.
    """
    try:
        with open(filepath, "rb") as f:
            header = f.read(32)
    except (OSError, PermissionError):
        return None

    # Check for Jet database signatures
    for sig, db_type in JET_DB_SIGNATURES:
        if sig in header:
            return db_type

    # Check for ACE signatures (Microsoft.ACE.OLEDB.*)
    for sig, db_type in ACE_SIGNATURES:
        if sig in header:
            return db_type

    # Also check for the ACE "Standard ACE DB" 32-byte signature
    # ACE databases start with specific bytes: 00 61 64 69 76 20 34 2e 30 (Jet 4.0)
    # but also have the ACE provider string embedded
    ace_marker = b"Microsoft.ACE.OLEDB"
    if ace_marker in header:
        # Determine version from the header
        if b"12.0" in header:
            return "Microsoft.ACE.OLEDB.12.0"
        elif b"14.0" in header:
            return "Microsoft.ACE.OLEDB.14.0"
        elif b"15.0" in header:
            return "Microsoft.ACE.OLEDB.15.0"
        return "Microsoft.ACE.OLEDB (unknown version)"

    # Check for the "Standard Jet DB" signature (bytes 0x00-0x0F)
    # Jet databases have a specific page header format
    if header[:2] == b"\x00\x61":  # Common Jet/ACE header start
        return "Standard Jet DB (unidentified version)"

    return None


# ──────────────────────────────────────────────────────────────────────
# 6. Safe Temporary Database Copy
# ──────────────────────────────────────────────────────────────────────
def create_safe_temp_copy(source_path: str, output_dir: Path) -> Optional[str]:
    """
    Create a safe, read-only copy of the Access database in a temp directory.
    This prevents locking issues and protects the original file.
    Returns the temp file path, or None on failure.
    """
    try:
        # Create a secure temp directory
        temp_base = tempfile.mkdtemp(prefix="access_extractor_", dir=str(output_dir))
        temp_db = os.path.join(temp_base, os.path.basename(source_path))

        # Copy the file
        import shutil
        shutil.copy2(source_path, temp_db)

        # Set read-only to prevent accidental modifications
        os.chmod(temp_db, 0o444)

        return temp_db
    except Exception as e:
        print(f"[WARN] Could not create temp copy: {e}")
        # Fallback: try copying to the output directory itself
        try:
            safe_name = f"temp_{os.path.basename(source_path)}"
            fallback = output_dir / safe_name
            shutil.copy2(source_path, str(fallback))
            return str(fallback)
        except Exception:
            return None


# ──────────────────────────────────────────────────────────────────────
# 7. Database Connection & Export Engine
# ──────────────────────────────────────────────────────────────────────
def get_connection_string(db_path: str, db_type: str) -> str:
    """Build the appropriate OLE DB connection string based on database type."""
    # Clean the path for connection string
    safe_path = db_path.replace("'", "''")

    if "ACE" in db_type:
        return f"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={safe_path};Persist Security Info=False;"
    elif "Jet" in db_type:
        return f"Provider=Microsoft.Jet.OLEDB.4.0;Data Source={safe_path};Persist Security Info=False;"
    else:
        # Default to ACE (more compatible)
        return f"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={safe_path};Persist Security Info=False;"


def list_tables_pyodbc(db_path: str, db_type: str) -> List[str]:
    """List all table names in the Access database using pyodbc."""
    tables = []
    conn_str = get_connection_string(db_path, db_type)

    try:
        import pyodbc
        conn = pyodbc.connect(conn_str, timeout=30)
        cursor = conn.cursor()

        # Use MSysObjects (Access-native) to list user tables
        cursor.execute("SELECT NAME FROM MSysObjects WHERE TYPE = 1 AND NAME NOT LIKE 'MSys%'")
        tables = [row[0] for row in cursor.fetchall()]

        # Fallback: try cursor.tables() if MSysObjects failed
        if not tables:
            try:
                tables = [r.table_name for r in cursor.tables() if r.table_type == "TABLE"]
            except Exception:
                pass

        cursor.close()
        conn.close()
    except Exception as e:
        print(f"[WARN] pyodbc failed: {e}")

    return sorted(tables)


def export_table_pyodbc(db_path: str, table_name: str, output_path: str, db_type: str = "unknown", max_rows: int = 65536) -> Tuple[int, int]:
    """
    Export a single table to .xls format using pyodbc + xlwt.
    Handles tables larger than 65,536 rows by splitting across sheets.
    Returns (total_rows_exported, sheets_created).
    """
    conn_str = get_connection_string(db_path, db_type)
    total_exported = 0
    sheets_created = 0

    try:
        import pyodbc
        import xlwt

        conn = pyodbc.connect(conn_str, timeout=30)
        cursor = conn.cursor()

        # Get column info
        cursor.execute(f'SELECT * FROM [{table_name}] WHERE 1=0')
        columns = [desc[0] for desc in cursor.description]
        col_count = len(columns)

        # Create workbook
        workbook = xlwt.Workbook()
        chunk_size = max_rows

        # Fetch all rows at once (Access ODBC does NOT support OFFSET/FETCH)
        cursor.execute(f'SELECT * FROM [{table_name}]')
        all_rows = cursor.fetchall()

        if not all_rows:
            cursor.close()
            conn.close()
            return 0, 0

        # Split into chunks of max_rows for sheet creation
        for sheet_index in range(0, len(all_rows), chunk_size):
            if sheet_index // chunk_size >= 10:
                print(f"  [WARN] Table '{table_name}' has more than 10 sheets of data — stopping at 10.")
                break

            chunk = all_rows[sheet_index:sheet_index + chunk_size]
            sheet_num = sheet_index // chunk_size + 1
            sheet_name = f"{table_name[:28]}_S{sheet_num}" if len(table_name) > 28 else f"{table_name}_S{sheet_num}"
            if len(sheet_name) > 31:
                sheet_name = sheet_name[:31]
            sheet = workbook.add_sheet(sheet_name)

            # Write header row
            for col_idx, col_name in enumerate(columns):
                style = xlwt.XFStyle()
                font = xlwt.Font()
                font.bold = True
                style.font = font
                sheet.write(0, col_idx, str(col_name), style)

            # Write data rows
            for row_idx, row in enumerate(chunk):
                for col_idx, value in enumerate(row):
                    if value is None:
                        sheet.write(row_idx + 1, col_idx, "")
                    elif isinstance(value, (int, float)):
                        sheet.write(row_idx + 1, col_idx, value)
                    else:
                        val_str = str(value)
                        if len(val_str) > 32767:
                            val_str = val_str[:32767]
                        sheet.write(row_idx + 1, col_idx, val_str)

            total_exported += len(chunk)
            sheets_created += 1

        # Save workbook
        workbook.save(output_path)

        cursor.close()
        conn.close()

    except Exception as e:
        print(f"  [ERROR] Failed to export table '{table_name}': {e}")
        # Clean up partial file
        try:
            if os.path.exists(output_path):
                os.remove(output_path)
        except Exception:
            pass

    return total_exported, sheets_created


def export_table_dao(db_path: str, table_name: str, output_dir: Path, max_rows: int = 65536) -> Tuple[int, int]:
    """
    DAO fallback: export a table using win32com.client DAO.
    This is used when pyodbc fails (e.g., missing ODBC drivers).
    """
    total_exported = 0
    sheets_created = 0

    try:
        import xlwt
        import win32com.client
        try:
            dao = win32com.client.Dispatch("DAO.DBEngine.120")
        except Exception:
            dao = win32com.client.Dispatch("DAO.DBEngine.36")

        db = dao.OpenDatabase(db_path)
        recordset = db.OpenRecordset(f"[{table_name}]", 0)  # dbOpenTable

        if recordset.EOF:
            recordset.Close()
            db.Close()
            return 0, 0

        fields = [field.Name for field in recordset.Fields]
        field_count = len(fields)

        workbook = xlwt.Workbook()

        sheet_index = 0
        row_idx = 0

        while not recordset.EOF:
            if sheet_index >= 10:
                print(f"  [WARN] Table '{table_name}' has more than 10 sheets — stopping at 10.")
                break

            # Start a new sheet every max_rows
            if row_idx % max_rows == 0:
                sheet_name = f"{table_name[:28]}_S{sheet_index+1}" if len(table_name) > 28 else f"{table_name}_S{sheet_index+1}"
                if len(sheet_name) > 31:
                    sheet_name = sheet_name[:31]
                sheet = workbook.add_sheet(sheet_name)

                # Header
                for col_idx, col_name in enumerate(fields):
                    style = xlwt.XFStyle()
                    font = xlwt.Font()
                    font.bold = True
                    style.font = font
                    sheet.write(0, col_idx, str(col_name), style)

            # Write current row
            sheet_row = (row_idx % max_rows) + 1
            for col_idx, field in enumerate(recordset.Fields):
                val = field.Value
                if val is None:
                    sheet.write(sheet_row, col_idx, "")
                elif isinstance(val, (int, float)):
                    sheet.write(sheet_row, col_idx, val)
                else:
                    val_str = str(val)
                    if len(val_str) > 32767:
                        val_str = val_str[:32767]
                    sheet.write(sheet_row, col_idx, val_str)

            recordset.MoveNext()
            row_idx += 1
            if row_idx % max_rows == 0:
                total_exported += max_rows
                sheets_created += 1

        # Handle remaining rows in the last partial sheet
        if row_idx % max_rows != 0:
            total_exported += row_idx % max_rows
            sheets_created += 1
        elif row_idx > 0:
            pass  # already counted above

        output_path = output_dir / f"{table_name}.xls"
        workbook.save(str(output_path))

        recordset.Close()
        db.Close()

    except Exception as e:
        print(f"  [ERROR] DAO export failed for '{table_name}': {e}")

    return total_exported, sheets_created


def export_all_tables(db_path: str, db_type: str, output_dir: Path) -> dict:
    """
    Main export orchestrator.
    Tries pyodbc first, falls back to DAO.
    Returns summary dict.
    """
    summary = {
        "tables": [],
        "total_rows": 0,
        "total_sheets": 0,
        "method_used": "",
        "errors": [],
    }

    print(f"  Listing tables...")
    tables = list_tables_pyodbc(db_path, db_type)

    if not tables:
        print("  [WARN] pyodbc returned no tables. Trying DAO fallback for listing...")
        # Try DAO listing
        try:
            import win32com.client
            try:
                dao = win32com.client.Dispatch("DAO.DBEngine.120")
            except Exception:
                dao = win32com.client.Dispatch("DAO.DBEngine.36")
            db = dao.OpenDatabase(db_path)
            tables = [table.Name for table in db.TableDefs if not table.Name.startswith("MSys")]
            db.Close()
        except Exception as e:
            print(f"  [ERROR] DAO table listing also failed: {e}")
            summary["errors"].append(f"Could not list tables: {e}")
            return summary

    print(f"  Found {len(tables)} table(s): {', '.join(tables)}")

    # Try pyodbc first
    method = "pyodbc"
    for table_name in tables:
        print(f"  Exporting table: {table_name}")
        output_path = output_dir / f"{table_name}.xls"

        rows, sheets = export_table_pyodbc(db_path, table_name, str(output_path), db_type)
        if rows > 0:
            summary["tables"].append({
                "name": table_name,
                "rows": rows,
                "sheets": sheets,
                "file": str(output_path),
                "method": "pyodbc",
            })
            summary["total_rows"] += rows
            summary["total_sheets"] += sheets
            summary["method_used"] = "pyodbc"
        else:
            # Fallback to DAO
            print(f"  [FALLBACK] Trying DAO for table: {table_name}")
            rows, sheets = export_table_dao(db_path, table_name, output_dir)
            if rows > 0:
                summary["tables"].append({
                    "name": table_name,
                    "rows": rows,
                    "sheets": sheets,
                    "file": str(output_dir / f"{table_name}.xls"),
                    "method": "DAO",
                })
                summary["total_rows"] += rows
                summary["total_sheets"] += sheets
                summary["method_used"] = "pyodbc/DAO"
            else:
                summary["errors"].append(f"Failed to export table '{table_name}' with both methods")
                print(f"  [ERROR] Failed to export '{table_name}'")

    if not summary["method_used"]:
        summary["method_used"] = "none (all failed)"

    return summary


# ──────────────────────────────────────────────────────────────────────
# 8. Main Entry Point
# ──────────────────────────────────────────────────────────────────────
def main():
    """Main entry point with full logging."""
    logger = None
    output_dir = None

    try:
        # Step 1: Pick the application folder FIRST (needed for output_dir)
        print("[STEP 1/7] Selecting application folder...")
        app_folder = pick_folder_gui("Select the legacy application folder")
        if not app_folder:
            print("[ERROR] No folder selected. Exiting.")
            return

        app_folder = Path(app_folder).resolve()

        # NOW create output directory inside the selected folder
        output_dir = app_folder / OUTPUT_DIR_NAME
        output_dir.mkdir(exist_ok=True)

        # Initialize logging (now in the correct location)
        logger = setup_logging(str(output_dir / "extraction_log.txt"))
        logger.info("Starting extraction process...")
        logger.info(f"Selected folder: {app_folder}")
        logger.info(f"Folder exists: {app_folder.exists()}")

        # Count files in folder
        exe_count = sum(1 for _ in app_folder.rglob("*.exe"))
        dll_count = sum(1 for _ in app_folder.rglob("*.dll"))
        ini_count = sum(1 for _ in app_folder.rglob("*.ini"))
        udl_count = sum(1 for _ in app_folder.rglob("*.udl"))
        db_count = sum(1 for _ in app_folder.rglob("*.mdb")) + sum(1 for _ in app_folder.rglob("*.accdb"))
        
        logger.info(f"Folder contents: {exe_count} .exe, {dll_count} .dll, {ini_count} .ini, {udl_count} .udl, {db_count} .mdb/.accdb")
        
        # Step 2: Scan for embedded connection strings
        logger.info("=" * 50)
        logger.info("STEP 2/7: Scanning binaries for connection strings")
        logger.info("=" * 50)
        
        binary_results = scan_directory_for_binaries(app_folder)
        logger.info(f"Found {len(binary_results)} connection string(s) in binaries")
        
        raw_strings = []
        for src, conn_str in binary_results:
            logger.info(f"  BINARY: {src}")
            logger.info(f"    Connection string: {conn_str}")
            raw_strings.append((src, conn_str))
        
        # Step 3: Scan .ini, .udl, and Registry
        logger.info("=" * 50)
        logger.info("STEP 3/7: Scanning config files and Registry")
        logger.info("=" * 50)
        
        ini_results = scan_ini_files(app_folder)
        logger.info(f"Found {len(ini_results)} connection string(s) in .ini files")
        for src, conn_str in ini_results:
            logger.info(f"  INI: {src}")
            logger.info(f"    Connection string: {conn_str}")
        raw_strings.extend(ini_results)
        
        udl_results = scan_udl_files(app_folder)
        logger.info(f"Found {len(udl_results)} connection string(s) in .udl files")
        for src, conn_str in udl_results:
            logger.info(f"  UDL: {src}")
            logger.info(f"    Connection string: {conn_str}")
        raw_strings.extend(udl_results)
        
        reg_results = scan_registry()
        logger.info(f"Found {len(reg_results)} connection string(s) in Registry")
        for src, conn_str in reg_results:
            logger.info(f"  REGISTRY: {src}")
            logger.info(f"    Connection string: {conn_str}")
        raw_strings.extend(reg_results)
        
        logger.info(f"Total raw strings found: {len(raw_strings)}")
        
        # Step 4: Resolve paths
        logger.info("=" * 50)
        logger.info("STEP 4/7: Resolving database paths")
        logger.info("=" * 50)
        
        user_profile = os.path.expanduser("~")
        resolved_paths = []
        
        for i, (src, conn_str) in enumerate(raw_strings):
            logger.info(f"Resolving string {i+1}/{len(raw_strings)}: {conn_str}")
            resolved = resolve_path(conn_str, app_folder, user_profile)
            if resolved:
                resolved_paths.append((src, conn_str, resolved))
                logger.info(f"  RESOLVED: {conn_str} -> {resolved}")
                logger.info(f"  File exists: {os.path.isfile(resolved)}")
                if os.path.isfile(resolved):
                    logger.info(f"  File size: {os.path.getsize(resolved)} bytes")
            else:
                logger.warning(f"  UNRESOLVED: {conn_str} (from {src})")
        
        # If no raw strings resolved, look for database files directly
        if not resolved_paths:
            logger.info("No connection strings resolved. Searching for database files directly...")
            db_files = []
            for ext in ("*.mdb", "*.accdb", "*.mde", "*.adp"):
                for f in app_folder.rglob(ext):
                    db_files.append(f)
            
            if db_files:
                logger.info(f"Found {len(db_files)} database file(s) directly in folder")
                for f in db_files:
                    resolved_paths.append(("Direct file search", str(f), str(f)))
                    logger.info(f"  FOUND: {f} ({os.path.getsize(f)} bytes)")
            else:
                logger.warning("No database files found. Prompting user to select folder...")
                db_folder = pick_folder_gui("Select the folder containing the database file")
                if not db_folder:
                    logger.error("No folder selected. Exiting.")
                    print("[ERROR] No folder selected. Exiting.")
                    return
                db_folder = Path(db_folder).resolve()
                logger.info(f"User selected folder: {db_folder}")
                
                for ext in ("*.mdb", "*.accdb", "*.mde", "*.adp"):
                    for f in db_folder.rglob(ext):
                        resolved_paths.append(("Direct selection", str(f), str(f)))
                        logger.info(f"  FOUND: {f} ({os.path.getsize(f)} bytes)")
        
        # Step 5: Verify database headers
        logger.info("=" * 50)
        logger.info("STEP 5/7: Verifying database headers")
        logger.info("=" * 50)
        
        valid_db = None
        db_type = None
        
        for i, (src, raw, resolved) in enumerate(resolved_paths):
            logger.info(f"Verifying database {i+1}/{len(resolved_paths)}: {resolved}")
            header_type = verify_access_header(resolved)
            if header_type:
                valid_db = resolved
                db_type = header_type
                logger.info(f"  VALID DATABASE FOUND")
                logger.info(f"    Type: {header_type}")
                logger.info(f"    Source: {src}")
                logger.info(f"    Path: {resolved}")
                break
            else:
                logger.warning(f"  INVALID header: {resolved} (from {src})")
        
        if not valid_db:
            logger.error("No valid Access database found. Exiting.")
            print("[ERROR] No valid Access database found. Exiting.")
            print()
            print("RAW STRINGS FOUND IN .EXE/.DLL/INI/UDL/REGISTRY:")
            for src, conn_str in raw_strings:
                print(f"  {src}: {conn_str}")
            return

        # Step 6: Create temp copy and export
        logger.info("=" * 50)
        logger.info("STEP 6/7: Creating safe copy and exporting tables")
        logger.info("=" * 50)
        
        logger.info(f"Output directory: {output_dir}")
        
        temp_db = create_safe_temp_copy(valid_db, output_dir)
        if not temp_db:
            temp_db = valid_db
            logger.warning("Could not create temp copy, using original database")
        else:
            logger.info(f"Temp copy created: {temp_db}")
            logger.info(f"Temp copy size: {os.path.getsize(temp_db)} bytes")
        
        logger.info(f"Working with database: {temp_db}")
        logger.info(f"Database type: {db_type}")
        
        # Export all tables
        logger.info("Starting table export...")
        export_summary = export_all_tables(temp_db, db_type, output_dir)
        
        # Step 7: Generate summary
        logger.info("=" * 50)
        logger.info("STEP 7/7: Generating summary report")
        logger.info("=" * 50)
        
        # Print console summary
        print()
        print("=" * 60)
        print("  EXTRACTION COMPLETE")
        print("=" * 60)
        print()
        print(f"  ACTUAL DATABASE FILE PATH ON DISK: {valid_db}")
        print(f"  Database type: {db_type}")
        print(f"  Output directory: {output_dir}")
        print(f"  Tables exported: {len(export_summary['tables'])}")
        print(f"  Total rows: {export_summary['total_rows']}")
        print(f"  Total sheets: {export_summary['total_sheets']}")
        print(f"  Method: {export_summary['method_used']}")
        
        if export_summary["errors"]:
            print()
            print("  ERRORS:")
            for err in export_summary["errors"]:
                print(f"    - {err}")
        
        print()
        print("  RAW STRINGS FOUND IN .EXE/.DLL/INI/UDL/REGISTRY:")
        for src, conn_str in raw_strings:
            print(f"    {src}: {conn_str}")
        print()
        print(f"  ACTUAL DATABASE FILE PATH ON DISK: {valid_db}")
        print()
        
        # Log the summary
        logger.info("EXTRACTION SUMMARY")
        logger.info(f"  ACTUAL DATABASE FILE PATH ON DISK: {valid_db}")
        logger.info(f"  Database type: {db_type}")
        logger.info(f"  Output directory: {output_dir}")
        logger.info(f"  Tables exported: {len(export_summary['tables'])}")
        logger.info(f"  Total rows exported: {export_summary['total_rows']}")
        logger.info(f"  Total sheets created: {export_summary['total_sheets']}")
        logger.info(f"  Export method: {export_summary['method_used']}")
        
        if export_summary["errors"]:
            logger.warning("ERRORS OCCURRED:")
            for err in export_summary["errors"]:
                logger.warning(f"  - {err}")
        
        logger.info("RAW STRINGS FOUND:")
        for src, conn_str in raw_strings:
            logger.info(f"  {src}: {conn_str}")
        
        logger.info("RESOLVED PATHS:")
        for src, raw, resolved in resolved_paths:
            logger.info(f"  {raw} -> {resolved} (from {src})")
        
        logger.info("TABLE EXPORT DETAILS:")
        for t in export_summary["tables"]:
            logger.info(f"  Table: {t['name']}")
            logger.info(f"    Rows exported: {t['rows']}")
            logger.info(f"    Sheets created: {t['sheets']}")
            logger.info(f"    Output file: {t['file']}")
            logger.info(f"    Method: {t['method']}")
        
        # Write summary file
        summary_path = output_dir / SUMMARY_FILE
        with open(summary_path, "w", encoding="utf-8") as f:
            f.write("=" * 70 + "\n")
            f.write("  LEGACY ACCESS DATA EXTRACTION SUMMARY\n")
            f.write("=" * 70 + "\n\n")
            f.write(f"Session started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Application Folder: {app_folder}\n")
            f.write(f"Database Type: {db_type}\n")
            f.write(f"ACTUAL DATABASE FILE PATH ON DISK: {valid_db}\n")
            f.write(f"Output Directory: {output_dir}\n")
            f.write(f"Python Version: {sys.version}\n")
            f.write(f"Platform: {sys.platform}\n\n")
            
            f.write("-" * 70 + "\n")
            f.write("  RAW STRINGS FOUND IN .EXE/.DLL/INI/UDL/REGISTRY\n")
            f.write("-" * 70 + "\n")
            for src, conn_str in raw_strings:
                f.write(f"  Source: {src}\n")
                f.write(f"  String: {conn_str}\n\n")
            f.write("\n")
            
            f.write("-" * 70 + "\n")
            f.write("  RESOLVED PATHS\n")
            f.write("-" * 70 + "\n")
            for src, raw, resolved in resolved_paths:
                f.write(f"  Raw: {raw}\n")
                f.write(f"  Resolved: {resolved}\n")
                f.write(f"  Source: {src}\n\n")
            f.write("\n")
            
            f.write("-" * 70 + "\n")
            f.write("  EXPORT RESULTS\n")
            f.write("-" * 70 + "\n")
            f.write(f"  Tables exported: {len(export_summary['tables'])}\n")
            f.write(f"  Total rows: {export_summary['total_rows']}\n")
            f.write(f"  Total sheets: {export_summary['total_sheets']}\n")
            f.write(f"  Method: {export_summary['method_used']}\n\n")
            
            for t in export_summary["tables"]:
                f.write(f"  Table: {t['name']}\n")
                f.write(f"    Rows: {t['rows']}\n")
                f.write(f"    Sheets: {t['sheets']}\n")
                f.write(f"    File: {t['file']}\n")
                f.write(f"    Method: {t['method']}\n\n")
            
            if export_summary["errors"]:
                f.write("  ERRORS:\n")
                for err in export_summary["errors"]:
                    f.write(f"    - {err}\n")
                f.write("\n")
        
        logger.info(f"Summary saved to: {summary_path}")
        
        # Final log entry
        logger.info("=" * 70)
        logger.info("  EXTRACTION COMPLETED SUCCESSFULLY")
        logger.info("=" * 70)
        logger.info(f"Session ended: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        logger.info(f"Log file: {output_dir / 'extraction_log.txt'}")
        logger.info(f"Summary file: {summary_path}")
        
        print(f"  Summary saved to: {summary_path}")
        print(f"  Detailed log saved to: {output_dir / 'extraction_log.txt'}")
        print()
        
    except Exception as e:
        # Handle unexpected errors with full traceback
        import traceback
        error_msg = f"UNEXPECTED ERROR: {e}"
        traceback_str = traceback.format_exc()
        
        print(f"[FATAL ERROR] {e}")
        print(traceback_str)
        
        # Log the error
        if logger:
            logger.error(error_msg)
            logger.error(traceback_str)
            logger.error("=" * 70)
            logger.error("  EXTRACTION FAILED")
            logger.error("=" * 70)
        else:
            # Try to log even if logger wasn't initialized
            try:
                error_log = output_dir / "extraction_log.txt"
                with open(error_log, "w", encoding="utf-8") as f:
                    f.write(f"EXTRACTION FAILED\n")
                    f.write(f"Error: {e}\n")
                    f.write(f"Traceback:\n{traceback_str}\n")
            except Exception:
                pass
        
    finally:
        if logger:
            logger.info("Logging session closed.")

if __name__ == "__main__":
    main()
