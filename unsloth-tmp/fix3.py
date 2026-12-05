with open("extract_legacy_access_to_xls.py", "r", encoding="utf-8") as f:
    content = f.read()

# Fix 11: Fix registry paths (remove wildcards that don't work with winreg)
old = '''    search_paths = [
        # OLE DB providers
        (HKLM, r"SOFTWARE\Microsoft\Jet\4.0\Engines"),
        (HKCU, r"Software\Microsoft\Jet\4.0\Engines"),
        (HKLM, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"),
        (HKLM, r"SOFTWARE\Microsoft\Office\1[0-9]\Access\Connectivity"),
        (HKCU, r"Software\Microsoft\Office\1[0-9]\Access\Connectivity"),
        # Common application-specific keys (generic wildcard)
        (HKCU, r"Software\*\*\*\.mdb"),
        (HKCU, r"Software\*\*\*\.accdb"),
        (HKLM, r"SOFTWARE\*\*\*\.mdb"),
        (HKLM, r"SOFTWARE\*\*\*\.accdb"),
    ]'''
new = '''    # Office versions to check (no wildcards — winreg does not support them)
    office_versions = ["16.0", "15.0", "14.0", "12.0", "11.0"]
    search_paths = [
        (HKLM, r"SOFTWARE\Microsoft\Jet\4.0\Engines"),
        (HKCU, r"Software\Microsoft\Jet\4.0\Engines"),
        (HKLM, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"),
    ]
    for ver in office_versions:
        search_paths.append((HKLM, rf"SOFTWARE\Microsoft\Office\{ver}\Access\Connectivity"))
        search_paths.append((HKCU, rf"Software\Microsoft\Office\{ver}\Access\Connectivity"))'''
content = content.replace(old, new)

# Fix 12: Fix VirtualStore path generation (was broken)
old = '''def _get_virtualstore_paths(base_folder: Path, user_profile: Optional[str], candidate: str) -> List[str]:
    """Generate likely VirtualStore paths for a candidate filename."""
    paths = []
    profile = user_profile or os.path.expanduser("~")
    drive = base_folder.drive or "C:"

    # VirtualStore lives under the user's profile
    virtualstore = Path(profile) / "AppData" / "Local" / "Microsoft" / "Windows" / "WinStore" / "VirtualStore"
    # Also check the old-style per-drive VirtualStore
    for sub in ("", drive.lstrip("\\\\")):
        p = virtualstore / sub / str(base_folder.relative_to(drive) if base_folder.drive else base_folder.name) / candidate
        paths.append(str(p))

    # Also check INetCache (some installers place DBs there)
    inet_cache = Path(profile) / "AppData" / "Local" / "Microsoft" / "Windows" / "INetCache"
    for root_dir in inet_cache.rglob(candidate):
        if root_dir.is_file():
            paths.append(str(root_dir))

    # Fallback: just look for the filename anywhere under profile / AppData
    appdata = Path(profile) / "AppData"
    for root_dir in appdata.rglob(candidate):
        if root_dir.is_file():
            paths.append(str(root_dir))

    return paths'''
new = '''def _get_virtualstore_paths(base_folder: Path, user_profile: Optional[str], candidate: str) -> List[str]:
    """Generate likely VirtualStore paths for a candidate filename."""
    paths = []
    profile = user_profile or os.path.expanduser("~")

    # VirtualStore lives under the user's profile
    virtualstore = Path(profile) / "AppData" / "Local" / "Microsoft" / "Windows" / "VirtualStore"
    if virtualstore.exists():
        # Try the full relative path from the drive root
        try:
            rel = base_folder.relative_to(base_folder.anchor)
            p = virtualstore / rel / candidate
            paths.append(str(p))
        except ValueError:
            pass
        # Try just the folder name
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

    return paths'''
content = content.replace(old, new)

# Fix 13: Fix output_dir timing (was created before folder selection)
old = '''    logger = None

    # Determine output directory for logs
    output_dir = Path.cwd() / OUTPUT_DIR_NAME

    try:
        # Step 0: Initialize logging
        logger = setup_logging(str(output_dir / "extraction_log.txt"))
        logger.info("Starting extraction process...")

        # Step 1: Pick the application folder
        logger.info("=" * 50)
        logger.info("STEP 1/7: Selecting application folder")
        logger.info("=" * 50)
        logger.info("Opening folder picker dialog...")

        app_folder = pick_folder_gui("Select the legacy application folder")
        if not app_folder:
            logger.error("No folder selected. Exiting.")
            print("[ERROR] No folder selected. Exiting.")
            return

        app_folder = Path(app_folder).resolve()
        logger.info(f"Selected folder: {app_folder}")
        logger.info(f"Folder exists: {app_folder.exists()}")'''
new = '''    logger = None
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

        # Step 0: Initialize logging (now in the correct location)
        logger = setup_logging(str(output_dir / "extraction_log.txt"))
        logger.info("Starting extraction process...")
        logger.info(f"Selected folder: {app_folder}")
        logger.info(f"Folder exists: {app_folder.exists()}")'''
content = content.replace(old, new)

# Fix 14: Remove the old output_dir.mkdir call (now done earlier)
old = '''        output_dir.mkdir(exist_ok=True)
        logger.info(f"Output directory: {output_dir}")'''
new = '''        logger.info(f"Output directory: {output_dir}")'''
content = content.replace(old, new)

# Fix 15: Fix export_table_pyodbc to accept db_type
old = '''def export_table_pyodbc(db_path: str, table_name: str, output_path: str, max_rows: int = 65536) -> Tuple[int, int]:
    """
    Export a single table to .xls format using pyodbc + xlwt.
    Handles tables larger than 65,536 rows by splitting across sheets.
    Returns (total_rows_exported, sheets_created).
    """
    conn_str = get_connection_string(db_path, "unknown")'''
new = '''def export_table_pyodbc(db_path: str, table_name: str, output_path: str, db_type: str = "unknown", max_rows: int = 65536) -> Tuple[int, int]:
    """
    Export a single table to .xls format using pyodbc + xlwt.
    Handles tables larger than 65,536 rows by splitting across sheets.
    Returns (total_rows_exported, sheets_created).
    """
    conn_str = get_connection_string(db_path, db_type)'''
content = content.replace(old, new)

# Fix 16: Update the call to export_table_pyodbc to pass db_type
old = '''        rows, sheets = export_table_pyodbc(db_path, table_name, str(output_path))'''
new = '''        rows, sheets = export_table_pyodbc(db_path, table_name, str(output_path), db_type)'''
content = content.replace(old, new)

# Fix 17: Remove the now-unused pick_folder_tkinter (merged into pick_folder)
old = '''def pick_folder_tkinter(title: str = "Select Folder") -> Optional[str]:
    """tkinter fallback folder picker."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        path = filedialog.askdirectory(title=title)
        root.destroy()
        return path if path else None
    except Exception:
        return None


def pick_folder_gui(title: str = "Select Folder") -> Optional[str]:
    """Try native dialog first, then tkinter fallback."""
    result = pick_folder(title)
    if result:
        return result
    return pick_folder_tkinter(title)'''
new = '''def pick_folder_gui(title: str = "Select Folder") -> Optional[str]:
    """Open a folder picker dialog 
