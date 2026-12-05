with open("extract_legacy_access_to_xls.py", "r", encoding="utf-8") as f:
    content = f.read()

# Fix 8: Fix DAO version detection (was backwards)
old = '''        import xlwt
        dao = win32com.client.Dispatch("DAO.DBEngine.120")
        try:
            dao = win32com.client.Dispatch("DAO.DBEngine.36")
        except Exception:
            pass'''
new = '''        import xlwt
        import win32com.client
        try:
            dao = win32com.client.Dispatch("DAO.DBEngine.120")
        except Exception:
            dao = win32com.client.Dispatch("DAO.DBEngine.36")'''
content = content.replace(old, new)

# Fix 9: Fix DAO pagination (was O(n^2) with MoveFirst/MoveNext)
old = '''        offset = 0
        sheet_index = 0

        while True:
            if sheet_index >= 10:
                print(f"  [WARN] Table '{table_name}' has more than 10 sheets — stopping at 10.")
                break

            # Move to offset (DAO doesn't support OFFSET natively, so we seek)
            recordset.MoveFirst()
            for _ in range(offset):
                if recordset.EOF:
                    break
                recordset.MoveNext()

            if recordset.EOF:
                break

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

            row_idx = 0
            chunk_count = 0
            while not recordset.EOF and chunk_count < max_rows:
                for col_idx, field in enumerate(recordset.Fields):
                    val = field.Value
                    if val is None:
                        sheet.write(row_idx + 1, col_idx, "")
                    elif isinstance(val, (int, float)):
                        sheet.write(row_idx + 1, col_idx, val)
                    else:
                        val_str = str(val)
                        if len(val_str) > 32767:
                            val_str = val_str[:32767]
                        sheet.write(row_idx + 1, col_idx, val_str)
                recordset.MoveNext()
                row_idx += 1
                chunk_count += 1

            total_exported += row_idx
            sheets_created += 1
            offset += row_idx

            if chunk_count < max_rows:
                break'''
new = '''        sheet_index = 0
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
            pass  # already counted above'''
content = content.replace(old, new)

# Fix 10: Fix DAO in export_all_tables (same version bug)
old = '''            dao = win32com.client.Dispatch("DAO.DBEngine.120")
            try:
                dao = win32com.client.Dispatch("DAO.DBEngine.36")
            except Exception:
                pass'''
new = '''            import win32com.client
            try:
                dao = win32com.client.Dispatch("DAO.DBEngine.120")
            except Exception:
                dao = win32com.client.Dispatch("DAO.DBEngine.36")'''
content = content.replace(old, new)

with open("extract_legacy_access_to_xls.py", "w", encoding="utf-8") as f:
    f.write(content)
print("Fixes 8-10 applied (DAO version + pagination)")
