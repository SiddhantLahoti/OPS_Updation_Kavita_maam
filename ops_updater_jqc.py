from io import BytesIO
import openpyxl


TARGET_METRICS = ["OFFER", "SEGOMA SEALED", "SEGOMA QC DONE"]

LUMOS_CONCAT_HEADER = "CONCATENATE\nSku # & PO #"
MINED_CONCAT_HEADER = "CONCATENATE\nPO# & SKU #"


def clean_text(value):
    """Convert cell values to clean strings (removes accidental '.0' or extra spaces)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def normalize_header(value):
    """Collapse newlines/multiple spaces to a single space for reliable header matching."""
    if value is None:
        return ""
    return " ".join(str(value).split()).upper()


def is_valid_positive_number(value):
    """
    Returns (True, int_or_float) only if value is a valid number != 0.
    Blanks, 0, text, booleans, or Excel errors return (False, None).
    """
    if value is None or isinstance(value, bool):
        return False, None
    if isinstance(value, (int, float)):
        if value == 0:
            return False, None
        return True, int(value) if float(value).is_integer() else float(value)
    try:
        num = float(str(value).strip())
        if num == 0:
            return False, None
        return True, int(num) if num.is_integer() else num
    except ValueError:
        return False, None


def is_addable_ops_cell(value):
    """
    Checks if an existing OPS cell can receive an addition.
    - Blank/None -> treated as 0 (addable)
    - Valid number (including 0) -> addable
    - Text / formula / error -> NOT addable (will be flagged)
    """
    if value is None or str(value).strip() == "":
        return True, 0
    if isinstance(value, bool):
        return False, None
    if isinstance(value, (int, float)):
        return True, int(value) if float(value).is_integer() else float(value)
    try:
        num = float(str(value).strip())
        return True, int(num) if num.is_integer() else num
    except ValueError:
        return False, None


def find_header_row(ws, required_headers, max_scan_rows=10):
    """Finds the row number and {original_header_name: last_matching_col_index} map."""
    req_norm = {normalize_header(h): h for h in required_headers}
    for row_idx in range(1, max_scan_rows + 1):
        col_map = {}
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            norm = normalize_header(val)
            if norm in req_norm:
                col_map[req_norm[norm]] = col_idx
        if len(col_map) == len(required_headers):
            return row_idx, col_map
    raise ValueError(f"Could not find headers {required_headers} in sheet '{ws.title}'.")


def read_jqc_rows(jqc_bytes):
    """Reads the active/opened sheet of File A (JQC) and returns a list of row dicts."""
    wb = openpyxl.load_workbook(BytesIO(jqc_bytes), data_only=True)
    ws = wb.active

    needed = ["New SKU", "PO No", "OFFER", "SEGOMA SEALED", "SEGOMA QC DONE"]
    header_row, col_map = find_header_row(ws, needed)

    style_col = None
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=header_row, column=c).value
        if val and "STYLE" in str(val).upper():
            style_col = c
            break

    records = []
    for r in range(header_row + 1, ws.max_row + 1):
        sku = clean_text(ws.cell(row=r, column=col_map["New SKU"]).value)
        po = clean_text(ws.cell(row=r, column=col_map["PO No"]).value)

        if not sku and not po:
            continue

        style_no = clean_text(ws.cell(row=r, column=style_col).value) if style_col else ""
        metrics = {m: ws.cell(row=r, column=col_map[m]).value for m in TARGET_METRICS}

        records.append({
            "jqc_row": r,
            "sku": sku,
            "po": po,
            "lookup_key": f"{sku}{po}",
            "style": style_no,
            "metrics": metrics,
        })

    return records


def build_ops_lookup(ops_bytes, concat_header, sheet_name="OPS"):
    """
    Opens an OPS workbook in read-only data_only mode to read cached values
    from the exact concat_header column and locates the target metric columns.
    """
    wb_val = openpyxl.load_workbook(BytesIO(ops_bytes), data_only=True)
    if sheet_name not in wb_val.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found. Available sheets: {wb_val.sheetnames}")

    ws_val = wb_val[sheet_name]
    required = [concat_header] + TARGET_METRICS
    header_row, col_map = find_header_row(ws_val, required)

    concat_col = col_map[concat_header]
    metric_cols = {m: col_map[m] for m in TARGET_METRICS}

    style_col = None
    for c in range(1, ws_val.max_column + 1):
        val = ws_val.cell(row=header_row, column=c).value
        if val and "IG STYLE" in str(val).upper():
            style_col = c
            break
    if style_col is None:
        for c in range(1, ws_val.max_column + 1):
            val = ws_val.cell(row=header_row, column=c).value
            if val and "STYLE" in str(val).upper():
                style_col = c
                break

    key_to_rows = {}
    for r in range(header_row + 1, ws_val.max_row + 1):
        concat_val = clean_text(ws_val.cell(row=r, column=concat_col).value)
        if concat_val and concat_val != "#N/A":
            key_to_rows.setdefault(concat_val, []).append(r)

    return key_to_rows, header_row, metric_cols, style_col


def update_single_ops(ops_bytes, jqc_records, source_label, concat_header, sheet_name="OPS", progress_callback=None):
    """
    Updates one OPS workbook in memory while keeping all other sheets,
    formulas, lookups, and formatting untouched.
    """
    key_to_rows, _, metric_cols, style_col = build_ops_lookup(ops_bytes, concat_header, sheet_name)

    wb_write = openpyxl.load_workbook(BytesIO(ops_bytes), data_only=False)
    ws_write = wb_write[sheet_name]

    updated_logs = []
    flagged_logs = []
    missing_logs = []

    total = len(jqc_records)
    for idx, rec in enumerate(jqc_records):
        if progress_callback:
            progress_callback(idx + 1, total)

        key = rec["lookup_key"]
        matched_rows = key_to_rows.get(key, [])

        if not matched_rows:
            missing_logs.append({
                "File": source_label,
                "JQC Row": rec["jqc_row"],
                "New SKU": rec["sku"],
                "PO No": rec["po"],
                "Combined Key": key,
                "Style #": rec["style"],
                "Reason": "SKU + PO not found in OPS tab",
            })
            continue

        if len(matched_rows) > 1:
            flagged_logs.append({
                "File": source_label,
                "OPS Row": ", ".join(map(str, matched_rows)),
                "New SKU": rec["sku"],
                "PO No": rec["po"],
                "Style #": rec["style"],
                "Column": "ALL",
                "JQC Value": "-",
                "OPS Existing Value": "Multiple rows",
                "Reason": f"Duplicate SKU + PO found on OPS rows {matched_rows}; left untouched",
            })
            continue

        ops_row = matched_rows[0]
        ops_style = clean_text(ws_write.cell(row=ops_row, column=style_col).value) if style_col else ""
        display_style = rec["style"] or ops_style

        for metric in TARGET_METRICS:
            jqc_raw = rec["metrics"][metric]
            valid_jqc, jqc_num = is_valid_positive_number(jqc_raw)

            if not valid_jqc:
                flagged_logs.append({
                    "File": source_label,
                    "OPS Row": ops_row,
                    "New SKU": rec["sku"],
                    "PO No": rec["po"],
                    "Style #": display_style,
                    "Column": metric,
                    "JQC Value": "" if jqc_raw is None else str(jqc_raw),
                    "OPS Existing Value": str(ws_write.cell(row=ops_row, column=metric_cols[metric]).value or ""),
                    "Reason": "JQC value is blank, 0, or non-numeric (OPS untouched)",
                })
                continue

            target_cell = ws_write.cell(row=ops_row, column=metric_cols[metric])
            ops_raw = target_cell.value
            addable_ops, ops_num = is_addable_ops_cell(ops_raw)

            if not addable_ops:
                flagged_logs.append({
                    "File": source_label,
                    "OPS Row": ops_row,
                    "New SKU": rec["sku"],
                    "PO No": rec["po"],
                    "Style #": display_style,
                    "Column": metric,
                    "JQC Value": jqc_num,
                    "OPS Existing Value": str(ops_raw),
                    "Reason": "OPS cell contains non-numeric text/formula (OPS untouched)",
                })
                continue

            new_total = ops_num + jqc_num
            if isinstance(new_total, float) and new_total.is_integer():
                new_total = int(new_total)

            target_cell.value = new_total

            updated_logs.append({
                "File": source_label,
                "OPS Row": ops_row,
                "New SKU": rec["sku"],
                "PO No": rec["po"],
                "Style #": display_style,
                "Column": metric,
                "Previous OPS Value": ops_num,
                "Added from JQC": jqc_num,
                "New OPS Value": new_total,
            })

    out_stream = BytesIO()
    wb_write.save(out_stream)
    out_stream.seek(0)

    return out_stream.getvalue(), updated_logs, flagged_logs, missing_logs


def process_ops_files(jqc_bytes, lumos_bytes=None, mined_bytes=None, progress_callback=None):
    """Main entry point for Streamlit (supports Lumos OPS, Mined OPS, or both)."""
    if lumos_bytes is None and mined_bytes is None:
        raise ValueError("Please upload at least one target file (Lumos OPS or Mined OPS).")

    jqc_records = read_jqc_rows(jqc_bytes)
    active_files = (1 if lumos_bytes is not None else 0) + (1 if mined_bytes is not None else 0)
    total_steps = len(jqc_records) * active_files
    completed_steps = 0

    lumos_out, lumos_upd, lumos_flg, lumos_mis = None, [], [], []
    mined_out, mined_upd, mined_flg, mined_mis = None, [], [], []

    if lumos_bytes is not None:
        def lumos_progress(step, _):
            if progress_callback and total_steps > 0:
                progress_callback(step / total_steps, f"Updating Lumos OPS ({step}/{len(jqc_records)})...")

        lumos_out, lumos_upd, lumos_flg, lumos_mis = update_single_ops(
            lumos_bytes,
            jqc_records,
            source_label="Lumos OPS",
            concat_header=LUMOS_CONCAT_HEADER,
            progress_callback=lumos_progress,
        )
        completed_steps += len(jqc_records)

    if mined_bytes is not None:
        def mined_progress(step, _):
            if progress_callback and total_steps > 0:
                current = completed_steps + step
                progress_callback(current / total_steps, f"Updating Mined OPS ({step}/{len(jqc_records)})...")

        mined_out, mined_upd, mined_flg, mined_mis = update_single_ops(
            mined_bytes,
            jqc_records,
            source_label="Mined OPS",
            concat_header=MINED_CONCAT_HEADER,
            progress_callback=mined_progress,
        )

    return {
        "total_jqc_rows": len(jqc_records),
        "lumos_bytes": lumos_out,
        "mined_bytes": mined_out,
        "updated": lumos_upd + mined_upd,
        "flagged": lumos_flg + mined_flg,
        "missing": lumos_mis + mined_mis,
    }