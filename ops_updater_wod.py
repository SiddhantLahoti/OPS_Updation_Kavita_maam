from io import BytesIO
import openpyxl


WOD_ORDER_HEADER = "LCM Order NO"
WOD_QTY_HEADER = "Casting Return Invoice Qty"

OPS_ORDER_HEADER = "Commercial order#"
OPS_RECEIVED_HEADER = "Received"

NA_STRINGS = {"#N/A", "N/A", "NA", "NONE", "NULL", "-"}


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


def format_number(num):
    """Return int if the float has no fractional part, otherwise rounded float."""
    if isinstance(num, float):
        rounded = round(num, 6)
        return int(rounded) if rounded.is_integer() else rounded
    return num


def parse_wod_qty(value):
    """
    Returns (True, number) if value is a valid non-zero number.
    Blanks, 0, NA strings, booleans, or invalid text return (False, None).
    """
    if value is None or isinstance(value, bool):
        return False, None
    if isinstance(value, (int, float)):
        if value == 0:
            return False, None
        return True, format_number(value)
    text = str(value).strip()
    if not text or text.upper() in NA_STRINGS:
        return False, None
    try:
        num = float(text)
        if num == 0:
            return False, None
        return True, format_number(num)
    except ValueError:
        return False, None


def parse_ops_received_cell(raw_val, cached_val):
    """
    Determines the starting numeric value for the OPS 'Received' cell:
    - Blank / None / '#N/A' / 'NA' (either raw or cached formula result) -> treated as 0 (addable)
    - Valid number >= 0 (raw or cached numeric formula value) -> addable
    - Negative numbers, unexpected non-numeric text, or live formulas -> NOT addable (flagged and left untouched)
    """
    if raw_val is None:
        return True, 0

    if isinstance(raw_val, bool):
        return False, None

    if isinstance(raw_val, (int, float)):
        if raw_val < 0:
            return False, None
        return True, format_number(raw_val)

    if isinstance(raw_val, str):
        stripped = raw_val.strip()
        if stripped == "" or stripped.upper() in NA_STRINGS:
            return True, 0

        # Do not overwrite live Excel formulas in Received
        if stripped.startswith("="):
            return False, None

        try:
            num = float(stripped)
            if num < 0:
                return False, None
            return True, format_number(num)
        except ValueError:
            return False, None

    return False, None


def find_header_row(ws, required_headers, max_scan_rows=10):
    """Finds the first row number and {original_header_name: col_index} map."""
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


def read_and_group_wod(wod_bytes):
    """
    Reads the active sheet of the WOD Tariff workbook, combines duplicate
    'LCM Order NO' rows by summing 'Casting Return Invoice Qty', and returns
    summary counts + grouped order records.
    """
    wb = openpyxl.load_workbook(BytesIO(wod_bytes), data_only=True)
    ws = wb.active

    header_row, col_map = find_header_row(ws, [WOD_ORDER_HEADER, WOD_QTY_HEADER])
    order_col = col_map[WOD_ORDER_HEADER]
    qty_col = col_map[WOD_QTY_HEADER]

    total_data_rows = 0
    skipped_zero_blank_rows = 0
    grouped = {}

    for r in range(header_row + 1, ws.max_row + 1):
        order_no = clean_text(ws.cell(row=r, column=order_col).value)
        raw_qty = ws.cell(row=r, column=qty_col).value

        if not order_no and raw_qty is None:
            continue

        total_data_rows += 1
        valid_qty, qty_num = parse_wod_qty(raw_qty)
        if not order_no or not valid_qty:
            skipped_zero_blank_rows += 1
            continue

        if order_no not in grouped:
            grouped[order_no] = {
                "order_no": order_no,
                "total_qty": 0,
                "wod_rows": [],
            }
        grouped[order_no]["total_qty"] = format_number(grouped[order_no]["total_qty"] + qty_num)
        grouped[order_no]["wod_rows"].append(r)

    records = list(grouped.values())
    return records, total_data_rows, skipped_zero_blank_rows


def build_ops_order_lookup(ops_bytes, sheet_name="OPS"):
    """
    Opens an OPS workbook in data_only=True mode to build a lookup from
    'Commercial order#' -> list of matching row numbers, along with column indexes.
    """
    wb_val = openpyxl.load_workbook(BytesIO(ops_bytes), data_only=True)
    if sheet_name not in wb_val.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found. Available sheets: {wb_val.sheetnames}")

    ws_val = wb_val[sheet_name]
    header_row, col_map = find_header_row(ws_val, [OPS_ORDER_HEADER, OPS_RECEIVED_HEADER])

    order_col = col_map[OPS_ORDER_HEADER]
    received_col = col_map[OPS_RECEIVED_HEADER]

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

    header_norm = normalize_header(OPS_ORDER_HEADER)
    order_to_rows = {}
    for r in range(header_row + 1, ws_val.max_row + 1):
        order_val = clean_text(ws_val.cell(row=r, column=order_col).value)
        if not order_val or order_val.upper() in NA_STRINGS:
            continue
        # Skip repeated sub-header rows (e.g., Row 5 in Lumos/Mined OPS sheets)
        if normalize_header(order_val) == header_norm:
            continue
        order_to_rows.setdefault(order_val, []).append(r)

    return ws_val, order_to_rows, received_col, style_col


def update_single_ops_wod(ops_bytes, wod_records, source_label, sheet_name="OPS", progress_callback=None):
    """
    Updates 'Received' in a single OPS workbook for matching 'Commercial order#' rows.
    Returns updated workbook bytes, matched order set, and detailed logs.
    """
    ws_val, order_to_rows, received_col, style_col = build_ops_order_lookup(ops_bytes, sheet_name)

    wb_write = openpyxl.load_workbook(BytesIO(ops_bytes), data_only=False)
    ws_write = wb_write[sheet_name]

    matched_orders = set()
    updated_logs = []
    flagged_logs = []
    duplicate_order_count = 0
    other_flagged_count = 0
    total_qty_added = 0

    total = len(wod_records)
    for idx, rec in enumerate(wod_records):
        if progress_callback:
            progress_callback(idx + 1, total)

        order_no = rec["order_no"]
        matched_rows = order_to_rows.get(order_no, [])

        if not matched_rows:
            continue

        matched_orders.add(order_no)
        wod_rows_str = ", ".join(map(str, rec["wod_rows"]))

        if len(matched_rows) > 1:
            duplicate_order_count += 1
            flagged_logs.append({
                "File": source_label,
                "OPS Row(s)": ", ".join(map(str, matched_rows)),
                "Commercial order#": order_no,
                "IG Style #": "",
                "WOD Qty": rec["total_qty"],
                "WOD Rows": wod_rows_str,
                "OPS Existing Value": "Multiple rows",
                "Issue Type": "Duplicate Order in OPS",
                "Reason": f"Duplicate Commercial order# found on OPS rows {matched_rows}; left untouched",
            })
            continue

        ops_row = matched_rows[0]
        ops_style = clean_text(ws_val.cell(row=ops_row, column=style_col).value) if style_col else ""

        target_cell = ws_write.cell(row=ops_row, column=received_col)
        raw_val = target_cell.value
        cached_val = ws_val.cell(row=ops_row, column=received_col).value

        addable, base_num = parse_ops_received_cell(raw_val, cached_val)
        if not addable:
            other_flagged_count += 1
            flagged_logs.append({
                "File": source_label,
                "OPS Row(s)": str(ops_row),
                "Commercial order#": order_no,
                "IG Style #": ops_style,
                "WOD Qty": rec["total_qty"],
                "WOD Rows": wod_rows_str,
                "OPS Existing Value": "" if raw_val is None else str(raw_val),
                "Issue Type": "Invalid / Non-Numeric Cell",
                "Reason": "OPS 'Received' cell contains text, formula, or negative value; left untouched",
            })
            continue

        new_total = format_number(base_num + rec["total_qty"])
        target_cell.value = new_total
        total_qty_added = format_number(total_qty_added + rec["total_qty"])

        # Keep 'Previous Received' uniformly string-typed for clean Arrow/Streamlit serialization
        if raw_val is None or str(raw_val).strip() == "":
            prev_display = "0 (was Blank)"
        elif isinstance(raw_val, str) and raw_val.strip().upper() in NA_STRINGS:
            prev_display = f"0 (was {raw_val.strip()})"
        else:
            prev_display = str(base_num)

        updated_logs.append({
            "File": source_label,
            "OPS Row": ops_row,
            "Commercial order#": order_no,
            "IG Style #": ops_style,
            "WOD Row Count": len(rec["wod_rows"]),
            "WOD Rows": wod_rows_str,
            "Previous Received": prev_display,
            "Added from WOD": rec["total_qty"],
            "New Received": new_total,
        })

    out_stream = BytesIO()
    wb_write.save(out_stream)
    out_stream.seek(0)

    file_stats = {
        "updated_count": len(updated_logs),
        "qty_added": total_qty_added,
        "duplicate_count": duplicate_order_count,
        "other_flagged_count": other_flagged_count,
    }
    return out_stream.getvalue(), matched_orders, updated_logs, flagged_logs, file_stats


def process_wod_files(wod_bytes, lumos_bytes=None, mined_bytes=None, progress_callback=None):
    """Main entry point for the WOD Tariff tab in Streamlit (supports Lumos OPS, Mined OPS, or both)."""
    if lumos_bytes is None and mined_bytes is None:
        raise ValueError("Please upload at least one target file (Lumos OPS or Mined OPS).")

    wod_records, total_wod_rows, skipped_rows = read_and_group_wod(wod_bytes)
    has_lumos = lumos_bytes is not None
    has_mined = mined_bytes is not None
    active_files = (1 if has_lumos else 0) + (1 if has_mined else 0)
    total_steps = len(wod_records) * active_files
    completed_steps = 0

    lumos_out, lumos_matched, lumos_upd, lumos_flg, lumos_stats = None, set(), [], [], None
    mined_out, mined_matched, mined_upd, mined_flg, mined_stats = None, set(), [], [], None

    if has_lumos:
        def lumos_progress(step, _):
            if progress_callback and total_steps > 0:
                progress_callback(step / total_steps, f"Updating Lumos OPS ({step}/{len(wod_records)})...")

        lumos_out, lumos_matched, lumos_upd, lumos_flg, lumos_stats = update_single_ops_wod(
            lumos_bytes,
            wod_records,
            source_label="Lumos OPS",
            progress_callback=lumos_progress,
        )
        completed_steps += len(wod_records)

    if has_mined:
        def mined_progress(step, _):
            if progress_callback and total_steps > 0:
                current = completed_steps + step
                progress_callback(current / total_steps, f"Updating Mined OPS ({step}/{len(wod_records)})...")

        mined_out, mined_matched, mined_upd, mined_flg, mined_stats = update_single_ops_wod(
            mined_bytes,
            wod_records,
            source_label="Mined OPS",
            progress_callback=mined_progress,
        )

    # Determine missing orders based on which OPS file(s) were uploaded
    if has_lumos and has_mined:
        missing_reason = "Not found in Lumos OPS or Mined OPS"
        missing_col_label = "N/A (checked across both)"
    elif has_lumos:
        missing_reason = "Not found in Lumos OPS"
        missing_col_label = "-"
    else:
        missing_reason = "Not found in Mined OPS"
        missing_col_label = "-"

    missing_logs = []
    both_files_orders = []
    for rec in wod_records:
        order_no = rec["order_no"]
        in_lumos = order_no in lumos_matched
        in_mined = order_no in mined_matched

        if not in_lumos and not in_mined:
            missing_logs.append({
                "LCM Order NO": order_no,
                "Combined WOD Qty": rec["total_qty"],
                "WOD Row Count": len(rec["wod_rows"]),
                "WOD Rows": ", ".join(map(str, rec["wod_rows"])),
                "Reason": missing_reason,
            })
        elif has_lumos and has_mined and in_lumos and in_mined:
            both_files_orders.append(order_no)

    total_wod_qty = format_number(sum(r["total_qty"] for r in wod_records))

    # Build summary stats table dynamically for uploaded workbook(s)
    summary_table = []
    if has_lumos:
        summary_table.append({
            "Target Workbook": "Lumos OPS",
            "Orders Updated": lumos_stats["updated_count"],
            "Total Qty Added": lumos_stats["qty_added"],
            "Duplicate Orders in OPS (Untouched)": lumos_stats["duplicate_count"],
            "Other Flagged Cells": lumos_stats["other_flagged_count"],
            "Missing Orders": str(len(missing_logs)) if not has_mined else missing_col_label,
        })
    if has_mined:
        summary_table.append({
            "Target Workbook": "Mined OPS",
            "Orders Updated": mined_stats["updated_count"],
            "Total Qty Added": mined_stats["qty_added"],
            "Duplicate Orders in OPS (Untouched)": mined_stats["duplicate_count"],
            "Other Flagged Cells": mined_stats["other_flagged_count"],
            "Missing Orders": str(len(missing_logs)) if not has_lumos else missing_col_label,
        })
    if has_lumos and has_mined:
        summary_table.append({
            "Target Workbook": "Total / Across Both Files",
            "Orders Updated": lumos_stats["updated_count"] + mined_stats["updated_count"],
            "Total Qty Added": format_number(lumos_stats["qty_added"] + mined_stats["qty_added"]),
            "Duplicate Orders in OPS (Untouched)": lumos_stats["duplicate_count"] + mined_stats["duplicate_count"],
            "Other Flagged Cells": lumos_stats["other_flagged_count"] + mined_stats["other_flagged_count"],
            "Missing Orders": str(len(missing_logs)),
        })

    return {
        "total_wod_rows": total_wod_rows,
        "skipped_wod_rows": skipped_rows,
        "unique_orders_count": len(wod_records),
        "total_wod_qty": total_wod_qty,
        "both_files_orders": both_files_orders,
        "summary_table": summary_table,
        "lumos_bytes": lumos_out,
        "mined_bytes": mined_out,
        "updated": lumos_upd + mined_upd,
        "flagged": lumos_flg + mined_flg,
        "missing": missing_logs,
    }