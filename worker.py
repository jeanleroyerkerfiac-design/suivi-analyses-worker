def update_workbook(excel_bytes, sheet_name, new_entries):
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes))
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    max_col = ws.max_column
    header_row = detect_param_header_row(ws, max_col)
    threshold_row = find_threshold_row(ws, max_col)
    first_data_row = detect_first_data_row(ws, header_row, threshold_row, max_col)
    key_to_col = build_column_map(ws, header_row, max_col)

    num_new = len(new_entries)
    insert_row = first_data_row
    touched_rows = set()

    if num_new > 0:
        ws.insert_rows(insert_row, amount=num_new)
        ref_row = min(insert_row + num_new, ws.max_row)

        for idx, entry in enumerate(new_entries):
            r = insert_row + idx
            touched_rows.add(r)
            if ws.row_dimensions[ref_row].height:
                ws.row_dimensions[r].height = ws.row_dimensions[ref_row].height
            uncertain_keys = entry.get("_uncertain_keys", set())

            for c in range(1, max_col + 1):
                src = ws.cell(ref_row, c)
                dst = ws.cell(r, c)
                if not isinstance(dst, openpyxl.cell.cell.MergedCell):
                    if src.has_style:
                        dst.font = src.font
                        dst.alignment = src.alignment
                        dst.number_format = src.number_format
                    dst.fill = TRANSPARENT_FILL
                dst.border = THIN_BORDER

            for key, val in entry.items():
                if key.startswith("_") or val is None:
                    continue
                c = key_to_col.get(key)
                if not c:
                    continue
                cell = ws.cell(r, c)
                if isinstance(cell, openpyxl.cell.cell.MergedCell):
                    continue
                cell.value = val

                spec_val = ws.cell(threshold_row, c).value if threshold_row else None
                if exceeds_threshold(val, spec_val):
                    cell.fill = RED_FILL
                    fnt = copy(cell.font) if cell.font else Font()
                    fnt.bold = True
                    cell.font = fnt
                elif key in uncertain_keys:
                    cell.fill = YELLOW_FILL
                else:
                    cell.fill = ORANGE_FILL

        sort_start = insert_row
        sort_end = min(insert_row + num_new + 150 - 1, ws.max_row)
        sortable_rows = [r_idx for r_idx in range(sort_start, sort_end + 1) if r_idx >= first_data_row]

        if len(sortable_rows) > 1:
            rows_snapshot = []
            for order_idx, r_idx in enumerate(sortable_rows):
                dt = ws.cell(r_idx, 1).value
                if isinstance(dt, datetime.datetime):
                    sort_dt = dt
                elif isinstance(dt, datetime.date):
                    sort_dt = datetime.datetime(dt.year, dt.month, dt.day)
                else:
                    sort_dt = datetime.datetime(1900, 1, 1)

                row_vals = []
                for c in range(1, max_col + 1):
                    cell = ws.cell(r_idx, c)
                    raw_v = None if isinstance(cell, openpyxl.cell.cell.MergedCell) else cell.value
                    row_vals.append((
                        raw_v,
                        cell.fill if cell.has_style else TRANSPARENT_FILL,
                        bool(cell.has_style and cell.font and cell.font.bold),
                        cell.number_format if cell.has_style else "General",
                    ))
                rows_snapshot.append((sort_dt, order_idx, row_vals))

            rows_snapshot.sort(key=lambda item: (-safe_ts(item[0]), item[1]))

            for target_r, (_, _, row_vals) in zip(sortable_rows, rows_snapshot):
                touched_rows.add(target_r)
                for c_idx, (val, fl, is_bold, nf) in enumerate(row_vals, start=1):
                    dst = ws.cell(target_r, c_idx)
                    if not isinstance(dst, openpyxl.cell.cell.MergedCell) and not is_formula(val):
                        dst.value = val
                    dst.fill = fl
                    if is_bold and not (dst.font and dst.font.bold):
                        fnt = copy(dst.font) if dst.font else Font()
                        fnt.bold = True
                        dst.font = fnt
                    dst.number_format = nf
                    dst.border = THIN_BORDER

    for r_idx in touched_rows:
        for c in range(1, max_col + 1):
            ws.cell(r_idx, c).border = THIN_BORDER

    out_buf = io.BytesIO()
    wb.save(out_buf)
    del wb
    return out_buf.getvalue()
