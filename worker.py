import base64
import datetime
import io
import os
import re
import zipfile
from copy import copy

import openpyxl
from openpyxl.styles import Border, Font, PatternFill, Side
from pypdf import PdfReader
from flask import Flask, jsonify, request

app = Flask(__name__)

TRANSPARENT_FILL = PatternFill(fill_type=None)
ORANGE_FILL = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
YELLOW_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
RED_FILL = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

THIN_BLACK = Side(border_style="thin", color="000000")
THIN_BORDER = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)

PARAM_TO_COL = {
    "ph à 20": "L",
    "azote total kjeldahl": "M",
    "nitrites + nitrates": "N",
    "nitrites": "O",
    "nitrates calculés": "P",
    "azote global": "Q",
    "phosphore": "R",
    "dbo5": "S",
    "st-dco": "T",
    "dco": "T",
    "mes": "U",
    "indice hydrocarbure": "V",
    "cot": "W",
    "date d'analyse cot": "X",
    "couleur": "Y",
    "ph au moment de la mesure couleur": "Z",
    "arsenic": "AA",
    "cadmium": "AB",
    "chrome": "AC",
    "cuivre": "AD",
    "nickel": "AE",
    "plomb": "AF",
    "zinc": "AG",
    "mercure": "AH",
    "métaux totaux": "AI",
}


def parse_date_fr(text):
    if not text:
        return None
    m = re.search(r"\b(\d{2})[./-](\d{2})[./-](\d{2,4})\b", text)
    if not m:
        return None
    day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if year < 100:
        year += 2000
    try:
        return datetime.datetime(year, month, day)
    except ValueError:
        return None


def parse_numeric_or_limit(raw_val):
    if raw_val is None:
        return None, False
    s = raw_val.strip().replace(",", ".")
    if not s:
        return None, False
    if s.startswith("<"):
        return s, False
    try:
        if "." in s:
            return float(s), False
        return int(s), False
    except ValueError:
        return s, True


def extract_pdf_data(pdf_bytes, filename):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    full_text = "\n".join((page.extract_text() or "") for page in reader.pages)
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in full_text.splitlines() if ln.strip()]
    joined = "\n".join(lines)

    entry = {
        "B": filename,
        "_uncertain_cols": set(),
    }

    m_rep = re.search(r"RAPPORT D'ANALYSE\s+([A-Z0-9/_-]+)", joined, re.IGNORECASE)
    if m_rep:
        entry["C"] = m_rep.group(1).strip()

    m_dos = re.search(r"Numéro de dossier\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_dos:
        entry["D"] = m_dos.group(1).strip()

    m_id = re.search(r"Numéro d'identification\s*\|?\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_id:
        entry["E"] = m_id.group(1).strip()

    m_date = re.search(r"Date d'échantillonnage\s*\|?\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_date:
        dt = parse_date_fr(m_date.group(1))
        if dt:
            entry["A"] = dt

    m_heure = re.search(r"le\s+\d{2}[./-]\d{2}[./-]\d{2,4}\s*(?:à|0)?\s*(\d{1,2}[hH:]\d{2})", joined)
    if m_heure:
        entry["F"] = m_heure.group(1).lower().replace("h", ":")

    m_temp = re.search(r"température[^:]*:\s*(-?\d+(?:[.,]\d+)?)\s*°?C", joined, re.IGNORECASE)
    if m_temp:
        val_temp, _ = parse_numeric_or_limit(m_temp.group(1))
        entry["G"] = val_temp

    m_rec = re.search(r"Réception le\s*\|?\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_rec:
        entry["H"] = m_rec.group(1).strip()

    m_drap = re.search(r"Date du rapport\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_drap:
        dt_r = parse_date_fr(m_drap.group(1))
        if dt_r:
            entry["I"] = dt_r

    m_ech = re.search(r"Echantillonneur\s*\|?\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_ech:
        entry["J"] = m_ech.group(1).strip()

    m_val = re.search(r"validés électroniquement par\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_val:
        entry["K"] = m_val.group(1).strip()

    for idx, line in enumerate(lines):
        low = line.lower()
        for key, col_letter in PARAM_TO_COL.items():
            if key in low:
                candidate_zone = " ".join(lines[idx : min(idx + 3, len(lines))])
                if col_letter == "X":
                    dt_cot = parse_date_fr(candidate_zone)
                    if dt_cot and "X" not in entry:
                        entry["X"] = dt_cot
                else:
                    m_num = re.search(r"([<>]?\s*\d+(?:[.,]\d+)?)", candidate_zone)
                    if m_num and col_letter not in entry:
                        parsed, is_uncertain = parse_numeric_or_limit(m_num.group(1))
                        if parsed is not None:
                            entry[col_letter] = parsed
                            if is_uncertain:
                                entry["_uncertain_cols"].add(col_letter)

    return entry


def collect_reports_from_payload(reports):
    extracted = []
    for item in reports:
        fname = item.get("fileName", "rapport.pdf")
        raw_bytes = base64.b64decode(item["base64"])
        if fname.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                for zname in zf.namelist():
                    if zname.lower().endswith(".pdf") and not zname.startswith("__MACOSX"):
                        extracted.append(extract_pdf_data(zf.read(zname), os.path.basename(zname)))
        elif fname.lower().endswith(".pdf"):
            extracted.append(extract_pdf_data(raw_bytes, os.path.basename(fname)))
    return extracted


def find_threshold_row(ws):
    for r_idx in range(1, ws.max_row + 1):
        row_txt = " ".join(str(ws.cell(r_idx, c).value or "") for c in range(1, 6))
        if "Socle Commun A1-Amendement Organique" in row_txt:
            return r_idx
    for r_idx in range(1, ws.max_row + 1):
        row_txt = " ".join(str(ws.cell(r_idx, c).value or "") for c in range(1, 6))
        if "Seuils" in row_txt:
            return r_idx
    return None


def exceeds_threshold(val, spec_str):
    if not isinstance(val, (int, float)) or spec_str is None:
        return False
    s = str(spec_str).strip()
    if s in ("", "-"):
        return False
    m_range = re.match(r"^(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)$", s)
    if m_range:
        low, high = float(m_range.group(1)), float(m_range.group(2))
        return float(val) < low or float(val) > high
    m_max = re.match(r"^<=?\s*(\d+(?:\.\d+)?)", s)
    if m_max:
        limit = float(m_max.group(1))
        return float(val) > limit
    return False


def get_merged_non_anchors(ws):
    blocked = set()
    for rng in ws.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if not (r == rng.min_row and c == rng.min_col):
                    blocked.add((r, c))
    return blocked


def is_row_in_merged_range(ws, row_idx):
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row_idx <= rng.max_row:
            return True
    return False


def safe_set_value(ws, row, col, value, blocked):
    if (row, col) in blocked:
        return
    cell = ws.cell(row, col)
    if isinstance(cell, openpyxl.cell.cell.MergedCell):
        return
    cell.value = value


def update_workbook(excel_bytes, sheet_name, new_entries):
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes))
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    last_col = min(max(35, ws.max_column), 60)
    threshold_row = find_threshold_row(ws)
    insert_row = 3
    num_new = len(new_entries)

    if num_new > 0:
        ws.insert_rows(insert_row, amount=num_new)
        ref_row = insert_row + num_new
        blocked = get_merged_non_anchors(ws)

        for idx, entry in enumerate(new_entries):
            r = insert_row + idx
            if ref_row <= ws.max_row and ws.row_dimensions[ref_row].height:
                ws.row_dimensions[r].height = ws.row_dimensions[ref_row].height
            uncertain_cols = entry.get("_uncertain_cols", set())

            for c in range(1, last_col + 1):
                src = ws.cell(ref_row, c)
                dst = ws.cell(r, c)
                if not isinstance(dst, openpyxl.cell.cell.MergedCell):
                    if src.has_style:
                        dst.font = copy(src.font)
                        dst.alignment = copy(src.alignment)
                        dst.number_format = src.number_format
                    dst.fill = TRANSPARENT_FILL
                dst.border = THIN_BORDER

            for col_letter, val in entry.items():
                if col_letter.startswith("_") or val is None:
                    continue
                c = openpyxl.utils.column_index_from_string(col_letter)
                safe_set_value(ws, r, c, val, blocked)

                cell = ws.cell(r, c)
                if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                    spec_val = ws.cell(threshold_row, c).value if threshold_row else None
                    if exceeds_threshold(val, spec_val):
                        cell.fill = RED_FILL
                        fnt = copy(cell.font) if cell.font else Font()
                        fnt.bold = True
                        cell.font = fnt
                    elif col_letter in uncertain_cols:
                        cell.fill = YELLOW_FILL
                    else:
                        cell.fill = ORANGE_FILL

        sort_start = insert_row
        sort_end = min(insert_row + num_new + 150 - 1, ws.max_row)

        sortable_rows = [
            r_idx for r_idx in range(sort_start, sort_end + 1)
            if not is_row_in_merged_range(ws, r_idx)
        ]

        if len(sortable_rows) > 1:
            rows_snapshot = []
            for r_idx in sortable_rows:
                dt = ws.cell(r_idx, 1).value
                if isinstance(dt, datetime.datetime):
                    sort_dt = dt
                elif isinstance(dt, datetime.date):
                    sort_dt = datetime.datetime(dt.year, dt.month, dt.day)
                else:
                    sort_dt = datetime.datetime(1900, 1, 1)

                row_vals = []
                for c in range(1, last_col + 1):
                    cell = ws.cell(r_idx, c)
                    val = None if isinstance(cell, openpyxl.cell.cell.MergedCell) else cell.value
                    row_vals.append((
                        val,
                        copy(cell.font) if cell.has_style else None,
                        copy(cell.fill) if cell.has_style else None,
                        copy(cell.alignment) if cell.has_style else None,
                        cell.number_format if cell.has_style else "General",
                    ))
                rows_snapshot.append((sort_dt, row_vals))

            rows_snapshot.sort(key=lambda item: item[0], reverse=True)

            for target_r, (_, row_vals) in zip(sortable_rows, rows_snapshot):
                for c_idx, (val, fnt, fl, aln, nf) in enumerate(row_vals, start=1):
                    dst = ws.cell(target_r, c_idx)
                    if not isinstance(dst, openpyxl.cell.cell.MergedCell):
                        dst.value = val
                    if fnt:
                        dst.font = fnt
                    if fl:
                        dst.fill = fl
                    if aln:
                        dst.alignment = aln
                    dst.number_format = nf
                    dst.border = THIN_BORDER

    max_border_row = min(ws.max_row, insert_row + num_new + 150)
    for r_idx in range(1, max_border_row + 1):
        for c in range(1, last_col + 1):
            ws.cell(r_idx, c).border = THIN_BORDER

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()


@app.route("/process", methods=["POST"])
def process_endpoint():
    try:
        data = request.get_json(force=True)
        excel_bytes = base64.b64decode(data["excelBase64"])
        sheet_name = data.get("targetSheet", "Suivi des analyses")
        output_name = data.get("outputFileName", "resultat.xlsx")
        reports = data.get("reports", [])

        new_entries = collect_reports_from_payload(reports)
        updated_bytes = update_workbook(excel_bytes, sheet_name, new_entries)

        return jsonify({
            "ok": True,
            "outputFileName": output_name,
            "updatedExcelBase64": base64.b64encode(updated_bytes).decode("utf-8"),
        })
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500


@app.route("/", methods=["GET"])
def health():
    return "Worker Python actif", 200


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)
