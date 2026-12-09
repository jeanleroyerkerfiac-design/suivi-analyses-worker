import base64
import datetime
import io
import os
import re
import traceback
import unicodedata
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

PARAM_ALIASES = {
    "date_prelevement": ["jour du prelevement", "date d'echantillonnage", "date echantillonnage"],
    "fichier": ["name of the file", "nom et type du fichier", "fichier"],
    "produit": ["produit"],
    "num_lot": ["n°lot", "n° lot", "numero de lot", "lot"],
    "ref_analyse": ["ref analyse", "reference analyse", "rapport d'analyse"],
    "code_labo": ["cod ech labo", "code echantillon", "numero d'identification"],
    "ms": ["matiere seche ms", "ms (en% du poids brut)", "matiere seche"],
    "mo": ["matiere organique mo", "mo (en % du poids brut)"],
    "ph": ["ph (eau)", "ph a 20", "ph"],
    "conductivite": ["conductivite ms/cm", "conductivite"],
    "ntk": ["azote total ou ntk", "azote total kjeldahl", "ntk"],
    "nh4": ["azote ammoniacal nh4", "nh4"],
    "no3": ["azote nitrique no3", "no3"],
    "n_global": ["azote global"],
    "p2o5": ["phosphore p2o5", "phosphore"],
    "cao": ["calcium cao", "calcium"],
    "mgo": ["magnesiummgo", "magnesium mgo", "magnesium"],
    "k2o": ["potassium k2o", "potassium"],
    "na2o": ["sodium na2o", "sodium"],
    "so3": ["soufre so3", "soufre"],
    "cd": ["cadmium cd", "cadmium"],
    "cr": ["chrome cr", "chrome"],
    "cr6": ["chrome vi"],
    "cu": ["cuivre cu", "cuivre"],
    "hg": ["mercure hg", "mercure"],
    "ni": ["nickel ni", "nickel"],
    "pb": ["plomb pb", "plomb"],
    "se": ["selenium se", "selenium"],
    "zn": ["zinc zn", "zinc"],
    "as": ["arsenic as", "arsenic"],
    "mn": ["manganaise mn", "manganese mn", "manganese"],
    "b": ["bore b", "bore"],
    "tl": ["thallium tl", "thallium"],
    "v": ["vanadium v", "vanadium"],
    "cl": ["chlore cl", "chlore"],
    "hap_16": ["total 16 hap", "16 hap"],
    "fluoranthene": ["fluoranthene"],
    "benzo_b_fluoranthene": ["benzo(b)fluoranthene"],
    "benzo_a_pyrene": ["benzo(a)pyrene"],
    "somme_7_pcb": ["somme 7 pcb", "total 7 pcb"],
    "ismo": ["ismo % de la matiere organique", "ismo"],
    "ecoli": ["coliformes thermotolerants", "e.coli", "escherichia coli"],
    "salmonella": ["salmonella"],
    "enterocoques": ["enteroccoques", "enterocoques"],
    "listeria": ["listeria monocytogenes", "listeria"],
    "clostridium": ["clostridium perfingens", "clostridium perfringens"],
    "helminthes": ["oeufs d'helminthes", "helminthes"],
}


def normalize_text(text):
    if text is None:
        return ""
    s = unicodedata.normalize("NFKD", str(text))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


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
    s = str(raw_val).strip().replace(",", ".")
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

    extracted = {
        "fichier": filename,
        "_uncertain_keys": set(),
    }

    m_rep = re.search(r"RAPPORT D'ANALYSE\s+([A-Z0-9/_-]+)", joined, re.IGNORECASE)
    if m_rep:
        extracted["ref_analyse"] = m_rep.group(1).strip()

    m_dos = re.search(r"Numéro de dossier\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_dos:
        extracted["num_lot"] = m_dos.group(1).strip()

    m_id = re.search(r"Numéro d'identification\s*\|?\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_id:
        extracted["code_labo"] = m_id.group(1).strip()

    m_date = re.search(r"Date d'échantillonnage\s*\|?\s*:\s*([^\n]+)", joined, re.IGNORECASE)
    if m_date:
        dt = parse_date_fr(m_date.group(1))
        if dt:
            extracted["date_prelevement"] = dt

    for idx, line in enumerate(lines):
        low = normalize_text(line)
        for key, aliases in PARAM_ALIASES.items():
            if key in extracted or key in ("date_prelevement", "fichier", "ref_analyse", "num_lot", "code_labo"):
                continue
            if any(alias in low for alias in aliases):
                zone = " ".join(lines[idx : min(idx + 3, len(lines))])
                m_num = re.search(r"([<>]?\s*\d+(?:[.,]\d+)?)", zone)
                if m_num:
                    parsed, is_uncertain = parse_numeric_or_limit(m_num.group(1))
                    if parsed is not None:
                        extracted[key] = parsed
                        if is_uncertain:
                            extracted["_uncertain_keys"].add(key)

    return extracted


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


def detect_param_header_row(ws, max_col):
    best_row = 2
    best_score = -1
    for r in range(1, min(ws.max_row, 25) + 1):
        non_empty = 0
        has_key_col = False
        for c in range(1, max_col + 1):
            val = ws.cell(r, c).value
            if val is not None and str(val).strip() != "":
                non_empty += 1
                norm = normalize_text(val)
                if "prelevement" in norm or "name of the file" in norm or "produit" in norm:
                    has_key_col = True
        score = non_empty + (50 if has_key_col else 0)
        if score > best_score:
            best_score = score
            best_row = r
    return best_row


def build_column_map(ws, header_row, max_col):
    header_by_col = {}
    for c in range(1, max_col + 1):
        norm = normalize_text(ws.cell(header_row, c).value)
        if norm:
            header_by_col[c] = norm

    key_to_col = {}
    for key, aliases in PARAM_ALIASES.items():
        for alias in aliases:
            norm_alias = normalize_text(alias)
            for c, h_norm in header_by_col.items():
                if h_norm == norm_alias or norm_alias in h_norm:
                    key_to_col[key] = c
                    break
            if key in key_to_col:
                break
    return key_to_col


def find_threshold_row(ws, max_col):
    for target in ("socle commun a1-amendement organique", "seuils"):
        for r_idx in range(1, min(ws.max_row, 30) + 1):
            row_txt = " ".join(
                normalize_text(ws.cell(r_idx, c).value)
                for c in range(1, min(max_col, 15) + 1)
                if ws.cell(r_idx, c).value is not None
            )
            if target in row_txt:
                return r_idx
    return None


def detect_first_data_row(ws, header_row, threshold_row, max_col):
    start_search = max(header_row + 1, (threshold_row or 0) + 1)
    for r in range(start_search, ws.max_row + 1):
        val_a = ws.cell(r, 1).value
        val_b = ws.cell(r, 2).value
        val_c = ws.cell(r, 3).value
        if isinstance(val_a, (datetime.datetime, datetime.date)):
            return r
        if any(v is not None and str(v).strip() != "" for v in (val_a, val_b, val_c)):
            norm_a = normalize_text(val_a)
            if not any(kw in norm_a for kw in ("frequence", "socle", "circulaire", "avis du", "nfu", "seuils")):
                return r
    return start_search


def exceeds_threshold(val, spec_str):
    if not isinstance(val, (int, float)) or spec_str is None:
        return False
    s = str(spec_str).strip().replace(",", ".")
    if s in ("", "-", "/"):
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


def is_formula(val):
    return isinstance(val, str) and val.startswith("=")


def safe_ts(dt):
    try:
        return dt.timestamp()
    except (OSError, OverflowError, ValueError):
        return (dt - datetime.datetime(1970, 1, 1)).total_seconds()


def snapshot_fill(cell):
    if not cell.has_style or cell.fill is None or cell.fill.fill_type is None:
        return None
    color_val = None
    if cell.fill.start_color is not None:
        color_val = cell.fill.start_color.rgb or cell.fill.start_color.theme
    return (cell.fill.fill_type, str(color_val) if color_val is not None else None)


def restore_fill(cell, fill_info):
    if not fill_info:
        cell.fill = TRANSPARENT_FILL
        return
    f_type, c_val = fill_info
    if c_val and len(c_val) in (6, 8) and all(ch in "0123456789abcdefABCDEF" for ch in c_val):
        rgb = c_val[-6:]
        cell.fill = PatternFill(start_color=rgb, end_color=rgb, fill_type=f_type)
    else:
        cell.fill = PatternFill(fill_type=f_type)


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
                        if src.font is not None:
                            dst.font = copy(src.font)
                        if src.alignment is not None:
                            dst.alignment = copy(src.alignment)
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
                        snapshot_fill(cell),
                        bool(cell.has_style and cell.font and cell.font.bold),
                        cell.number_format if cell.has_style else "General",
                    ))
                rows_snapshot.append((sort_dt, order_idx, row_vals))

            rows_snapshot.sort(key=lambda item: (-safe_ts(item[0]), item[1]))

            for target_r, (_, _, row_vals) in zip(sortable_rows, rows_snapshot):
                touched_rows.add(target_r)
                for c_idx, (val, fl_info, is_bold, nf) in enumerate(row_vals, start=1):
                    dst = ws.cell(target_r, c_idx)
                    if not isinstance(dst, openpyxl.cell.cell.MergedCell) and not is_formula(val):
                        dst.value = val
                    restore_fill(dst, fl_info)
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
        tb = traceback.format_exc()
        app.logger.error("Erreur /process : %s\n%s", exc, tb)
        return jsonify({
            "ok": False,
            "error": str(exc),
            "trace": tb,
        }), 500


@app.route("/", methods=["GET"])
def health():
    return "Worker Python actif (v-font-copy)", 200


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)
