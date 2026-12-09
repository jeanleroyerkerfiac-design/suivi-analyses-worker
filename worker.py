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
    "date_prelevement": ["jour du prelevement", "date de prelevement", "date d'echantillonnage"],
    "fichier": ["name of the file", "nom et type du fichier", "fichier"],
    "produit": ["produit"],
    "num_lot": ["n°lot", "n° lot", "numero de lot", "reference"],
    "ref_analyse": ["ref analyse", "reference analyse", "rapport d'analyses", "rapport d'analyse", "n lims"],
    "code_labo": ["cod ech labo", "code echantillon", "n echantillon", "numero d'identification"],
    "ms": ["matiere seche ms", "ms (en% du poids brut)"],
    "mo": ["matiere organique mo", "mo (en % du poids brut)"],
    "ph": ["ph (eau)", "ph extrait a l'eau"],
    "conductivite": ["conductivite ms/cm", "conductivite"],
    "ntk": ["azote total ou ntk", "azote total dumas", "azote total kjeldahl"],
    "nh4": ["azote ammoniacal nh4", "azote ammoniacal"],
    "no3": ["azote nitrique no3", "azote nitrique"],
    "n_global": ["azote global"],
    "p2o5": ["phosphore p2o5", "phosphore (p2o5) total"],
    "cao": ["calcium cao", "calcium (cao) total"],
    "mgo": ["magnesiummgo", "magnesium (mgo) total", "magnesium mgo"],
    "k2o": ["potassium k2o", "potassium (k2o) total"],
    "na2o": ["sodium na2o", "sodium (na2o) total"],
    "so3": ["soufre so3", "soufre (so3) total"],
    "cd": ["cadmium cd"],
    "cr": ["chrome cr"],
    "cr6": ["chrome vi"],
    "cu": ["cuivre cu"],
    "hg": ["mercure hg"],
    "ni": ["nickel ni"],
    "pb": ["plomb pb"],
    "se": ["selenium se"],
    "zn": ["zinc zn"],
    "as": ["arsenic as"],
    "mn": ["manganaise mn", "manganese mn"],
    "b": ["bore b"],
    "tl": ["thallium tl"],
    "v": ["vanadium v"],
    "cl": ["chlore cl"],
    "films_pse": ["films +pse >5mm", "films et pse > 5 mm"],
    "autres_plastiques": ["autres plastiques >5mm", "autres plastiques > 5mm"],
    "verres_metaux": ["verres + metaux >2mm", "verres et metaux > 2 mm"],
    "plastique_total": ["plastique >2mm", "total synthetiques>2mm"],
    "verres_seuls": ["verres >2mm"],
    "metaux_seuls": ["metaux >2mm"],
    "inertes_total": ["verres + metaux + plastiques > 2 mm"],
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


def _to_number(num_str):
    cleaned = num_str.replace(" ", "").replace(",", ".")
    if "." in cleaned:
        return float(cleaned)
    return int(cleaned)


def _extract_aurea_row_values(line):
    """
    Extrait (val_sec, unit_sec, val_brut, unit_brut) depuis une ligne Auréa.
    Exemple : 'NF EN 13654-2 17,1 g N/kg# 17 9,6 g N/kgAzote total Dumas'
    """
    # Retire les préfixes de norme / méthode au début de ligne
    s = re.sub(
        r"^(?:NF\s*EN\s*(?:ISO\s*)?\d+(?:[-/]\d+)*(?:\s+et\s+(?:NF\s*EN\s*(?:ISO\s*)?)?\d+(?:[-/]\d+)*)?(?:\s+[a-z]+\s+\d{4}(?:\s*\([^)]*\))?)?|FD\s*U?\s*\d+(?:[-/]\d+)*|MI\s*[\d/]+-METH-MOP-\d+(?:\s+et\s+[\d/]+-METH-MOP-\d+)?|M[eé]thode\s+interne\s+[\d/]+-METH-MOP-\d+|Calcul)\s*",
        "",
        line,
        flags=re.IGNORECASE,
    ).strip()

    # Pattern typique : <val_sec> <unit_sec>? [#]? <site_code>? <val_brut> <unit_brut> <label>
    m = re.match(
        r"^(<\s*\d+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)\s*(%|g(?:\s+[A-Za-z0-9]+)?/kg|mg(?:\s+[A-Za-z]+)?/kg|µg/kg|mS/m|unit[eé]\s*pH|/g\s*MB|/1,5g\s*MB)?\s*(?:#\s*)?(?:\b(?:17|33C|45)\b\s+)?(<\s*\d+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)?\s*(%|g(?:\s+[A-Za-z0-9]+)?/kg|mg(?:\s+[A-Za-z]+)?/kg|mg/t\s*MB|µg/kg|mS/m|unit[eé]\s*pH|/g\s*MB|/1,5g\s*MB)?\s*(.+)$",
        s,
        flags=re.IGNORECASE,
    )
    if not m:
        return None
    return {
        "val_sec": m.group(1),
        "unit_sec": (m.group(2) or "").strip(),
        "val_brut": m.group(3),
        "unit_brut": (m.group(4) or "").strip(),
        "label": (m.group(5) or "").strip(),
    }


def _format_val(raw_num_str, scale=1.0):
    if raw_num_str is None:
        return None
    s = raw_num_str.strip().replace(" ", "").replace(",", ".")
    is_lt = s.startswith("<")
    num_part = s[1:].strip() if is_lt else s
    try:
        val = float(num_part) * scale
        if abs(val - round(val)) < 1e-9 and scale == 1.0 and "." not in num_part:
            val_fmt = str(int(round(val)))
        else:
            val_fmt = f"{val:.6g}"
        return f"<{val_fmt}" if is_lt else float(val_fmt)
    except ValueError:
        return raw_num_str


def extract_pdf_data(pdf_bytes, filename):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    lines = []
    for page in reader.pages:
        for ln in (page.extract_text() or "").splitlines():
            s = re.sub(r"\s+", " ", ln).strip()
            if s:
                lines.append(s)
    joined = "\n".join(lines)

    extracted = {
        "fichier": filename,
        "_uncertain_keys": set(),
    }

    # Date de prélèvement : souvent placée juste après le n° de commande sur les rapports Auréa
    m_date = re.search(r"Date de pr[ée]l[èe]vement\s*:\s*(\d{2}/\d{2}/\d{4})", joined, re.IGNORECASE)
    if not m_date:
        m_date = re.search(r"\b(\d{2}/\d{2}/\d{4})\s*\(i\)", joined)
    if not m_date:
        m_date = re.search(r"Date d'[ée]chantillonnage\s*\|?\s*:\s*(\d{2}/\d{2}/\d{4})", joined, re.IGNORECASE)
    if m_date:
        dt = parse_date_fr(m_date.group(1))
        if dt:
            extracted["date_prelevement"] = dt

    m_lims = re.search(r"\b(PORL\d+[A-Z0-9_-]*)\b", joined, re.IGNORECASE)
    if m_lims:
        extracted["ref_analyse"] = m_lims.group(1).strip()

    m_ech = re.search(r"\bN\s*ECHANTILLON\s+(\d+)\b", joined, re.IGNORECASE)
    if m_ech:
        extracted["code_labo"] = m_ech.group(1).strip()

    m_ref = re.search(r"\b(24136_[A-Za-z0-9_-]+)\b", joined)
    if m_ref:
        extracted["num_lot"] = m_ref.group(1).strip()

    if re.search(r"Amendement organique", joined, re.IGNORECASE):
        extracted["produit"] = "Amendement organique"

    for line in lines:
        parsed_row = _extract_aurea_row_values(line)
        if not parsed_row:
            continue
        lbl_norm = normalize_text(parsed_row["label"])
        if not lbl_norm:
            continue

        val_sec = parsed_row["val_sec"]
        unit_sec = normalize_text(parsed_row["unit_sec"])
        val_brut = parsed_row["val_brut"] or val_sec
        unit_brut = normalize_text(parsed_row["unit_brut"]) if parsed_row["val_brut"] else unit_sec

        # Matière sèche (% du brut)
        if "matiere seche" in lbl_norm and "ms" not in extracted:
            extracted["ms"] = _format_val(val_brut or val_sec)
        # Matière organique sur brut (% du poids brut)
        elif "matiere organique sur brut" in lbl_norm and "mo" not in extracted:
            extracted["mo"] = _format_val(val_brut or val_sec)
        # pH
        elif "ph extrait a l'eau" in lbl_norm and "ph" not in extracted:
            extracted["ph"] = _format_val(val_brut or val_sec)
        # Conductivité
        elif lbl_norm.startswith("conductivite") and "conductivite" not in extracted:
            extracted["conductivite"] = _format_val(val_brut or val_sec)
        # Azote total (g N/kg -> % du poids brut = /10)
        elif "azote total" in lbl_norm and "ntk" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["ntk"] = _format_val(val_brut, scale=scale)
        # Azote ammoniacal (g N/kg -> % du poids brut = /10)
        elif "azote ammoniacal" in lbl_norm and "nh4" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["nh4"] = _format_val(val_brut, scale=scale)
        # Azote nitrique (g N/kg -> % du poids brut = /10)
        elif "azote nitrique" in lbl_norm and "no3" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["no3"] = _format_val(val_brut, scale=scale)
        # Phosphore P2O5 (g P2O5/kg -> % du poids brut = /10)
        elif "phosphore" in lbl_norm and "p2o5" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["p2o5"] = _format_val(val_brut, scale=scale)
        # Calcium CaO (g CaO/kg -> % du poids brut = /10)
        elif "calcium" in lbl_norm and "cao" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["cao"] = _format_val(val_brut, scale=scale)
        # Magnésium MgO (g MgO/kg -> % du poids brut = /10)
        elif "magnesium" in lbl_norm and "mgo" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["mgo"] = _format_val(val_brut, scale=scale)
        # Potassium K2O (g K2O/kg -> % du poids brut = /10)
        elif "potassium" in lbl_norm and "k2o" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["k2o"] = _format_val(val_brut, scale=scale)
        # Sodium Na2O (g Na2O/kg -> % du poids brut = /10)
        elif "sodium" in lbl_norm and "na2o" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["na2o"] = _format_val(val_brut, scale=scale)
        # Soufre SO3 (g SO3/kg -> % du poids brut = /10)
        elif "soufre" in lbl_norm and "so3" not in extracted:
            scale = 0.1 if "g " in unit_brut else 1.0
            extracted["so3"] = _format_val(val_brut, scale=scale)
        # ETM sur MS (mg/kg)
        elif "cuivre" in lbl_norm and "cu" not in extracted:
            extracted["cu"] = _format_val(val_sec)
        elif "zinc" in lbl_norm and "zn" not in extracted:
            extracted["zn"] = _format_val(val_sec)
        elif "arsenic" in lbl_norm and "as" not in extracted:
            extracted["as"] = _format_val(val_sec)
        elif "cadmium" in lbl_norm and "cd" not in extracted:
            extracted["cd"] = _format_val(val_sec)
        elif "chrome" in lbl_norm and "cr" not in extracted:
            extracted["cr"] = _format_val(val_sec)
        elif "mercure" in lbl_norm and "hg" not in extracted:
            extracted["hg"] = _format_val(val_sec)
        elif "nickel" in lbl_norm and "ni" not in extracted:
            extracted["ni"] = _format_val(val_sec)
        elif "plomb" in lbl_norm and "pb" not in extracted:
            extracted["pb"] = _format_val(val_sec)
        elif "selenium" in lbl_norm and "se" not in extracted:
            extracted["se"] = _format_val(val_sec)
        # Inertes et impuretés (page 3)
        elif "films et pse" in lbl_norm and "films_pse" not in extracted:
            extracted["films_pse"] = _format_val(val_sec)
        elif "autres plastiques" in lbl_norm and "autres_plastiques" not in extracted:
            extracted["autres_plastiques"] = _format_val(val_sec)
        elif "verres et metaux" in lbl_norm and "verres_metaux" not in extracted:
            extracted["verres_metaux"] = _format_val(val_sec)
        # HAP & PCB
        elif "somme 7 pcb" in lbl_norm and "somme_7_pcb" not in extracted:
            extracted["somme_7_pcb"] = _format_val(val_sec)
        elif "fluoranthene" in lbl_norm and "fluoranthene" not in extracted:
            extracted["fluoranthene"] = _format_val(val_sec)
        elif "benzo(b)fluoranthene" in lbl_norm and "benzo_b_fluoranthene" not in extracted:
            extracted["benzo_b_fluoranthene"] = _format_val(val_sec)
        elif "benzo(a)pyrene" in lbl_norm and "benzo_a_pyrene" not in extracted:
            extracted["benzo_a_pyrene"] = _format_val(val_sec)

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
    return "Worker Python actif (v-aurea-v2)", 200


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)
