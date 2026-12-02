import fitz
import re
import os
import sys
import json
import csv
from collections import defaultdict

from config import REPORTES_DIR as FOLDER

NUM_RE = re.compile(r'^-?\d[\d.,]*%?$')

_CURRENT_FMT = 'ar'  # 'ar' = period thousands / comma decimal; 'us' = comma thousands / period decimal


def get_words(page):
    """Words with coordinates normalized to visual (rotated) page space."""
    m = page.rotation_matrix
    out = []
    for x0, y0, x1, y1, text, block_no, line_no, word_no in page.get_text("words"):
        r = fitz.Rect(x0, y0, x1, y1) * m
        r.normalize()
        out.append((r.x0, r.y0, r.x1, r.y1, text, block_no, line_no, word_no))
    return out


def detect_number_format(page):
    """Inspect all numeric tokens on the page; a separator followed by >=4
    digits with no other separator in the token must be a decimal separator
    (real thousands groups are exactly 3 digits). Majority vote decides."""
    words = get_words(page)
    votes = {'ar': 0, 'us': 0}
    for w in words:
        t = w[4]
        if w[0] < 580:
            continue
        m = re.match(r'^-?(\d+)([.,])(\d+)$', t)
        if not m:
            continue
        sep, frac = m.group(2), m.group(3)
        if len(frac) >= 4:
            votes['ar' if sep == ',' else 'us'] += 1
    if votes['us'] > votes['ar']:
        return 'us'
    return 'ar'


def to_number(s):
    if s is None:
        return None
    neg = s.startswith('-')
    if neg:
        s = s[1:]
    is_pct = s.endswith('%')
    if is_pct:
        s = s[:-1]
    if _CURRENT_FMT == 'ar':
        s = s.replace('.', '').replace(',', '.')
    else:
        s = s.replace(',', '')
    try:
        v = float(s)
    except ValueError:
        return None
    return -v if neg else v

def group_rows(page, x_min=0):
    words = get_words(page)
    rows = defaultdict(list)
    for x0, y0, x1, y1, text, block_no, line_no, word_no in words:
        if x0 < x_min:
            continue
        key = round(y0 / 2.0)  # bucket by ~2pt tolerance
        rows[key].append((x0, y0, x1, y1, text))
    # merge adjacent buckets that are actually the same row (tolerance issue)
    sorted_keys = sorted(rows.keys())
    merged = []
    used = set()
    for k in sorted_keys:
        if k in used:
            continue
        group = list(rows[k])
        # check next bucket for closeness
        if (k + 1) in rows:
            ys = [w[1] for w in group]
            ys2 = [w[1] for w in rows[k + 1]]
            if abs(min(ys2) - max(ys)) < 1.5:
                group += rows[k + 1]
                used.add(k + 1)
        group.sort(key=lambda w: w[0])
        merged.append(group)
    return merged


def parse_full_row(page):
    """Return list of rows; each row is list of (x0, text) tuples sorted by x, for x>=0."""
    return group_rows(page, x_min=0)


def extract_numeric_tail(tokens_x580):
    """tokens_x580: list of (x0, text) with x0>=580, sorted by x.
    Returns dict with keys precio, tir, vn, ars, usd, pct (some may be None),
    handling lone '-' as sign merge for the *next* token."""
    values = []  # list of (raw_text_signed)
    pending_neg = False
    for x0, text in tokens_x580:
        if text == '-':
            pending_neg = True
            continue
        if NUM_RE.match(text):
            v = text
            if pending_neg:
                v = '-' + v
                pending_neg = False
            values.append(v)
        else:
            pending_neg = False  # stray non-numeric, reset
    result = {"precio": None, "tir": None, "vn": None, "ars": None, "usd": None, "pct": None}
    if not values:
        return result
    # last must be pct cartera
    if values[-1].endswith('%'):
        result["pct"] = values[-1]
        values = values[:-1]
    if len(values) >= 1:
        result["usd"] = values[-1]
        values = values[:-1]
    if len(values) >= 1:
        result["ars"] = values[-1]
        values = values[:-1]
    if len(values) >= 1:
        result["vn"] = values[-1]
        values = values[:-1]
    # remaining: could be tir (%) then precio, or just precio
    if values and values[-1].endswith('%'):
        result["tir"] = values[-1]
        values = values[:-1]
    if values:
        result["precio"] = values[-1]
        values = values[:-1]
    return result


def parse_header(page):
    words = get_words(page)  # (x0,y0,x1,y1,text,block,line,word_no)

    def same_row(w1, w2, tol=3.0):
        return abs(w1[1] - w2[1]) < tol

    def words_right_of(w, min_x=None, max_dx=250):
        y = w[1]
        x = w[0] if min_x is None else min_x
        cands = [o for o in words if same_row(w, o) and o[0] > x]
        cands.sort(key=lambda o: o[0])
        return [o for o in cands if o[0] - x < max_dx]

    comitente = None
    cliente_nombre = None
    mep = None
    ccl = None
    fecha_valuacion = None

    for w in words:
        text = w[4]
        if text == 'COMITENTE':
            rights = words_right_of(w, max_dx=550)
            if rights:
                comitente = rights[0][4]
            name_parts = []
            for o in rights[1:]:
                if o[0] >= 550 or o[4] in ('CCL', 'MEP', '$'):
                    break
                name_parts.append(o[4])
            cliente_nombre = ' '.join(name_parts)
        elif text == 'MEP':
            rights = words_right_of(w, max_dx=150)
            for o in rights:
                if re.match(r'^[\d.,]+$', o[4]):
                    mep = to_number(o[4])
                    break
        elif text == 'CCL':
            rights = words_right_of(w, max_dx=150)
            for o in rights:
                if re.match(r'^[\d.,]+$', o[4]):
                    ccl = to_number(o[4])
                    break
        elif text == 'Fecha':
            rights = words_right_of(w, max_dx=200)
            joined = [o[4] for o in rights]
            if joined[:2] == ['de', 'Valuacion']:
                for o in rights[2:]:
                    if re.match(r'\d{1,2}/\d{1,2}/\d{4}', o[4]):
                        fecha_valuacion = o[4]
                        break

    return comitente, cliente_nombre, mep, ccl, fecha_valuacion


def parse_pdf(path):
    global _CURRENT_FMT
    doc = fitz.open(path)
    page = doc[0]
    _CURRENT_FMT = detect_number_format(page)
    rows = parse_full_row(page)
    comitente, cliente_nombre, mep, ccl, fecha_valuacion = parse_header(page)

    records = []  # instrument-level rows
    totals = []   # Total X rows (subtotals + grand total)
    current_moneda = None
    current_tipo = None

    for row in rows:
        texts = [t for (x0, y0, x1, y1, t) in row]

        if texts and texts[0] in ('COMITENTE', 'MEP', 'CCL', 'CLIENTE', 'Valores', 'MONEDA'):
            continue
        if 'Fecha' in texts and 'de' in texts and 'Valuacion' in texts:
            continue

        # section / total / instrument row: use x0>=580 tokens for numbers
        row_x580 = [(x0, t) for (x0, y0, x1, y1, t) in row if x0 >= 580]
        left_tokens = [(x0, t) for (x0, y0, x1, y1, t) in row if x0 < 580]

        if not row_x580:
            # could be a pure section header like "PESOS" or "BONOS SOBERANOS" alone,
            # or "USD" moneda header with no numbers on this line (rare)
            if left_tokens:
                first_x = left_tokens[0][0]
                text0 = left_tokens[0][1]
                if first_x < 130 and text0 in ('PESOS', 'USD'):
                    current_moneda = text0
                    # desde el 27/11/2026 SBS agrega la seccion "USD LINK" (letras en pesos atadas al dolar)
                    if text0 == 'USD' and len(left_tokens) > 1 and left_tokens[1][1] == 'LINK':
                        current_moneda = 'USD LINK'
            continue

        vals = extract_numeric_tail(row_x580)

        # determine moneda/tipo/label from left tokens
        first_x = left_tokens[0][0] if left_tokens else None
        first_text = left_tokens[0][1] if left_tokens else ''

        if first_text == 'Total' and len(left_tokens) >= 2 and left_tokens[1][1] == 'general':
            totals.append({
                "scope": "GENERAL", "moneda": None, "tipo_activo": None,
                "vn": to_number(vals["vn"]), "ars": to_number(vals["ars"]),
                "usd": to_number(vals["usd"]), "pct": to_number(vals["pct"]),
            })
            continue
        if first_text == 'Total' and first_x < 100:
            # "Total PESOS" / "Total USD"
            moneda_label = ' '.join(t for _, t in left_tokens[1:])
            current_moneda = moneda_label.strip()
            totals.append({
                "scope": "MONEDA", "moneda": current_moneda, "tipo_activo": None,
                "vn": to_number(vals["vn"]), "ars": to_number(vals["ars"]),
                "usd": to_number(vals["usd"]), "pct": to_number(vals["pct"]),
            })
            continue
        if first_text == 'Total':
            # "Total LIQUIDEZ" / "Total BONOS SOBERANOS" etc (tipo de activo subtotal)
            tipo_label = ' '.join(t for _, t in left_tokens[1:])
            totals.append({
                "scope": "TIPO_ACTIVO", "moneda": current_moneda, "tipo_activo": tipo_label.strip(),
                "vn": to_number(vals["vn"]), "ars": to_number(vals["ars"]),
                "usd": to_number(vals["usd"]), "pct": to_number(vals["pct"]),
            })
            continue

        # moneda header inline with first tipo (e.g. "PESOS LIQUIDEZ Peso ...")
        if first_x is not None and first_x < 100 and first_text in ('PESOS', 'USD'):
            current_moneda = first_text
            rest_left = left_tokens[1:]
            if first_text == 'USD' and rest_left and rest_left[0][1] == 'LINK':
                current_moneda = 'USD LINK'
                rest_left = rest_left[1:]
        else:
            rest_left = left_tokens

        if not rest_left:
            continue

        # Next token might be TIPO_ACTIVO (appears once per section, left-most ~130-280)
        # Heuristic: if this rest_left[0] x is in [100,290] and vn/ars/usd present -> could be
        # either "TIPO_ACTIVO + instrumento" (first row of section) or just "instrumento" (subsequent rows)
        tipo_x = rest_left[0][0]
        if tipo_x < 290:
            current_tipo = rest_left[0][1] if tipo_x < 175 else current_tipo
            # actually tipo activo text starts ~137-176; instrumento text starts ~280-310
            # find split: first token(s) with x<280 belong to TIPO_ACTIVO, rest to INSTRUMENTO
            tipo_tokens = [t for x0, t in rest_left if x0 < 280]
            instr_tokens = [t for x0, t in rest_left if x0 >= 280]
            if tipo_tokens:
                current_tipo = ' '.join(tipo_tokens)
            instrumento = ' '.join(instr_tokens)
        else:
            instrumento = ' '.join(t for _, t in rest_left)

        records.append({
            "moneda": current_moneda,
            "tipo_activo": current_tipo,
            "instrumento": instrumento.strip(),
            "precio": to_number(vals["precio"]),
            "tir": to_number(vals["tir"]),
            "vn": to_number(vals["vn"]),
            "ars": to_number(vals["ars"]),
            "usd": to_number(vals["usd"]),
            "pct": to_number(vals["pct"]),
        })

    return {
        "file": os.path.basename(path),
        "number_format": _CURRENT_FMT,
        "comitente": comitente,
        "cliente_nombre": cliente_nombre,
        "mep": mep,
        "ccl": ccl,
        "fecha_valuacion": fecha_valuacion,
        "records": records,
        "totals": totals,
    }


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else None
    if target:
        result = parse_pdf(os.path.join(FOLDER, target))
        print(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        print("usage: parse_carteras.py <filename>")
