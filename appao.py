"""
Analyse des offres – moteur à règles (sans IA, sans clé API).
Lancement :  streamlit run app.py
Tout le code est dans ce fichier.
"""
import html
import io
import math
import os
import re
import unicodedata
import zipfile
from collections import Counter

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

# ============================================================ Couleurs YAS
YAS_BLUE = "#0B2A5B"
YAS_YELLOW = "#FFC800"
YAS_LIGHT = "#FFF6CC"

NOTE = {"Conforme": 10, "Partiellement conforme": 5, "Non conforme": 0}
CONF_OPTIONS = list(NOTE.keys())
EXCLUDE_RE = re.compile(r"\bcv\b|dipl|attestation|rccm|\bnif\b|cnss|\bccp\b|ecobank|bancaire|fiscal|"
                        r"organigramme|carte.?grise|note.?de.?service|hsse|\bcif\b|registre|\brib\b")

# ============================================================ Normalisation
REPL = {"’": "'", "‘": "'", "–": "-", "—": "-", "℃": "°C", "Φ": "phi", "×": "x",
        "≥": ">=", "≤": "<=", "\u202f": " ", "\xa0": " ", "“": '"', "”": '"',
        "ﬁ": "fi", "ﬂ": "fl", "²": "2", "³": "3"}


def clean(s):
    s = unicodedata.normalize("NFKC", str(s))
    for a, b in REPL.items():
        s = s.replace(a, b)
    return re.sub(r"[ \t]+", " ", s)


def fold(s):
    s = clean(s).lower()
    s = re.sub(r"°\s*c\b", "°c", s)
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


STOP = set("de la le les des du et en un une au aux pour par sur dans avec ou que qui est sont "
           "the and for with sera seront doit doivent cette ces son sa ses".split())

# ============================================================ Concepts (synonymes FR/EN)
CONCEPTS = {
    "depth": r"profondeur|depth|internal dimension|dimensions? internes?",
    "load": r"charge|load|\bkg\b|load-bearing|capacite de charge",
    "galva": r"galvan|sgcc|zinc|acier",
    "coast": r"cotier|marin|salin|salt|embrun|coastal|corrosion|phosphat|rust",
    "uv": r"\buv\b|anti-?uv|ultraviol",
    "paint": r"peinture|poudre|powder|coating|revetement|spray",
    "ral": r"ral ?7035|gris|grey|gray",
    "ip": r"\bip ?\d{2}",
    "ik": r"\bik ?\d{2}",
    "rain": r"pluie|rain|immersion|water|\beau\b",
    "dust": r"poussi|dust",
    "insul": r"isol|insulat|\bpef\b|polyur|\beps\b|sandwich|double[ -]?(paroi|layer|wall)",
    "ac": r"climatis|air.?cond|\bac\b|compression|refrigerat|\bclim|climatiseur",
    "hex": r"echangeur|heat.?exchang|\bhex\b",
    "freecool": r"free.?cool",
    "capacity": r"capacit|capacity|refroidissement|cooling",
    "power_in": r"alimentation|power (input|supply)|input|entree|\b220|\b230|\b50 ?hz|\b60 ?hz",
    "dc48": r"48 ?v|\bdc\b|48vdc",
    "regul": r"regul|control|thermostat|intelligent",
    "dehum": r"deshum|dehum|condens",
    "restart": r"redemar|restart|automatic start|power-on|auto.?start|startup",
    "overload": r"surcharge|overload|overcurrent|surintens|self-protect|protection",
    "temp": r"temperature|temp\b|°c|celsius",
    "humid": r"humid",
    "alarm": r"alarm|alerte|alarme|fault|defaut|panne",
    "door": r"porte|door|ouverture|gate",
    "intrusion": r"intrus|access|acces|theft|vol\b",
    "pdu": r"\bpdu\b|distribution ac|ac distribution|ac output|sortie ac|socket|prise|mcb",
    "dcdist": r"distribution dc|dc distribution|llvd|blvd|dc output|distributeur",
    "breaker": r"disjonct|breaker|\bmcb\b|rcbo|\bcb\b",
    "spd": r"parafoudre|\bspd\b|surge|lightning|foudre",
    "earth": r"terre|ground|earth|\bpe\b",
    "busbar": r"barre|busbar|cuivre|copper",
    "compart_eq": r"compartiment|compartment|equipment|equipement|user space",
    "compart_en": r"energie|energy|batter|batterie|power cabin",
    "separation": r"separat|physique|physical",
    "rails": r"rail|mounting|montage",
    "sensor": r"capteur|sensor",
    "smoke": r"fumee|smoke",
    "snmp": r"snmp",
    "serial": r"rs485|rs232|modbus",
    "nms": r"nms|supervis|monitor|surveill|netEco|imaster",
    "lock": r"serrure|lock|three.?point|3 points|trois points",
    "antivand": r"antivandal|anti.?theft|antivol|vandal|theft",
    "cable_in": r"cable entry|entree|entrees|cabling|bottom|par le bas|at the bottom|haut",
    "gland": r"presse.?etoupe|gland|etanche|sealed|watertight",
    "fibre": r"fibre|fiber|optical|optique",
    "lithium": r"lithium|lifepo|lfp",
    "autonomy": r"autonom|autonomy|backup|heure|hour",
    "iec60529": r"60529",
    "iec61969": r"61969",
    "tia": r"\btia\b|eia",
    "rohs": r"rohs",
    "warranty": r"garantie|warranty|guarantee",
    "spare": r"piece|spare|rechange|pdr|availab|disponib",
    "redund": r"n\+1|redond|redundan",
    "solar": r"solaire|solar|photovolt|\bpv\b",
    "pouces": r"\b19\b|pouces?|inch|\brack\b",
    "rack_u": r"\d+ ?u\b",
    "dehum_ok": r"condens",
}
CONCEPT_RE = {k: re.compile(v) for k, v in CONCEPTS.items()}
NEG_EXC = re.compile(r"non[- ]?condens\w*|no condens\w*|sans condens\w*|non-condensation|no condensation")
NEG_RE = re.compile(r"\b(non|no|not|aucun|aucune|absence|without|pas de|ne peut pas|cannot)\b")
DECL_RE = re.compile(r"\boui\b|\byes\b|\bconforme\b|\bcompliant\b|\bok\b|\binclus\b|\binclude\b|\bincluded\b")
PEND_RE = re.compile(r"a definir|a confirmer|a communiquer|exemple|example|to be (confirmed|defined|communicated)|"
                     r"a determiner|sous reserve|selon le fabricant")
DIR_MIN = re.compile(r"capacit|ampera|puissance|charge|autonom|garantie|disponib|profondeur|refroid|"
                     r"debit|courant|resistance|duree|humid|jusqu")
DIR_MAX = re.compile(r"delai|temps|consommation|contre-pression|bruit")

# ============================================================ Unités et nombres
UNIT_ALIASES = {"°c": "c", "c": "c", "%": "%", "kva": "kva", "kwe": "kw", "kw": "kw", "kwh": "kwh",
                "w": "w", "kpa": "kpa", "mm": "mm", "m3": "m3", "m2": "m2", "m": "m", "kg": "kg", "t": "t",
                "vac": "v", "vdc": "v", "v": "v", "a": "a", "ah": "ah", "hz": "hz", "u": "u",
                "mois": "mois", "month": "mois", "months": "mois", "an": "ans", "ans": "ans", "year": "ans",
                "years": "ans", "jour": "jours", "jours": "jours", "day": "jours", "days": "jours",
                "semaine": "sem", "semaines": "sem", "week": "sem", "weeks": "sem", "h": "h",
                "heure": "h", "heures": "h", "hour": "h", "hours": "h", "min": "min", "minute": "min",
                "minutes": "min", "s": "s", "sec": "s", "seconde": "s", "secondes": "s", "second": "s",
                "seconds": "s", "db": "db", "bar": "bar", "l": "l", "ltr": "l", "tr/min": "rpm"}
UNIT_PAT = "|".join(re.escape(k) for k in sorted(UNIT_ALIASES, key=len, reverse=True))
NUM_BODY = r"[+-]?\d+(?:[.,]\d+)?"
NUM_RE = re.compile(r"(?<![\w.])(" + NUM_BODY + r")\s*(" + UNIT_PAT + r")?(?!\w)")
IP_RE = re.compile(r"\bip ?-?(\d{2})\b")
IK_RE = re.compile(r"\bik ?(\d{2})\b")
RAL_RE = re.compile(r"\bral ?(\d{4})\b")
INCH_RE = re.compile(r"(\d{1,2})\s*(?:\"|''|-inch|inch|pouces?|-in\b)")


def _f(x):
    return float(x.replace(",", "."))


def numbers(t):
    """Valeurs chiffrées (valeur, unité normalisée) présentes dans un texte replié."""
    t = re.sub(r"(?<=\d) (?=\d{3}(?!\d))", "", t)
    out = []
    for m in NUM_RE.finditer(t):
        out.append((_f(m.group(1)), UNIT_ALIASES.get(m.group(2)) if m.group(2) else None))
    out += [(float(m.group(1)), "ip") for m in IP_RE.finditer(t)]
    out += [(float(m.group(1)), "ik") for m in IK_RE.finditer(t)]
    out += [(float(m.group(1)), "ral") for m in RAL_RE.finditer(t)]
    out += [(float(m.group(1)), "in") for m in INCH_RE.finditer(t)]
    return out


def concepts_of(t):
    return {k for k, rx in CONCEPT_RE.items() if rx.search(t)}


# ============================================================ Contraintes de l'exigence
RANGE_RE = re.compile(r"(" + NUM_BODY + r")\s*(" + UNIT_PAT + r")?\s*(?:a|to|-)\s*(" + NUM_BODY
                      + r")\s*(" + UNIT_PAT + r")?(?!\w)")
MIN_RE = re.compile(r"(?:>=|minimum|minimal|au moins|at least|jusqu\w*)\D{0,12}?(" + NUM_BODY + r")\s*("
                    + UNIT_PAT + r")?(?!\w)|(" + NUM_BODY + r")\s*(" + UNIT_PAT + r")?\s*(?:minimum|minimal)")
MAX_RE = re.compile(r"(?:<=|maximum|maximal|au plus|at most)\D{0,12}?(" + NUM_BODY + r")\s*(" + UNIT_PAT
                    + r")?(?!\w)|(" + NUM_BODY + r")\s*(" + UNIT_PAT + r")?\s*(?:maximum|maximal)")


def parse_constraints(label, spec):
    """Transforme l'exigence en contraintes : eq / min / max / range."""
    f = fold(spec)
    cons, used_vals = [], set()
    for m in RANGE_RE.finditer(f):
        u1, u2 = m.group(2), m.group(4)
        u = UNIT_ALIASES.get(u2 or u1)
        lo, hi = _f(m.group(1)), _f(m.group(3))
        if lo > hi:
            lo, hi = hi, lo
        cons.append({"kind": "range", "lo": lo, "hi": hi, "u": u})
        used_vals |= {(lo, u), (hi, u)}
    for m in MIN_RE.finditer(f):
        g = m.groups()
        val, unit = (g[0], g[1]) if g[0] else (g[2], g[3])
        u = UNIT_ALIASES.get(unit) if unit else None
        cons.append({"kind": "min", "v": _f(val), "u": u})
        used_vals.add((_f(val), u))
    for m in MAX_RE.finditer(f):
        g = m.groups()
        val, unit = (g[0], g[1]) if g[0] else (g[2], g[3])
        u = UNIT_ALIASES.get(unit) if unit else None
        cons.append({"kind": "max", "v": _f(val), "u": u})
        used_vals.add((_f(val), u))
    has_cmp = bool(cons)
    for v, u in numbers(f):
        if u is None or (v, u) in used_vals:
            continue
        if u in ("in", "ip", "ik", "ral"):
            kind = "eq"
        elif has_cmp:
            continue
        else:
            kind = "min" if DIR_MIN.search(fold(label)) else "max" if DIR_MAX.search(fold(label)) else "eq"
        cons.append({"kind": kind, "v": v, "u": u})
    # « IP65 minimum » : l'indice IP est un minimum
    if re.search(r"\bip ?\d{2}", f) and re.search(r"minimum|minimal|au moins", f):
        for c in cons:
            if c["u"] == "ip" and c["kind"] == "eq":
                c["kind"] = "min"
    return cons


def _tol(v, u):
    return 0.0 if u in ("in", "u", "ip", "ik", "ral") else max(abs(v) * 0.005, 0.01)


def check(c, pnums):
    """'sat', 'viol' ou None pour une contrainte, face aux valeurs d'un passage."""
    u = c["u"]
    same = [v for v, pu in pnums if pu == u]
    compat = same + ([v for v, pu in pnums if pu is None] if u is not None else [])
    if c["kind"] == "range":
        if not same:
            return None
        if min(same) <= c["lo"] and max(same) >= c["hi"]:
            return "sat"
        if max(same) < c["hi"] or min(same) > c["lo"]:
            return "viol"
        return None
    if c["kind"] == "eq":
        if any(abs(v - c["v"]) <= _tol(c["v"], u) for v in compat):
            return "sat"
        return "viol" if same else None
    if c["kind"] == "min":
        if any(v >= c["v"] for v in compat):
            return "sat"
        return "viol" if same else None
    if c["kind"] == "max":
        if any(v <= c["v"] for v in compat):
            return "sat"
        return "viol" if same else None
    return None


# ============================================================ Lecture des fichiers
def expand(name, data):
    """Décompresse les ZIP (imbriqués) et renvoie (nom, octets) des fichiers finaux."""
    if name.lower().endswith(".zip"):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                for info in z.infolist():
                    if not info.is_dir() and not info.filename.startswith("__MACOSX"):
                        yield from expand(f"{name}/{info.filename}", z.read(info.filename))
        except zipfile.BadZipFile:
            return
    else:
        yield name, data


def decode(data):
    for enc in ("utf-8", "cp1252", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="ignore")


def ocr_image(img):
    """OCR Tesseract (français puis anglais) ; texte vide si Tesseract n'est pas installé."""
    try:
        import pytesseract
        try:
            return pytesseract.image_to_string(img, lang="fra+eng").strip()
        except Exception:
            return pytesseract.image_to_string(img).strip()
    except Exception:
        return ""


def ocr_status():
    try:
        import pytesseract
        pytesseract.get_tesseract_version()
        return "OCR des scans : disponible"
    except Exception:
        return "OCR des scans : indisponible (installez Tesseract)"


def _ocr_pdf_page(data, index):
    try:
        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(data)
        try:
            img = pdf[index].render(scale=2.5).to_pil().convert("L")
        finally:
            pdf.close()
        return ocr_image(img)
    except Exception:
        return ""


def read_pdf(data, ocr):
    """Texte + lignes de tableaux par page ; OCR si la page n'a presque pas de texte."""
    import pdfplumber
    pages = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for i, p in enumerate(pdf.pages):
            text = (p.extract_text() or "").strip()
            rows = []
            try:
                for tb in p.extract_tables():
                    for row in tb:
                        cells = [re.sub(r"\s+", " ", str(c)).strip() for c in row if c not in (None, "")]
                        if cells:
                            rows.append(" | ".join(cells))
            except Exception:
                pass
            if len(text) < 30 and not rows and ocr:
                text = _ocr_pdf_page(data, i) or text
            pages.append((i + 1, "\n".join([text] + rows)))
    return pages


def read_docx(data):
    import docx
    d = docx.Document(io.BytesIO(data))
    parts = [p.text for p in d.paragraphs if p.text.strip()]
    for t in d.tables:
        for row in t.rows:
            parts.append(" | ".join(c.text.strip() for c in row.cells))
    return "\n".join(parts)


def read_xlsx(data):
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    pages = []
    for ws in wb.worksheets:
        lines = []
        for row in ws.iter_rows(values_only=True):
            vals = [str(v).strip() for v in row if v not in (None, "")]
            if vals:
                lines.append(" | ".join(vals))
        pages.append((ws.title, "\n".join(lines)))
    return pages


def read_pptx(data):
    pages = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        slides = [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
        slides.sort(key=lambda n: int(re.findall(r"\d+", n)[-1]))
        for n in slides:
            xml = z.read(n).decode("utf-8", "ignore")
            paras = re.findall(r"<a:p>(.*?)</a:p>", xml, re.S)
            texts = ["".join(html.unescape(t) for t in re.findall(r"<a:t>([^<]*)</a:t>", p)) for p in paras]
            pages.append((len(pages) + 1, "\n".join(t for t in texts if t.strip())))
    return pages


def read_file(name, data, ocr, errors):
    ext = os.path.splitext(name.lower())[1]
    try:
        if ext == ".pdf":
            return read_pdf(data, ocr)
        if ext == ".docx":
            return [(1, read_docx(data))]
        if ext in (".xlsx", ".xlsm"):
            return read_xlsx(data)
        if ext == ".pptx":
            return read_pptx(data)
        if ext in (".html", ".htm"):
            return [(1, html.unescape(re.sub(r"<[^>]+>", " ", decode(data))))]
        if ext in (".txt", ".md", ".csv", ".json", ".xml"):
            return [(1, decode(data))]
        if ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"):
            if not ocr:
                return []
            from PIL import Image
            return [(1, ocr_image(Image.open(io.BytesIO(data))))]
        errors.append(f"{name} : format non pris en charge (enregistrez-le en PDF, Word ou Excel)")
    except Exception as e:
        errors.append(f"{name} : lecture impossible ({e})")
    return []


def doc_kind(name, text):
    """Type de document : offre, fiche technique (valeurs), tableau de conformité (déclaratif), tableur."""
    n = fold(name)
    t = fold(text[:4000])
    if name.lower().endswith((".xlsx", ".xls", ".xlsm")):
        return "tableau", 0.5
    if re.search(r"tableau de conformit|conformite technique|conformity|tableau des conformit", n + " " + t[:800]):
        return "declaration", 0.8
    if re.search(r"offre|proposition|soumission", n):
        return "offre", 0.85
    if re.search(r"datasheet|fiche technique|spec of|specification|manual|manuel|parameter|parametre", n):
        return "fiche", 1.0
    if re.search(r"datasheet|fiche technique|technical parameters|parametres techniques", t):
        return "fiche", 1.0
    return "offre", 0.85


SPLIT_RE = re.compile(r"(?<=[.;!?])\s+|\n+")


def make_units(doc, pages):
    """Découpe en unités (lignes de tableau, phrases) enrichies : nombres, concepts, négation, déclaration."""
    kind, weight = doc_kind(doc, " ".join(t for _, t in pages))
    units = []
    for label, text in pages:
        for part in SPLIT_RE.split(clean(text or "")):
            part = re.sub(r"\s+", " ", part).strip()
            if len(part) < 3:
                continue
            f = fold(part)
            u = {"doc": doc, "page": label, "text": part[:400], "f": f, "kind": kind, "weight": weight,
                 "nums": numbers(f), "concepts": concepts_of(f),
                 "toks": set(t for t in re.findall(r"[a-z0-9]+", f) if len(t) >= 3 and t not in STOP)}
            f2 = NEG_EXC.sub(" ", f)
            u["neg"] = bool(NEG_RE.search(f2))
            u["decl"] = bool(DECL_RE.search(f))
            u["pend"] = bool(PEND_RE.search(f))
            units.append(u)
    return units


# ============================================================ Grille Excel
def find_company_blocks(ws, max_row=6):
    blocks = []
    for r in range(1, max_row):
        for c in range(1, ws.max_column + 1):
            name = ws.cell(r, c).value
            if not isinstance(name, str) or not name.strip():
                continue
            for rr in range(r + 1, min(r + 3, ws.max_row) + 1):
                hv = ws.cell(rr, c).value
                if isinstance(hv, str) and "justif" in hv.lower():
                    cols = {"j": c, "c": c + 1, "n": c + 2, "row": rr}
                    for k in range(c, c + 4):
                        h = ws.cell(rr, k).value
                        if isinstance(h, str):
                            if "conform" in h.lower():
                                cols["c"] = k
                            elif "note" in h.lower():
                                cols["n"] = k
                    blocks.append({"name": name.strip(), **cols})
                    break
    return blocks


def detect_criteria(ws, first_row):
    """Critères : ligne avec un libellé (colonne A) ou une exigence (colonne B) ; libellé hérité des cellules fusionnées."""
    crit, last_label = [], ""
    for r in range(first_row, ws.max_row + 1):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        if isinstance(a, str) and a.strip():
            last_label = a.strip()
        if not last_label and b is None:
            continue
        spec = "" if b is None else str(b).strip()
        lab = last_label
        if isinstance(a, str) and a.strip() and a.strip().lower().startswith(("total", "pourcentage", "conclusion")):
            continue
        if lab.isupper() and not spec:
            continue  # titre de section
        if not spec and not (isinstance(a, str) and a.strip()):
            continue
        crit.append({"id": r, "label": lab, "spec": spec})
    return crit


# ============================================================ Moteur de décision
def tok_idf(units):
    df = Counter()
    for u in units:
        df.update(u["toks"])
    n = max(1, len(units))
    return {t: math.log((n + 1) / (c + 1)) + 1 for t, c in df.items()}


def unit_frac(u, crit_concepts, crit_toks, idf):
    if crit_concepts:
        return len(crit_concepts & u["concepts"]) / len(crit_concepts)
    if not crit_toks:
        return 0.0
    tot = sum(idf.get(t, 1.0) for t in crit_toks)
    got = sum(idf.get(t, 1.0) for t in crit_toks & u["toks"])
    return got / tot if tot else 0.0


def quote(u):
    t = u["text"] if len(u["text"]) <= 240 else u["text"][:237] + "…"
    return f"« {t} » ({u['doc']}, p. {u['page']})"


def pick(res, pred, default):
    """Première unité (la plus pertinente) qui satisfait pred ; sinon la valeur par défaut."""
    for _, u, s in res:
        if pred(u, s):
            return u
    return default


def decide(crit, units, idf):
    """Renvoie dict(code, method, just, flags, conf) pour un critère."""
    crit_concepts = concepts_of(fold(crit["label"] + " " + crit["spec"]))
    crit_toks = set(t for t in re.findall(r"[a-z0-9]+", fold(crit["label"] + " " + crit["spec"]))
                    if len(t) >= 3 and t not in STOP)
    cons = parse_constraints(crit["label"], crit["spec"])
    cand = []
    for u in units:
        fr = unit_frac(u, crit_concepts, crit_toks, idf)
        if fr >= 0.5:
            cand.append((fr, u))
    if not cand:
        return {"code": "N", "method": "aucune précision", "just": "aucune précision",
                "flags": [], "conf": 0.75}
    cand.sort(key=lambda x: -x[0])
    res = []
    for fr, u in cand:
        st_ = [check(c, u["nums"]) for c in cons]
        res.append((fr, u, st_))

    strong = lambda u: u["weight"] >= 0.8
    sat_strong = set(i for _, u, s in res if strong(u) for i, x in enumerate(s) if x == "sat")
    sat_weak = set(i for _, u, s in res for i, x in enumerate(s) if x == "sat")
    viol_strong = [(fr, u, s) for fr, u, s in res if strong(u) and "viol" in s]
    decl_pos = [(fr, u) for fr, u in cand if u["kind"] == "declaration" and u["decl"] and fr >= 1.0]
    neg_units = [(fr, u) for fr, u in cand if u["neg"] and not u["decl"] and fr >= 0.5]
    pend = any(u["pend"] for _, u in cand[:3])
    n = len(cons)

    if n:  # exigence chiffrée
        viol_idx = {i for _, _, s in viol_strong for i, x in enumerate(s) if x == "viol"}
        if viol_strong and decl_pos and not (sat_strong & viol_idx):
            fr, u, s = viol_strong[0]
            return {"code": "N", "method": "contradiction déclaration / fiche",
                    "just": quote(u) + " ; " + quote(decl_pos[0][1]),
                    "flags": ["le tableau déclare « Oui » mais la fiche donne une valeur différente"], "conf": 0.7}
        if viol_strong and not sat_strong:
            fr, u, s = viol_strong[0]
            return {"code": "N", "method": "valeur différente",
                    "just": quote(u), "flags": [], "conf": 0.9}
        if n and len(sat_strong) == n:
            code = "P" if pend else "C"
            best = pick(res, lambda u, s: strong(u) and all(x == "sat" for x in s), res[0][1])
            return {"code": code, "method": "valeur vérifiée",
                    "just": quote(best), "flags": ["valeur à confirmer"] if pend else [], "conf": 0.9}
        if sat_strong:
            best = pick(res, lambda u, s: strong(u) and any(x == "sat" for x in s), res[0][1])
            return {"code": "P", "method": "valeur partiellement vérifiée",
                    "just": quote(best), "flags": ["une partie seulement des valeurs est retrouvée"], "conf": 0.75}
        if len(sat_weak) == n and any(all(x == "sat" for x in s) and strong(u) for _, u, s in res):
            u = pick(res, lambda u, s: all(x == "sat" for x in s), res[0][1])
            return {"code": "C", "method": "déclaration", "just": quote(u),
                    "flags": ["déclaratif : fiche technique absente"], "conf": 0.6}
        if decl_pos:
            return {"code": "C", "method": "déclaration", "just": quote(decl_pos[0][1]),
                    "flags": ["déclaratif : valeur non chiffrée"], "conf": 0.5}
        if neg_units:
            fr, u = neg_units[0]
            return {"code": "N", "method": "négation", "just": quote(u), "flags": [], "conf": 0.7}
        fr, u = cand[0]
        return {"code": "P", "method": "mot-clé sans valeur", "just": quote(u),
                "flags": ["valeur non précisée"], "conf": 0.5}

    # exigence qualitative
    best_fr, best_u = cand[0]
    if neg_units and neg_units[0][0] >= best_fr:
        fr, u = neg_units[0]
        return {"code": "N", "method": "négation", "just": quote(u), "flags": [], "conf": 0.7}
    if best_fr >= 0.99 and ((strong(best_u) and best_u["kind"] != "tableau") or decl_pos):
        code = "P" if pend else "C"
        return {"code": code, "method": "mot-clé complet" if strong(best_u) else "déclaration",
                "just": quote(best_u), "flags": [], "conf": 0.7 if strong(best_u) else 0.6}
    return {"code": "P", "method": "correspondance partielle", "just": quote(best_u),
            "flags": ["correspondance partielle, à vérifier"], "conf": 0.5}


LABEL = {"C": "Conforme", "P": "Partiellement conforme", "N": "Non conforme"}


def analyse(criteria, companies):
    rows = []
    for comp in companies:
        idf = tok_idf(comp["units"])
        for c in criteria:
            d = decide(c, comp["units"], idf)
            flags = list(d["flags"])
            if d["conf"] < 0.7:
                flags.append("à relire en priorité (confiance faible)")
            rows.append({"Soumissionnaire": comp["name"], "Ligne": c["id"], "Critère": c["label"],
                         "Exigence": c["spec"], "Conformité": LABEL[d["code"]], "Note": NOTE[LABEL[d["code"]]],
                         "Justification": d["just"], "Méthode": d["method"],
                         "Confiance": round(d["conf"], 2), "À vérifier": " ; ".join(flags)})
    return pd.DataFrame(rows)


# ============================================================ Export Excel
def export_excel(grid_bytes, blocks, df, n_criteria, first_row, last_row):
    wb = openpyxl.load_workbook(io.BytesIO(grid_bytes))
    ws = wb.worksheets[0]
    by_name = {b["name"]: b for b in blocks}
    # cellules fusionnées qui bloqueraient l'écriture ligne par ligne
    targets = set()
    for b in blocks:
        targets |= {b["j"], b["c"], b["n"]}
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= first_row and any(rng.min_col <= t <= rng.max_col for t in targets):
            ws.unmerge_cells(str(rng))
    wrap = Alignment(wrap_text=True, vertical="top")
    for _, r in df.iterrows():
        b = by_name.get(r["Soumissionnaire"])
        if not b:
            continue
        row = int(r["Ligne"])
        text = r["Justification"] or ""
        if r["À vérifier"]:
            text = (text + "\n" if text else "") + "⚠ À VÉRIFIER : " + r["À vérifier"]
        ws.cell(row, b["j"]).value = text
        ws.cell(row, b["j"]).alignment = wrap
        ws.cell(row, b["c"]).value = r["Conformité"]
        ws.cell(row, b["n"]).value = int(r["Note"])

    rs = wb.create_sheet("Résultats")
    head_fill = PatternFill("solid", fgColor=YAS_BLUE.lstrip("#"))
    cols = ["Soumissionnaire", "Ligne", "Critère", "Exigence", "Conformité", "Note", "Justification",
            "Méthode", "Confiance", "À vérifier"]
    rs.append(cols)
    for cell in rs[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
    for _, r in df.iterrows():
        rs.append([r[c] for c in cols])
    for row in rs.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = wrap
    rs.append([])
    rs.append(["TOTAUX", "", "", "", "", "Note totale", "Pourcentage"])
    for name, sub in df.groupby("Soumissionnaire", sort=False):
        total = int(sub["Note"].sum())
        pct = total / (10 * n_criteria) if n_criteria else 0
        rs.append([name, "", "", "", "", total, f"{pct:.0%}"])
    for col, w in zip("ABCDEFGHIJ", (22, 8, 34, 30, 22, 10, 80, 26, 10, 60)):
        rs.column_dimensions[col].width = w
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ===================================================================== INTERFACE
# ===== INTERFACE =====
st.set_page_config(page_title="Analyse des offres – YAS", page_icon="📑", layout="wide")
st.markdown(f"""
<style>
  .stApp {{ background:#FFFFFF; }}
  .stApp h1, .stApp h2, .stApp h3, .stApp p, .stApp label, .stApp span, .stApp li,
  .stApp [data-testid="stMarkdownContainer"], .stApp [data-testid="stCaptionContainer"],
  [data-testid="stSidebar"], [data-testid="stSidebar"] * {{ color:{YAS_BLUE}; }}
  .stApp h1, .stApp h2, .stApp h3 {{ color:{YAS_BLUE} !important; }}
  .stApp .yas-band, .stApp .yas-band * {{ color:#FFFFFF; }}
  .stApp .yas-band .yas-badge {{ color:{YAS_BLUE} !important; background:{YAS_YELLOW}; }}
  .stApp .yas-band .yas-sub {{ opacity:.9; }}
  [data-testid="stSidebar"] {{ background:{YAS_LIGHT}; }}
  .stButton > button, .stDownloadButton > button {{ background:{YAS_YELLOW}; border:0;
               font-weight:700; border-radius:8px; }}
  .stButton > button *, .stDownloadButton > button * {{ color:{YAS_BLUE} !important; }}
  .stButton > button:hover, .stDownloadButton > button:hover {{ background:{YAS_BLUE}; }}
  .stButton > button:hover *, .stDownloadButton > button:hover * {{ color:{YAS_YELLOW} !important; }}
  [data-testid="stFileUploader"] section {{ border:2px dashed {YAS_BLUE}; background:#FFFFFF; }}
  [data-testid="stFileUploader"] section * {{ color:{YAS_BLUE} !important; }}
  [data-testid="stFileUploader"] button {{ background:{YAS_YELLOW}; color:{YAS_BLUE} !important; border:0; }}
</style>
<div class="yas-band">
  <span class="yas-badge">yas</span>
  <div><div class="yas-title">Analyse des offres</div>
       <div class="yas-sub">Comparaison des offres aux critères du cahier des charges</div></div>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### Paramètres")
    use_ocr = st.checkbox("Lire les scans (OCR)", value=True)
    st.caption(ocr_status())
    st.markdown("---")
    st.caption("Aucune clé API ni IA externe : tout tourne sur votre ordinateur.")

st.header("1. Grille d'évaluation")
grid_file = st.file_uploader("Grille Excel des critères (.xlsx)", type=["xlsx", "xlsm"], key="grid")
if not grid_file:
    st.info("Chargez la grille Excel pour commencer.")
    st.stop()

grid_bytes = grid_file.getvalue()
ws_grid = openpyxl.load_workbook(io.BytesIO(grid_bytes)).worksheets[0]
blocks = find_company_blocks(ws_grid)
if not blocks:
    st.error("Aucun soumissionnaire détecté : le nom doit figurer dans les 5 premières lignes, "
             "avec « Justification », « Conformité » et « Note » juste en dessous.")
    st.stop()
first_row = max(b["row"] for b in blocks) + 1
last_row = ws_grid.max_row
st.success("Soumissionnaires détectés : " + ", ".join(b["name"] for b in blocks))

criteria_all = detect_criteria(ws_grid, first_row)
if not criteria_all:
    st.error("Aucun critère trouvé.")
    st.stop()
st.caption("Critères détectés. Décochez ceux à ne pas évaluer.")
crit_df = pd.DataFrame(criteria_all)
crit_df.insert(0, "Inclure", True)
crit_edit = st.data_editor(crit_df, hide_index=True, disabled=["id", "label", "spec"], key="crit")
criteria = [{"id": int(r["id"]), "label": r["label"], "spec": r["spec"]}
            for _, r in crit_edit.iterrows() if r["Inclure"]]

st.header("2. Offres des soumissionnaires")
st.write("Déposez pour chaque soumissionnaire ses documents : PDF, Word, Excel, PowerPoint, images, ZIP…")
uploads = {}
cols = st.columns(min(3, len(blocks)))
for i, b in enumerate(blocks):
    with cols[i % len(cols)]:
        uploads[b["name"]] = st.file_uploader(f"Offre de {b['name']}", accept_multiple_files=True,
                                              key=f"up_{b['name']}")

st.header("3. Analyse")
if st.button("Analyser les offres", type="primary", disabled=not criteria):
    errors, companies, reports = [], [], []
    with st.spinner("Lecture et comparaison des documents…"):
        for b in blocks:
            units, count = [], 0
            for f in uploads.get(b["name"]) or []:
                for name, data in expand(f.name, f.getvalue()):
                    if EXCLUDE_RE.search(fold(name)):
                        reports.append({"Soumissionnaire": b["name"], "Fichier": name,
                                        "Pages / feuilles": 0, "Caractères lus": 0,
                                        "Statut": "ignoré (administratif)"})
                        continue
                    pages = read_file(name, data, use_ocr, errors)
                    chars = sum(len(t) for _, t in pages)
                    reports.append({"Soumissionnaire": b["name"], "Fichier": name,
                                    "Pages / feuilles": len(pages), "Caractères lus": chars, "Statut": "lu"})
                    units += make_units(name, pages)
                    count += 1
            if count:
                companies.append({"name": b["name"], "units": units})
        if companies:
            st.session_state["df"] = analyse(criteria, companies)
            st.session_state["blocks"] = [b for b in blocks if any(c["name"] == b["name"] for c in companies)]
            st.session_state["n_criteria"] = len(criteria)
            st.session_state["reports"] = pd.DataFrame(reports)
            st.session_state["errors"] = errors
            st.session_state["grid_rows"] = (first_row, last_row)
        else:
            st.error("Déposez au moins une offre.")

if "df" in st.session_state:
    st.subheader("Résultats")
    for e in st.session_state["errors"]:
        st.warning(e)
    with st.expander("Contrôle de la lecture des fichiers"):
        rep = st.session_state["reports"]
        st.dataframe(rep, hide_index=True)
        if ((rep["Caractères lus"] == 0) & (rep["Statut"] == "lu")).any():
            st.warning("Certains fichiers n'ont donné aucun texte : activez l'OCR (Tesseract) ou convertissez-les en PDF.")
    st.caption("Lignes à relire en priorité : confiance < 0,7 (colonne « À vérifier »). "
               "Vous pouvez corriger la conformité : la note se met à jour automatiquement.")
    edited = st.data_editor(
        st.session_state["df"], hide_index=True,
        disabled=["Soumissionnaire", "Ligne", "Critère", "Exigence", "Note", "Méthode", "Confiance"],
        column_config={
            "Conformité": st.column_config.SelectboxColumn(options=CONF_OPTIONS, required=True),
            "Justification": st.column_config.TextColumn(width="large"),
            "À vérifier": st.column_config.TextColumn(width="medium"),
        },
        key="res_editor",
    )
    edited = edited.copy()
    edited["Note"] = edited["Conformité"].map(NOTE).fillna(0).astype(int)

    st.subheader("Totaux")
    n = st.session_state["n_criteria"]
    tot = edited.groupby("Soumissionnaire", sort=False)["Note"].sum().reset_index()
    tot["Pourcentage"] = (tot["Note"] / (10 * n)).map(lambda x: f"{x:.0%}")
    st.dataframe(tot, hide_index=True)

    fr, lr = st.session_state["grid_rows"]
    st.download_button(
        "Télécharger le résultat (.xlsx)",
        data=export_excel(grid_bytes, st.session_state["blocks"], edited, n, fr, lr),
        file_name="resultat_analyse_offres.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
