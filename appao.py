"""
Analyse des offres – version simple (sans IA, sans clé API).
Tout le code est dans ce fichier.   Lancement :  streamlit run app.py
"""
import html
import io
import math
import os
import re
import unicodedata
import zipfile

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

# ============================================================ Couleurs YAS
YAS_BLUE = "#0B2A5B"
YAS_YELLOW = "#FFC800"
YAS_LIGHT = "#FFF6CC"

# ============================================================ Paramètres
NOTE = {"Conforme": 10, "Partiellement conforme": 5, "Non conforme": 0}
CONF_OPTIONS = list(NOTE.keys())
TEXT_EXT = {".txt", ".md", ".csv", ".json", ".xml"}
HTML_EXT = {".html", ".htm"}
IMG_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp"}
STOP = set("de la le les des du et en un une au aux pour par sur dans avec ou que qui est sont "
           "the and for with sera seront doit doivent".split())
UNITS = ["kva", "kwh", "kwe", "kw", "kpa", "cm3", "mm", "m3", "ah", "hz", "tr/min", "°c", "ltr",
         "l", "v", "a", "h", "%", "kg", "tonnes", "mois", "ans", "an", "jours", "semaines", "bar", "t", "m"]
UNIT_RE = "|".join(re.escape(u) for u in UNITS)
NUM_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*(" + UNIT_RE + r")?(?![a-z0-9])")
UNIT_ALIAS = {"kwe": "kw", "an": "ans", "ltr": "l", "tonnes": "t"}


# ============================================================ Outils texte
def fold(s):
    """Minuscules, sans accents, espaces insécables remplacés."""
    s = str(s).replace("’", "'").lower().replace("\u202f", " ").replace("\xa0", " ")
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def tokens(s):
    return {t for t in re.findall(r"[a-z0-9]+", fold(s)) if len(t) >= 3 and t not in STOP}


def parse_nums(s):
    """Extrait les valeurs chiffrées avec leur unité : '850 KVA' -> [(850.0, 'kva')]."""
    s = fold(s)
    s = re.sub(r"(?<=\d) (?=\d{3}(?!\d))", "", s)  # « 2 050 » -> « 2050 »
    out = []
    for m in NUM_RE.finditer(s):
        try:
            val = float(m.group(1).replace(",", "."))
        except ValueError:
            continue
        unit = m.group(2)
        out.append((val, UNIT_ALIAS.get(unit, unit) if unit else None))
    return out


def same_value(a, b):
    (va, ua), (vb, ub) = a, b
    if ua and ub and ua != ub:
        return False
    return abs(va - vb) <= max(abs(va) * 0.005, 0.01)


# ============================================================ Lecture des fichiers
def expand(name, data):
    """Décompresse les ZIP (y compris imbriqués) et renvoie (nom, octets) des fichiers finaux."""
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
    """OCR avec Tesseract si installé ; sinon renvoie du texte vide."""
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


def read_pdf(data, ocr):
    import pdfplumber
    pages = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for i, p in enumerate(pdf.pages, 1):
            pages.append([i, (p.extract_text() or "").strip()])
    if ocr:
        for item in pages:
            if len(item[1]) < 30:  # page sans texte : scan
                item[1] = _ocr_pdf_page(data, item[0] - 1) or item[1]
    return [(a, b) for a, b in pages]


def _ocr_pdf_page(data, index):
    try:
        import pypdfium2 as pdfium
        pdf = pdfium.PdfDocument(data)
        try:
            img = pdf[index].render(scale=2.5).to_pil()
        finally:
            pdf.close()
        return ocr_image(img)
    except Exception:
        return ""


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


def read_xls(data):
    df_dict = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None)  # nécessite xlrd
    pages = []
    for title, df in df_dict.items():
        lines = [" | ".join(str(v) for v in row if pd.notna(v)) for row in df.values.tolist()]
        pages.append((title, "\n".join(l for l in lines if l)))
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
    """Renvoie une liste de (page ou feuille, texte) selon le format du fichier."""
    ext = os.path.splitext(name.lower())[1]
    try:
        if ext == ".pdf":
            return read_pdf(data, ocr)
        if ext == ".docx":
            return [(1, read_docx(data))]
        if ext in (".xlsx", ".xlsm"):
            return read_xlsx(data)
        if ext == ".xls":
            return read_xls(data)
        if ext == ".pptx":
            return read_pptx(data)
        if ext in HTML_EXT:
            return [(1, html.unescape(re.sub(r"<[^>]+>", " ", decode(data))))]
        if ext in TEXT_EXT:
            return [(1, decode(data))]
        if ext in IMG_EXT:
            if not ocr:
                return []
            from PIL import Image
            return [(1, ocr_image(Image.open(io.BytesIO(data))))]
        errors.append(f"{name} : format non pris en charge (enregistrez-le en PDF, Word ou Excel)")
    except Exception as e:
        errors.append(f"{name} : lecture impossible ({e})")
    return []


def make_units(doc, pages):
    """Découpe les pages en phrases / lignes courtes, en gardant le document et la page."""
    units = []
    for label, text in pages:
        for part in re.split(r"(?<=[.;!?])\s+|\n+", text or ""):
            part = re.sub(r"\s+", " ", part).strip()
            if len(part) >= 3:
                units.append({"doc": doc, "page": label, "text": part[:400]})
    return units


# ============================================================ Grille Excel
def find_company_blocks(ws, max_row=6):
    """Repère les en-têtes « nom du soumissionnaire » suivis de Justification / Conformité / Note."""
    blocks = []
    for r in range(1, max_row):
        for c in range(1, ws.max_column + 1):
            name = ws.cell(r, c).value
            if not isinstance(name, str) or not name.strip():
                continue
            for rr in range(r + 1, min(r + 3, ws.max_row) + 1):
                hv = ws.cell(rr, c).value
                if isinstance(hv, str) and "justif" in hv.lower():
                    cols = {"j": c, "c": c + 1, "n": c + 2}
                    for k in range(c, c + 4):
                        h = ws.cell(rr, k).value
                        if isinstance(h, str):
                            if "conform" in h.lower():
                                cols["c"] = k
                            elif "note" in h.lower():
                                cols["n"] = k
                    blocks.append({"name": name.strip(), "row": rr, **cols})
                    break
    return blocks


def detect_criteria(ws):
    """Critères = lignes avec un libellé en colonne A ; l'exigence (colonne B) est facultative."""
    crit = []
    for r in range(3, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if not isinstance(a, str) or not a.strip():
            continue
        lab = a.strip()
        if lab.lower().startswith(("total", "pourcentage", "conclusion")) or (lab.isupper() and len(lab) > 20):
            continue  # totaux et titres de section
        spec = ws.cell(r, 2).value
        crit.append({"id": r, "label": lab, "spec": "" if spec is None else str(spec).strip()})
    return crit


# ============================================================ Analyse (règles)
def evaluate(crit, units):
    """Compare un critère aux passages des offres. Renvoie (conformité, justification, points à vérifier)."""
    label_tok = tokens(crit["label"]) or tokens(crit["spec"])
    spec_nums = parse_nums(crit["spec"])
    scored = []
    for u in units:
        s = len(label_tok & tokens(u["text"]))
        if s:
            scored.append((s, u))
    if not scored:
        return "Non conforme", "aucune précision", ["aucun passage trouvé dans l'offre"]

    scored.sort(key=lambda x: -x[0])
    best = scored[0][0]
    top = [u for s, u in scored if s >= max(1, best - 1)][:3]
    quotes = "; ".join(f"« {u['text']} » ({u['doc']}, p. {u['page']})" for u in top[:2])
    nums_top = [n for u in top for n in parse_nums(u["text"])]
    flags = []

    if spec_nums:  # critère chiffré : on compare les valeurs
        found = [s for s in spec_nums if any(same_value(s, p) for p in nums_top)]
        spec_units = {s[1] for s in spec_nums if s[1]}
        diff = [p for p in nums_top
                if p[1] in spec_units and not any(same_value(s, p) for s in spec_nums)]
        if len(found) == len(spec_nums):
            conf = "Conforme"
        elif found:
            conf = "Partiellement conforme"
            flags.append("une partie seulement des valeurs demandées est retrouvée")
        elif diff:
            conf = "Non conforme"
            flags.append("valeur différente trouvée : " + ", ".join(f"{v:g} {u}" for v, u in diff[:3]))
        else:
            conf = "Partiellement conforme"
            flags.append("critère mentionné mais valeur absente")
        return conf, quotes, flags

    # critère qualitatif : on regarde la part des mots-clés retrouvés
    need = max(2, math.ceil(0.6 * len(label_tok)))
    if best >= need:
        conf = "Conforme"
    else:
        conf = "Partiellement conforme"
        flags.append("correspondance partielle, à vérifier")
    return conf, quotes, flags


def analyse(criteria, companies):
    rows = []
    for comp in companies:
        for c in criteria:
            conf, just, flags = evaluate(c, comp["units"])
            rows.append({"Soumissionnaire": comp["name"], "Ligne": c["id"], "Critère": c["label"],
                         "Exigence": c["spec"], "Conformité": conf, "Note": NOTE[conf],
                         "Justification": just, "À vérifier": " ; ".join(flags)})
    return pd.DataFrame(rows)


# ============================================================ Export Excel
def export_excel(grid_bytes, blocks, df, n_criteria):
    """Remplit la grille d'origine (si elle a des blocs) et ajoute une feuille « Résultats »."""
    wb = openpyxl.load_workbook(io.BytesIO(grid_bytes))
    ws = wb.worksheets[0]
    by_name = {b["name"]: b for b in blocks}
    wrap = Alignment(wrap_text=True, vertical="top")
    for _, r in df.iterrows():
        b = by_name.get(r["Soumissionnaire"])
        if not b:
            continue
        text = r["Justification"] or ""
        if r["À vérifier"]:
            text = (text + "\n" if text else "") + "⚠ À VÉRIFIER : " + r["À vérifier"]
        ws.cell(int(r["Ligne"]), b["j"]).value = text
        ws.cell(int(r["Ligne"]), b["j"]).alignment = wrap
        ws.cell(int(r["Ligne"]), b["c"]).value = r["Conformité"]
        ws.cell(int(r["Ligne"]), b["n"]).value = int(r["Note"])

    rs = wb.create_sheet("Résultats")
    head_fill = PatternFill("solid", fgColor=YAS_BLUE.lstrip("#"))
    cols = ["Soumissionnaire", "Ligne", "Critère", "Exigence", "Conformité", "Note", "Justification", "À vérifier"]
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
    rs.append(["TOTAUX", "", "", "", "", "Note totale", "Pourcentage", ""])
    for name, sub in df.groupby("Soumissionnaire", sort=False):
        total = int(sub["Note"].sum())
        pct = total / (10 * n_criteria) if n_criteria else 0
        rs.append([name, "", "", "", "", total, f"{pct:.0%}", ""])
    for col, w in zip("ABCDEFGH", (22, 8, 34, 30, 22, 12, 80, 60)):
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
  .stDataFrame, [data-testid="stDataFrame"] {{ color:{YAS_BLUE}; }}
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

# ---- 1. Grille
st.header("1. Grille d'évaluation")
grid_file = st.file_uploader("Grille Excel des critères (.xlsx)", type=["xlsx", "xlsm"], key="grid")
if not grid_file:
    st.info("Chargez la grille Excel pour commencer.")
    st.stop()

grid_bytes = grid_file.getvalue()
ws_grid = openpyxl.load_workbook(io.BytesIO(grid_bytes)).worksheets[0]
blocks = find_company_blocks(ws_grid)
if not blocks:
    st.error("Aucun soumissionnaire détecté. Dans la grille, le nom du soumissionnaire doit figurer "
             "dans les 5 premières lignes, avec « Justification », « Conformité » et « Note » juste en dessous.")
    st.stop()
st.success("Soumissionnaires détectés : " + ", ".join(b["name"] for b in blocks))

criteria_all = detect_criteria(ws_grid)
if not criteria_all:
    st.error("Aucun critère trouvé : les libellés doivent être en colonne A (à partir de la ligne 3).")
    st.stop()
st.caption("Critères détectés. Décochez ceux à ne pas évaluer.")
crit_df = pd.DataFrame(criteria_all)
crit_df.insert(0, "Inclure", True)
crit_edit = st.data_editor(crit_df, hide_index=True, disabled=["id", "label", "spec"], key="crit")
criteria = [{"id": int(r["id"]), "label": r["label"], "spec": r["spec"]}
            for _, r in crit_edit.iterrows() if r["Inclure"]]

# ---- 2. Offres
st.header("2. Offres des soumissionnaires")
st.write("Déposez pour chaque soumissionnaire ses documents : PDF, Word, Excel, CSV, PowerPoint, images, ZIP…")
uploads = {}
cols = st.columns(min(3, len(blocks)))
for i, b in enumerate(blocks):
    with cols[i % len(cols)]:
        uploads[b["name"]] = st.file_uploader(f"Offre de {b['name']}", accept_multiple_files=True,
                                              key=f"up_{b['name']}")

# ---- 3. Analyse
st.header("3. Analyse")
if st.button("Analyser les offres", type="primary", disabled=not criteria):
    errors, companies, reports = [], [], []
    with st.spinner("Lecture et comparaison des documents…"):
        for b in blocks:
            units, count = [], 0
            for f in uploads.get(b["name"]) or []:
                for name, data in expand(f.name, f.getvalue()):
                    pages = read_file(name, data, use_ocr, errors)
                    chars = sum(len(t) for _, t in pages)
                    reports.append({"Soumissionnaire": b["name"], "Fichier": name,
                                    "Pages / feuilles": len(pages), "Caractères lus": chars})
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
        else:
            st.error("Déposez au moins une offre.")

# ---- 3b. Résultats (modifiables)
if "df" in st.session_state:
    st.subheader("Résultats")
    if st.session_state["errors"]:
        for e in st.session_state["errors"]:
            st.warning(e)
    with st.expander("Contrôle de la lecture des fichiers"):
        rep = st.session_state["reports"]
        st.dataframe(rep)
        if (rep["Caractères lus"] == 0).any():
            st.warning("Certains fichiers n'ont donné aucun texte : essayez l'OCR, ou convertissez-les en PDF.")

    st.caption("Vous pouvez corriger la conformité et la justification : la note se met à jour automatiquement.")
    edited = st.data_editor(
        st.session_state["df"],
        hide_index=True,
        disabled=["Soumissionnaire", "Ligne", "Critère", "Exigence", "Note"],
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

    st.download_button(
        "Télécharger le résultat (.xlsx)",
        data=export_excel(grid_bytes, st.session_state["blocks"], edited, n),
        file_name="resultat_analyse_offres.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )