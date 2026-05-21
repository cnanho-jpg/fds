"""
extractor_substance.py
Extraction FDS → onglet Substance du tableau SEIRICH Complet.
Basé sur le code original Substance (regex + pdfplumber).
Adapté pour Streamlit : accepte des bytes PDF au lieu d'un chemin fichier.
"""

import io
import re

import pdfplumber

# ═══════════════════════════════════════════════════════════════
# MAPPING COLONNES SUBSTANCE (vérifié sur Tableau_type_SEIRICH_Complet.xlsx)
# ═══════════════════════════════════════════════════════════════
COL_SUBSTANCE = {
    # ── Identification ────────────────────────────────────────
    "nom": 1, "numero_ce": 2, "numero_cas": 3,
    "fiche_toxico": 4, "fiche_demeter": 5,
    "seirich": 6, "mixie": 7, "saisie_mixie": 8,
    # ── Mentions ──────────────────────────────────────────────
    "mention_peau": 9, "ototoxique": 10,
    "sens_cutanee": 11, "sens_resp": 12,
    # ── CMR ───────────────────────────────────────────────────
    "cmr_c1": 13, "cmr_c1_date": 14,
    "cmr_c2": 15, "cmr_c2_date": 16,
    "cmr_m1": 17, "cmr_m1_date": 18,
    "cmr_m2": 19, "cmr_m2_date": 20,
    "cmr_r1": 21, "cmr_r1_date": 22,
    "cmr_r2": 23, "cmr_r2_date": 24,
    # ── VLEP source 1 ─────────────────────────────────────────
    "vlep1_8h_val": 25, "vlep1_8h_unit": 26, "vlep1_8h_nat": 27,
    "vlep1_8h_date": 28, "vlep1_8h_sei": 29,
    "vlep1_ct_val": 30, "vlep1_ct_unit": 31, "vlep1_ct_nat": 32,
    "vlep1_ct_date": 33, "vlep1_ct_sei": 34,
    # ── VLEP source 2 ─────────────────────────────────────────
    "vlep2_8h_val": 35, "vlep2_8h_unit": 36, "vlep2_8h_nat": 37,
    "vlep2_8h_date": 38, "vlep2_8h_sei": 39,
    "vlep2_ct_val": 40, "vlep2_ct_unit": 41, "vlep2_ct_nat": 42,
    "vlep2_ct_date": 43, "vlep2_ct_sei": 44,
    # ── VLEP source 3 ─────────────────────────────────────────
    "vlep3_8h_val": 45, "vlep3_8h_unit": 46, "vlep3_8h_nat": 47,
    "vlep3_8h_date": 48, "vlep3_8h_sei": 49,
    "vlep3_ct_val": 50, "vlep3_ct_unit": 51, "vlep3_ct_nat": 52,
    "vlep3_ct_date": 53, "vlep3_ct_sei": 54,
    # ── VLEP source 4 ─────────────────────────────────────────
    "vlep4_8h_val": 55, "vlep4_8h_unit": 56, "vlep4_8h_nat": 57,
    "vlep4_8h_date": 58, "vlep4_8h_sei": 59,
    "vlep4_ct_val": 60, "vlep4_ct_unit": 61, "vlep4_ct_nat": 62,
    "vlep4_ct_date": 63, "vlep4_ct_sei": 64,
    # ── REACH ─────────────────────────────────────────────────
    "svhc": 65, "svhc_date": 66,
    "restriction": 67, "restriction_no": 68,
    "autorisation": 69, "autor_date": 70,
    "statut": 71, "sante_env": 72,
    # ── Mentions H (20 slots) ─────────────────────────────────
    "h01": 73,  "h02": 74,  "h03": 75,  "h04": 76,  "h05": 77,
    "h06": 78,  "h07": 79,  "h08": 80,  "h09": 81,  "h10": 82,
    "h11": 83,  "h12": 84,  "h13": 85,  "h14": 86,  "h15": 87,
    "h16": 88,  "h17": 89,  "h18": 90,  "h19": 91,  "h20": 92,
    # ── Conseils P (20 slots) ─────────────────────────────────
    "p01": 93,  "p02": 94,  "p03": 95,  "p04": 96,  "p05": 97,
    "p06": 98,  "p07": 99,  "p08": 100, "p09": 101, "p10": 102,
    "p11": 103, "p12": 104, "p13": 105, "p14": 106, "p15": 107,
    "p16": 108, "p17": 109, "p18": 110, "p19": 111, "p20": 112,
    "champs": 113,
}

HEADER_ROW_SUBSTANCE = 4
DATA_START_SUBSTANCE = 5

D = "-"  # valeur par défaut

# ═══════════════════════════════════════════════════════════════
# RÉFÉRENTIELS
# ═══════════════════════════════════════════════════════════════
CMR_MAP = {
    "1A": {"C": "C1A", "M": "M1A", "R": "R1A"},
    "1B": {"C": "C1B", "M": "M1B", "R": "R1B"},
    "2":  {"C": "C2",  "M": "M2",  "R": "R2"},
}
VLEP_UNITS = {
    "mg/m3": "mg/m3", "mg/m³": "mg/m3",
    "ppm": "ppm", "ppb": "ppm", "ml/m3": "ppm",
    "fibre/cm3": "fibre/cm3", "fibres/cm3": "fibre/cm3",
    "f/cm3": "fibre/cm3", "f/cm³": "fibre/cm3", "f/ml": "fibre/cm3",
    "mg/l": "mg/m3",
}

# ═══════════════════════════════════════════════════════════════
# LECTURE PDF (bytes)
# ═══════════════════════════════════════════════════════════════
def lire_pdf_bytes_substance(pdf_bytes: bytes) -> str:
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            parts = [p.extract_text() or "" for p in pdf.pages]
        return "\n".join(parts)
    except Exception:
        return ""


# ═══════════════════════════════════════════════════════════════
# UTILITAIRES REGEX
# ═══════════════════════════════════════════════════════════════
FLAGS = re.IGNORECASE | re.UNICODE

def _has(pattern, text):
    return bool(re.search(pattern, text, FLAGS))

def _dedup(lst):
    return list(dict.fromkeys(lst))

def _norm_unit(raw):
    return VLEP_UNITS.get(raw.lower().strip().replace(" ", ""), raw.strip())

def _clean_val(v):
    return v.replace(",", ".").strip() if v else D

def _yn(condition):
    return "Oui" if condition else "Non"


# ═══════════════════════════════════════════════════════════════
# NOM DU PRODUIT / DE LA SUBSTANCE
# ═══════════════════════════════════════════════════════════════
_NOM_RE = re.compile(
    r"(?:Nom\s+(?:du\s+produit|de\s+(?:la\s+)?substance|chimique)"
    r"|D[ée]nomination\s+(?:commerciale|chimique|IUPAC)"
    r"|D[ée]signation\s+(?:du\s+produit|commerciale)"
    r"|Identificateur\s+(?:de\s+produit|de\s+la\s+substance)"
    r"|Product\s+name|Substance\s+name|Chemical\s+name|Trade\s+name|Product\s+identifier"
    r"|Handelsname|Produktname|Nombre\s+del\s+producto|Nome\s+del\s+prodotto)"
    r"\s*[:\s]+([^\n]{2,100})",
    FLAGS,
)

def _extract_nom(text):
    m = _NOM_RE.search(text)
    if not m:
        return D
    raw = m.group(1).strip()
    raw = re.sub(r"\s*[≥≤><=]\s*\d+.*$", "", raw).strip()
    raw = re.sub(r"\s*\d+[\.,]\d+\s*%.*$", "", raw).strip()
    return raw if len(raw) >= 2 else D


# ═══════════════════════════════════════════════════════════════
# N° CAS / CE
# ═══════════════════════════════════════════════════════════════
_CAS_RE = re.compile(
    r"(?:No\.?-?CAS|N°\.?\s*CAS|Num[eé]ro\s+CAS|CAS\s*-?\s*Nr\.?|CAS\s*-?\s*No\.?"
    r"|CAS\s+number|CAS\s+Nummer|N[oú]mero\s+CAS)\s*[:\s]+(\d{2,7}-\d{2}-\d)",
    FLAGS,
)
_CE_RE = re.compile(
    r"(?:No\.?-?CE|N°\.?\s*CE|Num[eé]ro\s+CE|EINECS|ELINCS|EC\s*No\.?"
    r"|EC\s*-?\s*Nr\.?|EC\s+number|EINECS\s+number)\s*[:\s]+(\d{3}-\d{3}-\d)",
    FLAGS,
)

def _extract_cas(text):
    m = _CAS_RE.search(text)
    return m.group(1) if m else D

def _extract_ce(text):
    m = _CE_RE.search(text)
    return m.group(1) if m else D


# ═══════════════════════════════════════════════════════════════
# MENTIONS SÉCURITÉ
# ═══════════════════════════════════════════════════════════════
def _extract_mention_peau(text):
    if any(_has(rf"\b{h}\b", text) for h in ("H310", "H311", "H312", "H313")):
        return _yn(True)
    patterns = [
        r"absorption\s+cutan[ée]e\s+(?:possible|significative|important)",
        r"r[eé]sorption\s+cutan[ée]e",
        r"skin\s+absorption\s+(?:possible|significant|may\s+occur)",
        r"dermal\s+absorption\s+(?:possible|significant)",
        r"penetrates?\s+(?:the\s+)?skin",
        r"notation\s+[«\"]?peau[»\"]?",
        r"skin\s+notation",
        r"(?:VME|VLE|TWA|STEL|VLEP)[^\n]{0,60}peau\b",
    ]
    return _yn(any(_has(p, text) for p in patterns))

def _extract_ototoxique(text):
    indicators = [
        r"ototox", r"cochléo", r"hearing\s+(?:loss|damage|impairment)",
        r"surdité", r"perte\s+d[ue]\s+l[oa\s]ouïe", r"tinnitus",
        r"kanamycin", r"gentamicin", r"streptomycin", r"neomycin",
        r"tobramycin", r"amikacin", r"aminoglycoside",
    ]
    return _yn(any(_has(p, text) for p in indicators))

def _extract_sens_cutanee(text):
    indicators = [
        r"\bH317\b", r"sensibilis\w+\s+cutan[ée]e?", r"skin\s+sensitiz",
        r"Hautsensibilisierung", r"allergie\s+de\s+contact", r"contact\s+allerg",
    ]
    return _yn(any(_has(p, text) for p in indicators))

def _extract_sens_resp(text):
    if _has(r"\bH334\b", text):
        return _yn(True)
    resp_pat = re.compile(
        r"sensibilis\w+\s+respirat|respiratory\s+sensitiz"
        r"|Atemsensibilisierung|allergie\s+respiratoire|asthme\s+(?:professionnel|allergique)",
        FLAGS,
    )
    for m in resp_pat.finditer(text):
        ctx = text[m.end():m.end() + 100]
        if re.search(r"donn[eé]e\s+non\s+disponible|not\s+available", ctx, FLAGS):
            continue
        return _yn(True)
    return _yn(False)


# ═══════════════════════════════════════════════════════════════
# CMR
# ═══════════════════════════════════════════════════════════════
_CMR_PREFIXES = {
    "C": [r"Carc\.?", r"Canc[eé]rog[eè]ne?", r"Cancérigène",
          r"Carcinogen(?:ic)?", r"Karzinogen", r"Cancerog[eè]n[oa]"],
    "M": [r"Muta\.?", r"Mutag[eè]ne?", r"Mutagenic(?:ity)?", r"Mutagen"],
    "R": [r"Repr\.?", r"Reprotox(?:ique)?", r"Toxique\s+pour\s+la\s+reproduction",
          r"Reproductive\s+tox", r"Reproduktionstoxisch"],
}

def _cmr_extract(text, letter):
    prefixes = "|".join(_CMR_PREFIXES[letter])
    pat = re.compile(
        rf"(?:{prefixes})"
        r"(?:\.?\s*(?:cat\.?|cat[eé]gorie|category)?)?"
        r"\s+(\d[AB]?)\b",
        FLAGS,
    )
    hits = []
    for m in pat.finditer(text):
        cat = m.group(1).strip().upper()
        if cat == "1":
            cat = "1B"
        val = CMR_MAP.get(cat, {}).get(letter)
        if val and val not in hits:
            hits.append(val)
    # Aussi déduire depuis codes H
    h_to_cmr = {
        "H350": ("C","1B"), "H351": ("C","2"),
        "H340": ("M","1B"), "H341": ("M","2"),
        "H360": ("R","1B"), "H361": ("R","2"),
    }
    for code, (typ, val_cmr) in h_to_cmr.items():
        if typ == letter and _has(rf"\b{code}\b", text):
            formatted = CMR_MAP.get(val_cmr.replace(letter,""), {}).get(letter) or (letter + val_cmr)
            if formatted not in hits:
                hits.append(formatted)
    v1 = hits[0] if hits else D
    v2 = hits[1] if len(hits) > 1 else D
    return v1, v2


# ═══════════════════════════════════════════════════════════════
# VLEP
# ═══════════════════════════════════════════════════════════════
_UNIT_PAT = r"(mg/m[³3]|ppm|ppb|ml/m[³3]|fibres?/cm[³3]|f/cm[³3]|mg/[lL])"

_TWA_PREFIXES = (
    r"VME", r"VLEP[\s\-]*8\s*[hH]", r"TWA", r"TLV[\s\-]*TWA",
    r"MAK", r"AGW", r"WEL[\s\-]*TWA", r"OEL\b",
    r"valeur\s+limite\s+(?:d[eu]\s+)?8\s*[hH]",
    r"Langzeitwert", r"Schichtmittelwert",
)
_STEL_PREFIXES = (
    r"VLE\b(?!\s*-\s*8)", r"VLEP[\s\-]*CT", r"STEL",
    r"TLV[\s\-]*STEL", r"WEL[\s\-]*STEL", r"Kurzzeitwert", r"KZW",
    r"valeur\s+limite\s+court[\s\-]terme",
)

def _build_vlep_re(prefixes):
    pre = "|".join(prefixes)
    return re.compile(
        rf"(?:{pre})" r"[^\d\n]{{0,60}}?" rf"(\d+[\.,]?\d*)\s*{_UNIT_PAT}",
        FLAGS,
    )

_RE_TWA  = _build_vlep_re(_TWA_PREFIXES)
_RE_STEL = _build_vlep_re(_STEL_PREFIXES)

_NAT_CONT = re.compile(r"contraignante?|r[eé]glementaire|legally\s+binding|verbindlich|obligatoire", FLAGS)
_NAT_INDI = re.compile(r"indicative?|recommand[eé]e?|advisory|nicht\s+verbindlich", FLAGS)

def _extract_vlep(text):
    all_8h = [(_clean_val(m.group(1)), _norm_unit(m.group(2))) for m in _RE_TWA.finditer(text)]
    all_ct = [(_clean_val(m.group(1)), _norm_unit(m.group(2))) for m in _RE_STEL.finditer(text)]
    seen_8h, seen_ct = set(), set()
    uniq_8h, uniq_ct = [], []
    for v, u in all_8h:
        if v not in seen_8h:
            seen_8h.add(v); uniq_8h.append((v, u))
    for v, u in all_ct:
        if v not in seen_ct:
            seen_ct.add(v); uniq_ct.append((v, u))
    nat = "Contraignante" if _NAT_CONT.search(text) else ("Indicative" if _NAT_INDI.search(text) else D)
    results = []
    for i in range(4):
        e = {}
        if i < len(uniq_8h):
            e["8h_val"], e["8h_unit"] = uniq_8h[i]; e["8h_nat"] = nat
        else:
            e["8h_val"] = e["8h_unit"] = e["8h_nat"] = D
        if i < len(uniq_ct):
            e["ct_val"], e["ct_unit"] = uniq_ct[i]; e["ct_nat"] = nat
        else:
            e["ct_val"] = e["ct_unit"] = e["ct_nat"] = D
        results.append(e)
    return results


# ═══════════════════════════════════════════════════════════════
# MENTIONS H / CONSEILS P
# ═══════════════════════════════════════════════════════════════
_H_RE = re.compile(r"\b(EUH\d{3}[A-Z]?|H[2-4]\d{2}[A-Z]?)\b", FLAGS)
_P_RE = re.compile(r"\b(P\d{3}(?:\+P\d{3})*)\b", FLAGS)

def _extract_hp(text):
    return _dedup(_H_RE.findall(text))[:20], _dedup(_P_RE.findall(text))[:20]


# ═══════════════════════════════════════════════════════════════
# REACH
# ═══════════════════════════════════════════════════════════════
_SVHC_POS = re.compile(
    r"SVHC|substance\s+(?:extr[eê]mement\s+pr[eé]occupante|of\s+very\s+high\s+concern)"
    r"|liste\s+candidate|candidate\s+list", FLAGS,
)
_SVHC_NEG = re.compile(
    r"ne\s+figure\s+pas|not\s+(?:listed|identified|included|present)"
    r"|non\s+inscrite?|nicht\s+enthalten", FLAGS,
)
_RESTRICT_POS = re.compile(
    r"annexe\s*XVII|annex\s*XVII|restrict(?:ion)?\s+(?:list|liste|entry)|Anhang\s*XVII", FLAGS,
)
_RESTRICT_NEG = re.compile(
    r"pas\s+(?:de\s+)?restriction|not\s+restricted|keine\s+Beschränkung|aucune\s+restriction", FLAGS,
)
_AUTOR_POS = re.compile(
    r"annexe\s*XIV|annex\s*XIV|autorisation\s+REACH|subject\s+to\s+authorisation", FLAGS,
)
_PE_POS = re.compile(
    r"perturbateur\s+endocrinien|endocrine\s+disrupt|Hormonstörer", FLAGS,
)
_PE_NEG = re.compile(
    r"ne\s+contient\s+pas.*perturb|no\s+endocrine\s+disrupt|nicht\s+als\s+Hormonstörer", FLAGS,
)

def _extract_reach(text):
    svhc = "Oui" if (_SVHC_POS.search(text) and not _SVHC_NEG.search(text)) else "Non"
    if _RESTRICT_POS.search(text) and not _RESTRICT_NEG.search(text):
        no_m = re.search(r"annexe\s*XVII[,\s]+(?:entr[eé]e\s+)?(?:n[°o]?\s*)?(\d+)", text, FLAGS)
        restriction, restrict_no = "Oui", (no_m.group(1) if no_m else D)
    else:
        restriction, restrict_no = "Non", D
    autorisation = "Oui" if _AUTOR_POS.search(text) else "Non"
    pe = "Oui" if (_PE_POS.search(text) and not _PE_NEG.search(text)) else "Non"
    return svhc, restriction, restrict_no, autorisation, pe


# ═══════════════════════════════════════════════════════════════
# ORCHESTRATION : texte → dict colonnes
# ═══════════════════════════════════════════════════════════════
def _extract_from_text(text: str) -> dict:
    """Extrait toutes les données substance depuis le texte brut."""
    d = {k: D for k in COL_SUBSTANCE}

    d["nom"]        = _extract_nom(text)
    d["numero_ce"]  = _extract_ce(text)
    d["numero_cas"] = _extract_cas(text)
    for k in ("fiche_toxico","fiche_demeter","seirich","mixie","saisie_mixie"):
        d[k] = D

    d["mention_peau"] = _extract_mention_peau(text)
    d["ototoxique"]   = _extract_ototoxique(text)
    d["sens_cutanee"] = _extract_sens_cutanee(text)
    d["sens_resp"]    = _extract_sens_resp(text)

    d["cmr_c1"], d["cmr_c2"] = _cmr_extract(text, "C")
    d["cmr_m1"], d["cmr_m2"] = _cmr_extract(text, "M")
    d["cmr_r1"], d["cmr_r2"] = _cmr_extract(text, "R")
    for k in ("cmr_c1_date","cmr_c2_date","cmr_m1_date","cmr_m2_date",
              "cmr_r1_date","cmr_r2_date"):
        d[k] = D

    vlep_sources = _extract_vlep(text)
    for i, src in enumerate(vlep_sources[:4]):
        p = f"vlep{i+1}_"
        d[p+"8h_val"]  = src.get("8h_val", D)
        d[p+"8h_unit"] = src.get("8h_unit", D)
        d[p+"8h_nat"]  = src.get("8h_nat", D)
        d[p+"8h_date"] = D
        d[p+"8h_sei"]  = D
        d[p+"ct_val"]  = src.get("ct_val", D)
        d[p+"ct_unit"] = src.get("ct_unit", D)
        d[p+"ct_nat"]  = src.get("ct_nat", D)
        d[p+"ct_date"] = D
        d[p+"ct_sei"]  = D

    svhc, restriction, restrict_no, autorisation, pe = _extract_reach(text)
    d["svhc"]          = svhc
    d["svhc_date"]     = D
    d["restriction"]   = restriction
    d["restriction_no"] = restrict_no
    d["autorisation"]  = autorisation
    d["autor_date"]    = D
    d["statut"]        = D
    d["sante_env"]     = pe

    h_list, p_list = _extract_hp(text)
    for i in range(20):
        d[f"h{i+1:02d}"] = h_list[i] if i < len(h_list) else D
        d[f"p{i+1:02d}"] = p_list[i] if i < len(p_list) else D

    d["champs"] = D
    return d


# ═══════════════════════════════════════════════════════════════
# PIPELINE PRINCIPAL : PDF bytes → dict colonnes
# ═══════════════════════════════════════════════════════════════
def extraire_substance(pdf_bytes: bytes, filename: str = "") -> dict:
    """
    Pipeline complet pour un PDF → données Substance SEIRICH.
    Retourne un dict avec _filename, _source, et toutes les données extraites.
    """
    texte = lire_pdf_bytes_substance(pdf_bytes)
    if not texte.strip():
        return {"_filename": filename, "_error": "PDF vide ou non lisible",
                "_source": "substance_regex"}

    d = _extract_from_text(texte)
    d["_filename"] = filename
    d["_source"] = "substance_regex"
    return d
