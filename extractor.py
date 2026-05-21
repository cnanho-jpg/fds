"""
extractor.py — Moteur d'extraction FDS → onglet Composition
Supporte Groq (gratuit) et Regex (sans API)
"""

import re
import json
import time
import logging
from pathlib import Path
from typing import Optional

logger = logging.getLogger(__name__)

try:
    import fitz  # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False

# ══════════════════════════════════════════════════════════════════════════════
# MODÈLES DISPONIBLES
# ══════════════════════════════════════════════════════════════════════════════
GROQ_MODELS = {
    "llama-3.3-70b-versatile": "Llama 3.3 70B — meilleur (recommandé)",
    "llama-3.1-8b-instant":    "Llama 3.1 8B — rapide",
    "mixtral-8x7b-32768":      "Mixtral 8x7B — équilibré",
}

# ══════════════════════════════════════════════════════════════════════════════
# PROMPT GROQ — Composition
# ══════════════════════════════════════════════════════════════════════════════
SYSTEM_PROMPT = """Tu es un expert en sécurité chimique, réglementation REACH/CLP/GHS et SEIRICH.
Tu extrais des données d'une FDS et retournes UNIQUEMENT du JSON valide, sans texte ni ```.

RÈGLES :
- Si une info est absente → null
- Booléens : "Oui" ou "Non"
- Pour MÉLANGE (rubrique 3.2) : une entrée par substance
- Pour SUBSTANCE PURE (rubrique 3.1) : une entrée (valeur=100)
"""

EXTRACTION_PROMPT = """Extrais TOUTES les données de cette FDS pour le format SEIRICH Composition.
Retourne UNIQUEMENT ce JSON, rien d'autre :
{
  "nom_produit": "...",
  "fournisseur": "...",
  "reference_produit": "...",
  "date_revision": "...",
  "type_document": "substance",
  "substances": [
    {
      "nom_usage": null, "numero_ce": null, "numero_cas": null, "nom_substance": null,
      "signe_concentration": null, "valeur": null, "valeur_min": null, "valeur_max": null,
      "unite": "%",
      "mention_peau": "Non", "ototoxique": "Non",
      "sensibilisation_cutanee": "Non", "sensibilisation_resp": "Non",
      "cmr_c_val1": null, "cmr_c_val2": null,
      "cmr_m_val1": null, "cmr_m_val2": null,
      "cmr_r_val1": null, "cmr_r_val2": null,
      "vlep_1_8h_valeur": null, "vlep_1_8h_unite": null, "vlep_1_8h_nature": null,
      "vlep_1_8h_date": null,
      "vlep_1_ct_valeur": null, "vlep_1_ct_unite": null, "vlep_1_ct_nature": null,
      "vlep_1_ct_date": null,
      "svhc": "Non", "restriction": "Non", "autorisation": "Non",
      "mentions_h": [], "mentions_euh": [], "conseils_p": []
    }
  ]
}

GUIDE :
- numero_ce : N° CE, EINECS, EC number, EG-Nr., EG-Nummer
- numero_cas : N° CAS, CAS-Nr., CAS number, CAS No.
- mention_peau : "Oui" si skin/peau/cutané/Haut/piel/transdermal/voie cutanée
- ototoxique : "Oui" si kanamycin/gentamicin/streptomycin/neomycin/tobramycin/amikacin/ototoxic
- sensibilisation_cutanee : "Oui" si H317/Skin Sens./sensibilisation cutanée
- sensibilisation_resp : "Oui" si H334/Resp. Sens./sensibilisation respiratoire
- CMR depuis H : H350→C1B, H351→C2, H340→M1B, H341→M2, H360→R1B, H361→R2
- VLEP priorité France (VME/VLE) > UE (TWA/STEL) > autres (MAK/TLV)
- SVHC : liste candidate REACH article 59
- mentions_h : TOUS H200-H420, EUH001-EUH401 (rubriques 2,3,15,16)
- conseils_p : TOUS P101-P501, combinés (P308+P313)

FDS :
"""

# ══════════════════════════════════════════════════════════════════════════════
# EXTRACTION TEXTE PDF
# ══════════════════════════════════════════════════════════════════════════════
def extract_pdf_text(pdf_source, max_chars: int = 70000) -> str:
    if not HAS_PYMUPDF:
        raise RuntimeError("PyMuPDF requis : pip install PyMuPDF")
    if isinstance(pdf_source, (str, Path)):
        doc = fitz.open(str(pdf_source))
    else:
        doc = fitz.open(stream=pdf_source, filetype="pdf")
    pages = [re.sub(r"\n{3,}", "\n\n", p.get_text("text")) for p in doc]
    doc.close()
    return "\n".join(pages)[:max_chars]


# ══════════════════════════════════════════════════════════════════════════════
# NETTOYAGE JSON
# ══════════════════════════════════════════════════════════════════════════════
def _clean_json(raw: str) -> str:
    raw = raw.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.MULTILINE)
    raw = re.sub(r"```\s*$", "", raw, flags=re.MULTILINE)
    idx = raw.find("{")
    if idx > 0:
        raw = raw[idx:]
    idx = raw.rfind("}")
    if idx >= 0:
        raw = raw[:idx+1]
    return raw.strip()


# ══════════════════════════════════════════════════════════════════════════════
# EXTRACTION GROQ
# ══════════════════════════════════════════════════════════════════════════════
def extract_with_groq(text: str, api_key: str, model: str = "llama-3.3-70b-versatile",
                      retries: int = 2) -> dict:
    try:
        from groq import Groq, RateLimitError
    except ImportError:
        return {"_error": "groq non installé : pip install groq", "_source": "groq_error"}

    client = Groq(api_key=api_key)
    for attempt in range(retries + 1):
        try:
            response = client.chat.completions.create(
                model=model, max_tokens=4096, temperature=0.0,
                messages=[
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user",   "content": EXTRACTION_PROMPT + "\n\n" + text},
                ],
            )
            raw = response.choices[0].message.content or ""
            data = json.loads(_clean_json(raw))
            return {"_source": f"groq/{model}", **data}
        except json.JSONDecodeError as e:
            if attempt == retries:
                return {"_source": "groq_json_error", "_error": f"JSON invalide: {e}"}
            time.sleep(2)
        except Exception as e:
            err = str(e)
            if "rate" in err.lower() or "429" in err:
                time.sleep(30 * (attempt + 1))
            else:
                if attempt == retries:
                    return {"_source": "groq_api_error", "_error": err}
                time.sleep(3)
    return {"_source": "groq_max_retries", "_error": "Max tentatives atteint"}


# ══════════════════════════════════════════════════════════════════════════════
# FALLBACK REGEX
# ══════════════════════════════════════════════════════════════════════════════
_RE_CAS     = re.compile(r"\b(\d{2,7}-\d{2}-\d)\b")
_RE_CE      = re.compile(r"\b(\d{3}-\d{3}-\d)\b")
_RE_H       = re.compile(r"\b(H[2-4]\d{2}|EUH\d{3}[A-Z]?)\b")
_RE_P       = re.compile(r"\b(P[1-5]\d{2}(?:[+]P[1-5]\d{2})*)\b")
_RE_PRODUIT = re.compile(
    r"(?:Nom du produit|Product name|Produktname|Nombre del producto|Product identifier)"
    r"\s*[:\|]\s*([^\n]{3,100})", re.I)
_RE_VLEP_8H = re.compile(
    r"(?:VME|TWA|TLV.TWA|VLEP.?8|Grenzwert|MAK|WEL.TWA|OEL)"
    r"[^0-9]{0,30}?(\d+[,.]?\d*)\s*(mg/m[³3]|ppm|mg/L|µg/m[³3])", re.I)
_RE_VLEP_CT = re.compile(
    r"(?:VLE|STEL|TLV.STEL|VLCT|KZW|WEL.STEL|court.terme|Kurzzeitwert)"
    r"[^0-9]{0,30}?(\d+[,.]?\d*)\s*(mg/m[³3]|ppm|mg/L|µg/m[³3])", re.I)
_RE_PEAU    = re.compile(r"\b(?:skin|peau|cutané|dermique|haut|piel|transdermal|voie cutanée)\b", re.I)
_RE_SVHC    = re.compile(r"\b(?:SVHC|substance extrêmement préoccupante|very high concern|article 59|liste candidate)\b", re.I)
_AMINOGLYCOSIDES = {"kanamycin","kanamycine","gentamicin","gentamicine","streptomycin",
    "streptomycine","neomycin","néomycin","tobramycin","amikacin","aminoglycoside","ototoxiqu"}
_H_TO_CMR = {"H350":("C","1B"),"H351":("C","2"),"H340":("M","1B"),"H341":("M","2"),
             "H360":("R","1B"),"H361":("R","2")}


def extract_with_regex(text: str, filename: str = "") -> dict:
    m = _RE_PRODUIT.search(text)
    nom = m.group(1).strip() if m else Path(filename).stem
    h_all   = list(dict.fromkeys(_RE_H.findall(text)))
    h_codes = [h for h in h_all if h.startswith("H")]
    euh     = [h for h in h_all if h.startswith("EUH")]
    p_codes = list(dict.fromkeys(_RE_P.findall(text)))
    cas_list = list(dict.fromkeys(_RE_CAS.findall(text)))
    ce_list  = list(dict.fromkeys(_RE_CE.findall(text)))
    def _pf(s):
        try: return float(str(s).replace(",","."))
        except: return None
    vlep_8h_v = vlep_8h_u = None
    m = _RE_VLEP_8H.search(text)
    if m: vlep_8h_v, vlep_8h_u = _pf(m.group(1)), m.group(2).replace("3","³")
    vlep_ct_v = vlep_ct_u = None
    m = _RE_VLEP_CT.search(text)
    if m: vlep_ct_v, vlep_ct_u = _pf(m.group(1)), m.group(2).replace("3","³")
    cmr_c = cmr_m = cmr_r = None
    for h in h_codes:
        if h in _H_TO_CMR:
            typ, val = _H_TO_CMR[h]
            if typ=="C" and not cmr_c: cmr_c=val
            elif typ=="M" and not cmr_m: cmr_m=val
            elif typ=="R" and not cmr_r: cmr_r=val
    tl = text.lower()
    return {
        "_source": "regex", "nom_produit": nom, "fournisseur": None,
        "reference_produit": None, "date_revision": None, "type_document": "substance",
        "substances": [{
            "nom_usage": nom, "numero_ce": ce_list[0] if ce_list else None,
            "numero_cas": cas_list[0] if cas_list else None, "nom_substance": nom,
            "signe_concentration": "=", "valeur": 100,
            "valeur_min": None, "valeur_max": None, "unite": "%",
            "mention_peau":           "Oui" if _RE_PEAU.search(text) else "Non",
            "ototoxique":             "Oui" if any(w in tl for w in _AMINOGLYCOSIDES) else "Non",
            "sensibilisation_cutanee":"Oui" if re.search(r"\b(H317|Skin Sens)\b", text, re.I) else "Non",
            "sensibilisation_resp":   "Oui" if re.search(r"\b(H334|Resp\.? Sens)\b", text, re.I) else "Non",
            "cmr_c_val1": cmr_c, "cmr_c_val2": None,
            "cmr_m_val1": cmr_m, "cmr_m_val2": None,
            "cmr_r_val1": cmr_r, "cmr_r_val2": None,
            "vlep_1_8h_valeur": vlep_8h_v, "vlep_1_8h_unite": vlep_8h_u, "vlep_1_8h_nature": None, "vlep_1_8h_date": None,
            "vlep_1_ct_valeur": vlep_ct_v, "vlep_1_ct_unite": vlep_ct_u, "vlep_1_ct_nature": None, "vlep_1_ct_date": None,
            "svhc": "Oui" if _RE_SVHC.search(text) else "Non",
            "restriction": "Non", "autorisation": "Non",
            "mentions_h": h_codes, "mentions_euh": euh, "conseils_p": p_codes,
        }],
    }


# ══════════════════════════════════════════════════════════════════════════════
# MAPPING → COLONNES SEIRICH COMPOSITION
# ══════════════════════════════════════════════════════════════════════════════
def yn(v) -> str:
    if v is None: return "Non"
    return "Oui" if str(v).lower() in ("oui","yes","true","1") else "Non"


def build_seirich_row(nom_produit: str, s: dict) -> dict:
    row = {
        1: nom_produit or s.get("nom_usage"),
        2: s.get("nom_usage"),
        3: s.get("numero_ce"),
        4: s.get("numero_cas"),
        5: s.get("nom_substance"),
        6: s.get("signe_concentration"),
        7: s.get("valeur"),
        8: s.get("valeur_min"),
        9: s.get("valeur_max"),
        10: s.get("unite", "%"),
        11: yn(s.get("mention_peau")),
        12: yn(s.get("ototoxique")),
        13: yn(s.get("sensibilisation_cutanee")),
        14: yn(s.get("sensibilisation_resp")),
        15: s.get("cmr_c_val1"), 16: None, 17: s.get("cmr_c_val2"), 18: None,
        19: s.get("cmr_m_val1"), 20: None, 21: s.get("cmr_m_val2"), 22: None,
        23: s.get("cmr_r_val1"), 24: None, 25: s.get("cmr_r_val2"), 26: None,
        27: s.get("vlep_1_8h_valeur"), 28: s.get("vlep_1_8h_unite"),
        29: s.get("vlep_1_8h_nature"), 30: s.get("vlep_1_8h_date"),
        31: "Oui" if s.get("vlep_1_8h_valeur") else None,
        32: s.get("vlep_1_ct_valeur"), 33: s.get("vlep_1_ct_unite"),
        34: s.get("vlep_1_ct_nature"), 35: s.get("vlep_1_ct_date"),
        36: "Oui" if s.get("vlep_1_ct_valeur") else None,
        67: yn(s.get("svhc")), 69: yn(s.get("restriction")), 71: yn(s.get("autorisation")),
    }
    h_all = list(s.get("mentions_h", [])) + list(s.get("mentions_euh", []))
    for i, c in enumerate(h_all[:20]): row[75 + i] = c
    for i, c in enumerate(s.get("conseils_p", [])[:20]): row[95 + i] = c
    return row


def map_extraction_to_rows(result: dict) -> list:
    nom = result.get("nom_produit", "")
    substances = result.get("substances", [])
    if not substances:
        return [build_seirich_row(nom, {})]
    return [build_seirich_row(nom, s) for s in substances]


# ══════════════════════════════════════════════════════════════════════════════
# PIPELINE PRINCIPAL
# ══════════════════════════════════════════════════════════════════════════════
def process_pdf(pdf_source, provider: str = "regex", api_key: str = "",
                model: str = "", max_chars: int = 70000, filename: str = "") -> dict:
    try:
        text = extract_pdf_text(pdf_source, max_chars=max_chars)
    except Exception as e:
        return {"_filename": filename, "_error": f"Extraction PDF impossible: {e}",
                "nom_produit": Path(filename).stem, "substances": [], "_source": "error"}
    if provider == "groq" and api_key:
        result = extract_with_groq(text, api_key=api_key, model=model or "llama-3.3-70b-versatile")
        if "_error" in result:
            fallback = extract_with_regex(text, filename)
            fallback["_warning"] = f"Fallback regex (erreur Groq: {result['_error'][:60]})"
            fallback["_filename"] = filename
            return fallback
    else:
        result = extract_with_regex(text, filename)
    result["_filename"] = filename
    return result
