"""
extractor_produit.py
Extraction FDS → onglet Produit du tableau SEIRICH Complet.
Basé sur le code original Produit (Groq + pdfplumber).
Adapté pour Streamlit : accepte des bytes PDF au lieu d'un chemin fichier.
"""

import io
import re
import json
import time

import pdfplumber

# ═══════════════════════════════════════════════════════════════
# MAPPING COLONNES PRODUIT (vérifié sur Tableau_type_SEIRICH_Complet.xlsx)
# ═══════════════════════════════════════════════════════════════
COL_PRODUIT = {
    "NOM": 1, "NOM_USAGE": 2, "UFI": 3,
    "FOURN_NOM": 4, "FOURN_ADR1": 5, "FOURN_ADR2": 6,
    "FOURN_ADR3": 7, "FOURN_ADR4": 8,
    "CLASSE_USAGE": 9, "FDS_DISPO": 10, "DATE_FDS": 11,
    "STATUT": 12, "DATE_ARR": 13, "DATE_FIN_U": 14, "DATE_FIN_P": 15,
    "PICTO_1": 16, "PICTO_2": 17, "PICTO_3": 18, "PICTO_4": 19, "PICTO_5": 20,
    "PRES_MENTION": 21, "EUH208": 22, "EUH210": 23,
    "MENTION_1": 24,          # Col 24 = code mention 1, +1=texte, +2=classe, +3=catégorie
    "PRES_CONSEIL": 104,
    "CONSEIL_1": 105,         # Col 105 = code conseil 1, +1=texte
    "AVERT": 145, "ETAT": 146, "COMBUST": 147,
    "ECLAIR_S": 148, "ECLAIR_V": 149, "ECLAIR_U": 150, "ECLAIR_DISPO": 151,
    "TYPE_PHASE1": 152,
    "VAP_S": 153, "VAP_V": 154, "VAP_U": 155,
    "VAP_T_V": 156, "VAP_T_U": 157, "VAP_DISPO": 158,
    "EBULL_S": 159, "EBULL_V": 160, "EBULL_U": 161, "EBULL_DISPO": 162,
    "TYPE_PHASE2": 163, "COMMENT": 164,
}

HEADER_ROW_PRODUIT = 5   # ligne d'en-têtes dans le template
DATA_START_PRODUIT = 6   # première ligne de données

# ═══════════════════════════════════════════════════════════════
# VALEURS AUTORISÉES SEIRICH
# ═══════════════════════════════════════════════════════════════
ETATS_PHYSIQUES = [
    "Gaz", "Poudre fine (farine, ciment, sucre glace...)",
    "Granulés, pastilles, copeaux et solides peu friables",
    "Poudre ou grains (sucre cristallisé...)", "Poudre nanométrique",
    "Liquide", "Liquide visqueux et pâte",
]
TYPES_PHASE = [
    "Le produit est à base exclusivement aqueuse",
    "Le produit est un mélange eau/solvant",
    "Le produit est à base solvant", "Je ne sais pas",
]
PICTOGRAMMES = ["SGH01","SGH02","SGH03","SGH04","SGH05",
                "SGH06","SGH07","SGH08","SGH09"]
MENTIONS_VALIDES = [
    "EUH001","EUH006","EUH014","EUH018","EUH019","EUH029","EUH031","EUH032",
    "EUH044","EUH059","EUH066","EUH070","EUH071","EUH201","EUH201A","EUH202",
    "EUH203","EUH204","EUH205","EUH206","EUH207","EUH208","EUH209","EUH209A",
    "EUH210","EUH211","EUH212","EUH380","EUH381","EUH401",
    "H200","H201","H202","H203","H204","H205","H206","H207","H208",
    "H220","H221","H222","H223","H224","H225","H226","H227","H228",
    "H229","H230","H231","H232","H240","H241","H242",
    "H250","H251","H252","H260","H261",
    "H270","H271","H272","H280","H281","H290",
    "H300","H301","H302","H303","H304","H305",
    "H310","H311","H312","H313","H314","H315","H316","H317","H318","H319","H320",
    "H330","H331","H332","H333","H334","H335","H336",
    "H340","H341","H350","H350i","H351",
    "H360","H360D","H360Df","H360F","H360FD","H360Fd",
    "H361","H361d","H361f","H361fd","H362",
    "H370","H371","H372","H373",
    "H400","H401","H402","H410","H411","H412","H413","H420",
]
CLASSES_VALIDES = [
    "Aérosols","Cancérogénicité","Corrosion /irritation cutanée",
    "Danger par aspiration","Dangereux pour la couche d'ozone",
    "Dangers pour le milieu aquatique - Danger aigu",
    "Dangers pour le milieu aquatique - Danger chronique",
    "Explosibles","Explosibles désensibilisés",
    "Gaz comburants","Gaz inflammables","Gaz sous pression",
    "Liquides comburants","Liquides inflammables","Liquides pyrophoriques",
    "Lésions oculaires graves/irritation oculaire",
    "Matières solides comburants","Matières solides inflammables",
    "Matières solides pyrophoriques",
    "Mutagénicité sur les cellules germinales","Peroxydes organiques",
    "Sensibilisation cutanée","Sensibilisation respiratoire",
    "Substances et mélanges auto-échauffants","Substances et mélanges autoréactifs",
    "Substances et mélanges qui, au contact de l'eau, dégagent des gaz inflammables",
    "Substances ou mélanges corrosifs pour les métaux",
    "Toxicité aiguë (par inhalation)","Toxicité aiguë (par voie cutanée)",
    "Toxicité aiguë (par voie orale)","Toxicité pour la reproduction",
    "Toxicité spécifique pour certains organes cibles - Exposition répétée",
    "Toxicité spécifique pour certains organes cibles - Exposition unique",
]
CATEGORIES_VALIDES = [
    "1","1.1","1.2","1.3","1.4","1.5","1.6","1A","1B","1C",
    "2","2B","3","3-Effets narcotiques","3-Irritation des voies respiratoires",
    "4","5","A","B","C","D","E","Explosibles instables","F","G",
    "Gaz chimiquement instable A","Gaz chimiquement instable B",
    "Gaz comprimé","Gaz dissous","Gaz liquéfié","Gaz liquéfié réfrigéré",
    "Gaz pyrophorique","PBT","PMT",
    "Supplémentaire - effets sur ou via l'allaitement","vPvB","vPvM",
]
CONSEILS_VALIDES = [
    "P101","P102","P103","P201","P202","P210","P211","P212","P220","P221",
    "P222","P223","P230","P231","P231+P232","P232","P233","P234","P235",
    "P235+P410","P240","P241","P242","P243","P244","P250","P251","P260",
    "P261","P262","P263","P264","P270","P271","P272","P273","P280","P281",
    "P282","P283","P284","P285","P301","P301+P310","P301+P312",
    "P301+P330+P331","P302","P302+P334","P302+P335+P334","P302+P350",
    "P302+P352","P303","P303+P361+P353","P304","P304+P340","P304+P341",
    "P305","P305+P351+P338","P306","P306+P360","P307","P307+P311","P308",
    "P308+P311","P308+P313","P309","P309+P311","P310","P311","P312","P313",
    "P314","P315","P320","P321","P322","P330","P331","P332","P332+P313",
    "P333","P333+P313","P334","P335","P335+P334","P336","P336+P315","P337",
    "P337+P313","P338","P340","P341","P342","P342+P311","P350","P351","P352",
    "P353","P360","P361","P361+P364","P362","P362+P364","P363","P364","P370",
    "P370+P372+P380+P373","P370+P376","P370+P378","P370+P380",
    "P370+P380+P375","P370+P380+P375+P378","P371","P371+P380+P375","P372",
    "P373","P374","P375","P376","P377","P378","P380","P381","P390","P391",
    "P401","P402","P402+P404","P403","P403+P233","P403+P235","P404","P405",
    "P406","P407","P410","P410+P403","P410+P412","P411","P411+P235","P412",
    "P413","P420","P422","P501","P502","P503",
]
AVERT_VALIDES   = ["Attention", "Danger", "Pas de mention d'avertissement"]
COMBUST_VALIDES = ["Combustible", "Incombustible", "Je ne sais pas"]
EUH208_VALIDES  = ["OUI", "NON", "JE NE SAIS PAS"]
EUH210_VALIDES  = [
    "Q1 : OUI","Q1 : NON - Q2 : OUI","Q1 : NON - Q2 : NON",
    "Q1 : NON - Q2 : JE NE SAIS PAS","Q1 : JE NE SAIS PAS"
]
SIGNES_VALIDES  = [">","=","<","≥","≤","[...]"]
UNITES_T        = ["°C","°F","°K"]
UNITES_P        = ["Pa","bar","atm","mm Hg","kPa","hPa"]

# Déduction des pictogrammes depuis les codes H
H_TO_SGH = {
    "H200":"SGH01","H201":"SGH01","H202":"SGH01","H203":"SGH01","H204":"SGH01","H205":"SGH01",
    "H220":"SGH02","H221":"SGH02","H222":"SGH02","H223":"SGH02","H224":"SGH02","H225":"SGH02",
    "H226":"SGH02","H228":"SGH02","H240":"SGH02","H241":"SGH02","H242":"SGH02",
    "H250":"SGH02","H251":"SGH02","H252":"SGH02","H260":"SGH02","H261":"SGH02",
    "H270":"SGH03","H271":"SGH03","H272":"SGH03",
    "H280":"SGH04","H281":"SGH04",
    "H290":"SGH05","H314":"SGH05","H318":"SGH05",
    "H300":"SGH06","H301":"SGH06","H310":"SGH06","H311":"SGH06","H330":"SGH06","H331":"SGH06",
    "H302":"SGH07","H303":"SGH07","H312":"SGH07","H313":"SGH07",
    "H332":"SGH07","H333":"SGH07","H315":"SGH07","H317":"SGH07",
    "H319":"SGH07","H335":"SGH07","H336":"SGH07",
    "H304":"SGH08","H334":"SGH08",
    "H340":"SGH08","H341":"SGH08","H350":"SGH08","H350i":"SGH08","H351":"SGH08",
    "H360":"SGH08","H360D":"SGH08","H360Df":"SGH08","H360F":"SGH08",
    "H360FD":"SGH08","H360Fd":"SGH08",
    "H361":"SGH08","H361d":"SGH08","H361f":"SGH08","H361fd":"SGH08",
    "H362":"SGH08","H370":"SGH08","H371":"SGH08","H372":"SGH08","H373":"SGH08",
    "H400":"SGH09","H410":"SGH09","H411":"SGH09",
    "H412":"SGH09","H413":"SGH09","H420":"SGH09",
}

# ═══════════════════════════════════════════════════════════════
# PROMPT GROQ
# ═══════════════════════════════════════════════════════════════
PROMPT_PRODUIT = f"""Tu es un expert en fiches de données de sécurité (FDS) chimiques conformes au règlement REACH.

Extrais toutes les informations de cette FDS et retourne UNIQUEMENT un JSON valide, sans texte avant ni après, sans balises ```.

RÈGLES :
1. Utilise UNIQUEMENT les valeurs autorisées pour chaque champ
2. Si une valeur n'est pas dans la liste autorisée → mets-la dans commentaires_supplementaires
3. Si une info est absente → null
4. Nom du produit : cherche "Nom du produit", "Nom commercial", "Identificateur de produit", "Dénomination", "Désignation", "Trade name", "Product name", "Handelsname", "Produktname", "Nombre del producto", "Nome del prodotto"
5. Fournisseur : cherche "Société", "Fournisseur", "Fabricant", "Manufacturer", "Supplier", "Hersteller", "Company"
6. Pictogrammes : déduis-les TOUJOURS depuis les codes H selon CLP si les images ne sont pas lisibles
7. Tout ce qui ne rentre pas → commentaires_supplementaires

VALEURS AUTORISÉES :
- Etats physiques : {json.dumps(ETATS_PHYSIQUES, ensure_ascii=False)}
- Types de phase : {json.dumps(TYPES_PHASE, ensure_ascii=False)}
- Pictogrammes : {json.dumps(PICTOGRAMMES, ensure_ascii=False)}
- Mentions H/EUH : {json.dumps(MENTIONS_VALIDES, ensure_ascii=False)}
- Classes de danger : {json.dumps(CLASSES_VALIDES, ensure_ascii=False)}
- Catégories : {json.dumps(CATEGORIES_VALIDES, ensure_ascii=False)}
- Conseils P : {json.dumps(CONSEILS_VALIDES, ensure_ascii=False)}
- Avertissement : {json.dumps(AVERT_VALIDES, ensure_ascii=False)}
- Combustibilité : {json.dumps(COMBUST_VALIDES, ensure_ascii=False)}
- EUH208 : {json.dumps(EUH208_VALIDES, ensure_ascii=False)}
- EUH210 : {json.dumps(EUH210_VALIDES, ensure_ascii=False)}
- Signes : {json.dumps(SIGNES_VALIDES, ensure_ascii=False)}
- Unités température : {json.dumps(UNITES_T, ensure_ascii=False)}
- Unités pression : {json.dumps(UNITES_P, ensure_ascii=False)}

JSON ATTENDU (retourner ce JSON et RIEN d'autre) :
{{
  "nom": "Nom complet du produit chimique",
  "ufi": null,
  "fournisseur_nom": null,
  "fournisseur_adr1": null,
  "fournisseur_adr2": null,
  "fournisseur_adr3": null,
  "telephone_urgence": null,
  "date_revision": null,
  "avertissement": null,
  "pictogrammes": [],
  "presence_mentions_h": "NON",
  "euh208": "NON",
  "euh210": null,
  "mentions_h": [{{"code": "H225", "texte": "Texte officiel complet", "classe": "valeur autorisée", "categorie": "valeur autorisée"}}],
  "presence_conseils_p": "NON",
  "conseils_p": [{{"code": "P210", "texte": "Texte complet tel qu'écrit dans la FDS"}}],
  "etat_physique": null,
  "type_phase": null,
  "combustibilite": null,
  "point_eclair_signe": null,
  "point_eclair_valeur": null,
  "point_eclair_unite": null,
  "point_eclair_dispo": "NON",
  "tension_vapeur_signe": null,
  "tension_vapeur_valeur": null,
  "tension_vapeur_unite": null,
  "tension_vapeur_dispo": "NON",
  "temp_ebullition_signe": null,
  "temp_ebullition_valeur": null,
  "temp_ebullition_unite": null,
  "temp_ebullition_dispo": "NON",
  "commentaires_epi": null,
  "commentaires_stockage": null,
  "commentaires_transport": null,
  "commentaires_supplementaires": null
}}

TEXTE DE LA FDS :
"""

# ═══════════════════════════════════════════════════════════════
# LECTURE PDF (bytes)
# ═══════════════════════════════════════════════════════════════
def lire_pdf_bytes(pdf_bytes: bytes, max_chars: int = 12000) -> str:
    """Extrait le texte d'un PDF donné en bytes."""
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            texte = "\n".join(p.extract_text() or "" for p in pdf.pages)
        return texte[:max_chars]
    except Exception as e:
        return ""


# ═══════════════════════════════════════════════════════════════
# EXTRACTION VIA GROQ
# ═══════════════════════════════════════════════════════════════
def extraire_via_groq_produit(texte: str, api_key: str, model: str = "llama-3.3-70b-versatile") -> dict:
    """Appelle Groq pour extraire les données d'une FDS → onglet Produit."""
    try:
        from groq import Groq
    except ImportError:
        return {"_error": "groq non installé : pip install groq"}

    client = Groq(api_key=api_key)
    for tentative in range(3):
        try:
            response = client.chat.completions.create(
                model=model,
                max_tokens=3500,
                temperature=0,
                messages=[{"role": "user", "content": PROMPT_PRODUIT + texte}]
            )
            contenu = response.choices[0].message.content.strip()
            contenu = re.sub(r"^```(?:json)?\s*", "", contenu, flags=re.MULTILINE)
            contenu = re.sub(r"\s*```$", "", contenu, flags=re.MULTILINE)
            idx = contenu.find("{")
            if idx > 0:
                contenu = contenu[idx:]
            return json.loads(contenu.strip())
        except json.JSONDecodeError:
            time.sleep(2)
        except Exception as e:
            err = str(e)
            if "rate" in err.lower() or "429" in err:
                time.sleep(60)
            else:
                time.sleep(5)
    return {"_error": "Extraction Groq échouée après 3 tentatives"}


# ═══════════════════════════════════════════════════════════════
# HELPERS VALIDATION
# ═══════════════════════════════════════════════════════════════
def _D(v):
    """Valeur par défaut : '-' si None ou vide."""
    if v is None or str(v).strip() == "":
        return "-"
    return str(v)


def _deduire_pictos(mentions_h: list, pictos_ia: list) -> list:
    """Déduit les pictogrammes depuis les codes H si l'IA ne les a pas fournis."""
    valides = [p for p in (pictos_ia or []) if p in PICTOGRAMMES]
    if not valides:
        sgh_set = set()
        for mh in mentions_h:
            code = mh.get("code", "")
            base = re.sub(r"[a-zA-Z]+$", "", code)
            sgh = H_TO_SGH.get(code) or H_TO_SGH.get(base)
            if sgh:
                sgh_set.add(sgh)
        valides = sorted(list(sgh_set))
    return sorted(valides)


def _valider_mention(mh: dict):
    code = (mh.get("code") or "").strip()
    if code in MENTIONS_VALIDES:
        return {"code": code, "texte": mh.get("texte") or "-",
                "classe": mh.get("classe") or "-",
                "categ": mh.get("categorie") or mh.get("categ") or "-"}, None
    return None, code or None


def _valider_conseil(cp: dict):
    code = (cp.get("code") or "").strip()
    if code in CONSEILS_VALIDES:
        return {"code": code, "texte": cp.get("texte") or "-"}, None
    return None, code or None


# ═══════════════════════════════════════════════════════════════
# PIPELINE PRINCIPAL : PDF bytes → données validées
# ═══════════════════════════════════════════════════════════════
def extraire_produit(pdf_bytes: bytes, api_key: str, model: str = "llama-3.3-70b-versatile",
                     filename: str = "") -> dict:
    """
    Pipeline complet pour un PDF → données Produit SEIRICH.
    Retourne un dict avec _filename, _source, et toutes les données extraites.
    """
    texte = lire_pdf_bytes(pdf_bytes)
    if not texte.strip():
        return {"_filename": filename, "_error": "PDF vide ou non lisible"}

    if not api_key:
        return {"_filename": filename, "_error": "Clé API Groq manquante"}

    data = extraire_via_groq_produit(texte, api_key, model)
    if "_error" in data:
        data["_filename"] = filename
        return data

    data["_filename"] = filename
    data["_source"] = f"groq/{model}"
    return data


# ═══════════════════════════════════════════════════════════════
# CONSTRUCTION DU DICT DE LIGNE EXCEL
# ═══════════════════════════════════════════════════════════════
def preparer_ligne_produit(d: dict) -> dict:
    """
    À partir du dict brut retourné par Groq, construit un dict
    {colonne_int: valeur} prêt à être écrit dans la feuille Produit.
    """
    row = {}

    mentions_valides, mentions_invalides = [], []
    for mh in (d.get("mentions_h") or []):
        mv, mi = _valider_mention(mh)
        if mv:
            mentions_valides.append(mv)
        if mi:
            mentions_invalides.append(f"Mention non reconnue: {mi}")

    conseils_valides, conseils_invalides = [], []
    for cp in (d.get("conseils_p") or []):
        cv, ci = _valider_conseil(cp)
        if cv:
            conseils_valides.append(cv)
        if ci:
            conseils_invalides.append(f"Conseil non reconnu: {ci}")

    pictos = _deduire_pictos(mentions_valides, d.get("pictogrammes") or [])
    pictos_inconnus = [p for p in (d.get("pictogrammes") or []) if p not in PICTOGRAMMES]

    # Identification
    row[COL_PRODUIT["NOM"]]         = _D(d.get("nom"))
    row[COL_PRODUIT["NOM_USAGE"]]   = "-"
    row[COL_PRODUIT["UFI"]]         = _D(d.get("ufi"))
    row[COL_PRODUIT["FOURN_NOM"]]   = _D(d.get("fournisseur_nom"))
    row[COL_PRODUIT["FOURN_ADR1"]]  = _D(d.get("fournisseur_adr1"))
    row[COL_PRODUIT["FOURN_ADR2"]]  = _D(d.get("fournisseur_adr2"))
    row[COL_PRODUIT["FOURN_ADR3"]]  = _D(d.get("fournisseur_adr3"))
    row[COL_PRODUIT["FOURN_ADR4"]]  = "-"
    row[COL_PRODUIT["CLASSE_USAGE"]] = "-"
    row[COL_PRODUIT["FDS_DISPO"]]   = "OUI"
    row[COL_PRODUIT["DATE_FDS"]]    = _D(d.get("date_revision"))
    row[COL_PRODUIT["STATUT"]]      = "-"
    row[COL_PRODUIT["DATE_ARR"]]    = "-"
    row[COL_PRODUIT["DATE_FIN_U"]]  = "-"
    row[COL_PRODUIT["DATE_FIN_P"]]  = "-"

    # Pictogrammes (max 5)
    for k in range(5):
        row[COL_PRODUIT["PICTO_1"] + k] = pictos[k] if k < len(pictos) else "-"

    # Mentions H
    row[COL_PRODUIT["PRES_MENTION"]] = "OUI" if mentions_valides else "NON"
    row[COL_PRODUIT["EUH208"]]       = _D(d.get("euh208"))
    row[COL_PRODUIT["EUH210"]]       = _D(d.get("euh210"))

    for k, mh in enumerate(mentions_valides[:20]):
        base = COL_PRODUIT["MENTION_1"] + k * 4
        row[base]     = mh["code"]
        row[base + 1] = mh["texte"]
        row[base + 2] = mh["classe"]
        row[base + 3] = mh["categ"]
    for k in range(len(mentions_valides), 20):
        base = COL_PRODUIT["MENTION_1"] + k * 4
        row[base] = "-"; row[base+1] = "-"; row[base+2] = "-"; row[base+3] = "-"

    # Conseils P
    row[COL_PRODUIT["PRES_CONSEIL"]] = "OUI" if conseils_valides else "NON"
    for k, cp in enumerate(conseils_valides[:20]):
        base = COL_PRODUIT["CONSEIL_1"] + k * 2
        row[base] = cp["code"]; row[base + 1] = cp["texte"]
    for k in range(len(conseils_valides), 20):
        base = COL_PRODUIT["CONSEIL_1"] + k * 2
        row[base] = "-"; row[base + 1] = "-"

    # Propriétés physiques
    row[COL_PRODUIT["AVERT"]]        = _D(d.get("avertissement"))
    row[COL_PRODUIT["ETAT"]]         = _D(d.get("etat_physique"))
    row[COL_PRODUIT["COMBUST"]]      = _D(d.get("combustibilite"))
    row[COL_PRODUIT["ECLAIR_S"]]     = _D(d.get("point_eclair_signe"))
    row[COL_PRODUIT["ECLAIR_V"]]     = _D(d.get("point_eclair_valeur"))
    row[COL_PRODUIT["ECLAIR_U"]]     = _D(d.get("point_eclair_unite") or "°C")
    row[COL_PRODUIT["ECLAIR_DISPO"]] = _D(d.get("point_eclair_dispo"))
    row[COL_PRODUIT["TYPE_PHASE1"]]  = _D(d.get("type_phase"))
    row[COL_PRODUIT["VAP_S"]]        = _D(d.get("tension_vapeur_signe"))
    row[COL_PRODUIT["VAP_V"]]        = _D(d.get("tension_vapeur_valeur"))
    row[COL_PRODUIT["VAP_U"]]        = _D(d.get("tension_vapeur_unite") or "hPa")
    row[COL_PRODUIT["VAP_T_V"]]      = "-"
    row[COL_PRODUIT["VAP_T_U"]]      = "-"
    row[COL_PRODUIT["VAP_DISPO"]]    = _D(d.get("tension_vapeur_dispo"))
    row[COL_PRODUIT["EBULL_S"]]      = _D(d.get("temp_ebullition_signe"))
    row[COL_PRODUIT["EBULL_V"]]      = _D(d.get("temp_ebullition_valeur"))
    row[COL_PRODUIT["EBULL_U"]]      = _D(d.get("temp_ebullition_unite") or "°C")
    row[COL_PRODUIT["EBULL_DISPO"]]  = _D(d.get("temp_ebullition_dispo"))
    row[COL_PRODUIT["TYPE_PHASE2"]]  = _D(d.get("type_phase"))

    # Commentaires consolidés
    parties = []
    for k, label in [
        ("commentaires_epi", None),
        ("commentaires_stockage", "Stockage"),
        ("commentaires_transport", "Transport"),
    ]:
        v = _D(d.get(k))
        if v != "-":
            parties.append(f"{label}: {v}" if label else v)
    if d.get("telephone_urgence"):
        parties.append(f"Tel urgence: {d['telephone_urgence']}")
    parties.extend(mentions_invalides)
    parties.extend(conseils_invalides)
    if pictos_inconnus:
        parties.append(f"Pictos inconnus: {', '.join(pictos_inconnus)}")
    if d.get("commentaires_supplementaires"):
        parties.append(f"Infos sup: {d['commentaires_supplementaires']}")
    row[COL_PRODUIT["COMMENT"]] = " || ".join(parties) if parties else "-"

    return row
