"""
excel_builder.py — Génère le fichier SEIRICH Complet (.xlsx)
Écrit les 3 onglets : Produit, Substance, Composition
dans le template Tableau_type_SEIRICH_Complet.xlsx
"""

import io
import os
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from extractor_produit import COL_PRODUIT, DATA_START_PRODUIT
from extractor_substance import COL_SUBSTANCE, DATA_START_SUBSTANCE

# ── Styles ───────────────────────────────────────────────────────────────────
_FONT  = Font(name="Arial", size=9)
_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=False)
_SIDE  = Side(border_style="thin", color="AAAAAA")
_BDR   = Border(left=_SIDE, right=_SIDE, top=_SIDE, bottom=_SIDE)

# Couleurs par zone (Composition)
_C_IDENT   = PatternFill("solid", fgColor="DCE6F1")
_C_CONC    = PatternFill("solid", fgColor="FFFFFF")
_C_MENTION = PatternFill("solid", fgColor="FFFF99")
_C_CMR     = PatternFill("solid", fgColor="FFD7D7")
_C_VLEP    = PatternFill("solid", fgColor="E2EFDA")
_C_REACH   = PatternFill("solid", fgColor="F2F2F2")
_C_H       = PatternFill("solid", fgColor="FDEBD0")
_C_P       = PatternFill("solid", fgColor="EBF5FB")
_C_WHITE   = PatternFill("solid", fgColor="FFFFFF")

# Template par défaut (chemin dans le dossier de l'app)
_DEFAULT_TEMPLATE = os.path.join(os.path.dirname(__file__), "Tableau_type_SEIRICH_Complet.xlsx")
_UPLOADED_TEMPLATE = "/mnt/user-data/uploads/Tableau_type_SEIRICH_Complet.xlsx"


def _get_fill_composition(col: int) -> PatternFill:
    if col <= 5:   return _C_IDENT
    if col <= 10:  return _C_CONC
    if col <= 14:  return _C_MENTION
    if col <= 26:  return _C_CMR
    if col <= 66:  return _C_VLEP
    if col <= 74:  return _C_REACH
    if col <= 94:  return _C_H
    if col <= 114: return _C_P
    return _C_WHITE


def _load_template(template_bytes: bytes = None) -> object:
    """Charge le template SEIRICH Complet depuis bytes ou fichier local."""
    if template_bytes:
        wb = load_workbook(io.BytesIO(template_bytes))
    elif os.path.exists(_UPLOADED_TEMPLATE):
        wb = load_workbook(_UPLOADED_TEMPLATE)
    elif os.path.exists(_DEFAULT_TEMPLATE):
        wb = load_workbook(_DEFAULT_TEMPLATE)
    else:
        raise FileNotFoundError(
            "Template SEIRICH Complet introuvable. "
            "Chargez 'Tableau_type_SEIRICH_Complet.xlsx' via la sidebar."
        )
    # Supprimer les images pour éviter les erreurs PIL
    for sheet in wb.worksheets:
        sheet._images = []
    return wb


def _find_next_row(ws, start_row: int, key_col: int = 1) -> int:
    """Trouve la première ligne vide à partir de start_row."""
    row = start_row
    while ws.cell(row=row, column=key_col).value is not None:
        row += 1
    return row


def _write_row(ws, row_num: int, row_data: dict, max_col: int = None):
    """Écrit un dict {col_int: valeur} dans la feuille à la ligne row_num."""
    for col_idx, val in row_data.items():
        if isinstance(col_idx, int):
            if max_col and col_idx > max_col:
                continue
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.font  = _FONT
            cell.alignment = _ALIGN


# ═══════════════════════════════════════════════════════════════
# ÉCRITURE ONGLET PRODUIT
# ═══════════════════════════════════════════════════════════════
def _write_produit(ws, produit_rows: list):
    """Écrit toutes les lignes Produit dans la feuille."""
    for row_data in produit_rows:
        r = _find_next_row(ws, DATA_START_PRODUIT, key_col=1)
        # Écrire toutes les colonnes jusqu'à la 164
        for col_idx in range(1, 165):
            val = row_data.get(col_idx)
            cell = ws.cell(row=r, column=col_idx, value=val)
            cell.font = _FONT
            cell.alignment = _ALIGN


# ═══════════════════════════════════════════════════════════════
# ÉCRITURE ONGLET SUBSTANCE
# ═══════════════════════════════════════════════════════════════
def _write_substance(ws, substance_results: list):
    """Écrit toutes les lignes Substance dans la feuille."""
    for d in substance_results:
        if "_error" in d:
            continue
        r = _find_next_row(ws, DATA_START_SUBSTANCE, key_col=1)
        for key, col_idx in COL_SUBSTANCE.items():
            val = d.get(key)
            if val == "-":
                val = None
            cell = ws.cell(row=r, column=col_idx, value=val)
            cell.font = _FONT
            cell.alignment = _ALIGN


# ═══════════════════════════════════════════════════════════════
# ÉCRITURE ONGLET COMPOSITION
# ═══════════════════════════════════════════════════════════════
def _write_composition(ws, composition_rows: list):
    """Écrit toutes les lignes Composition dans la feuille avec couleurs SEIRICH."""
    DATA_START = 6  # données à partir de la ligne 6
    for i, row_data in enumerate(composition_rows):
        r = _find_next_row(ws, DATA_START, key_col=1)
        for col_idx in range(1, 115):
            val = row_data.get(col_idx)
            cell = ws.cell(row=r, column=col_idx, value=val)
            cell.font      = _FONT
            cell.alignment = _ALIGN
            cell.border    = _BDR
            cell.fill      = _get_fill_composition(col_idx)


# ═══════════════════════════════════════════════════════════════
# CONSTRUCTION EXCEL COMPLET (3 onglets)
# ═══════════════════════════════════════════════════════════════
def build_excel_complet(
    produit_rows: list,
    composition_rows: list,
    substance_results: list,
    template_bytes: bytes = None,
) -> bytes:
    """
    Construit le fichier SEIRICH Complet avec les 3 onglets remplis.

    Args:
        produit_rows       : liste de dicts {col_int: valeur} pour l'onglet Produit
        composition_rows   : liste de dicts {col_int: valeur} pour l'onglet Composition
        substance_results  : liste de dicts retournés par extraire_substance()
        template_bytes     : bytes du template xlsx (optionnel)

    Returns:
        bytes du fichier .xlsx
    """
    wb = _load_template(template_bytes)

    # ── Onglet Produit ─────────────────────────────────────────
    if "Produit" in wb.sheetnames and produit_rows:
        _write_produit(wb["Produit"], produit_rows)

    # ── Onglet Substance ───────────────────────────────────────
    if "Substance" in wb.sheetnames and substance_results:
        _write_substance(wb["Substance"], substance_results)

    # ── Onglet Composition ────────────────────────────────────
    if "Composition" in wb.sheetnames and composition_rows:
        _write_composition(wb["Composition"], composition_rows)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ═══════════════════════════════════════════════════════════════
# EXPORT PARTIEL (1 seul onglet) — utilisé pour les exports par tab
# ═══════════════════════════════════════════════════════════════
def build_excel_composition_only(composition_rows: list, template_bytes: bytes = None) -> bytes:
    """Export partiel : uniquement l'onglet Composition."""
    return build_excel_complet([], composition_rows, [], template_bytes)

def build_excel_produit_only(produit_rows: list, template_bytes: bytes = None) -> bytes:
    """Export partiel : uniquement l'onglet Produit."""
    return build_excel_complet(produit_rows, [], [], template_bytes)

def build_excel_substance_only(substance_results: list, template_bytes: bytes = None) -> bytes:
    """Export partiel : uniquement l'onglet Substance."""
    return build_excel_complet([], [], substance_results, template_bytes)


# Alias conservé pour compatibilité
def build_excel(composition_rows: list, template_bytes: bytes = None) -> bytes:
    return build_excel_composition_only(composition_rows, template_bytes)
