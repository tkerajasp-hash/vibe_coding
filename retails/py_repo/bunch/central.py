#!/usr/bin/env python3
"""
=============================================================================
  GÉNÉRATEUR D'ANALYSES — Guide Achat Véhicule
=============================================================================
  Lit votre fichier Excel existant et génère :
    1. Un dashboard HTML complet pour smartphone (graphiques interactifs)
    2. Des feuilles Excel enrichies : Comparatif, Recommandation, TCO

  Usage :
    python generer_analyses.py
    python generer_analyses.py --excel mon_fichier.xlsx

  Aucun scraping, aucun navigateur requis.
  Installation : pip install openpyxl
=============================================================================
"""

import argparse
import json
import sys
from datetime import datetime, date
from pathlib import Path
from collections import Counter

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

# ============================================================================
# CONFIG
# ============================================================================

EXCEL_FILE = "tke_guide_achat_vehicule.xlsx"

# Taux d'entretien annuel estimé par marque (€/an)
ENTRETIEN = {
    "Toyota": 600, "Lexus": 900, "Dacia": 400,
    "Hyundai": 600, "Kia": 600, "Honda": 650,
    "Mazda": 650, "Peugeot": 700, "Renault": 700,
    "default": 650,
}

# ============================================================================
# LECTURE DES DONNÉES EXCEL
# ============================================================================

def lire_donnees(filepath):
    wb = load_workbook(filepath, data_only=True)
    ws = wb["LA CENTRALE Données brutes"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        try:
            prix = row[6]
            c30  = row[10]
            if not isinstance(prix, (int, float)):
                continue
            if not isinstance(c30, (int, float)):
                # Recalculer si formule non évaluée
                c30 = int(prix * 0.65)

            cote_ref = row[14] if isinstance(row[14], (int, float)) else None
            ecart = None
            if cote_ref and isinstance(cote_ref, (int, float)) and cote_ref > 0:
                ecart = round((prix - cote_ref) / cote_ref * 100, 1)

            rows.append({
                "modele":    str(row[0] or ""),
                "marque":    str(row[1] or ""),
                "annee":     int(row[2]) if row[2] else 2023,
                "km":        int(row[3] or 0),
                "energie":   str(row[4] or "Hybride"),
                "puissance": int(row[5]) if row[5] else 0,
                "prix":      int(prix),
                "c27":       int(row[7])  if isinstance(row[7],  (int, float)) else int(prix * 0.85),
                "c28":       int(row[8])  if isinstance(row[8],  (int, float)) else int(prix * 0.80),
                "c29":       int(row[9])  if isinstance(row[9],  (int, float)) else int(prix * 0.75),
                "c30":       int(c30),
                "age":       float(row[11]) if row[11] else None,
                "garantie":  str(row[12] or "N.A."),
                "provenance":str(row[13] or "Inconnu"),
                "cote_ref":  int(cote_ref) if cote_ref else None,
                "ecart":     ecart,
                "finition":  str(row[16] or "") if len(row) > 16 else "",
            })
        except Exception:
            continue
    return wb, rows

# ============================================================================
# CALCULS
# ============================================================================

def calc_score(d):
    """Score composite 0-100 : rétention valeur, prix, kilométrage."""
    ret = (d["c30"] / d["prix"]) * 100
    p   = max(0, 1 - (d["prix"] - 15000) / 40000)
    k   = max(0, 1 - d["km"] / 120000)
    return round(min(100, max(0, ret * 0.5 + p * 100 * 0.3 + k * 100 * 0.2)))

def calc_tco(d):
    """Coût total sur 4 ans : achat - revente + entretien."""
    entretien_annuel = ENTRETIEN.get(d["marque"], ENTRETIEN["default"])
    return d["prix"] - d["c30"] + entretien_annuel * 4

def calc_perte_annuelle(d):
    return round((d["prix"] - d["c30"]) / 4)

def agreger_par_modele(rows):
    """Moyenne par (marque, modele)."""
    map_ = {}
    for r in rows:
        key = (r["marque"], r["modele"])
        if key not in map_:
            map_[key] = {**r, "_n": 1}
        else:
            m = map_[key]
            for f in ("prix", "km", "c27", "c28", "c29", "c30"):
                m[f] += r[f]
            m["_n"] += 1
    result = []
    for key, m in map_.items():
        n = m["_n"]
        entry = {**m}
        for f in ("prix", "km", "c27", "c28", "c29", "c30"):
            entry[f] = round(m[f] / n)
        entry["count"] = n
        result.append(entry)
    return result

# ============================================================================
# EXCEL — PAGES ENRICHIES
# ============================================================================

def _fill(c):
    c = str(c).lstrip("#")
    return PatternFill("solid", start_color=c, fgColor=c)

def _font(bold=False, color="FFFFFF", sz=9, italic=False):
    color = str(color).lstrip("#")
    return Font(bold=bold, color=color, size=sz, italic=italic, name="Calibri")

def _al(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _border_bottom(color="DDDDDD"):
    s = Side(style="thin", color=color.lstrip("#"))
    return Border(bottom=s)

BRAND_COLORS_XL = {
    "Toyota": "E8463A", "Lexus": "7C3AED", "Dacia": "16A34A",
    "Hyundai": "D97706", "Kia": "EA580C", "Honda": "0EA5E9",
    "default": "4F9EFF",
}

def generer_comparatif(wb, rows):
    """Crée/recrée la feuille Comparatif avec stats détaillées par modèle."""
    SHEET = "📊 Comparatif Principal"
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET, 1)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "4472C4"

    models = agreger_par_modele(rows)
    models_sorted = sorted(models, key=lambda m: calc_score(m), reverse=True)

    BG   = "0F1117"
    BG2  = "1A1D27"
    BG3  = "22263A"
    WHT  = "FFFFFF"
    GRY  = "8899AA"
    GRN  = "51D88A"
    AMB  = "FFD166"
    RED  = "FF6B6B"
    BLU  = "4F9EFF"

    # ── Largeurs colonnes ────────────────────────────────────────────────────
    col_widths = [2, 20, 10, 12, 10, 10, 10, 10, 10, 10, 12, 12, 14, 2]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── Bannière titre ───────────────────────────────────────────────────────
    for row in range(1, 5):
        ws.row_dimensions[row].height = 16
        for col in range(1, 15):
            ws.cell(row, col).fill = _fill(BG)

    ws.merge_cells("B2:M3")
    t = ws["B2"]
    t.value     = "📊  COMPARATIF PRINCIPAL — Guide Achat SUV Hybrides"
    t.font      = Font(bold=True, color=WHT, size=16, name="Calibri")
    t.fill      = _fill(BG)
    t.alignment = _al("left", "center")

    ws.merge_cells("B4:M4")
    sub = ws["B4"]
    sub.value = f"Analyse de {len(rows)} annonces · {len(models_sorted)} modèles · MAJ {date.today().strftime('%d/%m/%Y')}"
    sub.font  = _font(False, GRY, 9, True)
    sub.fill  = _fill(BG)
    ws.row_dimensions[5].height = 6

    # ── En-têtes colonnes ────────────────────────────────────────────────────
    headers = [
        ("Rang",         "center"), ("Modèle",        "left"),
        ("Marque",       "left"),   ("Prix moy. (€)", "right"),
        ("Km moy.",      "right"),  ("Année moy.",    "center"),
        ("Cote 2030 (€)","right"),  ("Rétention %",   "center"),
        ("Perte/an (€)", "right"),  ("TCO 4 ans (€)", "right"),
        ("Score /100",   "center"), ("Annonces",      "center"),
        ("Énergie",      "center"),
    ]
    r = 6
    ws.row_dimensions[r].height = 18
    for i, (h, al) in enumerate(headers):
        c = ws.cell(r, i + 2)
        c.value     = h
        c.font      = _font(True, "C8D8E8", 8)
        c.fill      = _fill("1E2A3A")
        c.alignment = _al(al, "center")
        c.border    = Border(bottom=Side(style="medium", color="4472C4"))

    # ── Données ──────────────────────────────────────────────────────────────
    medals = ["🥇", "🥈", "🥉"]
    for idx, m in enumerate(models_sorted):
        r += 1
        ws.row_dimensions[r].height = 16
        bg = BG2 if idx % 2 == 0 else BG3
        score  = calc_score(m)
        tco    = calc_tco(m)
        perte  = calc_perte_annuelle(m)
        ret    = round((m["c30"] / m["prix"]) * 100, 1)
        brand_col = BRAND_COLORS_XL.get(m["marque"], BRAND_COLORS_XL["default"])

        score_color = GRN if score >= 65 else (AMB if score >= 45 else RED)
        tco_color   = GRN if tco < 8000 else (AMB if tco < 15000 else RED)
        ret_color   = GRN if ret >= 60 else (AMB if ret >= 50 else RED)

        rang_txt = medals[idx] if idx < 3 else f"#{idx+1}"

        vals = [
            (rang_txt,           "center", WHT,        False, None),
            (m["modele"],        "left",   WHT,         idx<3, None),
            (m["marque"],        "left",   brand_col,  True,  None),
            (m["prix"],          "right",  WHT,        False, "#,##0"),
            (m["km"],            "right",  GRY,        False, "#,##0"),
            (m["annee"],         "center", GRY,        False, "0"),
            (m["c30"],           "right",  GRN,        False, "#,##0"),
            (ret / 100,          "center", ret_color,  True,  "0.0%"),
            (perte,              "right",  RED,        False, "#,##0"),
            (tco,                "right",  tco_color,  True,  "#,##0"),
            (score,              "center", score_color,True,  "0"),
            (m["count"],         "center", GRY,        False, "0"),
            (m["energie"],       "center", GRY,        False, None),
        ]

        for col_off, (val, h_al, col, bold, fmt) in enumerate(vals):
            c = ws.cell(r, col_off + 2)
            c.value     = val
            c.font      = _font(bold, col, 9)
            c.fill      = _fill(bg)
            c.alignment = _al(h_al, "center")
            c.border    = _border_bottom("2A3040")
            if fmt:
                c.number_format = fmt

    # ── Barre colorée score ── conditional formatting
    score_range = f"L7:L{r}"
    ws.conditional_formatting.add(score_range, ColorScaleRule(
        start_type="min", start_color="FF6B6B",
        mid_type="percentile", mid_value=50, mid_color="FFD166",
        end_type="max", end_color="51D88A"
    ))

    print(f"  ✅ Feuille '{SHEET}' créée ({len(models_sorted)} modèles)")
    return ws


def generer_recommandation(wb, rows):
    """Crée/recrée la feuille Recommandation avec analyse détaillée."""
    SHEET = "🏆 Recommandation 2030"
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET, 2)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "F59E0B"

    models = agreger_par_modele(rows)
    models_sorted = sorted(models, key=lambda m: calc_score(m), reverse=True)
    best         = models_sorted[0]
    best_tco     = sorted(models, key=calc_tco)[0]
    best_ret     = sorted(models, key=lambda m: m["c30"]/m["prix"], reverse=True)[0]
    sous_cote    = [r for r in rows if r["ecart"] is not None and r["ecart"] < -5]
    sur_cote     = [r for r in rows if r["ecart"] is not None and r["ecart"] > 5]
    marques_cnt  = Counter(r["marque"] for r in rows)

    BG = "0F1117"; BG2 = "1A1D27"; BG3 = "22263A"
    WHT = "FFFFFF"; GRY = "8899AA"; GRN = "51D88A"; AMB = "FFD166"; RED = "FF6B6B"

    for i, w in enumerate([2,28,22,16,16,16,2], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def section_header(row, title, emoji, bg_color="1E2A3A"):
        ws.row_dimensions[row].height = 20
        ws.merge_cells(f"B{row}:G{row}")
        c = ws.cell(row, 2)
        c.value     = f"  {emoji}  {title}"
        c.font      = Font(bold=True, color=WHT, size=12, name="Calibri")
        c.fill      = _fill(bg_color)
        c.alignment = _al("left", "center")
        return row + 1

    def kv_row(row, label, value, value_color=WHT, bold_val=False):
        ws.row_dimensions[row].height = 15
        bg = BG2 if row % 2 == 0 else BG3
        c_lbl = ws.cell(row, 2)
        c_lbl.value = label; c_lbl.font = _font(False, GRY, 9)
        c_lbl.fill = _fill(bg); c_lbl.alignment = _al("left")
        ws.merge_cells(f"C{row}:G{row}")
        c_val = ws.cell(row, 3)
        c_val.value = value; c_val.font = _font(bold_val, value_color, 10)
        c_val.fill = _fill(bg); c_val.alignment = _al("left")
        return row + 1

    # Titre
    for row in range(1, 5):
        ws.row_dimensions[row].height = 16
        for col in range(1, 8):
            ws.cell(row, col).fill = _fill(BG)
    ws.merge_cells("B2:G3")
    t = ws["B2"]
    t.value = "🏆  RECOMMANDATION & SYNTHÈSE — Guide Achat SUV Hybrides"
    t.font  = Font(bold=True, color=WHT, size=15, name="Calibri")
    t.fill  = _fill(BG); t.alignment = _al("left", "center")
    ws.merge_cells("B4:G4")
    sub = ws["B4"]
    sub.value = f"{len(rows)} annonces analysées · {len(models)} modèles · {date.today().strftime('%d/%m/%Y')}"
    sub.font = _font(False, GRY, 9, True); sub.fill = _fill(BG)

    r = 6

    # ── TOP 3 PODIUM ─────────────────────────────────────────────────────────
    r = section_header(r, "PODIUM — Top 3 meilleurs scores", "🥇", "1E3A2A")
    for i, m in enumerate(models_sorted[:3]):
        medal = ["🥇 MEILLEUR", "🥈 2ème", "🥉 3ème"][i]
        r = kv_row(r, medal, f"{m['marque']} {m['modele']}  —  Score {calc_score(m)}/100  —  {m['prix']:,} €  —  Ret. {round(m['c30']/m['prix']*100)}%",
                   ["FFD700","C0C0C0","CD7F32"][i], True)
    r += 1

    # ── MEILLEUR TCO ─────────────────────────────────────────────────────────
    r = section_header(r, "COÛT TOTAL LE PLUS BAS (achat - revente + entretien 4 ans)", "💰", "1E2A1E")
    r = kv_row(r, "Modèle champion TCO", f"{best_tco['marque']} {best_tco['modele']}", GRN, True)
    r = kv_row(r, "Prix d'achat moyen", f"{best_tco['prix']:,} €")
    r = kv_row(r, "Valeur revente 2030", f"{best_tco['c30']:,} €")
    r = kv_row(r, "Perte de valeur", f"{best_tco['prix'] - best_tco['c30']:,} €")
    r = kv_row(r, "Entretien estimé (4 ans)", f"{ENTRETIEN.get(best_tco['marque'], 650) * 4:,} €")
    r = kv_row(r, "TCO total 4 ans", f"{calc_tco(best_tco):,} €", GRN, True)
    r += 1

    # ── MEILLEURE RETENTION ──────────────────────────────────────────────────
    r = section_header(r, "MEILLEURE RÉTENTION DE VALEUR EN 2030", "📈", "1E1E3A")
    r = kv_row(r, "Modèle champion rétention", f"{best_ret['marque']} {best_ret['modele']}", GRN, True)
    r = kv_row(r, "% valeur conservée en 2030", f"{round(best_ret['c30']/best_ret['prix']*100, 1)} %", GRN, True)
    r = kv_row(r, "Valeur achat → 2030", f"{best_ret['prix']:,} € → {best_ret['c30']:,} €")
    r += 1

    # ── OPPORTUNITÉS & ALERTES ────────────────────────────────────────────────
    r = section_header(r, "OPPORTUNITÉS SOUS LA COTE MARCHÉ (> 5% en dessous)", "🎯", "1A2E1A")
    if sous_cote:
        for ann in sorted(sous_cote, key=lambda x: x["ecart"])[:8]:
            r = kv_row(r, f"{ann['marque']} {ann['modele']} ({ann['annee']})",
                       f"{ann['prix']:,} €  |  Cote réf: {ann['cote_ref']:,} €  |  Écart: {ann['ecart']:+.1f}%  |  {ann['km']:,} km",
                       GRN)
    else:
        r = kv_row(r, "—", "Aucune annonce sous la cote détectée")
    r += 1

    r = section_header(r, "ANNONCES SURÉVALUÉES (> 5% au-dessus de la cote)", "⚠️", "2E1A1A")
    if sur_cote:
        for ann in sorted(sur_cote, key=lambda x: x["ecart"], reverse=True)[:5]:
            r = kv_row(r, f"{ann['marque']} {ann['modele']} ({ann['annee']})",
                       f"{ann['prix']:,} €  |  Cote réf: {ann['cote_ref']:,} €  |  Écart: {ann['ecart']:+.1f}%",
                       RED)
    else:
        r = kv_row(r, "—", "Aucune annonce surévaluée détectée")
    r += 1

    # ── STATS MARCHÉ ─────────────────────────────────────────────────────────
    r = section_header(r, "STATISTIQUES MARCHÉ", "📊", "1E2A3A")
    avg_prix = round(sum(d["prix"] for d in rows) / len(rows))
    avg_km   = round(sum(d["km"]   for d in rows) / len(rows))
    r = kv_row(r, "Nombre total d'annonces",  f"{len(rows)}")
    r = kv_row(r, "Nombre de modèles distincts", f"{len(models)}")
    r = kv_row(r, "Prix moyen toutes marques", f"{avg_prix:,} €")
    r = kv_row(r, "Kilométrage moyen", f"{avg_km:,} km")
    r = kv_row(r, "Marque la + représentée", f"{marques_cnt.most_common(1)[0][0]} ({marques_cnt.most_common(1)[0][1]} annonces)")
    r = kv_row(r, "Annonces sous la cote (>5%)", f"{len(sous_cote)} annonce(s)", GRN if sous_cote else GRY)
    r = kv_row(r, "Annonces sur la cote (>5%)", f"{len(sur_cote)} annonce(s)", RED if sur_cote else GRY)
    r += 1

    # ── CONSEILS D'ACHAT ──────────────────────────────────────────────────────
    r = section_header(r, "CONSEILS STRATÉGIQUES", "💡", "2A1E1A")
    conseils = [
        ("Millésime idéal",
         "Les 2022-2023 ont subi leur grosse décote an1 (−20%). Technologie récente, garantie souvent active, prix 25-30% sous le neuf."),
        ("Hybride vs Diesel",
         "Les hybrides décotent ~2% moins vite/an. Le diesel est sous pression ZFE — évitez les > 100 000 km en diesel."),
        ("Garanties constructeur",
         "Toyota/Lexus : batterie hybride 10 ans. Hyundai : 5 ans. Kia : 7 ans. Achetez toujours en garantie active si possible."),
        ("Négociation",
         f"Les {len(sur_cote)} annonce(s) au-dessus de la cote sont négociables. Ciblez en priorité les annonces sous la cote."),
        ("Coût réel vs prix d'achat",
         f"Le TCO sur 4 ans (achat−revente+entretien) est plus révélateur que le prix affiché. Champion TCO : {best_tco['marque']} {best_tco['modele']} à {calc_tco(best_tco):,} €."),
    ]
    for titre, texte in conseils:
        ws.row_dimensions[r].height = 14
        bg = BG2 if r % 2 == 0 else BG3
        c1 = ws.cell(r, 2); c1.value = titre; c1.font = _font(True, AMB, 9)
        c1.fill = _fill(bg); c1.alignment = _al("left")
        ws.merge_cells(f"C{r}:G{r}")
        c2 = ws.cell(r, 3); c2.value = texte; c2.font = _font(False, WHT, 9)
        c2.fill = _fill(bg); c2.alignment = _al("left", "center", True)
        ws.row_dimensions[r].height = 28
        r += 1

    r += 1
    ws.merge_cells(f"B{r}:G{r}")
    foot = ws.cell(r, 2)
    foot.value = f"⚡ Analyse générée le {datetime.now().strftime('%d/%m/%Y à %H:%M')}  —  Données La Centrale  —  À titre indicatif"
    foot.font = _font(False, GRY, 8, True)
    foot.fill = _fill(BG)
    foot.alignment = _al("center")

    print(f"  ✅ Feuille '{SHEET}' créée")
    return ws


def generer_tco(wb, rows):
    """Crée/recrée la feuille TCO détaillée."""
    SHEET = "🔢 Calcul TCO"
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET, 3)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "10B981"

    models = agreger_par_modele(rows)
    models_sorted = sorted(models, key=calc_tco)

    BG = "0F1117"; BG2 = "1A1D27"; BG3 = "22263A"
    WHT = "FFFFFF"; GRY = "8899AA"; GRN = "51D88A"; AMB = "FFD166"; RED = "FF6B6B"

    col_widths = [2, 22, 12, 12, 12, 12, 12, 12, 14, 2]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Titre
    for row in range(1, 5):
        ws.row_dimensions[row].height = 16
        for col in range(1, 11):
            ws.cell(row, col).fill = _fill(BG)
    ws.merge_cells("B2:I3")
    t = ws["B2"]
    t.value = "🔢  COÛT TOTAL DE POSSESSION (TCO) — 4 ans"
    t.font = Font(bold=True, color=WHT, size=15, name="Calibri")
    t.fill = _fill(BG); t.alignment = _al("left", "center")
    ws.merge_cells("B4:I4")
    sub = ws["B4"]
    sub.value = "TCO = Prix d'achat − Valeur revente 2030 + Entretien estimé (4 ans)"
    sub.font = _font(False, GRY, 9, True); sub.fill = _fill(BG)

    r = 6
    ws.row_dimensions[r].height = 18
    headers = ["Modèle", "Marque", "Prix achat", "Valeur 2030", "Perte valeur",
               "Entretien 4 ans", "TCO total", "Perte/an"]
    for i, h in enumerate(headers):
        c = ws.cell(r, i + 2)
        c.value = h; c.font = _font(True, "C8D8E8", 8)
        c.fill = _fill("1E2A3A"); c.alignment = _al("center", "center")
        c.border = Border(bottom=Side(style="medium", color="10B981"))

    for idx, m in enumerate(models_sorted):
        r += 1
        ws.row_dimensions[r].height = 15
        bg = BG2 if idx % 2 == 0 else BG3
        entretien = ENTRETIEN.get(m["marque"], 650) * 4
        tco = calc_tco(m)
        perte_val = m["prix"] - m["c30"]
        perte_an  = calc_perte_annuelle(m)
        tco_color = GRN if tco < 8000 else (AMB if tco < 15000 else RED)
        brand_col = BRAND_COLORS_XL.get(m["marque"], BRAND_COLORS_XL["default"])

        vals = [
            (m["modele"],   "left",  WHT,       idx<3,  None),
            (m["marque"],   "left",  brand_col, True,   None),
            (m["prix"],     "right", WHT,       False,  "#,##0"),
            (m["c30"],      "right", GRN,       False,  "#,##0"),
            (perte_val,     "right", AMB,       False,  "#,##0"),
            (entretien,     "right", GRY,       False,  "#,##0"),
            (tco,           "right", tco_color, True,   "#,##0"),
            (perte_an,      "right", RED,       False,  "#,##0"),
        ]
        for col_off, (val, h_al, col, bold, fmt) in enumerate(vals):
            c = ws.cell(r, col_off + 2)
            c.value = val; c.font = _font(bold, col, 9)
            c.fill = _fill(bg); c.alignment = _al(h_al, "center")
            c.border = _border_bottom("2A3040")
            if fmt: c.number_format = fmt

    # Totaux / moyennes
    r += 2
    ws.row_dimensions[r].height = 16
    ws.merge_cells(f"B{r}:C{r}")
    avg_c = ws.cell(r, 2)
    avg_c.value = "Moyenne"; avg_c.font = _font(True, GRY, 9)
    avg_c.fill = _fill("1E2A3A"); avg_c.alignment = _al("right")

    avg_vals = [
        round(sum(m["prix"]           for m in models) / len(models)),
        round(sum(m["c30"]            for m in models) / len(models)),
        round(sum(m["prix"]-m["c30"]  for m in models) / len(models)),
        round(sum(ENTRETIEN.get(m["marque"],650)*4 for m in models) / len(models)),
        round(sum(calc_tco(m)         for m in models) / len(models)),
        round(sum(calc_perte_annuelle(m) for m in models) / len(models)),
    ]
    for i, v in enumerate(avg_vals):
        c = ws.cell(r, i + 4)
        c.value = v; c.font = _font(True, AMB, 9)
        c.fill = _fill("1E2A3A"); c.alignment = _al("right")
        c.number_format = "#,##0"

    ws.conditional_formatting.add(f"I7:I{r-2}", ColorScaleRule(
        start_type="min", start_color="51D88A",
        end_type="max", end_color="FF6B6B"
    ))

    print(f"  ✅ Feuille '{SHEET}' créée ({len(models_sorted)} modèles)")
    return ws

# ============================================================================
# DASHBOARD HTML
# ============================================================================

def generer_html(rows, html_path):
    """Génère un dashboard HTML complet et interactif pour smartphone."""
    models = agreger_par_modele(rows)
    data_js     = json.dumps(rows, ensure_ascii=False)
    models_js   = json.dumps([{**m, "score": calc_score(m), "tco": calc_tco(m),
                                "perte_an": calc_perte_annuelle(m)}
                               for m in models], ensure_ascii=False)
    brands_js   = json.dumps(list(dict.fromkeys(r["marque"] for r in rows)))
    maj         = datetime.now().strftime("%d/%m/%Y")
    nb          = len(rows)
    nb_models   = len(models)

    html = f"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0">
<title>Guide Achat SUV — Dashboard</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<link href="https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Sans:wght@300;400;500;600&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#0d0f14;--surface:#161921;--card:#1c2030;--border:#252a3a;
  --accent:#4f9eff;--accent2:#ff6b6b;--accent3:#51d88a;--accent4:#ffd166;
  --text:#e8ecf4;--muted:#6b7591;
}}
*{{margin:0;padding:0;box-sizing:border-box;-webkit-tap-highlight-color:transparent;}}
body{{background:var(--bg);color:var(--text);font-family:'DM Sans',sans-serif;font-size:14px;overflow-x:hidden;}}
header{{padding:20px 16px 14px;background:linear-gradient(180deg,#111520 0%,transparent 100%);
  position:sticky;top:0;z-index:100;backdrop-filter:blur(12px);border-bottom:1px solid var(--border);}}
header h1{{font-family:'DM Serif Display',serif;font-size:20px;line-height:1.2;}}
header h1 span{{color:var(--accent);font-style:italic;}}
header p{{color:var(--muted);font-size:11px;margin-top:3px;}}
.tabs{{display:flex;gap:6px;padding:12px 16px;overflow-x:auto;scrollbar-width:none;border-bottom:1px solid var(--border);background:var(--surface);}}
.tabs::-webkit-scrollbar{{display:none;}}
.tab{{flex-shrink:0;padding:6px 14px;border-radius:20px;border:1px solid var(--border);
  background:transparent;color:var(--muted);font-size:11px;font-weight:500;cursor:pointer;white-space:nowrap;}}
.tab.active{{background:var(--accent);border-color:var(--accent);color:#fff;}}
.section{{display:none;padding:14px 16px 90px;}}
.section.active{{display:block;}}
.card{{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:16px;margin-bottom:12px;}}
.card-title{{font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:1px;color:var(--muted);margin-bottom:14px;}}
.filter-bar{{display:flex;gap:6px;margin-bottom:12px;overflow-x:auto;scrollbar-width:none;padding-bottom:2px;}}
.filter-bar::-webkit-scrollbar{{display:none;}}
.fbtn{{flex-shrink:0;padding:4px 12px;border-radius:10px;border:1px solid var(--border);
  background:transparent;color:var(--muted);font-size:10px;font-weight:500;cursor:pointer;}}
.fbtn.active{{color:#fff;border-color:transparent;background:var(--accent);}}
.vehicle-list{{display:flex;flex-direction:column;gap:8px;}}
.vc{{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:12px 14px;
  position:relative;overflow:hidden;}}
.vc-bar{{position:absolute;left:0;top:0;bottom:0;width:3px;}}
.vc-top{{display:flex;justify-content:space-between;align-items:flex-start;}}
.vc-name{{font-weight:600;font-size:13px;}}
.vc-sub{{font-size:10px;color:var(--muted);margin-top:1px;}}
.vc-prix{{font-family:'DM Serif Display',serif;font-size:17px;color:var(--accent);text-align:right;}}
.vc-prix small{{font-family:'DM Sans',sans-serif;font-size:9px;color:var(--muted);display:block;}}
.vc-stats{{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-top:10px;}}
.vc-stat{{text-align:center;}}
.vc-stat-v{{font-size:12px;font-weight:600;}}
.vc-stat-l{{font-size:9px;color:var(--muted);margin-top:1px;}}
.score-bar{{margin-top:10px;height:3px;background:var(--border);border-radius:3px;overflow:hidden;}}
.score-fill{{height:100%;border-radius:3px;}}
.score-lbl{{display:flex;justify-content:space-between;margin-top:3px;}}
.score-lbl span,.score-lbl b{{font-size:9px;color:var(--muted);}}
.badge{{display:inline-flex;padding:2px 7px;border-radius:6px;font-size:9px;font-weight:600;}}
.bg{{background:rgba(81,216,138,.15);color:var(--accent3);}}
.bw{{background:rgba(255,209,102,.15);color:var(--accent4);}}
.bb{{background:rgba(255,107,107,.15);color:var(--accent2);}}
.cw{{position:relative;height:200px;margin:2px 0;}}
.cwt{{position:relative;height:260px;margin:2px 0;}}
.tco-row{{display:flex;justify-content:space-between;align-items:center;
  padding:9px 0;border-bottom:1px solid rgba(37,42,58,.5);}}
.tco-row:last-child{{border-bottom:none;}}
.tco-val{{font-size:13px;font-weight:700;}}
.insight{{background:var(--surface);border:1px solid var(--border);border-radius:10px;
  padding:12px;margin-bottom:8px;display:flex;gap:10px;align-items:flex-start;}}
.ii{{width:34px;height:34px;border-radius:9px;display:flex;align-items:center;
  justify-content:center;font-size:17px;flex-shrink:0;background:rgba(79,158,255,.12);}}
.it{{font-size:12px;font-weight:600;margin-bottom:2px;}}
.ix{{font-size:11px;color:var(--muted);line-height:1.5;}}
.legend{{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px;}}
.li{{display:flex;align-items:center;gap:4px;font-size:10px;color:var(--muted);}}
.ld{{width:7px;height:7px;border-radius:50%;}}
.bottom-nav{{position:fixed;bottom:0;left:0;right:0;background:rgba(13,15,20,.96);
  backdrop-filter:blur(16px);border-top:1px solid var(--border);
  display:flex;padding:6px 0 env(safe-area-inset-bottom,6px);z-index:200;}}
.ni{{flex:1;display:flex;flex-direction:column;align-items:center;gap:2px;
  padding:5px 0;cursor:pointer;color:var(--muted);}}
.ni.active{{color:var(--accent);}}
.ni-icon{{font-size:19px;line-height:1;}}
.ni-label{{font-size:8px;font-weight:500;text-transform:uppercase;letter-spacing:.5px;}}
.sl{{font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:1px;color:var(--muted);margin-bottom:10px;}}
.div{{height:1px;background:var(--border);margin:14px 0;}}
</style>
</head>
<body>
<header>
  <h1>Comparatif <span>SUV Hybrides</span></h1>
  <p>{nb} annonces · {nb_models} modèles · {maj}</p>
</header>
<div class="tabs">
  <div class="tab active" onclick="go('classement',this)">🏆 Classement</div>
  <div class="tab" onclick="go('prix',this)">💶 Prix</div>
  <div class="tab" onclick="go('decote',this)">📉 Décote</div>
  <div class="tab" onclick="go('tco',this)">🧮 TCO</div>
  <div class="tab" onclick="go('insights',this)">💡 Conseils</div>
</div>

<div id="s-classement" class="section active">
  <div class="filter-bar" id="fbar"></div>
  <div class="vehicle-list" id="vlist"></div>
</div>

<div id="s-prix" class="section">
  <div class="card"><div class="card-title">Prix moyen par modèle (€)</div><div class="cwt"><canvas id="cPrix"></canvas></div></div>
  <div class="card"><div class="card-title">Prix vs kilométrage — toutes annonces</div><div class="cwt"><canvas id="cScatter"></canvas></div></div>
  <div class="card"><div class="card-title">Répartition des annonces par marque</div><div class="cw"><canvas id="cDonut"></canvas></div></div>
</div>

<div id="s-decote" class="section">
  <div class="card"><div class="card-title">Courbes de valeur 2026 → 2030 par marque</div><div class="cwt"><canvas id="cDecote"></canvas></div><div class="legend" id="lDecote"></div></div>
  <div class="card"><div class="card-title">% valeur conservée en 2030 par modèle</div><div class="cwt"><canvas id="cRet"></canvas></div></div>
  <div class="card"><div class="card-title">Perte annuelle estimée (€/an)</div><div id="perte"></div></div>
</div>

<div id="s-tco" class="section">
  <div class="card"><div class="card-title">Coût total 4 ans (achat + entretien − revente)</div><div class="cwt"><canvas id="cTCO"></canvas></div><p style="font-size:9px;color:var(--muted);margin-top:6px">* Entretien estimé : Dacia 400€/an, Lexus 900€/an, autres 600€/an. Hors assurance et carburant.</p></div>
  <div class="card"><div class="card-title">Classement TCO — du moins au plus cher</div><div id="tcoList"></div></div>
</div>

<div id="s-insights" class="section"><div id="iContent"></div></div>

<div class="bottom-nav">
  <div class="ni active" onclick="go('classement',null,0)"><div class="ni-icon">🏆</div><div class="ni-label">Classement</div></div>
  <div class="ni" onclick="go('prix',null,1)"><div class="ni-icon">💶</div><div class="ni-label">Prix</div></div>
  <div class="ni" onclick="go('decote',null,2)"><div class="ni-icon">📉</div><div class="ni-label">Décote</div></div>
  <div class="ni" onclick="go('tco',null,3)"><div class="ni-icon">🧮</div><div class="ni-label">TCO</div></div>
  <div class="ni" onclick="go('insights',null,4)"><div class="ni-icon">💡</div><div class="ni-label">Conseils</div></div>
</div>

<script>
const RAW={data_js};
const M={models_js};
const BRANDS={brands_js};
const ENTRETIEN={{Toyota:600,Lexus:900,Dacia:400,Hyundai:600,Kia:600,Honda:650,Mazda:650,Peugeot:700,Renault:700,default:650}};
const BC={{Toyota:'#e8463a',Lexus:'#a78bfa',Dacia:'#51d88a',Hyundai:'#ffd166',Kia:'#f97316',Honda:'#0ea5e9',Mazda:'#ec4899',Peugeot:'#10b981',Renault:'#fbbf24',default:'#4f9eff'}};
const BB={{Toyota:'rgba(232,70,58,.15)',Lexus:'rgba(167,139,250,.15)',Dacia:'rgba(81,216,138,.15)',Hyundai:'rgba(255,209,102,.15)',Kia:'rgba(249,115,22,.15)',Honda:'rgba(14,165,233,.15)',Mazda:'rgba(236,72,153,.15)',Peugeot:'rgba(16,185,129,.15)',Renault:'rgba(251,191,36,.15)',default:'rgba(79,158,255,.15)'}};
const bc=b=>BC[b]||BC.default, bb=b=>BB[b]||BB.default;
const fmt=n=>n.toLocaleString('fr-FR');
let ci={{}},ab='all';

function go(n,t,i){{
  document.querySelectorAll('.section').forEach(s=>s.classList.remove('active'));
  document.getElementById('s-'+n).classList.add('active');
  document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));
  if(t)t.classList.add('active');
  else document.querySelectorAll('.tab')[i||0].classList.add('active');
  document.querySelectorAll('.ni').forEach((x,j)=>x.classList.toggle('active',j===(i??['classement','prix','decote','tco','insights'].indexOf(n))));
  if(!ci[n]){{ci[n]=1;setTimeout(()=>initS(n),60);}}
}}

// ── Classement ──────────────────────────────────────────────────────────────
function buildFilter(){{
  const b=document.getElementById('fbar');
  b.innerHTML='<button class="fbtn active" onclick="fb(\'all\',this)">Tous</button>'+
    BRANDS.map(x=>`<button class="fbtn" onclick="fb('${{x}}',this)">${{x}}</button>`).join('');
}}
function fb(br,btn){{
  ab=br;
  document.querySelectorAll('#fbar .fbtn').forEach(x=>x.classList.remove('active'));
  btn.classList.add('active');
  document.querySelectorAll('.vc').forEach(c=>{{c.style.display=(br==='all'||c.dataset.b===br)?'':'none';}});
}}
function buildClass(){{
  buildFilter();
  const l=document.getElementById('vlist');
  const ms=[...M].sort((a,b)=>b.score-a.score);
  ms.forEach((m,i)=>{{
    const r=Math.round(m.c30/m.prix*100);
    const e=m.cote_ref?Math.round((m.prix-m.cote_ref)/m.cote_ref*100):null;
    let badge='';
    if(e!==null){{
      if(e<-5)badge=`<span class="badge bg">↓${{Math.abs(e)}}% sous cote</span>`;
      else if(e>5)badge=`<span class="badge bb">↑${{e}}% sur cote</span>`;
      else badge=`<span class="badge bw">≈ cote marché</span>`;
    }}
    const sc=m.score>=65?'var(--accent3)':m.score>=45?'var(--accent4)':'var(--accent2)';
    const med=i===0?'🥇 ':i===1?'🥈 ':i===2?'🥉 ':'';
    l.innerHTML+=`<div class="vc" data-b="${{m.marque}}">
      <div class="vc-bar" style="background:${{bc(m.marque)}}"></div>
      <div style="padding-left:6px">
        <div class="vc-top">
          <div><div class="vc-name">${{med}}${{m.modele}}</div><div class="vc-sub">${{m.marque}} · ${{m.energie}} · ${{m.puissance}}ch · ${{m.count}} ann.</div></div>
          <div class="vc-prix">${{fmt(m.prix)}} €<small>prix moy.</small></div>
        </div>
        <div class="vc-stats">
          <div class="vc-stat"><div class="vc-stat-v">${{(m.km/1000).toFixed(0)}} k km</div><div class="vc-stat-l">Km moy.</div></div>
          <div class="vc-stat"><div class="vc-stat-v" style="color:var(--accent3)">${{r}}%</div><div class="vc-stat-l">Valeur 2030</div></div>
          <div class="vc-stat"><div class="vc-stat-v">${{fmt(m.tco)}} €</div><div class="vc-stat-l">TCO 4 ans</div></div>
        </div>
        <div class="score-bar"><div class="score-fill" style="width:${{m.score}}%;background:${{sc}}"></div></div>
        <div class="score-lbl"><span>${{badge}}</span><b>Score ${{m.score}}/100</b></div>
      </div>
    </div>`;
  }});
}}

// ── Init sections ───────────────────────────────────────────────────────────
function initS(n){{
  if(n==='prix')   initPrix();
  if(n==='decote') initDecote();
  if(n==='tco')    initTCO();
  if(n==='insights')buildInsights();
}}

// ── Prix ────────────────────────────────────────────────────────────────────
function initPrix(){{
  const ms=[...M].sort((a,b)=>a.prix-b.prix);
  new Chart(document.getElementById('cPrix').getContext('2d'),{{
    type:'bar',
    data:{{labels:ms.map(m=>m.modele),datasets:[{{data:ms.map(m=>m.prix),
      backgroundColor:ms.map(m=>bb(m.marque)),borderColor:ms.map(m=>bc(m.marque)),
      borderWidth:1.5,borderRadius:5}}]}},
    options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{display:false}},tooltip:{{callbacks:{{label:c=>` ${{fmt(c.raw)}} €`}}}}}},
      scales:{{
        x:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}},
        y:{{grid:{{display:false}},ticks:{{color:'#e8ecf4',font:{{size:10}}}}}}
      }}
    }}
  }});
  new Chart(document.getElementById('cScatter').getContext('2d'),{{
    type:'scatter',
    data:{{datasets:BRANDS.map(b=>{{return{{label:b,
      data:RAW.filter(d=>d.marque===b).map(d=>{{return{{x:d.km,y:d.prix,label:d.modele}}}}),
      backgroundColor:bb(b),borderColor:bc(b),pointRadius:5,pointHoverRadius:7}};}})}},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{labels:{{color:'#6b7591',font:{{size:9}},boxWidth:8,padding:8}}}},
        tooltip:{{callbacks:{{label:c=>`${{c.dataset.label}} — ${{fmt(c.raw.y)}}€ / ${{fmt(c.raw.x)}}km`}}}}}},
      scales:{{
        x:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k'}}}},
        y:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}}
      }}
    }}
  }});
  const cnt={{}};RAW.forEach(d=>{{cnt[d.marque]=(cnt[d.marque]||0)+1;}});
  new Chart(document.getElementById('cDonut').getContext('2d'),{{
    type:'doughnut',
    data:{{labels:Object.keys(cnt),datasets:[{{data:Object.values(cnt),
      backgroundColor:Object.keys(cnt).map(b=>bc(b)),
      borderColor:'#1c2030',borderWidth:2}}]}},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{position:'right',labels:{{color:'#6b7591',font:{{size:10}},padding:8}}}},
        tooltip:{{callbacks:{{label:c=>`${{c.label}}: ${{c.raw}} annonces`}}}}}}}}
  }});
}}

// ── Décote ──────────────────────────────────────────────────────────────────
function initDecote(){{
  const bm={{}};
  M.forEach(m=>{{
    if(!bm[m.marque])bm[m.marque]={{p:[],c27:[],c28:[],c29:[],c30:[]}};
    bm[m.marque].p.push(m.prix);bm[m.marque].c27.push(m.c27);
    bm[m.marque].c28.push(m.c28);bm[m.marque].c29.push(m.c29);bm[m.marque].c30.push(m.c30);
  }});
  const avg=a=>Math.round(a.reduce((x,y)=>x+y)/a.length);
  new Chart(document.getElementById('cDecote').getContext('2d'),{{
    type:'line',
    data:{{labels:['Achat (2026)','2027','2028','2029','2030'],
      datasets:Object.entries(bm).map(([b,d])=>{{return{{
        label:b,data:[avg(d.p),avg(d.c27),avg(d.c28),avg(d.c29),avg(d.c30)],
        borderColor:bc(b),backgroundColor:'transparent',tension:0.4,
        pointBackgroundColor:bc(b),pointRadius:4,borderWidth:2.5}};}})}},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{display:false}},
        tooltip:{{callbacks:{{label:c=>`${{c.dataset.label}}: ${{fmt(c.raw)}} €`}}}}}},
      scales:{{
        x:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}}}}}},
        y:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}}
      }}
    }}
  }});
  const lg=document.getElementById('lDecote');
  Object.keys(bm).forEach(b=>{{lg.innerHTML+=`<div class="li"><div class="ld" style="background:${{bc(b)}}"></div>${{b}}</div>`;}});
  const ms=[...M].sort((a,b)=>(b.c30/b.prix)-(a.c30/a.prix));
  new Chart(document.getElementById('cRet').getContext('2d'),{{
    type:'bar',
    data:{{labels:ms.map(m=>m.modele),datasets:[{{data:ms.map(m=>Math.round(m.c30/m.prix*100)),
      backgroundColor:ms.map(m=>bb(m.marque)),borderColor:ms.map(m=>bc(m.marque)),
      borderWidth:1.5,borderRadius:4}}]}},
    options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{display:false}},tooltip:{{callbacks:{{label:c=>`${{c.raw}}% conservé`}}}}}},
      scales:{{
        x:{{min:0,max:100,grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>v+'%'}}}},
        y:{{grid:{{display:false}},ticks:{{color:'#e8ecf4',font:{{size:9}}}}}}
      }}
    }}
  }});
  let ph='';
  [...M].sort((a,b)=>a.perte_an-b.perte_an).forEach(m=>{{
    const pct=Math.round((m.prix-m.c30)/m.prix*100);
    const col=m.perte_an<2000?'var(--accent3)':m.perte_an<4000?'var(--accent4)':'var(--accent2)';
    ph+=`<div class="tco-row">
      <div>
        <div style="font-size:11px;font-weight:600">
          <span style="display:inline-block;width:6px;height:6px;border-radius:50%;background:${{bc(m.marque)}};margin-right:5px;vertical-align:middle"></span>
          ${{m.modele}} <span style="color:var(--muted);font-weight:400">(${{m.marque}})</span>
        </div>
        <div style="font-size:9px;color:var(--muted)">${{pct}}% perdu sur 4 ans</div>
      </div>
      <div style="color:${{col}};font-weight:700;font-size:13px">${{fmt(m.perte_an)}} €/an</div>
    </div>`;
  }});
  document.getElementById('perte').innerHTML=ph;
}}

// ── TCO ─────────────────────────────────────────────────────────────────────
function initTCO(){{
  const ent=m=>(ENTRETIEN[m.marque]||ENTRETIEN.default)*4;
  const ms=[...M].sort((a,b)=>a.tco-b.tco);
  new Chart(document.getElementById('cTCO').getContext('2d'),{{
    type:'bar',
    data:{{labels:ms.map(m=>m.modele),datasets:[
      {{label:'Perte valeur',data:ms.map(m=>m.prix-m.c30),
        backgroundColor:ms.map(m=>bb(m.marque)),borderColor:ms.map(m=>bc(m.marque)),
        borderWidth:1.5,borderRadius:{{topLeft:0,topRight:0,bottomLeft:4,bottomRight:4}}}},
      {{label:'Entretien 4 ans',data:ms.map(m=>ent(m)),
        backgroundColor:'rgba(107,117,145,.2)',borderColor:'rgba(107,117,145,.5)',
        borderWidth:1,borderRadius:{{topLeft:4,topRight:4,bottomLeft:0,bottomRight:0}}}}
    ]}},
    options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{labels:{{color:'#6b7591',font:{{size:9}},boxWidth:8}}}},
        tooltip:{{callbacks:{{label:c=>`${{c.dataset.label}}: ${{fmt(c.raw)}} €`}}}}}},
      scales:{{
        x:{{stacked:true,grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}},
        y:{{stacked:true,grid:{{display:false}},ticks:{{color:'#e8ecf4',font:{{size:9}}}}}}
      }}
    }}
  }});
  let th='';
  ms.forEach((m,i)=>{{
    const col=m.tco<8000?'var(--accent3)':m.tco<15000?'var(--accent4)':'var(--accent2)';
    const med=i===0?'🥇 ':i===1?'🥈 ':i===2?'🥉 ':'';
    th+=`<div class="tco-row">
      <div>
        <div style="font-size:11px;font-weight:600">${{med}}
          <span style="display:inline-block;width:6px;height:6px;border-radius:50%;background:${{bc(m.marque)}};margin-right:4px;vertical-align:middle"></span>
          ${{m.modele}}
        </div>
        <div style="font-size:9px;color:var(--muted)">${{m.marque}} · achat ${{fmt(m.prix)}} € · revente ${{fmt(m.c30)}} €</div>
      </div>
      <div class="tco-val" style="color:${{col}}">${{fmt(m.tco)}} €</div>
    </div>`;
  }});
  document.getElementById('tcoList').innerHTML=th;
}}

// ── Insights ─────────────────────────────────────────────────────────────────
function buildInsights(){{
  const ms=[...M].sort((a,b)=>b.score-a.score);
  const best=ms[0], bestT=[...M].sort((a,b)=>a.tco-b.tco)[0];
  const bestR=[...M].sort((a,b)=>(b.c30/b.prix)-(a.c30/a.prix))[0];
  const sl=RAW.filter(d=>d.cote_ref&&d.ecart<-5);
  const su=RAW.filter(d=>d.cote_ref&&d.ecart>5);
  const avgPrix=Math.round(RAW.reduce((s,d)=>s+d.prix,0)/RAW.length);

  let html=`<div class="sl">Recommandations</div>`;
  const ins=[
    ['🏆','Meilleur score global',
     `<strong>${{best.modele}} (${{best.marque}})</strong> obtient le meilleur équilibre avec un score de <strong>${{best.score}}/100</strong>. Prix moyen : <strong>${{fmt(best.prix)}} €</strong> · Retient <strong>${{Math.round(best.c30/best.prix*100)}}%</strong> de valeur en 2030.`],
    ['💰','Coût total le plus bas sur 4 ans',
     `<strong>${{bestT.modele}} (${{bestT.marque}})</strong> coûte au total <strong>${{fmt(bestT.tco)}} €</strong> sur 4 ans (achat ${{fmt(bestT.prix)}} € − revente ${{fmt(bestT.c30)}} € + entretien).`],
    ['📈','Meilleure rétention de valeur',
     `<strong>${{bestR.modele}} (${{bestR.marque}})</strong> conserve <strong>${{Math.round(bestR.c30/bestR.prix*100)}}%</strong> de sa valeur en 2030. Idéal si vous revendez dans 4 ans.`],
    ['🎯',`${{sl.length}} annonce${{sl.length>1?'s':''}} sous la cote (>5%)`,
     sl.length>0?`Opportunités : ${{[...new Set(sl.map(d=>d.modele))].slice(0,4).join(', ')}}. Négociez encore — ces vendeurs sont ouverts.`:'Aucune annonce significativement sous la cote détectée actuellement.'],
    sl.length===0?null:['⚠️',`${{su.length}} annonce${{su.length>1?'s':''}} surévaluée${{su.length>1?'s':''}}`,
     `À éviter ou fortement négocier : ${{[...new Set(su.map(d=>d.modele))].slice(0,3).join(', ')}}.`],
  ].filter(Boolean);

  ins.forEach(([icon,title,text])=>{{
    html+=`<div class="insight"><div class="ii">${{icon}}</div><div><div class="it">${{title}}</div><div class="ix">${{text}}</div></div></div>`;
  }});

  html+=`<div class="div"></div><div class="sl">À savoir pour bien acheter</div>`;
  [
    ['📅','Millésime idéal : 2022-2023',
     'Ces années ont déjà absorbé la grosse décote de 1ère année (−20%). Technologie récente, garantie souvent encore active, prix 25-30% sous le neuf.'],
    ['🔋','Hybride vs Diesel',
     'Les hybrides décotent ~2% moins vite par an. Le diesel est sous pression ZFE — évitez les > 100 000 km ou les zones à circulation restreinte.'],
    ['🛡️','Garanties constructeur',
     'Toyota/Lexus : batterie hybride 10 ans. Hyundai : 5 ans. Kia : 7 ans. Un véhicule encore sous garantie se revend mieux et vous protège contre les pannes.'],
    ['📊','Prix moyen du marché',
     `Toutes marques confondues, le prix moyen des annonces analysées est de <strong>${{fmt(avgPrix)}} €</strong>. Référence utile pour négocier.`],
    ['🔍','Comment utiliser ce dashboard',
     'Onglet Classement : vue d\'ensemble avec score. Onglet Décote : choisissez ce qui perd le moins de valeur. Onglet TCO : le vrai coût. Les annonces sous la cote sont vos meilleures cibles.'],
  ].forEach(([icon,title,text])=>{{
    html+=`<div class="insight"><div class="ii">${{icon}}</div><div><div class="it">${{title}}</div><div class="ix">${{text}}</div></div></div>`;
  }});

  document.getElementById('iContent').innerHTML=html;
}}

// ── Init ────────────────────────────────────────────────────────────────────
Chart.defaults.color='#6b7591';
Chart.defaults.borderColor='#252a3a';
buildClass();
</script>
</body>
</html>"""

    html_path.write_text(html, encoding="utf-8")
    print(f"  ✅ Dashboard HTML : {html_path.name}  ({nb} annonces, {nb_models} modèles)")

# ============================================================================
# MAIN
# ============================================================================

def main():
    parser = argparse.ArgumentParser(
        description="Génère les analyses Excel et le dashboard HTML depuis votre fichier Excel existant"
    )
    parser.add_argument("--excel", default=EXCEL_FILE,
                        help=f"Fichier Excel source (défaut: {EXCEL_FILE})")
    args = parser.parse_args()

    filepath = Path(args.excel)
    if not filepath.exists():
        print(f"❌ Fichier non trouvé : {filepath}")
        print(f"   Vérifiez le chemin ou utilisez --excel chemin/vers/votre/fichier.xlsx")
        sys.exit(1)

    print("\n" + "█"*55)
    print("  GÉNÉRATEUR D'ANALYSES — Guide Achat Véhicule")
    print(f"  Démarrage : {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    print("█"*55)
    print(f"\n  📂 Lecture de : {filepath.name}")

    wb, rows = lire_donnees(filepath)

    if not rows:
        print("❌ Aucune donnée valide trouvée dans la feuille 'LA CENTRALE Données brutes'")
        sys.exit(1)

    models = agreger_par_modele(rows)
    print(f"  ✅ {len(rows)} annonces chargées — {len(models)} modèles distincts")

    # Générer les pages Excel
    print("\n  📊 Génération des feuilles Excel...")
    generer_comparatif(wb, rows)
    generer_recommandation(wb, rows)
    generer_tco(wb, rows)

    # Sauvegarder Excel
    wb.save(filepath)
    print(f"  💾 Excel sauvegardé : {filepath.name}")

    # Générer HTML
    print("\n  📱 Génération du dashboard HTML...")
    html_path = filepath.with_suffix(".html")
    generer_html(rows, html_path)

    print("\n" + "═"*55)
    print("  TERMINÉ")
    print("═"*55)
    print(f"  📊 Excel  : {filepath}")
    print(f"  📱 HTML   : {html_path}")
    print(f"\n  ✅ Tout est prêt à {datetime.now().strftime('%H:%M:%S')}\n")

if __name__ == "__main__":
    main()