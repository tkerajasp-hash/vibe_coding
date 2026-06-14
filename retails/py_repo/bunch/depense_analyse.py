"""
Analyse de dépenses bancaires
Usage: python analyse_depenses.py <chemin_dossier_csv>
"""

import sys
import re
import pandas as pd
from io import StringIO
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────
# 1. CATÉGORISATION
# ─────────────────────────────────────────────

CATEGORIES = {
    'Loyer': [r'IBAN FR6120041', r'FR7640618XXXXX86'],
    'Virements sortants': [r'FR7640618XXXXX62', r'FR7640618XXXXX97', r'FR7616958',
                           r'VIREMENT.*EMIS', r'VIREMENT.*INTERNE.*EMIS',
                           r'PAIEMENT.*LYDIA', r'LYDIA SOLUTIONS', r'PAIEMENT À'],
    'Transport': [r'NAVIGO', r'RATP', r'SNCF', r'BOLT', r'KEOLIS', r'NS SCHIPHOL'],
    'Courses alimentaires': [r'2D MARKET', r'LIDL', r'CARREFOUR', r'FRANPRIX',
                             r'INTERMARCHE', r'AUCHAN', r'PICARD', r'MONOPRIX',
                             r'BOUCHERIE', r'\bG 20\b', r'MOUSQUETAIRES',
                             r'JOINVILLE', r'TANG GOURMET', r'MAISON DU BLE',
                             r'CHARLETY MARCHE', r'BLOOMIE', r'SARL CLOUET',
                             r'SARL AZIZ', r'YI YUN', r'ANNETHERESE', r'\bLISA\b',
                             r'CARREFOUR BIO'],
    'Restaurants & bars': [r'KFC', r'MCDO', r'PIZZA', r'SUSHI', r'KEBAB',
                           r'INDIANA', r'INDIANE', r'RESTAURANT DE', r'ROYAL COUSCOUS',
                           r'DEL ARTE', r'AL SOLITO', r'BELLA PIAZZA', r'YU EN JIA',
                           r'QIAN ET JIN', r'NEW HOA', r'DELICES DE BELLEVILLE',
                           r'YAKI', r'BESTIES BAKERY', r'PRET A MANGER', r'LA ROYALE',
                           r'DELICREP', r'STREET POINT', r'TABAC DES SPORT',
                           r'LA FABRIQUE', r'SC-LA FABRIQUE', r'LA FABRIQUE AUX',
                           r'BOUL\.AMIRAL', r'SC-BOUL\.AMIRAL', r'94 FM', r'VINEA',
                           r'POUSSE CAFE', r'LE MONZA', r'SC-LE MONZA', r'RELAY',
                           r'DBNC', r'COMPTOIR BELGE', r'MACHI', r'SATOSHI',
                           r'TABAC DE LA MAIR', r'TABAC STORE', r'\bPAUL\b',
                           r'BRIOCHE DOREE', r'SARL MALAND', r'INDIANA TOLBIAC',
                           r'AVENIR MONDE', r'WANG YING', r'SC-CHEZ GUO',
                           r'CHEZ NICOS', r'SHERRY', r'INDIANE CAFE', r'LE MOULIN'],
    'Télécom': [r'BOUYGUES', r'FREE MOBILE', r'FREE TELECOM', r'GOOGLE ONE'],
    'Énergie': [r'ENI GAS', r'\bTOTAL\b'],
    'Assurance': [r'ALLSECUR', r'LUKO'],
    'Habillement': [r'JULES', r'SHEIN', r'KIABI', r'C ET A', r'LA REDOUTE',
                    r'CELIO', r'UNIQLO', r'JENNYFE'],
    'Loisirs & équipement': [r'PATHE', r'CINEMA', r'FEVER.*CINEMA', r'FNAC',
                             r'DARTY', r'IKEA', r'ELECTRO DEPOT', r'AMAZON',
                             r'CDISCOUNT', r'GIFI', r'\bACTION\b', r'HEMA'],
    'Formation': [r'EXAMTOPICS', r'UDEMY', r'DRS FONDS CPF', r'KRYTERION',
                  r'ADOBE', r'WEBASSESSOR'],
    'Voyage': [r'AIRBNB', r'OPODO', r'BASTIONHOTEL', r'PROEFLOKAAL', r'NLOVW'],
    'VTC & auto': [r'UBER', r'DIAC', r'EN VOITURE SIMONE'],
    'Retraits espèces': [r'RETRAIT'],
    '_Entrées': [r'VIREMENT.*RECU', r'PAIEMENT.*RECU', r'REMBOURSEMENT',
                 r'REGULARISATION', r'ANNULATION', r'CASHBACK', r'BACKMARKET',
                 r'PAIEMENT RECU'],
}


def categorize(label: str) -> str:
    u = label.upper()
    for cat, patterns in CATEGORIES.items():
        if any(re.search(p, u) for p in patterns):
            return cat
    return 'Autres'


# ─────────────────────────────────────────────
# 2. LECTURE DES CSV
# ─────────────────────────────────────────────

# Correspondance nom de fichier → libellé du mois
# Le script tente d'abord de détecter la période depuis l'en-tête du CSV,
# puis se rabat sur le nom du fichier.
MONTH_NAMES_FR = {
    '01': 'Janv', '02': 'Fév', '03': 'Mars', '04': 'Avr',
    '05': 'Mai',  '06': 'Juin','07': 'Juil', '08': 'Août',
    '09': 'Sept', '10': 'Oct', '11': 'Nov',  '12': 'Déc',
}


def parse_period_from_header(lines: list[str]) -> tuple[str, int] | None:
    """Tente d'extraire mois/année depuis la ligne 'Période'."""
    for line in lines[:3]:
        m = re.search(r'Du \d{2}/(\d{2})/(\d{4})', line)
        if m:
            month_num, year = m.group(1), m.group(2)
            label = f"{MONTH_NAMES_FR.get(month_num, month_num)} {year}"
            sort_key = int(year) * 100 + int(month_num)
            return label, sort_key
    return None


def parse_balance(line: str) -> float | None:
    parts = line.strip().split(',')
    if len(parts) >= 2 and '€' in parts[1]:
        try:
            return float(parts[1].replace('€', '').replace(' ', '').replace('\xa0', ''))
        except ValueError:
            pass
    return None


def read_csv_file(path: Path) -> tuple[str, int, float, float, pd.DataFrame] | None:
    """
    Retourne (month_label, sort_key, start_balance, end_balance, df_transactions).
    """
    with open(path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    period = parse_period_from_header(lines)
    if period is None:
        print(f"  ⚠ Impossible de lire la période dans {path.name}, fichier ignoré.")
        return None
    month_label, sort_key = period

    # Soldes
    balances = [b for line in lines[:4] if (b := parse_balance(line)) is not None]
    start_bal = balances[0] if len(balances) > 0 else 0.0
    end_bal   = balances[1] if len(balances) > 1 else 0.0

    # Trouver la ligne d'en-tête Date,...
    header_idx = next((i for i, l in enumerate(lines) if l.startswith('Date,')), None)
    if header_idx is None:
        print(f"  ⚠ En-tête 'Date' introuvable dans {path.name}, fichier ignoré.")
        return None

    df = pd.read_csv(StringIO(''.join(lines[header_idx:])))
    df.columns = df.columns.str.strip()

    def to_float(val):
        try:
            return abs(float(str(val).strip()))
        except ValueError:
            return 0.0

    rows = []
    for _, row in df.iterrows():
        label = str(row.get('Libellé', ''))
        debit  = to_float(row.get('Débit', ''))
        credit = to_float(row.get('Crédit', ''))
        if debit == 0 and credit == 0:
            continue
        rows.append({
            'Mois': month_label,
            'Date': row.get('Date', ''),
            'Libellé': label,
            'Débit': debit,
            'Crédit': credit,
            'Catégorie': categorize(label),
        })

    return month_label, sort_key, start_bal, end_bal, pd.DataFrame(rows)


def load_folder(folder: str) -> tuple[list[str], pd.DataFrame]:
    """Charge tous les CSV d'un dossier et retourne (months_ordered, df_all)."""
    csv_files = sorted(Path(folder).glob('*.csv'))
    if not csv_files:
        raise FileNotFoundError(f"Aucun fichier CSV trouvé dans : {folder}")

    results = []
    for f in csv_files:
        result = read_csv_file(f)
        if result:
            results.append(result)

    if not results:
        raise ValueError("Aucun fichier CSV valide trouvé.")

    results.sort(key=lambda x: x[1])  # tri chronologique
    months = [r[0] for r in results]
    df_all = pd.concat([r[4] for r in results], ignore_index=True)
    return months, df_all


# ─────────────────────────────────────────────
# 3. CONSTRUCTION DU FICHIER EXCEL
# ─────────────────────────────────────────────

# Palette
HEADER_BG    = 'FF1F3A5F'
HEADER_FG    = 'FFFFFFFF'
SUBHEADER_BG = 'FF2D6A9F'
SUBHEADER_FG = 'FFFFFFFF'
ALT_ROW      = 'FFEEF4FB'
WHITE        = 'FFFFFFFF'
TOTAL_BG     = 'FFD6E4F0'
LOYER_BG     = 'FFFFE0B2'
INCOME_BG    = 'FFE8F5E9'
THIN         = Side(style='thin', color='FFCCCCCC')
BORDER       = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _hcell(ws, row, col, value, bg=HEADER_BG, fg=HEADER_FG, bold=True, size=11):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name='Arial', bold=bold, color=fg, size=size)
    c.fill      = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.border    = BORDER
    return c


def _dcell(ws, row, col, value, fmt=None, bg=WHITE, bold=False, align='right'):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name='Arial', size=10, bold=bold)
    c.fill      = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal=align if fmt else 'left', vertical='center')
    c.border    = BORDER
    if fmt:
        c.number_format = fmt
    return c


def build_excel(months: list[str], df_all: pd.DataFrame, output_path: str):
    MONEY = '#,##0.00 €'
    NON_EXPENSE = {'_Entrées', 'Loyer', 'Virements sortants'}

    df_exp = df_all[(~df_all['Catégorie'].isin(NON_EXPENSE)) & (df_all['Débit'] > 0)].copy()
    pivot  = df_exp.groupby(['Mois', 'Catégorie'])['Débit'].sum().unstack(fill_value=0)
    pivot  = pivot.reindex(months, fill_value=0)
    cats   = list(pivot.sum().sort_values(ascending=False).index)
    pivot  = pivot[cats]

    loyer_by_month  = (df_all[(df_all['Catégorie'] == 'Loyer') & (df_all['Débit'] > 0)]
                       .groupby('Mois')['Débit'].sum().reindex(months, fill_value=0))
    income_by_month = (df_all[df_all['Crédit'] > 0]
                       .groupby('Mois')['Crédit'].sum().reindex(months, fill_value=0))

    wb  = Workbook()
    n   = len(months)
    tot = get_column_letter(n + 2)  # colonne TOTAL

    # ── Onglet 1 : Résumé ─────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = 'Résumé par mois'

    # Titre
    ws1.merge_cells(f'A1:{tot}1')
    t = ws1['A1']
    t.value     = f'Analyse des dépenses — {months[0]} à {months[-1]}'
    t.font      = Font(name='Arial', bold=True, size=14, color=HEADER_FG)
    t.fill      = PatternFill('solid', start_color=HEADER_BG)
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws1.row_dimensions[1].height = 30

    # En-têtes colonnes
    ws1.row_dimensions[2].height = 40
    _hcell(ws1, 2, 1, 'Catégorie')
    for j, m in enumerate(months):
        _hcell(ws1, 2, j + 2, m)
    _hcell(ws1, 2, n + 2, 'TOTAL')

    # Lignes de catégories
    for i, cat in enumerate(cats):
        r  = i + 3
        bg = ALT_ROW if i % 2 == 0 else WHITE
        ws1.row_dimensions[r].height = 18
        _dcell(ws1, r, 1, cat, bg=bg)
        for j, m in enumerate(months):
            val = pivot.loc[m, cat] if cat in pivot.columns else 0
            _dcell(ws1, r, j + 2, val if val else None, fmt=MONEY, bg=bg)
        col_start = get_column_letter(2)
        col_end   = get_column_letter(n + 1)
        _dcell(ws1, r, n + 2, f'=SUM({col_start}{r}:{col_end}{r})',
               fmt=MONEY, bg=TOTAL_BG, bold=True)

    # Ligne Loyer
    loyer_r = len(cats) + 3
    ws1.row_dimensions[loyer_r].height = 18
    _dcell(ws1, loyer_r, 1, 'Loyer', bg=LOYER_BG, bold=True)
    for j, m in enumerate(months):
        val = loyer_by_month.get(m, 0)
        _dcell(ws1, loyer_r, j + 2, val if val else None, fmt=MONEY, bg=LOYER_BG)
    _dcell(ws1, loyer_r, n + 2,
           f'=SUM({get_column_letter(2)}{loyer_r}:{get_column_letter(n+1)}{loyer_r})',
           fmt=MONEY, bg=LOYER_BG, bold=True)

    # Ligne TOTAL DÉPENSES
    total_r = loyer_r + 1
    ws1.row_dimensions[total_r].height = 22
    _hcell(ws1, total_r, 1, 'TOTAL DÉPENSES', SUBHEADER_BG)
    for j in range(n):
        col = get_column_letter(j + 2)
        c = ws1.cell(row=total_r, column=j + 2,
                     value=f'=SUM({col}3:{col}{loyer_r})')
        c.font          = Font(name='Arial', bold=True, color=SUBHEADER_FG, size=10)
        c.fill          = PatternFill('solid', start_color=SUBHEADER_BG)
        c.number_format = MONEY
        c.alignment     = Alignment(horizontal='right', vertical='center')
        c.border        = BORDER
    c = ws1.cell(row=total_r, column=n + 2,
                 value=f'=SUM({get_column_letter(2)}{total_r}:{get_column_letter(n+1)}{total_r})')
    c.font = Font(name='Arial', bold=True, color=SUBHEADER_FG, size=10)
    c.fill = PatternFill('solid', start_color=SUBHEADER_BG)
    c.number_format = MONEY
    c.alignment = Alignment(horizontal='right', vertical='center')
    c.border = BORDER

    # Ligne Revenus
    rev_r = total_r + 1
    ws1.row_dimensions[rev_r].height = 18
    _dcell(ws1, rev_r, 1, 'Revenus / Entrées', bg=INCOME_BG, bold=True)
    for j, m in enumerate(months):
        val = income_by_month.get(m, 0)
        _dcell(ws1, rev_r, j + 2, val if val else None, fmt=MONEY, bg=INCOME_BG)
    _dcell(ws1, rev_r, n + 2,
           f'=SUM({get_column_letter(2)}{rev_r}:{get_column_letter(n+1)}{rev_r})',
           fmt=MONEY, bg=INCOME_BG, bold=True)

    # Largeurs colonnes
    ws1.column_dimensions['A'].width = 22
    for j in range(n):
        ws1.column_dimensions[get_column_letter(j + 2)].width = 13
    ws1.column_dimensions[get_column_letter(n + 2)].width = 14
    ws1.freeze_panes = 'B3'

    # ── Onglet 2 : Détail ─────────────────────────────────────────────
    ws2 = wb.create_sheet('Détail transactions')
    for j, h in enumerate(['Mois', 'Date', 'Libellé', 'Catégorie', 'Débit', 'Crédit']):
        _hcell(ws2, 1, j + 1, h)
    ws2.row_dimensions[1].height = 25

    month_idx = {m: i for i, m in enumerate(months)}
    df_detail = df_all.copy()
    df_detail['Catégorie'] = df_detail['Catégorie'].replace('_Entrées', 'Entrée')
    df_detail['_sort'] = df_detail['Mois'].map(month_idx)
    df_detail = df_detail.sort_values(['_sort', 'Date']).drop('_sort', axis=1)

    for i, (_, row) in enumerate(df_detail.iterrows()):
        r  = i + 2
        bg = ALT_ROW if i % 2 == 0 else WHITE
        for col, key in enumerate(['Mois', 'Date', 'Libellé', 'Catégorie'], start=1):
            c = ws2.cell(row=r, column=col, value=row[key])
            c.font = Font(name='Arial', size=9)
            c.fill = PatternFill('solid', start_color=bg)
            c.border = BORDER
        if row['Débit']:
            c = ws2.cell(row=r, column=5, value=-row['Débit'])
            c.number_format = MONEY
            c.font  = Font(name='Arial', size=9, color='FF990000')
            c.fill  = PatternFill('solid', start_color=bg)
            c.border = BORDER
            c.alignment = Alignment(horizontal='right')
        if row['Crédit']:
            c = ws2.cell(row=r, column=6, value=row['Crédit'])
            c.number_format = MONEY
            c.font  = Font(name='Arial', size=9, color='FF006600')
            c.fill  = PatternFill('solid', start_color=bg)
            c.border = BORDER
            c.alignment = Alignment(horizontal='right')

    ws2.column_dimensions['A'].width = 13
    ws2.column_dimensions['B'].width = 12
    ws2.column_dimensions['C'].width = 42
    ws2.column_dimensions['D'].width = 22
    ws2.column_dimensions['E'].width = 14
    ws2.column_dimensions['F'].width = 14
    ws2.freeze_panes = 'A2'

    wb.save(output_path)
    print(f"\n✅ Fichier Excel généré : {output_path}")


# ─────────────────────────────────────────────
# 4. POINT D'ENTRÉE
# ─────────────────────────────────────────────

def main():
    if len(sys.argv) < 2:
        print("Usage: python analyse_depenses.py <chemin_dossier_csv> [fichier_sortie.xlsx]")
        sys.exit(1)

    folder      = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) >= 3 else "analyse_depenses.xlsx"

    print(f"📂 Lecture des CSV dans : {folder}")
    months, df_all = load_folder(folder)
    print(f"   → {len(months)} mois détectés : {', '.join(months)}")
    print(f"   → {len(df_all)} transactions chargées")

    print("📊 Génération du fichier Excel…")
    build_excel(months, df_all, output_path)

    # Affichage résumé console
    NON_EXPENSE = {'_Entrées', 'Loyer', 'Virements sortants'}
    df_exp = df_all[(~df_all['Catégorie'].isin(NON_EXPENSE)) & (df_all['Débit'] > 0)]
    pivot  = df_exp.groupby(['Mois', 'Catégorie'])['Débit'].sum().unstack(fill_value=0)
    pivot  = pivot.reindex(months, fill_value=0)
    print("\n📋 Résumé des dépenses (€) :")
    print(pivot[pivot.sum().sort_values(ascending=False).index].to_string())


if __name__ == '__main__':
    main()