"""
compare_csv.py — Comparateur de deux CSV avec rapport Excel coloré.

Usage :
    python compare_csv.py \
        --dir_a    /chemin/vers/dossier_a \
        --file_a   BO_1mars_2mars_2025.csv \
        --dir_b    /chemin/vers/dossier_b \
        --file_b   Looker_MOVE_1mars_2mars_2025.csv \
        --keys     "ipn,creation,idproposition" \
        --output_dir /chemin/vers/sorties \
        [--output_name comparaison.xlsx] \
        [--sep_a ;] [--sep_b ;] \
        [--encoding utf-8-sig] \
        [--fuzzy_threshold 0.7]

Arguments :
    --dir_a           Dossier contenant le fichier A  (défaut : dossier courant)
    --file_a          Nom du fichier A                OBLIGATOIRE
    --dir_b           Dossier contenant le fichier B  (défaut : dossier courant)
    --file_b          Nom du fichier B                OBLIGATOIRE
    --keys            Mots-clés séparés par virgule   OBLIGATOIRE
                      ex: "ipn,creation,idproposition"
                      Chaque mot-clé est cherché (contenu flou) dans les
                      noms de colonnes des deux fichiers.
    --output_dir      Dossier de sortie du fichier Excel (défaut : dossier courant)
    --output_name     Nom du fichier Excel             (défaut : comparaison.xlsx)
    --sep_a           Séparateur CSV fichier A         (défaut : auto-détection)
    --sep_b           Séparateur CSV fichier B         (défaut : auto-détection)
    --encoding        Encodage des CSV                 (défaut : utf-8-sig)
    --fuzzy_threshold Seuil similarité 0-1 pour matching colonnes (défaut : 0.7)
"""

import argparse
import os
import re
import sys
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ── Couleurs ─────────────────────────────────────────────────────────────────
RED_FILL      = PatternFill("solid", start_color="FFCCCC", end_color="FFCCCC")
HEADER_FILL_A = PatternFill("solid", start_color="4472C4", end_color="4472C4")
HEADER_FILL_B = PatternFill("solid", start_color="ED7D31", end_color="ED7D31")
HEADER_FILL_OK= PatternFill("solid", start_color="375623", end_color="375623")
HEADER_FONT   = Font(bold=True, color="FFFFFF", name="Arial", size=10)
CELL_FONT     = Font(name="Arial", size=9)


# ── Séparateur ────────────────────────────────────────────────────────────────
def resolve_sep(sep_arg):
    """Convertit l'argument --sep_x en caractère réel (gère 'tab', '\\t', ';', ',')."""
    if sep_arg is None:
        return None
    if sep_arg.lower() in ("tab", "\\t", "\t"):
        return "\t"
    return sep_arg


def detect_sep(path: str) -> str:
    with open(path, encoding="utf-8-sig", errors="replace") as f:
        first = f.readline()
    counts = {";": first.count(";"), ",": first.count(","), "\t": first.count("\t")}
    return max(counts, key=counts.get)


# ── Normalisation des dates ───────────────────────────────────────────────────
def normalize_date(val: str) -> str:
    if not isinstance(val, str):
        return val
    v = val.strip()
    m = re.match(r"^(\d{4})[/\-](\d{1,2})[/\-](\d{1,2})", v)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.match(r"^(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})", v)
    if m:
        return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    return v


def auto_normalize_dates(df: pd.DataFrame) -> pd.DataFrame:
    DATE_HINT = re.compile(r"date|timestamp|created|creation|time", re.I)
    for col in df.columns:
        if DATE_HINT.search(col):
            df[col] = df[col].astype(str).apply(normalize_date)
        else:
            sample = df[col].dropna().head(20)
            if sample.apply(lambda v: bool(re.match(r"^\d{1,4}[/\-]\d{1,2}[/\-]\d{2,4}", str(v)))).mean() > 0.5:
                df[col] = df[col].astype(str).apply(normalize_date)
    return df


# ── Nettoyage valeurs numériques ──────────────────────────────────────────────
def clean_numeric(val: str) -> str:
    if not isinstance(val, str):
        return val
    v = val.strip().replace("\xa0", "").replace("\u00a0", "").replace("€", "").replace(" ", "")
    # Virgule décimale → point  (ex: 1190,00 → 1190.00)
    if re.match(r"^-?\d+,\d+$", v):
        v = v.replace(",", ".")
    # Retire le signe %
    if v.endswith("%"):
        v = v[:-1]
    # Normalise les nombres : 1190.00 → 1190, 0.50 → 0.5, 1190.10 → 1190.1
    # Cela évite que "1190" et "1190.00" soient considérés différents
    if re.match(r"^-?\d+\.\d+$", v):
        try:
            v = str(float(v))          # "1190.00" → "1190.0"
            # Retire le .0 final pour les entiers : "1190.0" → "1190"
            if v.endswith(".0"):
                v = v[:-2]
        except ValueError:
            pass
    return v.strip()


def clean_df(df: pd.DataFrame) -> pd.DataFrame:
    for col in df.columns:
        df[col] = df[col].apply(clean_numeric)
    return df


# ── Recherche d'une colonne par mot-clé ──────────────────────────────────────
def find_column(keyword: str, columns: list, label: str) -> str:
    kw = keyword.lower().strip()
    matches = [c for c in columns if kw in c.lower()]
    if len(matches) == 1:
        return matches[0]
    if len(matches) == 0:
        print(f"  ⚠ Mot-clé '{keyword}' non trouvé dans {label}.")
        print(f"    Colonnes disponibles : {', '.join(columns)}")
        sys.exit(1)
    best = sorted(matches, key=len)[0]
    print(f"  ℹ '{keyword}' → plusieurs matchs dans {label} : {matches} → on prend '{best}'")
    return best


# ── Chargement CSV ────────────────────────────────────────────────────────────
def load_csv(path: str, sep, encoding: str) -> pd.DataFrame:
    s = resolve_sep(sep) or detect_sep(path)
    df = pd.read_csv(path, sep=s, encoding=encoding, dtype=str, keep_default_na=False)
    df.columns = df.columns.str.strip()
    return df


# ── Normalisation d'un nom de colonne ────────────────────────────────────────
def normalize_col_name(name: str) -> str:
    n = name.lower()
    for a, b in [("é","e"),("è","e"),("ê","e"),("à","a"),("â","a"),
                 ("ù","u"),("û","u"),("î","i"),("ô","o"),("ç","c")]:
        n = n.replace(a, b)
    return re.sub(r"[^a-z0-9]", "", n)


# ── Matching des colonnes A ↔ B ───────────────────────────────────────────────
def match_columns(cols_a: list, cols_b: list, fuzzy_threshold: float = 0.7) -> dict:
    """
    Retourne {col_a: col_b}.
    Passe 1 : exact après retrait du préfixe/suffixe commun de B.
    Passe 2 : exact sans retrait.
    Passe 3 : fuzzy (SequenceMatcher) avec seuil configurable.
    """
    prefix_b = ""
    suffix_b = ""
    if len(cols_b) > 3:
        parts = [c.split() for c in cols_b]
        min_len = min(len(p) for p in parts)
        prefix_tokens = []
        for i in range(min_len):
            tok = parts[0][i]
            if all(p[i].lower() == tok.lower() for p in parts):
                prefix_tokens.append(tok)
            else:
                break
        prefix_b = " ".join(prefix_tokens) + " " if prefix_tokens else ""
        if not prefix_b:
            suffix_tokens = []
            for i in range(1, min_len + 1):
                tok = parts[0][-i]
                if all(p[-i].lower() == tok.lower() for p in parts):
                    suffix_tokens.insert(0, tok)
                else:
                    break
            suffix_b = " " + " ".join(suffix_tokens) if suffix_tokens else ""

    def strip_affixes(name: str) -> str:
        n = name
        if prefix_b and n.startswith(prefix_b):
            n = n[len(prefix_b):]
        if suffix_b and n.endswith(suffix_b):
            n = n[:-len(suffix_b)]
        return n.strip()

    norm_a = {normalize_col_name(c): c for c in cols_a}
    mapping = {}
    used_b = set()

    # Passe 1 : exact + strip affixes
    for cb in cols_b:
        key = normalize_col_name(strip_affixes(cb))
        if key in norm_a and norm_a[key] not in mapping:
            mapping[norm_a[key]] = cb
            used_b.add(cb)

    # Passe 2 : exact sans strip
    for cb in [c for c in cols_b if c not in used_b]:
        key = normalize_col_name(cb)
        if key in norm_a and norm_a[key] not in mapping:
            mapping[norm_a[key]] = cb
            used_b.add(cb)

    # Passe 3 : fuzzy
    remaining_a = [c for c in cols_a if c not in mapping]
    remaining_b = [c for c in cols_b if c not in used_b]
    candidates = []
    for ca in remaining_a:
        na = normalize_col_name(ca)
        for cb in remaining_b:
            nb = normalize_col_name(strip_affixes(cb))
            score = SequenceMatcher(None, na, nb).ratio()
            if score >= fuzzy_threshold:
                candidates.append((score, ca, cb))

    candidates.sort(reverse=True)
    used_fa, used_fb = set(), set()
    for score, ca, cb in candidates:
        if ca not in used_fa and cb not in used_fb:
            mapping[ca] = cb
            used_fa.add(ca)
            used_fb.add(cb)

    if prefix_b:
        print(f"  Préfixe commun dans B : '{prefix_b.strip()}'")
    if suffix_b:
        print(f"  Suffixe commun dans B : '{suffix_b.strip()}'")
    print(f"  {len(mapping)} colonnes comparables (seuil fuzzy={fuzzy_threshold})")
    print("\n  Mapping colonnes A → B :")
    for ca, cb in sorted(mapping.items()):
        print(f"    '{ca}' → '{cb}'")

    return mapping


# ── Écriture d'un onglet Excel ────────────────────────────────────────────────
def write_sheet(ws, df: pd.DataFrame, header_fill, diff_cells=None):
    cols = list(df.columns)
    for ci, col in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=ci, value=col)
        cell.fill = header_fill
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for ri, (orig_idx, row) in enumerate(df.iterrows(), start=2):
        for ci, col in enumerate(cols, start=1):
            cell = ws.cell(row=ri, column=ci, value=row[col])
            cell.font = CELL_FONT
            if diff_cells and (orig_idx, col) in diff_cells:
                cell.fill = RED_FILL
    for ci, col in enumerate(cols, start=1):
        vals = [len(str(v)) for v in df[col].values[:200]]
        max_len = max([len(str(col))] + vals)
        ws.column_dimensions[get_column_letter(ci)].width = min(max_len + 2, 40)
    ws.freeze_panes = "A2"


# ── Comparaison ───────────────────────────────────────────────────────────────
def compare(df_a, df_b, key_cols_a, key_cols_b, col_map):
    key_a = list(key_cols_a)
    key_b = list(key_cols_b)

    keys_a = set(map(tuple, df_a[key_a].values.tolist()))
    keys_b = set(map(tuple, df_b[key_b].values.tolist()))
    common         = keys_a & keys_b
    only_in_a_keys = keys_a - keys_b
    only_in_b_keys = keys_b - keys_a

    def key_mask(df, key_cols, key_set):
        tuples = list(map(tuple, df[key_cols].values.tolist()))
        return pd.Series([t in key_set for t in tuples], index=df.index)

    only_in_a = df_a[key_mask(df_a, key_a, only_in_a_keys)].copy()
    only_in_b = df_b[key_mask(df_b, key_b, only_in_b_keys)].copy()
    comparable_a = [ca for ca in col_map if ca not in key_a]

    diff_a = set()
    diff_b = set()
    identical_idx = []

    for key in common:
        key_dict_a = dict(zip(key_a, key))
        key_dict_b = dict(zip(key_b, key))
        mask_a = pd.Series([True] * len(df_a), index=df_a.index)
        mask_b = pd.Series([True] * len(df_b), index=df_b.index)
        for ka, v in key_dict_a.items():
            mask_a &= (df_a[ka] == v)
        for kb, v in key_dict_b.items():
            mask_b &= (df_b[kb] == v)

        idx_a = df_a[mask_a].index.tolist()
        idx_b = df_b[mask_b].index.tolist()

        for ia, ib in zip(idx_a, idx_b):
            row_has_diff = False
            for ca in comparable_a:
                cb = col_map[ca]
                va = str(df_a.at[ia, ca]).strip()
                vb = str(df_b.at[ib, cb]).strip()
                if va != vb:
                    diff_a.add((ia, ca))
                    diff_b.add((ib, cb))
                    row_has_diff = True
            if not row_has_diff:
                identical_idx.append(ia)

    identical_a = df_a.loc[identical_idx].copy()
    return only_in_a, only_in_b, identical_a, diff_a, diff_b


# ── Génération Excel ──────────────────────────────────────────────────────────
def generate_excel(df_a, df_b, only_in_a, only_in_b, identical_a,
                   diff_a, diff_b, key_cols_a, key_cols_b, col_map, output_path):

    wb = Workbook()

    ws_a = wb.active
    ws_a.title = "Fichier A (BO)"
    write_sheet(ws_a, df_a, HEADER_FILL_A, diff_cells=diff_a)

    ws_b = wb.create_sheet("Fichier B (Looker)")
    write_sheet(ws_b, df_b, HEADER_FILL_B, diff_cells=diff_b)

    ws_ok = wb.create_sheet("Lignes identiques")
    write_sheet(ws_ok, identical_a, HEADER_FILL_OK)

    ws_oa = wb.create_sheet("Dans A mais pas dans B")
    write_sheet(ws_oa, only_in_a, HEADER_FILL_A)

    ws_ob = wb.create_sheet("Dans B mais pas dans A")
    write_sheet(ws_ob, only_in_b, HEADER_FILL_B)

    # Récapitulatif
    ws_r = wb.create_sheet("Récapitulatif")
    ws_r["A1"] = "Récapitulatif de la comparaison"
    ws_r["A1"].font = Font(bold=True, size=14, name="Arial")
    common_count = len(df_a) - len(only_in_a)
    stats = [
        ("Lignes dans A", len(df_a)),
        ("Lignes dans B", len(df_b)),
        ("Clés communes (présentes dans les deux)", common_count),
        ("  dont lignes 100% identiques", len(identical_a)),
        ("  dont lignes avec au moins 1 différence", common_count - len(identical_a)),
        ("Dans A uniquement (clé absente de B)", len(only_in_a)),
        ("Dans B uniquement (clé absente de A)", len(only_in_b)),
        ("Cellules différentes dans A", len(diff_a)),
        ("Cellules différentes dans B", len(diff_b)),
        ("", ""),
        ("Clés utilisées (A)", ", ".join(key_cols_a)),
        ("Clés utilisées (B)", ", ".join(key_cols_b)),
        ("Colonnes comparées", str(len(col_map))),
    ]
    for i, (label, val) in enumerate(stats, start=3):
        ws_r.cell(row=i, column=1, value=label).font = Font(
            bold=bool(label and not label.startswith(" ")), name="Arial", size=10)
        ws_r.cell(row=i, column=2, value=str(val)).font = Font(name="Arial", size=10)
    ws_r.column_dimensions["A"].width = 48
    ws_r.column_dimensions["B"].width = 60

    # Mapping colonnes
    ws_m = wb.create_sheet("Mapping colonnes")
    ws_m.cell(row=1, column=1, value="Colonne A").fill = HEADER_FILL_A
    ws_m.cell(row=1, column=1).font = HEADER_FONT
    ws_m.cell(row=1, column=2, value="Colonne B correspondante").fill = HEADER_FILL_B
    ws_m.cell(row=1, column=2).font = HEADER_FONT
    for i, (ca, cb) in enumerate(sorted(col_map.items()), start=2):
        ws_m.cell(row=i, column=1, value=ca).font = CELL_FONT
        ws_m.cell(row=i, column=2, value=cb).font = CELL_FONT
    ws_m.column_dimensions["A"].width = 35
    ws_m.column_dimensions["B"].width = 45

    wb.save(output_path)
    print(f"\n✅ Excel généré : {output_path}")
    print(f"   • {len(identical_a)} lignes 100% identiques")
    print(f"   • {common_count - len(identical_a)} lignes avec différences")
    print(f"   • {len(only_in_a)} dans A seulement / {len(only_in_b)} dans B seulement")


# ── CLI ───────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        description="Comparateur de deux CSV → rapport Excel coloré",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemples :
  # Minimal
  python compare_csv.py --file_a BO.csv --file_b Looker.csv --keys "ipn,creation"

  # Avec dossiers explicites et plusieurs clés
  python compare_csv.py \\
      --dir_a   /data/exports \\
      --file_a  BO_mars.csv \\
      --dir_b   /data/exports \\
      --file_b  Looker_mars.csv \\
      --keys    "ipn,creation,idproposition" \\
      --output_dir /data/resultats \\
      --output_name comparaison_mars.xlsx

  # Forcer le séparateur (si auto-détection échoue)
  python compare_csv.py --file_a a.csv --file_b b.csv --keys "id" --sep_a ";" --sep_b ","
        """
    )

    # Fichiers source
    parser.add_argument("--dir_a",    default=".",
                        help="Dossier contenant le fichier A (défaut : dossier courant)")
    parser.add_argument("--file_a",   required=True,
                        help="Nom du fichier CSV A (ex: BO.csv)")
    parser.add_argument("--dir_b",    default=".",
                        help="Dossier contenant le fichier B (défaut : dossier courant)")
    parser.add_argument("--file_b",   required=True,
                        help="Nom du fichier CSV B (ex: Looker.csv)")

    # Clés de comparaison
    parser.add_argument("--keys",     required=True,
                        help='Mots-clés séparés par virgule, ex: "ipn,creation,idproposition"')

    # Sortie
    parser.add_argument("--output_dir",  default=".",
                        help="Dossier de sortie du fichier Excel (défaut : dossier courant)")
    parser.add_argument("--output_name", default="comparaison.xlsx",
                        help="Nom du fichier Excel de sortie (défaut : comparaison.xlsx)")

    # Options CSV
    parser.add_argument("--sep_a",    default=None,
                        help="Séparateur CSV fichier A (défaut : auto). Valeurs : ; , tab")
    parser.add_argument("--sep_b",    default=None,
                        help="Séparateur CSV fichier B (défaut : auto). Valeurs : ; , tab")
    parser.add_argument("--encoding", default="utf-8-sig",
                        help="Encodage des CSV (défaut : utf-8-sig)")

    # Matching
    parser.add_argument("--fuzzy_threshold", default=0.7, type=float,
                        help="Seuil similarité fuzzy 0-1 pour le matching de colonnes (défaut : 0.7)")

    args = parser.parse_args()

    # Résolution des chemins
    path_a = Path(args.dir_a) / args.file_a
    path_b = Path(args.dir_b) / args.file_b
    output_dir = Path(args.output_dir)
    output_path = output_dir / args.output_name

    # Vérifications
    if not path_a.exists():
        print(f"❌ Fichier A introuvable : {path_a}")
        sys.exit(1)
    if not path_b.exists():
        print(f"❌ Fichier B introuvable : {path_b}")
        sys.exit(1)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Parsing des clés (liste séparée par virgules)
    l_clef = [k.strip() for k in args.keys.split(",") if k.strip()]
    if not l_clef:
        print("❌ Aucune clé fournie dans --keys")
        sys.exit(1)

    print("📂 Chargement…")
    print(f"  A : {path_a}")
    print(f"  B : {path_b}")
    df_a = load_csv(str(path_a), args.sep_a, args.encoding)
    df_b = load_csv(str(path_b), args.sep_b, args.encoding)
    print(f"  A : {len(df_a)} lignes × {len(df_a.columns)} colonnes")
    print(f"  B : {len(df_b)} lignes × {len(df_b.columns)} colonnes")

    print(f"\n🔑 Colonnes-clés : {l_clef}")
    key_cols_a, key_cols_b = [], []
    for kw in l_clef:
        ca = find_column(kw, df_a.columns.tolist(), "A")
        cb = find_column(kw, df_b.columns.tolist(), "B")
        print(f"  '{kw}' → A:'{ca}' / B:'{cb}'")
        key_cols_a.append(ca)
        key_cols_b.append(cb)

    print("\n📅 Normalisation dates…")
    df_a = auto_normalize_dates(df_a)
    df_b = auto_normalize_dates(df_b)

    print("\n🔢 Nettoyage numérique…")
    df_a = clean_df(df_a)
    df_b = clean_df(df_b)

    print("\n🔗 Matching colonnes…")
    col_map = match_columns(df_a.columns.tolist(), df_b.columns.tolist(), args.fuzzy_threshold)
    for ca, cb in zip(key_cols_a, key_cols_b):
        col_map[ca] = cb

    print("\n⚖️  Comparaison…")
    only_in_a, only_in_b, identical_a, diff_a, diff_b = compare(
        df_a, df_b, key_cols_a, key_cols_b, col_map)

    print("\n📊 Génération Excel…")
    print(f"  Sortie : {output_path}")
    generate_excel(df_a, df_b, only_in_a, only_in_b, identical_a,
                   diff_a, diff_b, key_cols_a, key_cols_b, col_map, str(output_path))


# =============================================================================
#  CONFIGURATION IDE — éditer ici pour lancer depuis PyCharm, VS Code, Spyder
#  sans passer par la ligne de commande.
#  Mettre RUN_FROM_IDE = True puis appuyer sur Run.
# =============================================================================

RUN_FROM_IDE = True   # ← Mettre True pour lancer depuis l'IDE

if RUN_FROM_IDE:
    # ── Fichier A ──────────────────────────────────────────────────────────────
    FILE_A       = r"/Users/ericjasp/Documents/mobilize/mistsubishi/looker_01mars_03mars_2025.csv"

    # ── Fichier B ──────────────────────────────────────────────────────────────
    FILE_B       = r"/Users/ericjasp/Documents/mobilize/mistsubishi/BO_1_au_2_mars_2025.csv"

    # ── Clés de comparaison ────────────────────────────────────────────────────
    # Mots-clés séparés par virgule. Le script cherche ces mots dans les noms
    # de colonnes (recherche insensible à la casse, contenu partiel).
    # Exemple : "ipn,creation,idproposition"
    L_CLEF       = "ipn,creation"

    # ── Sortie Excel ───────────────────────────────────────────────────────────
    OUTPUT_DIR   = r"/Users/ericjasp/Documents/mobilize/mistsubishi"
    OUTPUT_NAME  = "comparaison.xlsx"

    # ── Séparateurs CSV (None = auto-détection, sinon ";" ou "," ou "tab") ────
    SEP_A        = None
    SEP_B        = None

    # ── Encodage des CSV ───────────────────────────────────────────────────────
    ENCODING     = "utf-8-sig"

    # ── Seuil fuzzy pour le matching de colonnes (0.0 à 1.0) ──────────────────
    FUZZY_THRESHOLD = 0.7

    import sys
    sys.argv = [
        "compare_csv.py",
        "--file_a",          FILE_A,
        "--file_b",          FILE_B,
        "--keys",            L_CLEF,
        "--output_dir",      OUTPUT_DIR,
        "--output_name",     OUTPUT_NAME,
        "--encoding",        ENCODING,
        "--fuzzy_threshold", str(FUZZY_THRESHOLD),
    ]
    if SEP_A:
        sys.argv += ["--sep_a", SEP_A]
    if SEP_B:
        sys.argv += ["--sep_b", SEP_B]


if __name__ == "__main__":
    main()
