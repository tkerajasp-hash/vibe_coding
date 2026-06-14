from __future__ import annotations

# Affiné par Codex
# Comparateur CSV/Excel avec Polars, généré depuis l'interface DataTools.
# Installation : pip install polars pandas xlsxwriter openpyxl
# Exemple : python comparaison_polars_mapping.py --left "BO_1mars_2mars_2025.csv" --right "Looker_MOVE_1mars_2mars_2025.csv" --out comparaison_polars_mapping.xlsx

import argparse
import contextlib
import json
import os
import queue
import sys
import threading
import time
import tracemalloc
import traceback
from pathlib import Path
import pandas as pd
import polars as pl

LEFT_KEYS = ["Vin"]
RIGHT_KEYS = ["MoveMobilize Fs VIN"]
COL_MAP = {"Vin":"MoveMobilize Fs VIN"}
EXCEL_MAX_ROWS = 1_048_576
EXCEL_DATA_ROWS_PER_SHEET = EXCEL_MAX_ROWS - 1

# ============================================================================
# LANCEMENT DEPUIS UN IDE
# ============================================================================
#
# Utilisation :
#   1. Modifie les valeurs ci-dessous.
#   2. Clique sur Run dans PyCharm / VS Code / ton IDE.
#
# Si tu lances le fichier avec des arguments console, cette configuration est
# ignoree et les arguments CLI restent prioritaires.

UTILISER_PARAMETRES_IDE = True

PARAMETRES_IDE = {
    "left": "/Users/eric/Downloads/fichier_A.csv",
    "right": "/Users/eric/Downloads/fichier_B.csv",
    "out": "/Users/eric/Downloads/comparaison_polars_mapping.xlsx",
    "sep": "auto",

    # Colonnes clés servant à rapprocher les lignes.
    "left_keys": ["id","nom","prenom"],
    "right_keys": ["id","nom","prenom"],

    # Mapping des colonnes à comparer : colonne fichier A -> colonne fichier B.
    # Les colonnes clés peuvent rester dans le mapping, elles seront ignorées
    # pour la comparaison de valeurs car elles servent déjà à la jointure.
    "col_map": {
        "Vin": "MoveMobilize Fs VIN",
    },

    # Protection contre les jointures many-to-many.
    # True = arrete le script si une clé est vide ou dupliquee.
    # False = autorise les doublons, avec risque d'explosion du nombre de lignes.
    "strict_keys": True,
}

LANCER_INTERFACE_TKINTER = True


def detect_separator(path: str) -> str:
    with open(path, 'r', encoding='utf-8-sig', errors='ignore') as f:
        sample = ''.join(f.readline() for _ in range(5))
    scores = {s: sample.count(s) for s in [';', ',', '\t', '|']}
    sep = max(scores, key=scores.get)
    print(f"Separateur detecte pour {os.path.basename(path)} : {repr(sep)} {scores}")
    return sep


def normalize_separator(sep: str | None) -> str | None:
    if sep == "\\t":
        return "\t"
    return sep


def read_any(path: str, sep: str = None) -> pl.DataFrame:
    sep = normalize_separator(sep)
    ext = os.path.splitext(path)[1].lower()
    if ext in {'.xlsx', '.xls'}:
        df = pl.from_pandas(pd.read_excel(path, dtype=str).fillna(''))
        print(f"Lecture Excel {os.path.basename(path)} : {df.height} lignes, {len(df.columns)} colonnes")
        return df
    if sep is None or sep == 'auto':
        sep = detect_separator(path)
    df = pl.read_csv(path, separator=sep, infer_schema_length=0, ignore_errors=True).fill_null('')
    print(f"Lecture CSV {os.path.basename(path)} : {df.height} lignes, {len(df.columns)} colonnes, separateur={repr(sep)}")
    return df


def normalize(df: pl.DataFrame) -> pl.DataFrame:
    return df.with_columns([pl.col(c).cast(pl.Utf8).fill_null('').str.strip_chars().alias(c) for c in df.columns])


def add_join_key(df: pl.DataFrame, cols: list[str]) -> pl.DataFrame:
    if not cols:
        raise ValueError('Aucune colonne clé fournie')
    for c in cols:
        if c not in df.columns:
            raise ValueError(f'Colonne clé introuvable: {c}')
    exprs = []
    for i, c in enumerate(cols):
        if i:
            exprs.append(pl.lit('|||'))
        exprs.append(pl.col(c).cast(pl.Utf8).fill_null(''))
    return df.with_columns(pl.concat_str(exprs).alias('__join_key__'))


def key_diagnostics(df: pl.DataFrame, label: str) -> dict:
    total = df.height
    non_empty = df.filter(pl.col('__join_key__').str.strip_chars() != '')
    empty_count = total - non_empty.height
    unique_count = non_empty.select('__join_key__').n_unique()
    duplicate_rows = non_empty.height - unique_count
    dup_examples = (
        non_empty
        .group_by('__join_key__')
        .len()
        .filter(pl.col('len') > 1)
        .sort('len', descending=True)
        .head(20)
    )
    return {
        'label': label,
        'total': total,
        'non_empty': non_empty.height,
        'empty_count': empty_count,
        'unique_count': unique_count,
        'duplicate_rows': duplicate_rows,
        'dup_examples': dup_examples,
    }


def print_key_diagnostics(diag: dict):
    print(
        f"Diagnostic cles {diag['label']} : "
        f"{diag['total']} lignes, {diag['non_empty']} cles non vides, "
        f"{diag['unique_count']} cles uniques, {diag['empty_count']} cles vides, "
        f"{diag['duplicate_rows']} lignes en doublon"
    )
    if diag['dup_examples'].height:
        print(f"Top doublons {diag['label']} :")
        print(diag['dup_examples'])


def write_diagnostic_excel(out_path: str, left_diag: dict, right_diag: dict):
    diag_path = Path(out_path).with_name(f"{Path(out_path).stem}_diagnostic.xlsx")
    with pd.ExcelWriter(diag_path, engine='xlsxwriter') as writer:
        pd.DataFrame([
            ['A lignes', left_diag['total']],
            ['A cles non vides', left_diag['non_empty']],
            ['A cles uniques', left_diag['unique_count']],
            ['A cles vides', left_diag['empty_count']],
            ['A lignes en doublon', left_diag['duplicate_rows']],
            ['B lignes', right_diag['total']],
            ['B cles non vides', right_diag['non_empty']],
            ['B cles uniques', right_diag['unique_count']],
            ['B cles vides', right_diag['empty_count']],
            ['B lignes en doublon', right_diag['duplicate_rows']],
        ], columns=['Indicateur', 'Valeur']).to_excel(writer, sheet_name='Diagnostic', index=False)
        left_diag['dup_examples'].to_pandas().to_excel(writer, sheet_name='Doublons A', index=False)
        right_diag['dup_examples'].to_pandas().to_excel(writer, sheet_name='Doublons B', index=False)
    print(f"Diagnostic ecrit : {diag_path}")


def excel_sheet_name(base: str, part: int | None = None) -> str:
    suffix = "" if part is None else f" {part}"
    return f"{base[:31 - len(suffix)]}{suffix}"


def write_polars_excel(writer: pd.ExcelWriter, df: pl.DataFrame, sheet_name: str):
    total = df.height
    if total <= EXCEL_DATA_ROWS_PER_SHEET:
        df.to_pandas().to_excel(writer, sheet_name=excel_sheet_name(sheet_name), index=False)
        return

    print(
        f"Onglet '{sheet_name}' trop grand ({total:,} lignes). "
        f"Decoupage en plusieurs feuilles Excel.".replace(",", " ")
    )
    part = 1
    offset = 0
    while offset < total:
        chunk = df.slice(offset, EXCEL_DATA_ROWS_PER_SHEET)
        chunk.to_pandas().to_excel(writer, sheet_name=excel_sheet_name(sheet_name, part), index=False)
        offset += EXCEL_DATA_ROWS_PER_SHEET
        part += 1


def compare(
    left_path: str,
    right_path: str,
    out_path: str,
    sep: str = 'auto',
    left_keys: list[str] | None = None,
    right_keys: list[str] | None = None,
    col_map: dict[str, str] | None = None,
    strict_keys: bool = True,
):
    t0 = time.perf_counter()
    tracemalloc.start()

    left_key_cols = left_keys or LEFT_KEYS
    right_key_cols = right_keys or RIGHT_KEYS
    col_map = col_map or COL_MAP

    left = add_join_key(normalize(read_any(left_path, sep)), left_key_cols)
    right = add_join_key(normalize(read_any(right_path, sep)), right_key_cols)

    left_diag = key_diagnostics(left, 'A')
    right_diag = key_diagnostics(right, 'B')
    print_key_diagnostics(left_diag)
    print_key_diagnostics(right_diag)
    if strict_keys and (
        left_diag['empty_count']
        or right_diag['empty_count']
        or left_diag['duplicate_rows']
        or right_diag['duplicate_rows']
    ):
        write_diagnostic_excel(out_path, left_diag, right_diag)
        raise ValueError(
            "Cles vides ou dupliquees detectees. Jointure arretee pour eviter une explosion many-to-many. "
            "Corrige les cles, change de colonnes cles, ou mets strict_keys=False si tu veux forcer."
        )

    left = left.filter(pl.col('__join_key__').str.strip_chars() != '')
    right = right.filter(pl.col('__join_key__').str.strip_chars() != '')

    left_key_values = set(left.select('__join_key__').to_series().to_list())
    right_key_values = set(right.select('__join_key__').to_series().to_list())
    common = left_key_values & right_key_values
    only_left = left.filter(~pl.col('__join_key__').is_in(list(common))).drop('__join_key__')
    only_right = right.filter(~pl.col('__join_key__').is_in(list(common))).drop('__join_key__')

    joined = left.join(right, on='__join_key__', how='inner', suffix='__B')

    comparable = [(a, b) for a, b in col_map.items() if a not in left_key_cols and b in right.columns and a in left.columns]
    diff_exprs = []
    for a, b in comparable:
        b_joined = b if b not in left.columns else f'{b}__B'
        if b_joined in joined.columns:
            diff_exprs.append((pl.col(a).cast(pl.Utf8).fill_null('') != pl.col(b_joined).cast(pl.Utf8).fill_null('')).alias(f'__diff__{a}'))

    if diff_exprs:
        joined = joined.with_columns(diff_exprs)
        diff_cols = [c for c in joined.columns if c.startswith('__diff__')]
        any_diff = pl.any_horizontal([pl.col(c) for c in diff_cols])
        different = joined.filter(any_diff)
        identical = joined.filter(~any_diff)
    else:
        different = joined.head(0)
        identical = joined

    identical_out = identical.drop([c for c in identical.columns if c.startswith('__diff__')])
    different_out = different.drop([c for c in different.columns if c.startswith('__diff__')])

    with pd.ExcelWriter(out_path, engine='xlsxwriter') as writer:
        write_polars_excel(writer, identical_out, 'Identiques')
        write_polars_excel(writer, different_out, 'Differentes')
        write_polars_excel(writer, only_left, 'Dans A seulement')
        write_polars_excel(writer, only_right, 'Dans B seulement')
        pd.DataFrame({'colonne_A': list(col_map.keys()), 'colonne_B': list(col_map.values())}).to_excel(writer, sheet_name='Mapping colonnes', index=False)
        pd.DataFrame([
            ['Lignes A', left.height],
            ['Lignes B', right.height],
            ['Clés communes', len(common)],
            ['Identiques', identical.height],
            ['Différentes', different.height],
            ['Dans A seulement', only_left.height],
            ['Dans B seulement', only_right.height],
            ['Clés A', ', '.join(left_key_cols)],
            ['Clés B', ', '.join(right_key_cols)],
        ], columns=['Indicateur', 'Valeur']).to_excel(writer, sheet_name='Recapitulatif', index=False)

    current, peak = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    print(f'Fichier écrit: {out_path}')
    print(f'Temps: {time.perf_counter() - t0:.2f}s | Pic mémoire Python: {peak / 1024 / 1024:.1f} MB')


def run_with_params(params: dict):
    compare(
        params["left"],
        params["right"],
        params["out"],
        params.get("sep", "auto"),
        params.get("left_keys"),
        params.get("right_keys"),
        params.get("col_map"),
        params.get("strict_keys", True),
    )


class QueueWriter:
    def __init__(self, output_queue: queue.Queue):
        self.output_queue = output_queue

    def write(self, text: str):
        if text:
            self.output_queue.put(text)
        return len(text)

    def flush(self):
        pass


def get_columns(path: str, sep: str = 'auto') -> list[str]:
    sep = normalize_separator(sep)
    ext = os.path.splitext(path)[1].lower()
    if ext in {'.xlsx', '.xls'}:
        return list(pd.read_excel(path, dtype=str, nrows=0).columns)
    if sep is None or sep == 'auto':
        sep = detect_separator(path)
    return pl.read_csv(path, separator=sep, n_rows=0, infer_schema_length=0).columns


def launch_tkinter_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Comparateur CSV / Excel")
    root.geometry("1180x820")

    left_var = tk.StringVar(value=PARAMETRES_IDE.get("left", ""))
    right_var = tk.StringVar(value=PARAMETRES_IDE.get("right", ""))
    out_var = tk.StringVar(value=PARAMETRES_IDE.get("out", "comparaison_polars_mapping.xlsx"))
    sep_var = tk.StringVar(value=PARAMETRES_IDE.get("sep", "auto"))
    strict_var = tk.BooleanVar(value=PARAMETRES_IDE.get("strict_keys", True))
    status_var = tk.StringVar(value="Pret")

    left_columns: list[str] = []
    right_columns: list[str] = []
    log_queue: queue.Queue = queue.Queue()

    def browse_file(var: tk.StringVar):
        path = filedialog.askopenfilename(
            title="Choisir un fichier",
            filetypes=[
                ("CSV / Excel", "*.csv *.xlsx *.xls"),
                ("CSV", "*.csv"),
                ("Excel", "*.xlsx *.xls"),
                ("Tous les fichiers", "*.*"),
            ],
        )
        if path:
            var.set(path)

    def browse_out():
        path = filedialog.asksaveasfilename(
            title="Fichier de sortie",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=os.path.basename(out_var.get() or "comparaison.xlsx"),
        )
        if path:
            out_var.set(path)

    def fill_listbox(listbox: tk.Listbox, columns: list[str], selected: list[str]):
        listbox.delete(0, tk.END)
        for col in columns:
            listbox.insert(tk.END, col)
            if col in selected:
                listbox.selection_set(tk.END)

    def load_columns():
        nonlocal left_columns, right_columns
        try:
            if not left_var.get() or not right_var.get():
                messagebox.showwarning("Fichiers manquants", "Choisis le fichier A et le fichier B.")
                return
            left_columns = get_columns(left_var.get(), sep_var.get())
            right_columns = get_columns(right_var.get(), sep_var.get())
            fill_listbox(left_keys_box, left_columns, PARAMETRES_IDE.get("left_keys", []))
            fill_listbox(right_keys_box, right_columns, PARAMETRES_IDE.get("right_keys", []))
            left_col_combo["values"] = left_columns
            right_col_combo["values"] = right_columns
            if left_columns:
                left_col_combo.set(left_columns[0])
            if right_columns:
                right_col_combo.set(right_columns[0])
            status_var.set(f"Colonnes chargees : A={len(left_columns)} colonnes, B={len(right_columns)} colonnes")
        except Exception as exc:
            messagebox.showerror("Erreur chargement colonnes", str(exc))

    def selected_values(listbox: tk.Listbox) -> list[str]:
        return [listbox.get(i) for i in listbox.curselection()]

    def add_mapping():
        a = left_col_combo.get().strip()
        b = right_col_combo.get().strip()
        if not a or not b:
            return
        for item in mapping_tree.get_children():
            values = mapping_tree.item(item, "values")
            if values and values[0] == a:
                mapping_tree.item(item, values=(a, b))
                return
        mapping_tree.insert("", tk.END, values=(a, b))

    def remove_mapping():
        for item in mapping_tree.selection():
            mapping_tree.delete(item)

    def clear_mapping():
        for item in mapping_tree.get_children():
            mapping_tree.delete(item)

    def auto_mapping_same_names():
        clear_mapping()
        right_set = set(right_columns)
        for col in left_columns:
            if col in right_set:
                mapping_tree.insert("", tk.END, values=(col, col))

    def load_default_mapping():
        clear_mapping()
        for a, b in PARAMETRES_IDE.get("col_map", COL_MAP).items():
            mapping_tree.insert("", tk.END, values=(a, b))

    def mapping_dict() -> dict[str, str]:
        result = {}
        for item in mapping_tree.get_children():
            a, b = mapping_tree.item(item, "values")
            if a and b:
                result[str(a)] = str(b)
        return result

    def append_log(text: str):
        log_text.configure(state="normal")
        log_text.insert(tk.END, text)
        log_text.see(tk.END)
        log_text.configure(state="disabled")

    def drain_log_queue():
        try:
            while True:
                append_log(log_queue.get_nowait())
        except queue.Empty:
            pass
        root.after(150, drain_log_queue)

    def build_params() -> dict:
        left_keys = selected_values(left_keys_box)
        right_keys = selected_values(right_keys_box)
        if not left_keys or not right_keys:
            raise ValueError("Selectionne au moins une colonne cle dans A et dans B.")
        col_map = mapping_dict()
        if not col_map:
            raise ValueError("Ajoute au moins une correspondance de colonnes dans le mapping.")
        return {
            "left": left_var.get(),
            "right": right_var.get(),
            "out": out_var.get(),
            "sep": sep_var.get(),
            "left_keys": left_keys,
            "right_keys": right_keys,
            "col_map": col_map,
            "strict_keys": strict_var.get(),
        }

    def run_compare_thread(params: dict):
        writer = QueueWriter(log_queue)
        try:
            with contextlib.redirect_stdout(writer), contextlib.redirect_stderr(writer):
                run_with_params(params)
            log_queue.put("\nTermine.\n")
            status_var.set("Termine")
        except Exception:
            log_queue.put("\nERREUR\n")
            log_queue.put(traceback.format_exc())
            status_var.set("Erreur")
        finally:
            run_button.configure(state="normal")

    def run_compare_gui():
        try:
            params = build_params()
        except Exception as exc:
            messagebox.showerror("Parametres invalides", str(exc))
            return
        log_text.configure(state="normal")
        log_text.delete("1.0", tk.END)
        log_text.configure(state="disabled")
        status_var.set("Comparaison en cours...")
        run_button.configure(state="disabled")
        thread = threading.Thread(target=run_compare_thread, args=(params,), daemon=True)
        thread.start()

    root.columnconfigure(0, weight=1)
    root.rowconfigure(3, weight=1)

    files_frame = ttk.LabelFrame(root, text="Fichiers")
    files_frame.grid(row=0, column=0, sticky="ew", padx=12, pady=8)
    files_frame.columnconfigure(1, weight=1)

    ttk.Label(files_frame, text="Fichier A").grid(row=0, column=0, sticky="w", padx=8, pady=5)
    ttk.Entry(files_frame, textvariable=left_var).grid(row=0, column=1, sticky="ew", padx=8, pady=5)
    ttk.Button(files_frame, text="Parcourir", command=lambda: browse_file(left_var)).grid(row=0, column=2, padx=8, pady=5)

    ttk.Label(files_frame, text="Fichier B").grid(row=1, column=0, sticky="w", padx=8, pady=5)
    ttk.Entry(files_frame, textvariable=right_var).grid(row=1, column=1, sticky="ew", padx=8, pady=5)
    ttk.Button(files_frame, text="Parcourir", command=lambda: browse_file(right_var)).grid(row=1, column=2, padx=8, pady=5)

    ttk.Label(files_frame, text="Sortie Excel").grid(row=2, column=0, sticky="w", padx=8, pady=5)
    ttk.Entry(files_frame, textvariable=out_var).grid(row=2, column=1, sticky="ew", padx=8, pady=5)
    ttk.Button(files_frame, text="Choisir", command=browse_out).grid(row=2, column=2, padx=8, pady=5)

    options_frame = ttk.Frame(files_frame)
    options_frame.grid(row=3, column=1, sticky="w", padx=8, pady=5)
    ttk.Label(options_frame, text="Separateur").pack(side=tk.LEFT)
    ttk.Combobox(options_frame, textvariable=sep_var, width=10, values=["auto", ";", ",", "\\t", "|"]).pack(side=tk.LEFT, padx=8)
    ttk.Checkbutton(options_frame, text="Bloquer cles vides / doublons", variable=strict_var).pack(side=tk.LEFT, padx=12)
    ttk.Button(options_frame, text="Charger les colonnes", command=load_columns).pack(side=tk.LEFT, padx=8)

    keys_frame = ttk.LabelFrame(root, text="Cles de jointure")
    keys_frame.grid(row=1, column=0, sticky="nsew", padx=12, pady=8)
    keys_frame.columnconfigure(0, weight=1)
    keys_frame.columnconfigure(1, weight=1)

    ttk.Label(keys_frame, text="Cles fichier A").grid(row=0, column=0, sticky="w", padx=8)
    ttk.Label(keys_frame, text="Cles fichier B").grid(row=0, column=1, sticky="w", padx=8)
    left_keys_box = tk.Listbox(keys_frame, selectmode=tk.MULTIPLE, height=8, exportselection=False)
    right_keys_box = tk.Listbox(keys_frame, selectmode=tk.MULTIPLE, height=8, exportselection=False)
    left_keys_box.grid(row=1, column=0, sticky="nsew", padx=8, pady=5)
    right_keys_box.grid(row=1, column=1, sticky="nsew", padx=8, pady=5)

    mapping_frame = ttk.LabelFrame(root, text="Mapping colonnes a comparer")
    mapping_frame.grid(row=2, column=0, sticky="nsew", padx=12, pady=8)
    mapping_frame.columnconfigure(2, weight=1)

    left_col_combo = ttk.Combobox(mapping_frame, width=38, values=[])
    right_col_combo = ttk.Combobox(mapping_frame, width=38, values=[])
    left_col_combo.grid(row=0, column=0, padx=8, pady=6)
    right_col_combo.grid(row=0, column=1, padx=8, pady=6)
    ttk.Button(mapping_frame, text="Ajouter / remplacer", command=add_mapping).grid(row=0, column=2, sticky="w", padx=8)

    mapping_tree = ttk.Treeview(mapping_frame, columns=("A", "B"), show="headings", height=8)
    mapping_tree.heading("A", text="Colonne A")
    mapping_tree.heading("B", text="Colonne B")
    mapping_tree.grid(row=1, column=0, columnspan=3, sticky="nsew", padx=8, pady=5)

    mapping_buttons = ttk.Frame(mapping_frame)
    mapping_buttons.grid(row=2, column=0, columnspan=3, sticky="w", padx=8, pady=5)
    ttk.Button(mapping_buttons, text="Supprimer selection", command=remove_mapping).pack(side=tk.LEFT, padx=4)
    ttk.Button(mapping_buttons, text="Vider mapping", command=clear_mapping).pack(side=tk.LEFT, padx=4)
    ttk.Button(mapping_buttons, text="Mapping noms identiques", command=auto_mapping_same_names).pack(side=tk.LEFT, padx=4)
    ttk.Button(mapping_buttons, text="Mapping par defaut", command=load_default_mapping).pack(side=tk.LEFT, padx=4)

    bottom_frame = ttk.Frame(root)
    bottom_frame.grid(row=3, column=0, sticky="nsew", padx=12, pady=8)
    bottom_frame.columnconfigure(0, weight=1)
    bottom_frame.rowconfigure(1, weight=1)

    actions = ttk.Frame(bottom_frame)
    actions.grid(row=0, column=0, sticky="ew")
    run_button = ttk.Button(actions, text="Lancer la comparaison", command=run_compare_gui)
    run_button.pack(side=tk.LEFT)
    ttk.Label(actions, textvariable=status_var).pack(side=tk.LEFT, padx=12)

    log_text = tk.Text(bottom_frame, height=12, state="disabled", wrap="word")
    log_text.grid(row=1, column=0, sticky="nsew", pady=6)

    load_default_mapping()
    drain_log_queue()
    root.mainloop()


def main(argv=None):
    parser = argparse.ArgumentParser(description='Comparaison Polars avec clés A/B de noms différents.')
    parser.add_argument('--left', default="BO_1mars_2mars_2025.csv")
    parser.add_argument('--right', default="Looker_MOVE_1mars_2mars_2025.csv")
    parser.add_argument('--out', default='comparaison_polars_mapping.xlsx')
    parser.add_argument('--sep', default='auto')
    parser.add_argument('--left-keys', nargs='+', default=LEFT_KEYS)
    parser.add_argument('--right-keys', nargs='+', default=RIGHT_KEYS)
    parser.add_argument('--allow-duplicate-keys', action='store_true')
    parser.add_argument(
        '--col-map-json',
        default=None,
        help='Mapping JSON colonne A vers colonne B. Exemple: {"Vin":"MoveMobilize Fs VIN"}',
    )
    args = parser.parse_args(argv)
    col_map = json.loads(args.col_map_json) if args.col_map_json else COL_MAP
    compare(
        args.left,
        args.right,
        args.out,
        args.sep,
        args.left_keys,
        args.right_keys,
        col_map,
        strict_keys=not args.allow_duplicate_keys,
    )


if __name__ == '__main__':
    if LANCER_INTERFACE_TKINTER and len(sys.argv) == 1:
        launch_tkinter_gui()
    elif UTILISER_PARAMETRES_IDE and len(sys.argv) == 1:
        print("Mode IDE actif : lancement avec PARAMETRES_IDE.")
        run_with_params(PARAMETRES_IDE)
    else:
        main()
