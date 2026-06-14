#!/usr/bin/env python3
"""
Genere un explore LookML unique a partir de fichiers de views.

Le script accepte des fichiers ou dossiers contenant des views LookML. Il peut :
- extraire les noms de views et les champs utiles ;
- reprendre les jointures d'un modele LookML source avec --model ;
- deduire des jointures simples depuis les references ${view.field} et les
  champs de type cle etrangere (*_id) ;
- produire un fichier .model.lkml avec un seul explore ;
- produire un rapport JSON listant toutes les jointures trouvees/deduites.

Exemples :
    python MacBook/divers/lookml_generator.py views/ --base-view orders

    python MacBook/divers/lookml_generator.py views/*.view.lkml \
        --model legacy.model.lkml \
        --explore-name migration_explore \
        --output migration_explore.model.lkml \
        --joins-report migration_joins.json
"""

from __future__ import annotations

import argparse
import glob
import json
import re
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Iterable


VIEW_RE = re.compile(r"\bview\s*:\s*([A-Za-z_][\w]*)\s*\{")
EXPLORE_RE = re.compile(r"\bexplore\s*:\s*([A-Za-z_][\w]*)\s*\{")
JOIN_RE = re.compile(r"\bjoin\s*:\s*([A-Za-z_][\w]*)\s*\{")
FIELD_RE = re.compile(
    r"\b(dimension|dimension_group|measure|filter|parameter)\s*:\s*([A-Za-z_][\w]*)\s*\{"
)
REF_RE = re.compile(r"\$\{\s*([A-Za-z_][\w]*)\.([A-Za-z_][\w]*)\s*\}")


@dataclass
class FieldInfo:
    kind: str
    name: str
    body: str
    primary_key: bool = False
    references: list[tuple[str, str]] = field(default_factory=list)


@dataclass
class ViewInfo:
    name: str
    path: str
    fields: dict[str, FieldInfo] = field(default_factory=dict)

    @property
    def primary_keys(self) -> list[str]:
        keys = [name for name, info in self.fields.items() if info.primary_key]
        if "id" in self.fields and "id" not in keys:
            keys.append("id")
        return keys


@dataclass
class JoinInfo:
    name: str
    from_view: str
    to_view: str
    sql_on: str
    relationship: str = "many_to_one"
    join_type: str = "left_outer"
    source: str = "inferred"
    raw: str | None = None


def strip_line_comments(text: str) -> str:
    lines = []
    for line in text.splitlines():
        if line.lstrip().startswith("#"):
            continue
        lines.append(line)
    return "\n".join(lines)


def find_matching_brace(text: str, opening_brace_index: int) -> int:
    depth = 0
    in_string: str | None = None
    escaped = False

    for index in range(opening_brace_index, len(text)):
        char = text[index]
        if in_string:
            if escaped:
                escaped = False
            elif char == "\\":
                escaped = True
            elif char == in_string:
                in_string = None
            continue

        if char in {"'", '"'}:
            in_string = char
        elif char == "{":
            depth += 1
        elif char == "}":
            depth -= 1
            if depth == 0:
                return index

    raise ValueError("Bloc LookML non ferme : accolade fermante manquante")


def iter_named_blocks(
    text: str, pattern: re.Pattern[str], name_group: int = 1
) -> Iterable[tuple[str, str]]:
    for match in pattern.finditer(text):
        name = match.group(name_group)
        opening = text.find("{", match.end() - 1)
        if opening == -1:
            continue
        closing = find_matching_brace(text, opening)
        yield name, text[opening + 1 : closing]


def iter_field_blocks(text: str) -> Iterable[tuple[str, str, str]]:
    for match in FIELD_RE.finditer(text):
        kind = match.group(1)
        name = match.group(2)
        opening = text.find("{", match.end() - 1)
        if opening == -1:
            continue
        closing = find_matching_brace(text, opening)
        yield kind, name, text[opening + 1 : closing]


def discover_input_files(inputs: list[str]) -> list[Path]:
    files: list[Path] = []
    for value in inputs:
        matches = [Path(p) for p in glob.glob(value)]
        candidates = matches or [Path(value)]
        for candidate in candidates:
            if candidate.is_dir():
                files.extend(sorted(candidate.rglob("*.lkml")))
                files.extend(sorted(candidate.rglob("*.lookml")))
            elif candidate.is_file():
                files.append(candidate)

    unique: dict[str, Path] = {}
    for path in files:
        unique[str(path.resolve())] = path
    return list(unique.values())


def parse_views(paths: list[Path]) -> dict[str, ViewInfo]:
    views: dict[str, ViewInfo] = {}
    for path in paths:
        text = strip_line_comments(path.read_text(encoding="utf-8"))
        for view_name, view_body in iter_named_blocks(text, VIEW_RE):
            view = ViewInfo(name=view_name, path=str(path))
            for kind, field_name, field_body in iter_field_blocks(view_body):
                view.fields[field_name] = FieldInfo(
                    kind=kind,
                    name=field_name,
                    body=field_body,
                    primary_key=bool(re.search(r"\bprimary_key\s*:\s*yes\b", field_body)),
                    references=REF_RE.findall(field_body),
                )
            views[view_name] = view
    return views


def parse_model_joins(model_path: Path, known_views: set[str]) -> list[JoinInfo]:
    text = strip_line_comments(model_path.read_text(encoding="utf-8"))
    joins: list[JoinInfo] = []
    for explore_name, explore_body in iter_named_blocks(text, EXPLORE_RE):
        for join_name, join_body in iter_named_blocks(explore_body, JOIN_RE):
            sql_on_match = re.search(r"\bsql_on\s*:\s*(.*?);;", join_body, flags=re.DOTALL)
            if not sql_on_match:
                continue
            relationship = read_property(join_body, "relationship") or "many_to_one"
            join_type = read_property(join_body, "type") or "left_outer"
            refs = REF_RE.findall(sql_on_match.group(1))
            from_view = explore_name
            to_view = join_name
            if refs:
                views_in_sql = [view for view, _ in refs if view in known_views]
                if join_name in views_in_sql:
                    to_view = join_name
                other_views = [view for view in views_in_sql if view != join_name]
                if other_views:
                    from_view = other_views[0]
            joins.append(
                JoinInfo(
                    name=join_name,
                    from_view=from_view,
                    to_view=to_view,
                    sql_on=normalize_spaces(sql_on_match.group(1)),
                    relationship=relationship,
                    join_type=join_type,
                    source=f"model:{explore_name}",
                    raw=join_body.strip(),
                )
            )
    return joins


def read_property(body: str, name: str) -> str | None:
    match = re.search(rf"\b{re.escape(name)}\s*:\s*([^\n;]+)", body)
    if not match:
        return None
    return match.group(1).strip()


def normalize_spaces(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def singularize(name: str) -> str:
    if name.endswith("ies"):
        return name[:-3] + "y"
    if name.endswith("ses"):
        return name[:-2]
    if name.endswith("s") and not name.endswith("ss"):
        return name[:-1]
    return name


def infer_joins(views: dict[str, ViewInfo], base_view: str) -> list[JoinInfo]:
    joins: list[JoinInfo] = []
    known_view_names = set(views)

    for view in views.values():
        for field_info in view.fields.values():
            for ref_view, ref_field in field_info.references:
                if ref_view == view.name or ref_view not in known_view_names:
                    continue
                joins.append(
                    JoinInfo(
                        name=ref_view,
                        from_view=view.name,
                        to_view=ref_view,
                        sql_on=f"${{{view.name}.{field_info.name}}} = ${{{ref_view}.{ref_field}}}",
                        relationship="many_to_one",
                        source=f"reference:{view.name}.{field_info.name}",
                    )
                )

    for view in views.values():
        for field_name in view.fields:
            if not field_name.endswith("_id") or field_name == "id":
                continue
            stem = field_name[:-3]
            target_names = [
                stem,
                f"{stem}s",
                singularize(stem),
                f"{singularize(stem)}s",
            ]
            for target_name in target_names:
                if target_name not in views or target_name == view.name:
                    continue
                target_key = pick_primary_key(views[target_name], preferred=(field_name, "id"))
                if not target_key:
                    continue
                joins.append(
                    JoinInfo(
                        name=target_name,
                        from_view=view.name,
                        to_view=target_name,
                        sql_on=f"${{{view.name}.{field_name}}} = ${{{target_name}.{target_key}}}",
                        relationship="many_to_one",
                        source=f"foreign_key:{view.name}.{field_name}",
                    )
                )
                break

    return order_joins(deduplicate_joins(joins), base_view, views)


def pick_primary_key(view: ViewInfo, preferred: tuple[str, ...] = ()) -> str | None:
    for name in preferred:
        if name in view.fields:
            return name
    keys = view.primary_keys
    return keys[0] if keys else None


def deduplicate_joins(joins: list[JoinInfo]) -> list[JoinInfo]:
    seen: set[tuple[str, str, str]] = set()
    unique: list[JoinInfo] = []
    for join in joins:
        key = (join.from_view, join.to_view, join.sql_on)
        if key in seen:
            continue
        seen.add(key)
        unique.append(join)
    return unique


def order_joins(joins: list[JoinInfo], base_view: str, views: dict[str, ViewInfo]) -> list[JoinInfo]:
    ordered: list[JoinInfo] = []
    remaining = joins[:]
    included = {base_view}

    while remaining:
        progressed = False
        for join in remaining[:]:
            if join.from_view in included and join.to_view not in included:
                ordered.append(join)
                included.add(join.to_view)
                remaining.remove(join)
                progressed = True
            elif join.to_view in included and join.from_view not in included:
                ordered.append(reverse_join(join))
                included.add(join.from_view)
                remaining.remove(join)
                progressed = True
        if not progressed:
            ordered.extend(remaining)
            break

    for view_name in views:
        if view_name == base_view or view_name in {join.to_view for join in ordered}:
            continue
        fallback_key = pick_primary_key(views[view_name])
        sql_on = "1 = 1"
        source = "fallback:no_join_detected"
        if fallback_key:
            source = f"fallback:missing_path_to_{view_name}"
        ordered.append(
            JoinInfo(
                name=view_name,
                from_view=base_view,
                to_view=view_name,
                sql_on=sql_on,
                relationship="many_to_many",
                source=source,
            )
        )
    return ordered


def reverse_join(join: JoinInfo) -> JoinInfo:
    return JoinInfo(
        name=join.from_view,
        from_view=join.to_view,
        to_view=join.from_view,
        sql_on=join.sql_on,
        relationship=reverse_relationship(join.relationship),
        join_type=join.join_type,
        source=f"{join.source}:reversed",
        raw=join.raw,
    )


def reverse_relationship(relationship: str) -> str:
    mapping = {
        "many_to_one": "one_to_many",
        "one_to_many": "many_to_one",
        "one_to_one": "one_to_one",
        "many_to_many": "many_to_many",
    }
    return mapping.get(relationship, relationship)


def merge_model_and_inferred_joins(
    model_joins: list[JoinInfo], inferred_joins: list[JoinInfo], base_view: str, views: dict[str, ViewInfo]
) -> list[JoinInfo]:
    merged = deduplicate_joins(model_joins + inferred_joins)
    return order_joins(merged, base_view, views)


def render_model(explore_name: str, base_view: str, joins: list[JoinInfo], include_header: bool = True) -> str:
    lines: list[str] = []
    if include_header:
        lines.extend(
            [
                "# Fichier genere par lookml_generator.py",
                "# Verifier les jointures marquees fallback avant usage en production.",
                "",
            ]
        )
    lines.append(f"explore: {explore_name} {{")
    if explore_name != base_view:
        lines.append(f"  from: {base_view}")
    lines.append("")

    used_join_names: dict[str, int] = {}
    for join in joins:
        join_name = join.to_view
        used_join_names[join_name] = used_join_names.get(join_name, 0) + 1
        alias = join_name if used_join_names[join_name] == 1 else f"{join_name}_{used_join_names[join_name]}"
        lines.append(f"  join: {alias} {{")
        if alias != join_name:
            lines.append(f"    from: {join_name}")
        lines.append(f"    type: {join.join_type}")
        lines.append(f"    relationship: {join.relationship}")
        lines.append(f"    sql_on: {join.sql_on} ;;")
        lines.append(f"    # source: {join.source}")
        lines.append("  }")
        lines.append("")

    lines.append("}")
    return "\n".join(lines) + "\n"


def write_report(path: Path, views: dict[str, ViewInfo], joins: list[JoinInfo]) -> None:
    report = {
        "views": [
            {
                "name": view.name,
                "path": view.path,
                "primary_keys": view.primary_keys,
                "field_count": len(view.fields),
            }
            for view in views.values()
        ],
        "joins": [asdict(join) for join in joins],
    }
    path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Cree un explore LookML unique depuis des fichiers de views et liste les jointures."
    )
    parser.add_argument("inputs", nargs="+", help="Fichiers, dossiers ou globs contenant les views LookML.")
    parser.add_argument("--model", help="Modele LookML source pour reprendre les jointures existantes.")
    parser.add_argument("--base-view", help="View de depart de l'explore. Par defaut : premiere view trouvee.")
    parser.add_argument("--explore-name", help="Nom de l'explore genere. Par defaut : valeur de --base-view.")
    parser.add_argument("--output", default="explore_unique.model.lkml", help="Fichier LookML de sortie.")
    parser.add_argument(
        "--joins-report",
        default="explore_unique_joins.json",
        help="Rapport JSON des views et jointures detectees.",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Echoue si certaines views n'ont pas de chemin de jointure detecte.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    input_files = discover_input_files(args.inputs)
    if not input_files:
        print("Aucun fichier LookML trouve en entree.", file=sys.stderr)
        return 2

    views = parse_views(input_files)
    if not views:
        print("Aucune view LookML detectee dans les entrees.", file=sys.stderr)
        return 2

    base_view = args.base_view or next(iter(views))
    if base_view not in views:
        print(f"View de base introuvable: {base_view}", file=sys.stderr)
        print("Views disponibles: " + ", ".join(sorted(views)), file=sys.stderr)
        return 2

    inferred_joins = infer_joins(views, base_view)
    model_joins: list[JoinInfo] = []
    if args.model:
        model_joins = parse_model_joins(Path(args.model), set(views))

    joins = merge_model_and_inferred_joins(model_joins, inferred_joins, base_view, views)
    fallback_joins = [join for join in joins if join.source.startswith("fallback")]
    if args.strict and fallback_joins:
        print("Jointures manquantes en mode strict:", file=sys.stderr)
        for join in fallback_joins:
            print(f"- {join.to_view}: {join.source}", file=sys.stderr)
        return 1

    explore_name = args.explore_name or base_view
    Path(args.output).write_text(render_model(explore_name, base_view, joins), encoding="utf-8")
    write_report(Path(args.joins_report), views, joins)

    print(f"Views detectees: {len(views)}")
    print(f"Jointures generees: {len(joins)}")
    if fallback_joins:
        print(f"Attention: {len(fallback_joins)} jointure(s) fallback a verifier.")
    print(f"Explore genere: {args.output}")
    print(f"Rapport jointures: {args.joins_report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
