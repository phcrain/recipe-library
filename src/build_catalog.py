from __future__ import annotations

import argparse
import hashlib
import json
import re
from pathlib import Path
from typing import Any

import yaml
from docx import Document


def to_snake(stem: str) -> str:
    s = stem.strip().lower()
    s = re.sub(r"[^a-z0-9]+", "_", s)
    s = re.sub(r"_+", "_", s).strip("_")
    return s or "untitled_recipe"


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def extract_docx_text(path: Path) -> tuple[str, list[str]]:
    doc = Document(str(path))
    lines: list[str] = []

    for p in doc.paragraphs:
        text = " ".join(p.text.split())
        if text:
            lines.append(text)

    for table in doc.tables:
        for row in table.rows:
            cells = [" ".join(c.text.split()) for c in row.cells]
            cells = [c for c in cells if c]
            if cells:
                lines.append(" | ".join(cells))

    title = lines[0] if lines else to_snake(path.stem).replace("_", " ").title()
    return title, lines


def load_overrides(path: Path) -> dict[str, dict[str, Any]]:
    if not path.exists():
        return {}
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    if not isinstance(data, dict):
        return {}
    recipes = data.get("recipes", data)
    return recipes if isinstance(recipes, dict) else {}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--docx-dir", type=Path, required=True)
    parser.add_argument("--pdf-dir", type=Path, required=True)
    parser.add_argument("--overrides", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()

    overrides = load_overrides(args.overrides)
    entries: list[dict[str, Any]] = []

    if args.docx_dir.exists():
        for docx_path in sorted(args.docx_dir.glob("*.docx")):
            if docx_path.name.startswith("~$"):
                continue
            slug = docx_path.stem
            pdf_path = args.pdf_dir / f"{slug}.pdf"
            title, lines = extract_docx_text(docx_path)
            digest = sha256_file(docx_path)

            override = overrides.get(slug, {}) if isinstance(overrides.get(slug), dict) else {}
            tags = override.get("tags", [])
            aliases = override.get("aliases", [])
            search_blob = " ".join(
                [title, slug, " ".join(lines), " ".join(tags), " ".join(aliases)]
            ).lower()

            entries.append(
                {
                    "slug": slug,
                    "title": override.get("title", title),
                    "docx_path": docx_path.as_posix(),
                    "pdf_path": pdf_path.as_posix() if pdf_path.exists() else None,
                    "docx_sha256": digest,
                    "course": override.get("course"),
                    "cuisine": override.get("cuisine"),
                    "dietary": override.get("dietary", []),
                    "tags": tags,
                    "aliases": aliases,
                    "preview_lines": lines[:8],
                    "search_blob": search_blob,
                }
            )

    catalog = {
        "version": 1,
        "count": len(entries),
        "recipes": entries,
    }

    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(
        json.dumps(catalog, indent=2, sort_keys=False) + "\n",
        encoding="utf-8",
    )


if __name__ == "__main__":
    main()