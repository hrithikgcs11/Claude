"""CLI entry point: `python -m ppt_builder spec.json -o out.pptx`.

Supports JSON and YAML specs, either template-driven (kickoff/proposal/status)
or a custom slide-by-slide list.

Example spec (custom):

    {
      "type": "custom",
      "meta": {"title": "Project Atlas", "client": "ACME", "theme": "navy"},
      "slides": [
        {"kind": "cover"},
        {"kind": "agenda", "items": ["Context", "Approach", "Outcomes"]},
        {"kind": "content", "title": "Objective", "bullets": ["..."]},
        {"kind": "closing"}
      ]
    }
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Optional

from .builder import Deck
from .templates import build_from_spec


def _load(path: Path) -> dict:
    text = path.read_text()
    if path.suffix.lower() in (".yaml", ".yml"):
        import yaml  # type: ignore
        return yaml.safe_load(text)
    return json.loads(text)


def _build_custom(spec: dict, theme: Optional[str] = None) -> Deck:
    meta = spec.get("meta", {})
    theme_name = theme or spec.get("theme") or meta.get("theme") or "consulting"
    deck = Deck(
        title=meta.get("title", "Deck"),
        subtitle=meta.get("subtitle", ""),
        client=meta.get("client", ""),
        author=meta.get("author", ""),
        date=meta.get("date", ""),
        theme=theme_name,
        footer=meta.get("footer"),
    )
    for slide in spec.get("slides", []):
        kind = slide.pop("kind")
        deck.add(kind, **slide)
    return deck


def main(argv: Optional[list] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="ppt_builder",
        description="Build a consulting-style PowerPoint deck from a JSON/YAML spec.",
    )
    parser.add_argument("spec", type=Path, help="Path to JSON or YAML spec file")
    parser.add_argument("-o", "--output", type=Path, required=True, help="Output .pptx path")
    parser.add_argument("--theme", default=None, help="Theme name (overrides spec): consulting | navy | emerald | mono")
    args = parser.parse_args(argv)

    spec = _load(args.spec)
    kind = spec.get("type") or spec.get("template") or "kickoff"
    if kind == "custom":
        deck = _build_custom(spec, theme=args.theme)
    else:
        deck = build_from_spec(spec, theme=args.theme)
    out = deck.save(args.output)
    print(f"Wrote {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
