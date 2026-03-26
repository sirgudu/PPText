"""
Command-line interface for PPText.

Usage::

    pptext presentation.pptxt                  # → presentation.pptx
    pptext presentation.pptxt -o sortie.pptx   # nom de sortie explicite
    pptext presentation.pptxt -t modele.pptx   # utiliser un template
    pptext --layouts                            # lister les layouts disponibles
    pptext --layouts -t modele.pptx             # layouts du template
"""

import argparse
import os
import sys

from .parser import parse
from .generator import generate, list_layouts
from . import __version__


def main():
    ap = argparse.ArgumentParser(
        prog="pptext",
        description="PPText — génère des PowerPoint à partir de texte simple, façon Beamer.",
    )
    ap.add_argument(
        "input",
        nargs="?",
        help="Fichier source .pptxt",
    )
    ap.add_argument(
        "-o", "--output",
        help="Fichier de sortie .pptx (défaut : <input>.pptx)",
    )
    ap.add_argument(
        "-t", "--template",
        help="Template PowerPoint (.pptx) à utiliser",
    )
    ap.add_argument(
        "--layouts",
        action="store_true",
        help="Lister les layouts disponibles dans le template et quitter",
    )
    ap.add_argument(
        "-v", "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )

    args = ap.parse_args()

    # ── list layouts mode ─────────────────────────────────────────────
    if args.layouts:
        layouts = list_layouts(args.template)
        print("Layouts disponibles :")
        for idx, name in layouts:
            print(f"  {idx}: {name}")
        sys.exit(0)

    # ── compile mode ──────────────────────────────────────────────────
    if not args.input:
        ap.error("un fichier source .pptxt est requis")

    if not os.path.exists(args.input):
        print(f"Erreur : fichier introuvable — {args.input}", file=sys.stderr)
        sys.exit(1)

    with open(args.input, encoding="utf-8") as f:
        text = f.read()

    doc = parse(text)

    # CLI overrides
    if args.template:
        doc.metadata["template"] = args.template
    doc.metadata["_base_dir"] = os.path.dirname(os.path.abspath(args.input))

    # output path
    if args.output:
        output = args.output
    else:
        output = os.path.splitext(args.input)[0] + ".pptx"

    result = generate(doc, output)
    print(f"✓ {result}")


if __name__ == "__main__":
    main()
