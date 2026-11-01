"""Command line helpers.

    python -m fs_pptx inspect TEMPLATE            # list layouts + placeholder idx
    python -m fs_pptx guide TEMPLATE OUT.pptx     # labelled sample slide per layout
"""

import argparse
import json
import sys

from .deck import Deck
from .template import describe_layouts, format_layouts, open_template


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(prog="python -m fs_pptx")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_inspect = sub.add_parser("inspect", help="List the template's layouts and placeholders")
    p_inspect.add_argument("template")
    p_inspect.add_argument("--json", action="store_true", help="Machine-readable output")

    p_guide = sub.add_parser("guide", help="Write a deck with one labelled slide per layout")
    p_guide.add_argument("template")
    p_guide.add_argument("output")

    args = parser.parse_args(argv)
    if args.cmd == "inspect":
        prs = open_template(args.template)
        print(json.dumps(describe_layouts(prs), indent=2) if args.json else format_layouts(prs))
    elif args.cmd == "guide":
        out = Deck(args.template).layout_guide(args.output)
        print(f"Wrote {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
