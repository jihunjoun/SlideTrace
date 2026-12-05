"""Command line entry point: python -m slidetrace [files or folders] [-o DIR]"""

from __future__ import annotations

import argparse
import sys

from . import __version__
from .compare import compare_files
from .report import expand_paths, export_all, load_files


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="slidetrace",
        description="Trace the origin of slides across PPTX files using creation identifiers. "
                    "Run without arguments to open the graphical interface.")
    ap.add_argument("inputs", nargs="*", help="PPTX files or folders")
    ap.add_argument("-o", "--out", help="folder for the report (HTML, CSV, JSON, SVG)")
    ap.add_argument("--all-objects", action="store_true",
                    help="also list object matches that lie inside matched slides")
    ap.add_argument("--version", action="version", version="SlideTrace " + __version__)
    args = ap.parse_args(argv)

    if not args.inputs:
        try:
            from .gui import run
        except ImportError as exc:
            print("The graphical interface needs PySide6 (pip install PySide6): %s" % exc, file=sys.stderr)
            print("The command line works without it: python -m slidetrace FILES -o DIR", file=sys.stderr)
            return 2
        return run()

    paths = expand_paths(args.inputs)
    if not paths:
        print("No PPTX files found.", file=sys.stderr)
        return 2
    files = load_files(paths)
    result = compare_files(files)

    print("Files: %d" % len(files))
    for f in files:
        if f.error:
            print("  %-32s ERROR: %s" % (f.name, f.error))
        else:
            print("  %-32s %2d slides (%d with p14), %3d objects (%d with a16)"
                  % (f.name, len(f.slides), f.slides_with_id, f.object_count, f.objects_with_id))
    shown = [m for m in result.matches if args.all_objects or not (m.kind != "slide" and m.inside_slide_match)]
    print("\nMatches: %d" % len(shown))
    for m in shown:
        a = "%s / %s%s" % (m.file_a, m.slide_a, " / " + m.item_a if m.item_a else "")
        b = "%s / %s%s" % (m.file_b, m.slide_b, " / " + m.item_b if m.item_b else "")
        print("  [%s] %s\n      %s\n      %s%s" % (m.kind, m.identifier, a, b, "\n      " + m.detail if m.detail else ""))
    if result.duplicates:
        print("\nIdentifiers repeated inside one file: %d" % len(result.duplicates))
        for d in result.duplicates:
            print("  [%s] %s in %s: %s" % (d.kind, d.identifier, d.file, d.places))
    if args.out:
        for path in export_all(result, args.out):
            print("wrote", path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
