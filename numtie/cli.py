import argparse
import json
import sys
from dataclasses import asdict

from . import __version__
from .check import ConfigError, run


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="numtie",
        description="Check numbers in .docx and .pptx files against an Excel workbook.")
    parser.add_argument("config", nargs="?", default="numtie.toml")
    parser.add_argument("--json", action="store_true", help="print results as JSON")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)
    # A redirected Windows console cannot print every currency sign; never crash on one.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    try:
        results = run(args.config)
    except (ConfigError, OSError, ValueError) as error:
        print(f"numtie: {error}", file=sys.stderr)
        return 2
    failed = sum(not r.ok for r in results)
    if args.json:
        print(json.dumps([asdict(r) for r in results], indent=2))
    else:
        for r in results:
            print(f"{'ok  ' if r.ok else 'FAIL'}  {r.figure}  [{r.file}, {r.where}]  {r.message}")
        print(f"\n{len(results) - failed} passed, {failed} failed")
    return 1 if failed else 0
