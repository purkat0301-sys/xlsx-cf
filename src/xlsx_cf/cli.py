"""Command line for xlsx-cf."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .scan import scan


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        prog="xlsx-cf",
        description="List conditional formatting rules in an .xlsx, with range, type and formula.",
    )
    p.add_argument("--version", action="version", version=f"xlsx-cf {__version__}")
    p.add_argument("file")
    p.add_argument("--format", choices=("text", "json"), default="text")
    a = p.parse_args(argv)
    try:
        findings = scan(Path(a.file))
    except (OSError, ValueError) as e:
        print(f"error: {e}", file=sys.stderr)
        return 2
    if a.format == "json":
        json.dump(
            {"rules": len(findings), "findings": [f.__dict__ for f in findings]},
            sys.stdout,
            indent=2,
        )
        sys.stdout.write("\n")
    else:
        print(f"{len(findings)} rule(s)")
        for f in findings:
            print(f"  {f.line()}")
    return 0
