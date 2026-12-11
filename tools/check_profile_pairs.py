#!/usr/bin/env python3
"""Check individual file/operation medians in a paired CPU and peak-RSS run."""

import argparse
import csv
import math
import sys
from pathlib import Path


def check(path):
    failures = 0
    rows = 0
    with path.open(newline="", encoding="utf-8") as stream:
        for row in csv.DictReader(stream):
            rows += 1
            key = "/".join(row[field] for field in ("fmt", "file", "op"))
            for metric, bound in (("cpu", 1.03), ("rss", 1.05)):
                before, after = (float(row[f"{side}_{metric}"]) for side in ("base", "tip"))
                if not all(math.isfinite(value) and value > 0 for value in (before, after)):
                    raise ValueError(f"{key} has an invalid {metric} measurement")
                if after > before * bound:
                    print(f"{key} {metric} {before:g} -> {after:g} ({after/before - 1:+.1%})")
                    failures += 1
            if any(row[f"base_{field}"] != row[f"tip_{field}"] for field in ("status", "len")):
                print(f"{key} returned a different status or output length")
                failures += 1
    if not rows:
        raise ValueError("paired profile contains no measurements")
    return failures == 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("paired_csv", type=Path)
    try:
        sys.exit(0 if check(parser.parse_args().paired_csv) else 1)
    except (KeyError, OSError, ValueError) as error:
        parser.exit(2, f"{error}\n")
