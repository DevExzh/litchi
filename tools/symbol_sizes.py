#!/usr/bin/env python3
"""Rank Rust functions by total code size across type arguments.

Pipe the output of nm -S --size-sort -C on an unstripped binary or LTO
object to this script. Counts include distinct compiler-generated clones.
"""

import argparse
import collections
import re
import sys


def function_name(symbol):
    """Remove nested type arguments, keeping the implementing type and trait."""
    name = re.sub(r"::h[0-9a-f]{16}$", "", symbol)
    result = []
    depth = 0
    for index, char in enumerate(name):
        if char == "<":
            # A receiver may itself start with a qualified associated type,
            # as in <<T as Trait>::Item as Debug>::fmt.
            if depth == 0 and (
                index == 0 or name[index - 1] in "<& ([" or name.startswith("<impl ", index)
            ):
                result.append(char)
                continue
            depth += 1
        elif char == ">" and depth and name[index - 1] != "-":
            depth -= 1
        elif not depth:
            result.append(char)
    return "".join(result).replace("::::", "::").removesuffix("::")


def groups(lines):
    sizes = collections.Counter()
    counts = collections.Counter()
    for line in lines:
        fields = line.split(maxsplit=3)
        if len(fields) != 4 or fields[2] not in {"T", "t", "W", "w"}:
            continue
        function = function_name(fields[3].strip())
        sizes[function] += int(fields[1], 16)
        counts[function] += 1
    for function, size in sizes.most_common():
        yield size, counts[function], function


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--limit", type=int, default=30)
    args = parser.parse_args()
    print("bytes\tcopies\tfunction")
    for index, group in enumerate(groups(sys.stdin)):
        if index >= args.limit:
            break
        print(*group, sep="\t")
