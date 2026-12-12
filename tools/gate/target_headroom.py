#!/usr/bin/env python3
"""Discard only generated debug caches, between commands, when space is tight.

The target may hold at most `GATE_TARGET_MAX_GB` GiB (default 200) before its
`debug` cache is discarded. Only a real (not symlinked) directory named
`target` that carries the gate's ownership marker is ever pruned. Files that
vanish while the size is measured (for example a concurrent cargo run removing
them) are skipped, not fatal.
"""
import os
from pathlib import Path
import shutil
import sys

# Written by run_gate.sh into a target directory it owns.
MARKER = '.litchi-gate-owned'


def target_bytes(path: Path) -> int:
    total = 0
    for root, _dirs, files in os.walk(path, onerror=lambda _error: None):
        for name in files:
            try:
                info = os.lstat(os.path.join(root, name))
                blocks = getattr(info, 'st_blocks', None)
                total += info.st_size if blocks is None else blocks * 512
            except FileNotFoundError:
                continue
    return total


def main() -> int:
    # Do not resolve symbolic links: a link named `target` may point at a
    # directory the gate does not own.
    path = Path(os.path.abspath(sys.argv[1]))
    if path.name != 'target' or path.is_symlink():
        raise SystemExit(f'expected a real target directory, got {path}')
    if not path.exists():
        # A clean checkout has no target yet: there is nothing to prune.
        print(f'target_bytes=0 (no {path} yet)', flush=True)
        return 0
    if not path.is_dir():
        raise SystemExit(f'expected a target directory, got {path}')
    limit = int(os.environ.get('GATE_TARGET_MAX_GB', '200')) * 1024**3
    size = target_bytes(path)
    if size <= limit:
        print(f'target_bytes={size}', flush=True)
        return 0
    debug = path / 'debug'
    if not (path / MARKER).is_file():
        print(f'not pruning {path}: it has no {MARKER} marker ({size} bytes)', flush=True)
    elif debug.is_symlink():
        print(f'not pruning {debug}: it is a symbolic link', flush=True)
    else:
        print(f'pruning generated debug cache ({size} bytes in target): {debug}', flush=True)
        shutil.rmtree(debug, ignore_errors=True)
    return 0

if __name__ == '__main__':
    sys.exit(main())
