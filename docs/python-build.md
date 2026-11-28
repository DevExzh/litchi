# Building the Python bindings

The `litchi_py` package is built from `crates/pyo3-litchi` with
[maturin](https://www.maturin.rs/). It is a mixed package: the Python sources
in `python/litchi_py` (enums, exceptions, result types and the generated
element vocabulary) and the Rust extension module `litchi_py._native`.

## Requirements

- Rust 1.95 or later (the repository's `rust-toolchain.toml` selects it).
- Python 3.10 or later. The module uses the stable ABI of Python 3.10
  (`abi3-py310`), so one wheel serves every supported Python version on a
  platform.
- maturin 1.x: `pip install maturin`.
- `protoc`, because the bindings include the Apple iWork formats (see
  [Cargo features](features.md#system-requirements)).

## Development build

Run maturin from the crate directory, inside a virtual environment:

```sh
cd crates/pyo3-litchi
maturin develop            # debug build, installed into the active environment
maturin develop --release  # optimized build
```

## Wheels

```sh
cd crates/pyo3-litchi
maturin build --release
pip install ../../target/wheels/litchi_py-*.whl
```

maturin writes wheels to the workspace's `target/wheels/` directory. Pass
`--target <triple>` to build for another platform, and
`--manylinux 2014` (or use maturin's Docker image) for portable Linux wheels.

## Tests

The test suite uses only the standard library's `unittest` (pytest runs it
too). The runner builds the extension with cargo, stages the package in a
temporary directory and runs the tests; it needs neither maturin nor pip.
`--installed` tests the package the interpreter already has, such as an
installed wheel.

```sh
crates/pyo3-litchi/tests/run_tests.sh              # debug build
crates/pyo3-litchi/tests/run_tests.sh --release    # release build
crates/pyo3-litchi/tests/run_tests.sh --installed  # an installed wheel
```

`PYTHON` selects the interpreter, and `LITCHI_TEST_DATA` points at another
fixture root.

## Type checking

The package ships its Python sources, the extension's stub
(`python/litchi_py/_native.pyi`) and a `py.typed` marker inside the wheel, so
mypy, pyright and IDEs pick up the API types. The package, its stubs and the
test suite are checked strictly with the configuration in
`crates/pyo3-litchi/pyproject.toml`:

```sh
cd crates/pyo3-litchi
mypy
pyright
python -m mypy.stubtest litchi_py --allowlist stubtest-allowlist.txt --mypy-config-file pyproject.toml
```

`litchi_py/vocabulary.py` and the `add` overloads of `_native.pyi` are
generated from Litchi's property registry; regenerate them after a registry
change with an importable build:

```sh
python crates/pyo3-litchi/scripts/generate_vocabulary.py          # write
python crates/pyo3-litchi/scripts/generate_vocabulary.py --check  # verify
```

The wheel bundles `crates/pyo3-litchi/LICENSE`, a copy of the repository
license that the test suite keeps identical.
