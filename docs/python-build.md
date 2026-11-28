# Building the Python bindings

The `litchi_py` module is built from `crates/pyo3-litchi` with
[maturin](https://www.maturin.rs/).

## Requirements

- Rust 1.95 or later (the repository's `rust-toolchain.toml` selects it).
- Python 3.9 or later. The module uses the stable ABI (`abi3`), so one wheel
  serves every supported Python version on a platform.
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

The test suite uses only the standard library's `unittest`. The runner builds
the extension with cargo, stages it in a temporary directory and runs the
tests; it needs neither maturin nor pip.

```sh
crates/pyo3-litchi/tests/run_tests.sh            # debug build
crates/pyo3-litchi/tests/run_tests.sh --release  # release build
```

`PYTHON` selects the interpreter, and `LITCHI_TEST_DATA` points at another
fixture root.

## Type stubs

The package ships type stubs (`python/litchi_py/__init__.pyi`) and a
`py.typed` marker, so mypy and IDEs pick up the API types.
