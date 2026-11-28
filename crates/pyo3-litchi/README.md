# litchi-py

Python bindings for [Litchi](https://github.com/DevExzh/litchi), a Rust library
that reads and writes Office documents, workbooks and presentations
(OOXML, legacy binary, OpenDocument, RTF and Apple iWork).

> **Status:** pre-release (0.0.x). The API may change between versions.

## Installation

```bash
pip install litchi-py
```

Building from source needs a Rust toolchain and
[maturin](https://www.maturin.rs/) (`maturin build`). One abi3 wheel serves
Python 3.10 or later. The package ships its type stubs (PEP 561).

## Documentation

Usage, the API and the error model are documented in
[docs/python.md](https://github.com/DevExzh/litchi/blob/main/docs/python.md).

## License

Apache License, Version 2.0 ([LICENSE](https://github.com/DevExzh/litchi/blob/main/LICENSE)).
