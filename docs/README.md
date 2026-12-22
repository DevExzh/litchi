# Litchi documentation

Litchi reads and writes Microsoft Office, OpenDocument, RTF and Apple iWork
files through one Rust API, with a command line and Python bindings on top of
it.

## Start here

- [Getting started](getting-started.md): add the crate, open a file, make a
  first edit.
- [Cargo features and requirements](features.md): every feature flag, the
  system packages some of them need, and the supported toolchain.

## Rust guide

The [guide](guide/README.md) is organized by task:

- [Reading files](guide/reading.md)
- [Editing and transactions](guide/editing.md)
- [Saving and creating files](guide/saving.md)
- [Converting within Office families](guide/converting.md)
- [Raw package parts](guide/raw-parts.md)
- [Spreadsheets](guide/spreadsheets.md)
- [Presentations](guide/presentations.md)
- [Word-processing documents](guide/word-documents.md)
- [Apple iWork](guide/iwork.md)
- [OpenDocument](guide/odf.md)
- [Errors and limits](guide/errors-and-limits.md)
- [Security model](guide/security.md)

The API reference is on [docs.rs](https://docs.rs/litchi).

## Other interfaces

- [Command line](cli.md): the `litchi` binary.
- [Python bindings](python.md): the `litchi_py` module.
- [Building the Python bindings](python-build.md).

## Format support

- [Feature matrices](FEATURE_MATRIX.md): what each format reads and writes.

## Working on Litchi

- [Developing Litchi](development.md): build profiles, and reusing compiled
  crates between worktrees and target directories.
