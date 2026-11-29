# Litchi guide

Task-oriented documentation for the `litchi` crate. Unless a page says
otherwise, its examples use the unified API (`litchi::open`,
`litchi::create` and `litchi::File`) and need the cargo feature of each
format they open; see [Cargo features](../features.md). Examples that open a
file use small fixtures from the repository's `test-data/` directory, with
paths relative to `crates/litchi`, so they run as written there; use your own
paths instead.

## Working with files

- [Reading files](reading.md): opening, shared reads, family views, paths,
  queries, views and capabilities.
- [Editing and transactions](editing.md): the write verbs, find and replace,
  transactions and patches, batches, template merge and refresh.
- [Saving and creating files](saving.md): atomic saves, in-memory output and
  new files.
- [Converting within Office families](converting.md): typed conversion,
  fidelity reports and atomic export.
- [Raw package parts](raw-parts.md): reading and editing package parts
  directly.

## Formats

- [Spreadsheets](spreadsheets.md)
- [Presentations](presentations.md)
- [Word-processing documents](word-documents.md)
- [Apple iWork](iwork.md)
- [OpenDocument](odf.md)

## Reference

- [Errors and limits](errors-and-limits.md)
- [Security model](security.md)
