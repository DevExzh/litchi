# Command line

The `litchi` binary (package `litchi-cli`) runs the unified operations on
files from the shell. It opens every supported format the way `litchi::open`
does, including [the effects of the file name](guide/reading.md#what-the-file-name-changes). Its verbs, argument
order and option names follow OfficeCLI, so OfficeCLI scripts run with
`officecli` replaced by `litchi`.

## Installing

```sh
cargo install --git https://github.com/DevExzh/litchi litchi-cli
```

The binary includes the Apple iWork formats, so building it needs `protoc`
(see [Cargo features](features.md#system-requirements)).

## Commands

The file comes first, then the path, then options. Paths and selectors are
the same as in the Rust API (see [Reading files](guide/reading.md#paths-and-queries)).

| Command | Does |
|---|---|
| `create FILE [--type T] [--force]` | Create a blank document; the type comes from `--type` or the extension. Refuses an existing file unless `--force`. |
| `convert INPUT OUTPUT [--upgrade-biff8] [--fail-on-loss] [--no-verify-output]` | Convert within a supported document family. The output extension selects the target format. `--no-verify-output` skips the output fidelity check. For DOC to DOCX, it also skips the read-back that can reject unreadable generated DOCX content. |
| `markdown FILE [--hard-breaks]` | Write Markdown to standard output. Within a paragraph, the default uses a line feed and `--hard-breaks` uses a backslash followed by a line feed. Inside a heading, the default uses a space and `--hard-breaks` uses `<br>`. Cell line breaks use `<br>` in both modes. |
| `get FILE [PATH] [--depth N]` | Print the node at a path (default `/`) with N levels of children (default 1). |
| `query FILE SELECTOR [--limit N] [--depth N]` | Print every node a selector matches. |
| `view FILE [MODE \| --mode MODE]` | Print a view: `text` (default), `annotated`, `outline`, `stats` or `issues`. |
| `set FILE PATH --prop K=V... [--find T] [--replace T]` | Set properties on a node, or on every match of a scoped selector. `--find`/`--replace` are find and replace. |
| `add FILE PARENT (--type T \| --from PATH) [--prop K=V...] [--index N \| --after PATH \| --before PATH]` | Add an element, or a copy of the element at `--from`. `--at` is another name for `--index`. |
| `remove FILE PATH [--prop K=V...]` | Remove a node. |
| `move FILE PATH [--to PARENT] [--index N \| --after PATH \| --before PATH]` | Move a node. |
| `swap FILE PATH1 PATH2` | Swap two nodes. |
| `batch FILE (--input F \| --commands JSON) [--atomic \| --best-effort]` | Run a JSON array of batch items; `--input -` reads standard input. Atomic by default. |
| `capabilities (FILE \| --format T)` | Print what a file or a format supports. |
| `schema TYPE` | Print a format's properties: type, unit, values, aliases and constraints of each element's properties. |
| `import FILE PATH [SOURCE \| --file F \| --stdin]` | Import CSV or TSV into an XLSX, XLSB, XLS or ODS worksheet or an existing Numbers table. |
| `evaluate FILE PATH` | Print one cell's value, cached formula result or computed result. |
| `recalculate FILE` | Recalculate every formula and compare it with its cached value. |
| `merge TEMPLATE DATA --out FILE` | Fill `{{key}}` placeholders and Word merge fields from JSON or CSV data, one output per record. OfficeCLI's `merge TEMPLATE OUTPUT --data JSON` form is accepted too. |
| `refresh FILE [--clock DATETIME] [--write-cache]` | Recompute tables of contents, fields, slide numbers and dates, and formula caches. |
| `dump FILE [/] [--format batch] [--out F]` | Write the document as a replayable batch. |
| `raw FILE [PART] [--out F]` | Print a package part's XML, or list the parts. |
| `raw-set FILE PART --xpath X --action A [--xml X]` | Edit one part's XML at every element an XPath matches. |
| `add-part FILE PARENT --type T [--name P] [--content-type C --relationship R --data F]` | Add a package part and print its relationship id. |
| `validate FILE` | Check the package structure, read-only. Exits 1 when an error is found. |

Run `litchi <command> --help` for every option of a command.

Use `litchi convert original.xls editable.xls --upgrade-biff8` for an Excel
4.0 worksheet or Excel 5.0/95 workbook. The destination must be new. The
command lists the fidelity findings and counts of translated constructs.
Add `--fail-on-loss` to refuse a lossy copy. With `--json`, each finding
has a snake_case `category` and `severity`. Its `location` and `reason` objects
have a snake_case `kind` and the fields for that kind. For example,
`biff_records` locations give the first source offset and the occurrence count.
The `converted` object uses the same category names for its counts.

## Writes

A write saves the file in place, atomically, unless `--out FILE` names
another destination. A write that changes nothing leaves the file untouched.

A property the target does not support refuses the whole command (exit 4).
With `--unsupported warn` on `set`, `add` or `batch`, the other properties
are applied, each skipped property is reported as a warning, and the run
exits 9.

`refresh` never reads the system clock: date and time fields change only
when `--clock` gives a date (`YYYY-MM-DD` or `YYYY-MM-DDTHH:MM[:SS]`).

For Numbers, `import` requires an existing table such as `/sheet[1]/table[1]`
or an origin cell such as `/sheet[1]/table[1]/B2`. A table path starts at A1
unless you supply `--start-cell`. All rows and columns must fit in that table.
A sheet path alone cannot select a destination.

Numbers imports a decimal as a number only if it fits exactly in decimal128.
After removing redundant zeros, the coefficient must fit in 34 digits with a
power of ten from −6176 through 6111. For example, `1e6144` fits by using
a 34-digit coefficient. Values that would require rounding or fall outside
this range stay as text. Use `--no-infer` to keep all fields as text.

Numbers stores the exact imported amount, including the sign of zero.
On read, a decimal that equals a binary64 value or either shortest spelling
of that value behaves like a native float. For example, `123456789012345.12`
can display and export as `123456789012345.13`. Reimporting the original
field preserves its stored amount. Other decimal cells retain their exact
digits in text and compare exactly in numeric selectors, including grouped
numbers and unit suffixes.

The formula engine uses binary64 arithmetic. It accepts native float cells
and numeric literals whose nearest binary64 value has the same shortest
display spelling. For example, `=A1*0.1` is supported. A formula that reads
`9007199254740993` or uses `1e-400` as a literal returns
`unsupported_capability`. Numbers also refuses to create a formula in a table
tile that has not yet been allocated. In each refusal the workbook stays
unchanged.

`import`, `merge` and `refresh` take `--max-cells`, `--max-replacements`,
`--max-changes` and `--max-bytes` limits; the defaults are 65,536 items and
16 MiB.

## Limits

Three global options raise resource bounds for one run. Raise them only for
trusted input.

| Option | Bound | Default | Maximum |
|---|---|---|---|
| `--xls-max-external-sheets N` | Sheet names of one workbook an .xls file links to | 256 | 65535 |
| `--xls-max-cached-cells N` | Cached cell values of the workbooks an .xls file links to | 65536 | 16777216 |
| `--xml-attribute-limit N` | XML attributes of one part of a saved .xlsx file | 250000 | 1000000 |

A `limit_exceeded` error that one of them raises names it in its suggestion.

## Output

Text output is for people. With the global `--json` flag, reads print the
node view, and writes and batches print a result object with one entry per
item and a summary. Errors go to standard error, as `error[<code>]: <message>`
followed by any suggestion, or as a JSON object with `--json`, so standard
output carries only results.

## Exit statuses

| Status | Meaning | Codes |
|---|---|---|
| 0 | Success | |
| 1 | Other failure | `internal_error`, `cancelled`, `limit_exceeded`, `output_too_large`, `max_depth_exceeded`, `validation_error`, `merge_not_exact`, `refresh_failed` |
| 2 | Malformed command line | |
| 3 | Path | `not_found`, `path_not_found`, `zero_matches`, `out_of_range`, `range_target_not_found`, `invalid_path`, `invalid_selector`, `invalid_xpath`, `unsupported_path`, `bare_selector_rejected` |
| 4 | Property or argument | `invalid_value`, `unsupported_property`, `missing_property`, `duplicate_name`, `invalid_argument`, `missing_argument`, `invalid_json`, `corrupt_batch` |
| 5 | Unsupported | `unsupported_format`, `unsupported_capability`, `unsupported_element`, `unsupported_type`, `unsupported_command` |
| 6 | I/O | `file_not_found`, `file_locked`, `file_exists`, `file_required`, `io_error` |
| 7 | Corrupt input | `corrupt_file`, `invalid_input` |
| 8 | Protected | `document_protected` |
| 9 | Partial | A `--best-effort` batch with failed items, or a `--unsupported warn` write that skipped properties |

The codes are described in [Errors and limits](guide/errors-and-limits.md#codes).
