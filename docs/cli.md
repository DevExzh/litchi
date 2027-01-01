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

Release builds strip the CLI's symbols and keep the default unwind tables.
Stripping alone can leave the panic backtrace empty with `RUST_BACKTRACE=1`.
Panics still print a diagnostic and abort.

For a smaller release binary, run `cargo build-cli-small` from the repository
root. It builds for the host by default, accepts Cargo options such as
`--target` and `--locked`, and writes to the usual release directory.

- On x86-64 and AArch64 Linux with glibc or musl, GNU ld and lld remove
  unwind tables. This limits stack tracing even with external debug symbols.
  Position-independent execution is unchanged.
- On all other targets or with an incompatible linker such as gold, Cargo
  warns and builds the ordinary release binary. This preserves compact
  unwind information on macOS and the exception handling tables required
  on x64 Windows with both MSVC and GNU toolchains.

For profiling with symbols, debug information and unwind tables, run
`cargo build --profile profiling -p litchi-cli`.

## Commands

The file comes first, then the path, then options. Paths and selectors are
the same as in the Rust API (see [Reading files](guide/reading.md#paths-and-queries)).

| Command | Does |
|---|---|
| `create FILE [--type T \| --from TEMPLATE] [--prop K=V...] [--force]` | Create a blank document or [template](#office-templates), or start a document from an Office XML template. Supply initial properties with the same `--prop` keys as `set FILE /metadata`. Use `--force` to replace an existing file. |
| `save FILE [--out F] [--new-password-env NAME \| --remove-password]` | Save a copy or change the password of an unlocked OOXML file. |
| `convert INPUT OUTPUT [--upgrade-biff8] [--fail-on-loss] [--no-verify-output]` | Convert within a supported document family. Word targets include DOC, DOCX, ODT and RTF. The output extension selects the target format. `--no-verify-output` skips the output fidelity check. For DOC to DOCX, it also skips the read-back that can reject unreadable generated DOCX content. |
| `markdown FILE [-o PATH] [--hard-breaks] [--keep-equation-previews]` | [Export Markdown](#markdown) to standard output or a file. Within a paragraph, the default uses a line feed and `--hard-breaks` uses a backslash followed by a line feed. Inside a heading, the default uses a space and `--hard-breaks` uses `<br>`. Cell line breaks use `<br>` in both modes. |
| `get FILE [PATH] [--depth N]` | Print the node at a path (default `/`) with N levels of children (default 1). |
| `get FILE TARGET --save PATH [--force] [--max-extract-bytes N]` | [Save a picture or embedded file](#saving-pictures-and-embedded-files) by node path or selector. |
| `query FILE SELECTOR [--limit N] [--depth N]` | Print every node a selector matches. |
| `view FILE [MODE \| --mode MODE]` | Print `text` (default), `annotated`, `outline`, `stats` or `issues`. Use `/metadata` for [document properties](guide/reading.md#document-properties-by-name) or `/metadata/title` for a single property. |
| `set FILE PATH [--prop K=V]... [--clear K]... [--find T] [--replace T]` | Set or clear properties on a node or every match of a scoped selector. Use `--find` and `--replace` for literal replacements. The command also accepts the name `replace`. |
| `add FILE PARENT (--type T \| --from PATH) [--prop K=V...] [--index N \| --after PATH \| --before PATH]` | Add an element, or a copy of the element at `--from`. `--at` is another name for `--index`. |
| `remove FILE PATH [--prop K=V...] [--shift left \| up]` | Remove a node. |
| `move FILE PATH [--to PARENT] [--index N \| --after PATH \| --before PATH] [--prop K=V...] [--unsupported POLICY]` | Move a node. In DOCX you can set properties in the same move. |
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

Use `litchi convert budget.xlsx budget.ods --json` to export an Excel workbook
to ODS and inspect the fidelity findings. XLS and XLSB sources also work.
Add `--fail-on-loss` to leave the destination untouched if conversion would
drop or approximate content.

Use `litchi convert original.xls editable.xls --upgrade-biff8` for an Excel
4.0 worksheet or Excel 5.0/95 workbook. The destination must be new. The
command lists the fidelity findings and counts of translated constructs.
Add `--fail-on-loss` to refuse a lossy copy. With `--json`, each finding
has a snake_case `category` and `severity`. Its `location` and `reason` objects
have a snake_case `kind` and the fields for that kind. For example,
`biff_records` locations give the first source offset and the occurrence count.
The `converted` object uses the same category names for its counts.

## Password-protected files

Use `--password-env NAME` to unlock an input. Supply the name of an
environment variable containing the password. Keep the value out of command
arguments and batch JSON. A literal password typed in an `export` command
can remain in shell history. In Bash, read each password without echoing it
and export only the variable name. Unset both variables when finished.

```bash
printf 'Current password? '
IFS= read -rs INPUT_KEY
printf '\nNew password? '
IFS= read -rs OUTPUT_KEY
printf '\n'
export INPUT_KEY
export OUTPUT_KEY
litchi --password-env INPUT_KEY set budget.xlsx /Sheet1/A1 --prop value=Updated
litchi --password-env INPUT_KEY save budget.xlsx --new-password-env OUTPUT_KEY --out revised.xlsx
litchi --password-env INPUT_KEY save budget.xlsx --remove-password --out clear.xlsx
unset INPUT_KEY OUTPUT_KEY
```

DOCX, XLSX, XLSB and PPTX edits keep the password and encryption settings,
including when you use `--out`.
Without `--out`, `save` replaces the input. Only `--remove-password` saves
an unencrypted copy. That copy contains only the inner package and omits
all outer compound-file streams and storages. A dump contains readable
document content and omits the password. Protect it as you would a plaintext copy.

Some older LibreOffice files omit the DataSpaces storage. The CLI cannot
unlock those files. Open the file in LibreOffice and save it again with
a password. Rust callers can opt into this compatibility mode with
`OpenOptions::ooxml_encryption_limits` and `allow_missing_data_spaces`.

## Office templates

Use `litchi create letter.dotx` to create a Word template. Excel and
PowerPoint use `.xltx` and `.potx`. The macro-enabled variants `.dotm`,
`.xltm` and `.potm` start without a VBA project. You can also create
binary `.dot`, `.xlt` and `.pot` files. With no extension, use a command
such as `litchi create letter --type dotx`.

Use `litchi create invoice.xlsx --from invoice.xltx` to keep the content
of an unsigned, unencrypted XML template in a new document. A macro-enabled
template requires `.docm`, `.xlsm` or `.pptm` so any VBA project stays
in the file. To replay a dump into a template, create a blank template of
the same kind before running `batch`. Dump does not copy a VBA project.

When using `save --out` or writing an edit to another file, keep the
macro-enabled extension even if the document has no VBA project.
For example, save a copy of `report.docm` as `copy.docm`.

`convert` accepts a template as input and selects the output document
kind from its extension. It refuses template destinations by name.
To make a document in the same XML format, use `create --from`.

New Office XML files use Transitional conformance for compatibility with
older Office releases and other readers. `--strict` reports an error.

## iWork packages

For Pages, Numbers and Keynote, `validate` reports structural errors found by
the package readers, including broken object references, duplicate identifiers,
invalid table grids and missing embedded files. Use `--json` for the report
or `view FILE issues` to list findings in a package that opens.

When a chart has no readable uniform font size, `get` and `query` omit
`font.size` from its properties and warn once on standard error. The other
properties and nodes remain in the output.

## Saving pictures and embedded files

Use a node path for a single output file or a selector for a directory.
Only `--force` replaces files. Choose a private directory for untrusted
documents. A bare `-` is refused.

```sh
litchi get slides.pptx '/slide[1]/picture[1]' --save photo.jpg
litchi get slides.pptx '/slide[1]/chart[1]' --save chart.xml
litchi get report.docx ole --save attachments
litchi get budget.xlsx picture --save images --json
```

With `--json`, the report contains `saved` entries with `node` and `path`,
`skipped` entries with `node`, `code` and `reason`, and `stopped` (an error
with those same fields, or `null`). Text output lists the same outcomes.
A selector continues past unreadable nodes and existing files, returning
9 for skips. No matches returns 3 without creating a directory.

Output errors and the total size limit stop extraction. Earlier outputs
remain in the report and on disk. Each copy counts towards the 512 MiB
limit. For trusted inputs, raise it with `--max-extract-bytes N`.
See [supported nodes and file names](guide/reading.md#saving-pictures-and-embedded-files).

## Markdown

`litchi markdown report.docx` writes Markdown to standard output with embedded
images as `data:` URIs. Add `--json` to get the Markdown as a JSON string.

`litchi markdown report.docx -o notes.md` writes `notes.md` if the document
needs no image files. Otherwise it writes `notes.zip` containing `notes.md`
and the images it references, such as `assets/image1.png`. Repeated images
share a file. Both `-o` and `--output` replace the supplied extension and
print the resulting path. With `--json` the result looks like
`{"path":"notes.zip","format":"zip","assets":1}`.

Use `--no-pack` with `--output` to write the Markdown file and any `assets/`
directory side by side. Supply a filename, including when the parent
directory already exists. By default, an existing output file or loose
`assets/` directory stops the export. With `--force`, the CLI replaces the
output file and only the images it writes in `assets/`. It refuses symbolic
links at the directory or file destinations.

- Embedded pictures are included from DOC, DOCX, RTF, ODT and Pages bodies,
  PPT, PPTX, ODP and Keynote slides, and XLS, XLSX, XLSB, ODS and Numbers
  sheets. Standard output uses inline `data:` URIs. The CLI never fetches
  linked image files.
- RTF exports inline pictures in body paragraphs and table cells. A picture
  in a covered cell follows its table. The export omits pictures in floating
  shapes, headers, footers, field results and embedded object results.
- The image budget is 64 MiB per export. It covers image data and repeated
  references, including each inline URI. When an image exceeds the remaining
  budget, the CLI warns on standard error and keeps its label if available.
- The CLI converts PICT, WMF and EMF
  (including EMF+) to SVG for vector drawings or PNG for bitmap-only images.
  Failed conversions keep the original image. Use `--no-convert-images`
  to keep all original formats. Exported DOC WMF files include their
  original picture frame so standalone viewers can place the drawing.
- Empty links and images without data or a label are omitted. A link without
  a destination keeps its label. Descriptive image labels and informational
  markers such as `![Chart inventory unavailable]` remain visible. Use
  `--keep-empty` to retain empty links and unlabeled image placeholders.
- By default, when an embedded DOC or DOCX equation renders as LaTeX,
  the CLI skips its preview image. Use `--keep-equation-previews` to include
  both. If the equation cannot be converted, produces empty LaTeX or
  exceeds the export budget, the CLI keeps its preview or a placeholder.
  Other pictures are unaffected, even if they reuse the same image.
  Skipped previews do not count toward creating a ZIP.
- `--math dollar` is the default. It writes inline math as `$x$` and puts
  display math between lines containing `$$`. Use `--math latex` for
  `\(x\)` and `\[x\]`.

## Writes

A write saves the file in place, atomically, unless `--out FILE` names
another destination. A write that changes nothing leaves the file untouched.

A property the target does not support refuses the whole command (exit 4).
With `--unsupported warn` on `set`, `add` or `batch`, the other properties
are applied, each skipped property is reported as a warning, and the run
exits 9.

For DOCX, XLSX, XLSB and PPTX charts, a setting the chart type ignores can
produce a warning even without `--unsupported warn`. This applies to
`marker`, `showMarkers`, `markerSize`, `lineWidth`, `smooth` and
`scatterStyle`. Those warnings alone keep exit 0 by default. Turning off
an absent feature succeeds without changing the chart. When setting
`chartType`, these options apply to the new type in either key order.

`refresh` never reads the system clock: date and time fields change only
when `--clock` gives a date (`YYYY-MM-DD` or `YYYY-MM-DDTHH:MM[:SS]`).

In XLSX, `remove book.xlsx /Sheet1/B2:C4` erases the stored values,
formulas and cell formatting. Use `--shift left` or `--shift up` to close
the gap within those rows or columns. For example, after
`litchi remove book.xlsx /Sheet1/A2 --shift up`, a formula `=A4*10`
becomes `=A3*10`. A direct reference to A2 becomes `#REF!`, and
`SUM(A1:A4)` becomes `SUM(A1:A3)`. Excel recalculates the workbook on open.

References on other sheets follow the moved cells too. A hyperlink moves
with its cell and keeps its destination. For a filter covering A1:C6,
shifting B3 up leaves the filter in place. Moving only part of the
filter header fails without changing the file.

Litchi also refuses to split an array or table, delete a table header,
totals row or last data row, or split a rule that would need different
formulas for different cells. With `--unsupported warn`, the command
reports the skipped shift and leaves those cells intact.

This also applies to rules on other sheets. For example, a conditional
format that compares each cell in A1:C5 with the corresponding cell on
another sheet may need separate formulas after just column A moves.
Revision history, web publishing settings and unknown workbook or
worksheet extensions can also prevent a shift when Litchi cannot
check their references.

In XLS, `add book.xls /Sheet1/B2:C4 --type cell --prop shift=down`
opens a gap in columns B and C. Use `shift=right` to move cells in rows
2 through 4 instead. For a single cell you can include a value or formatting
in the same command. Use `remove book.xls /Sheet1/B2:C4 --shift up` or
`--shift left` to close a gap. Excel recalculates formulas when it opens
the edited workbook. A shift can split a shared formula. To delete an array
or what-if table, select the entire output range. A shift that would split
one of those ranges or push a stored cell off the sheet fails without
changing the file.

To set a whole band in XLSX, use `set book.xlsx /Sheet1/B:D --prop width=15`
or `set book.xlsx /Sheet1/2:5 --prop height=24pt`. Both ranges include their
endpoints, even on an empty sheet.

Use `add book.xlsx /Sheet1 --type row --index 1 --prop height=24pt` to
insert a row before row 2. The index starts at zero. Omit it to append,
or use `--type column --prop name=B --prop width=15` to insert a column
by letter. Both accept `hidden`, and `cols` seeds blank cells in a new row.
Remove whole rows or columns with `/Sheet1/row[2]`, `/Sheet1/col[B]`,
`/Sheet1/2:5` or `/Sheet1/B:D`. These edits update ordinary A1 references.
Litchi refuses dependencies it cannot move safely, including shared or
array formulas, tables, charts, pivots and drawings.

When editing a DOCX file, use `query FILE field` to find fields in document
order. Nested fields have their own positions, so a table of contents can
occupy several field positions. Its displayed text includes the cached page
numbers of the nested references.

Use `fieldType` and its operands for a typed field, or give the whole code
with `instruction`. A raw instruction takes precedence on `add`. A `set`
that supplies both must give the same type. The `text` property sets the
cached result independently. Litchi stores external references and command
instructions as text and never runs them or loads their targets.

Use `litchi query FILE chart` to include embedded charts that `*` omits.
For a binary PowerPoint chart such as `/slide[1]/chart[1]`, use `get` on
`series[1]` below the chart to read its name, categories and values.
On an unshared Microsoft Graph object, `set` can change existing plain
`title`, `catTitle` and `axisTitle` labels, a linear value axis
(`axisMin`, `axisMax`, `majorUnit`, `minorUnit`, `axisOrientation`),
`gridlines`, `minorGridlines`, `varyColors` on a single series, and
`gapWidth` and `overlap` on compatible bar and column charts. Set frame
properties such as `name`, `alt` and `width` separately. Chart data,
Excel and OOXML chart content, and encrypted chart edits are unsupported.

**Refresh the preview after changing chart content.** PowerPoint can show
the [cached OLE picture](https://learn.microsoft.com/en-us/windows/win32/com/object-states)
until you open and save the embedded object in Microsoft Graph.
LibreOffice Impress can also display and export the old picture.
The CLI saves the edited workbook, reports a warning and exits 9.
Read the chart again with `get` to check the stored settings.

On the XLSX workbook root, `get` shows the theme and scheme names.
Use `set` with `theme.font.major.latin`, `theme.font.minor.eastAsia`
or the other major and minor Latin and East Asian slots to change typefaces.
Changing a typeface removes its old `panose`, `pitchFamily` and `charset`
attributes. Other faces keep their font metadata. Typeface names are limited to
256 characters. An empty East Asian face clears that slot, and Latin faces
must be nonempty. Empty faces and theme names are omitted from `get`.
For dark and light colours such as `theme.color.dk1` and `theme.color.lt2`,
changing a system colour replaces it with a fixed RGB value. Assigning its
stored RGB value keeps the system reference. The workbook must already
have a theme.

Use `add --type pivottable` on an XLSX or XLSB sheet to
[create a pivot table](guide/editing.md#creating-a-pivot-table-in-xlsx-or-xlsb).
For example, to group a sales range by region and year, run

```sh
litchi add sales.xlsx /Report --type pivottable --prop 'source=Orders!A1:C101' \
  --prop position=B3 --prop rows=Region --prop cols=Year --prop values=Sales:sum
```

For an existing XLSX or XLSB pivot such as `/Sheet2/pivottable[1]`, `get` lists the
source, row and column fields, page filters and `Field:aggregate` values.
`dataFieldNumberFormats` lists stored number format IDs in value order,
with an empty entry for an unspecified format. Use `set` to change the name,
style, headers, stripes, totals, grand total caption, blank rows or layout.
Renaming may require removing dependent charts, slicers or timelines first.
`blankRows=true` requires a row axis and applies to its outermost field.
`subtotals` changes the outermost field of each axis. Use `defaultSubtotal`
instead to change every row and column field. `layout=classic` enables
in-grid drop zones. Choosing `compact`, `outline` or `tabular` turns them off.
In XLSX, `repeatLabels` reads as true when all fields with a level below them repeat
their labels, or just the outer ones. It is absent for other selections of fields.
Enabling it repeats the outer fields if none already repeat, or else all of them.
In XLSB, it reads as true when any row or column field repeats its labels, and
enabling it repeats the outer fields only if none already repeat.
In both formats, disabling it clears repetition on both axes. Compact fields can
hide repeated labels.

Changes to totals, captions, blank rows, repeated labels or layout require a refreshable
local worksheet range. They set `refreshOnLoad` on the shared cache.
Field subtotal items change immediately. Saved cells, row and column items,
and cache records stay unchanged until the spreadsheet application refreshes
the report. You can also
[change the source, fields, values and position](guide/editing.md#changing-or-removing-a-pivot-table-in-xlsx-or-xlsb)
or remove the pivot. These changes write the saved cells again.

### Resetting properties

Use `set --clear KEY` for properties marked `"clearable": true` in
`schema` or `capabilities` JSON. In a batch, give that key the JSON value
`null`. Clearing a formatting property removes the local override so that
the style or default applies. Clearing it again leaves the bytes unchanged.
Use a key only once per command. On a DOCX table,
`--clear border.all --prop 'border.top=single;8;0000FF'` leaves a blue
top border. Reversing the order clears all the borders. In XLSX, XLSB,
and XLS cells, as in PPTX tables and cells, a named side such as
`border.left` takes precedence over `border.all` in either order,
including when you clear that side.

On XLSX and XLSB cells and ranges, `--clear fill` removes a solid fill.
For a non-solid pattern, it resets the foreground color to automatic
and keeps the pattern and its background color.

```sh
litchi set report.docx '/body/p[1]/r[1]' --clear bold --prop italic=true
litchi batch report.docx --commands '[{"command":"set","path":"/body/tbl[1]/tr[1]","props":{"height":null,"header":null}}]'
```

Existing property-specific inputs such as `off`, `auto`, `none` and an
empty value keep their meanings. For example, `bold=off` on a DOCX run
overrides an inherited bold style, and `text=none` writes the word “none”.

### XLSX pivot slicers

```sh
litchi add sales.xlsx /Report --type slicer --prop 'pivotTable=/Report/pivottable[1]' \
  --prop field=Region --prop caption='Sales region' --prop name=Regions --prop position=H2
litchi set sales.xlsx '/Report/slicer[1]' --prop columnCount=2 --prop rowHeight=250000
litchi get sales.xlsx '/Report/slicer[1]'
```

`pivotTable` also accepts a pivot name on the same sheet. Its aliases are
`pivot`, `source` and `tableName`. Use `field` or `column` when adding the
slicer. The caption defaults to the field name. The button grid defaults
to one column and a row height of 225425 EMU. `get` reports the cache name,
extension `pivotCacheId` and `itemCount` for a tabular pivot slicer.

### Spreadsheet cell values

In XLSX, XLSB, XLS, ODS and Numbers, `--prop value=3` writes a number
that `SUM` can use. This applies to `set` and to formats that support
`add --type cell`. Use `--prop type=string` to preserve a product code or
leading zeros. Shell quotes alone do not force text.

```sh
litchi set book.xlsx /Sheet1/A1 --prop value=3
litchi set book.xlsx /Sheet1/A2 --prop value=01234 --prop type=string
litchi set budget.numbers '/sheet[1]/table[1]/B2' --prop value=42.5
```

The CLI uses the decimal syntax of `import`, including signs, fractions,
exponents and leading zeros. Spaces, grouping separators, currency signs,
percent signs, dates and words such as `true` keep the value as text.
The text number format (`@`) also keeps an untyped value as text.
An explicit type takes precedence. In Numbers, the CLI respects an existing
Text format. To write text, use `type=string` with the value. In JSON batches,
`{"value":"3"}` is text and `{"value":3}` is numeric.
In Numbers, writing the same numeric value back in JSON preserves a date,
while `type=number` turns a date into a number of seconds.

Cell types include `string`, `number` and `boolean`. XLSX, XLSB, XLS and ODS
accept ISO dates and times with `type=date`. For example,
`litchi set book.xlsx /Sheet1/A1 --prop value=2024-03-05 --prop type=date`
displays the date in a cell that had General formatting. An explicit
`numberformat` takes precedence. See [dates and times](guide/spreadsheets.md#dates-and-times).
Excel formats also accept `type=error` for values such as `#N/A`.
Numbers rejects decimal values that would lose precision, as it
does on import. Use `type=string` for long identifiers in any format.

For XLS, write formulas without a leading `=`. You can call functions such
as `SUMIFS`, `IFERROR`, `TEXTJOIN`, `XLOOKUP` and `EOMONTH`, and refer to
existing defined names. A sheet-local name takes precedence over the
workbook name. Qualify another sheet's name as `Sheet2!TaxRate`.

```sh
litchi add book.xls / --type namedrange --prop name=Minimum --prop ref=10
litchi set book.xls /Sheet1/D1 --prop 'formula=COUNTIFS(A1:A20,">="&Minimum)'
```

New XLS formulas request recalculation. Use `refresh book.xls --write-cache`
to store results that the evaluator can compute.

For Numbers, `import` requires an existing table such as `/sheet[1]/table[1]`
or an origin cell such as `/sheet[1]/table[1]/B2`. A table path starts at A1
unless you supply `--start-cell`. All rows and columns must fit in that table.
A sheet path alone cannot select a destination.

Numbers uses the native cell writer. Before writing an inferred number or
a numeric formula literal, import checks that the nearest finite binary64
value has the same decimal value in its shortest display. Spelling differences
such as `1.50` and `1.5` are accepted. Values such as `9007199254740993` and
`1e-400` cause `invalid_value` and leave the workbook unchanged. Use
`--no-infer` with formula inference off to keep the fields as text.

Native Numbers encoding, readback and verification rules still apply.
A displayed value can differ from the input, and the native writer can
refuse a value it cannot verify. Creating a formula in a table tile that
has not yet been allocated is unsupported.

`import`, `merge` and `refresh` take `--max-cells`, `--max-replacements`,
`--max-changes` and `--max-bytes` limits; the defaults are 65,536 items and
16 MiB.

## Equations

In RTF, `litchi query math.rtf equation` lists native Word equations in
source order, including repeated header and footer definitions. Use
`litchi get math.rtf '/equation[1]'` to read the first one. The default
CLI shows `mode` and, when conversion succeeds, `latex`. Unrecognized
equations keep their source and report `error`. RTF equation nodes are
read-only. A link or field result lists its equation separately from its
text. Tracked deletions stay in the file and are excluded from current math.
Legacy EQ fields remain fields.

Markdown includes supported equations in body paragraphs as LaTeX.
RTF conversions to DOCX, DOC and ODT carry supported equations. Converting
DOCX or ODT to RTF writes native Word math when the formula can be encoded.
Plain text and dumps omit native RTF equations. When an export or view
leaves equations out, its warning gives the number omitted and the first
location.

Use `latex`, its write alias `formula`, or an Office Math XML fragment in
`omml`. Choose one source per command. Read back `latex` when conversion is
available and `omml` for Office Math.

```sh
litchi create math.pptx
litchi add math.pptx / --type slide
litchi add math.pptx '/slide[1]' --type equation --prop 'formula=\frac{a}{b}' --prop x=2cm --prop y=3cm
litchi query math.pptx equation
litchi set math.pptx '/slide[1]/equation[1]' --prop 'latex=x^2'
litchi get math.pptx '/slide[1]/equation[1]'
litchi remove math.pptx '/slide[1]/equation[1]'
```

| Format | Parent for `add` | Options when adding | CLI build |
|---|---|---|---|
| DOCX | `/body` or `/body/p[1]` | `mode=display` under the body or `mode=inline` under a paragraph | Default |
| PPTX | `/slide[1]` or `/slide[1]/shape[1]` | `x`, `y`, `width`, `height` and `size` on a slide only | Default |
| XLSX | `/Sheet1` or `/Sheet1/C3` | `anchor` and `size` | `equation` |
| DOC | `/body/p[1]` | Inline object | `equation` |
| PPT | `/slide[1]` | `x`, `y` and `size` | `equation` |
| XLS | `/Sheet1` or `/Sheet1/C3` | `anchor` | `equation` |

The writer sizes the frame from the equation. Use a font size such as
`size=18pt` where supported. Only PPTX accepts `width` and `height`. On a
sheet, the cell anchors a drawing and keeps its value. Use
`/Sheet1/equation[1]` to change the drawing. A dump can omit equations
or retain only their fallback text or picture.

**Use PPTX for PowerPoint.** The legacy PPT writer can produce files that
PowerPoint refuses to open after an equation is added, even when
LibreOffice Impress displays the preview.

On a PPTX slide, you can add, edit and remove other drawings alongside an
equation, embedded object or zoom. Use the equation path to change or remove
the formula. Removing its entire shape also removes the matching preview.
You cannot edit the preview independently.

To include all formats and OLE equation objects, install with
`cargo install --git https://github.com/DevExzh/litchi --features equation litchi-cli`.

## Copy slides and drawings in a PPTX presentation

Use `--from` in place of `--type`. Give the destination parent first.
The source path refers to the current presentation, including earlier
commands in the same batch.

```sh
litchi add deck.pptx / --from '/slide[1]' --after '/slide[2]' --prop name=Summary
litchi add deck.pptx '/slide[3]' --from '/slide[1]/shape[1]' --prop x=2cm --prop y=1cm
```

A slide copy includes the notes, drawings and animations. Charts and
their embedded workbooks are independent. Links to other slides keep their
destinations. A self-link on a copied slide points to the copy.
Like PowerPoint, a slide copy keeps its comments and replies.
Copies go at the end unless you specify a slide position.

Copy a top-level shape, picture, connector, group, table or chart to any
slide. A paste on the same slide moves right and down by 12 points.
Across slides it keeps the coordinates. Explicit `x` and `y` take precedence.
Connectors inside a group follow its members. A copied connector that
would point outside the copy is refused. Use `zorder` to place the drawing.

In JSON, use `{"command":"add","parent":"/","from":"/slide[1]"}`.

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

A batch can mix writes with `get`, `query`, `view`, `raw`, `validate` and `dump`.
For example, this batch reads a cell between two changes.

```sh
litchi batch book.xlsx --json --commands '[
  {"op":"set","path":"/Sheet1/A1","props":{"value":"Draft"}},
  {"op":"get","path":"/Sheet1/A1","depth":0},
  {"op":"set","path":"/Sheet1/A1","props":{"value":"Final"}}
]'
```

The item at zero-based `index` 1 has `output.text` equal to `"Draft"`. Each
`output` holds the standalone command's JSON value. `query` accepts `selector`
or its alias `path`. `get` and `query` default to depth 1. `view` defaults to
`mode` `text`. `raw` lists parts unless you name a text part with `part`.
`validate` returns the report, including any findings. `dump` covers the
whole file. Even a read-only batch requires an editable file. For signed
files or read-only formats, run the individual read commands instead.

A failed read rolls back an atomic batch. With `--best-effort`, a failed read
gets its own error entry, later items run, and the command exits with status 9.
Protection, I/O and resource limits still abort both modes.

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
| 9 | Partial | A selector extraction with skipped nodes, a `--best-effort` batch with failed items, a `--unsupported warn` write that skipped properties, a saved PPT, DOCX or PPTX chart with a `stale_preview` warning, or a review that leaves tracked changes |

The codes are described in [Errors and limits](guide/errors-and-limits.md#codes).

## Acknowledgements

This software is based in part on the work of the Independent JPEG Group.
