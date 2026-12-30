# Python bindings

The `litchi_py` package exposes Litchi to Python 3.10 and later. Parsing and
editing run in Rust; opening a file and the document-wide reads release the
GIL. Every handle is immutable and can be shared between threads. The package
is strictly typed: closed vocabularies are `enum.Enum` classes, results have
precise types, and the wheel ships its stubs, so mypy, pyright and IDEs check
calls against the API.

## Installing

```sh
pip install litchi-py
```

Until a release is published on PyPI, build the package from source; see
[Building the Python bindings](python-build.md).

## Markdown export

`File.to_markdown()` returns Markdown as a string. Inside a paragraph, the
default writes a line feed for a manual break. Pass `hard_breaks=True` to
write a backslash followed by a line feed. Inside a heading, the default writes
a space and `hard_breaks=True` writes `<br>`. Cell breaks use `<br>` in both modes.

```python
import litchi_py

with litchi_py.open_bytes(br"{\rtf1 First\line Second}") as file:
    assert file.to_markdown(hard_breaks=True) == "First\\\nSecond\n\n"
```

## The unified API

`litchi_py.open(path)` (or `open_bytes(data)`) detects the format from the
content and returns a `File`, an immutable handle that is also a context
manager. Its reads use OfficeCLI's addressing and return OfficeCLI's node view
(`litchi_py.types.NodeView`): a dict with `path`, `type`, `text`, `preview`,
`style`, `childCount`, `format` (the element's own properties) and
`children`.

```python
import litchi_py
from litchi_py import ElementKind, FileFormat, Path, Selector, ViewMode

with litchi_py.open("report.docx") as doc:
    print(doc.format)                        # FileFormat.Docx
    assert doc.format is FileFormat.Docx

    paragraph = doc.get("/body/p[1]")        # the node view, one level of children
    print(paragraph.get("text"), paragraph["format"])
    for run in paragraph["children"]:
        print(run["path"], run["format"].get("bold"))

    print(doc.find("/body/p[999]"))          # None: nothing there
    headings = doc.query("paragraph[style=Heading1]", limit=10)
    print([heading["path"] for heading in headings])

    # Paths and selectors are also typed values, built or parsed.
    first = Path.root().child(ElementKind.Body).child(ElementKind.Paragraph, 1)
    print(doc.get(first, depth=0)["path"])
    titles = Selector.of(ElementKind.Paragraph).where("style", litchi_py.Comparison.Eq, "Title")
    print(len(doc.query(titles)))

    print(doc.view(ViewMode.Outline))        # text
    stats = doc.view(ViewMode.Stats, json=True)  # a typed dict, by family
    if "paragraphs" in stats:                # a word-processing document's stats
        print(stats["paragraphs"], stats["words"])
    print(doc.capabilities()["verbs"]["get"])

with litchi_py.open("data.xlsx") as book:
    cell = book.get("Sheet1!B2", depth=0)    # same as "/Sheet1/B2"
    rows = book.query("row", depth=1)        # each row with its cells
    print(cell["path"], len(rows))
    print(book.view(ViewMode.Text))
```

A path argument is a `Path` or path text, a selector argument a `Selector` or
selector text (`litchi_py.types.PathArg`, `SelectorArg` and `TargetArg`).
Use enum members for closed vocabularies. To turn text into a member, use the
enum's `parse` method, for example `ViewMode.parse("o")` or
`FileFormat.parse(".docx")`. The conversion target also accepts format text.

`depth` is the number of child levels a view lists (default 1 for `get` and
`find`, 0 for `query`; at most 64), and `max_nodes` bounds the nodes one call
returns (default 100,000; more is `LitchiError` with code
`ErrorCode.OutputTooLarge`). The unified reader covers every format `File`
opens, and each format's `capabilities()` reports which verbs, elements and
properties it supports. Apple Pages, Keynote and Numbers packages open as
`File` too, and so does an app-authored package directory of any of the
three: the `File` holds its single-file form, and `save()` writes it back as
a directory. The family classes below read iWork inputs through the same
`File`.

## Saving pictures and embedded files

`File.extract(target, output, overwrite=False, max_bytes=None)` accepts a
node path for one file or a selector for a directory. The result is a dict.
Each saved node has a string path. Skips and a stopping error identify
the node and give a code and reason. A selector with no matches raises
an exception. Only raise the 512 MiB total limit for trusted files.

```python
import litchi_py

with litchi_py.open("document.docx") as doc:
    report = doc.extract("picture", "images")
    for saved in report["saved"]:
        print(saved["node"], saved["path"])
    for skipped in report["skipped"]:
        print(skipped["node"], skipped["reason"])
    if report["stopped"]:
        print(report["stopped"]["reason"])
```

See [supported nodes and file names](guide/reading.md#saving-pictures-and-embedded-files).

## Editing

A `File` never changes: every write verb returns a new `File`, and the old one
stays readable. Properties are dicts with OfficeCLI's names (dotted keys are
fine). `add` takes an `ElementKind` and that kind's properties, typed as the
kind's `TypedDict` in `litchi_py.vocabulary` (`ParagraphProps`, ...), and
returns the new element's `Path`. Values keep their Python types: `None`
clears a property, `Length` and `RGBColor` are typed values, text is coerced
through the key's type (`"12pt"`, `"1F4E79"`), and any other type raises
`PropertyError`.

For spreadsheet cells, `{"value": 3}` stores a number and `{"value": "3"}`
stores text. The [CLI's numeric inference](cli.md#spreadsheet-cell-values)
applies only to command-line assignments.

```python
import litchi_py
from litchi_py import BatchMode, ElementKind, FileFormat, RGBColor

doc = litchi_py.open("report.docx")
doc = doc.set("/body/p[1]/r[1]", {"bold": True, "size": 14, "color": RGBColor(0x1F, 0x4E, 0x79)})
doc, path = doc.add("/body", ElementKind.Paragraph, {"text": "Appendix"}, after="/body/p[1]")
doc = doc.move(path, index=0).swap("/body/p[1]", "/body/p[2]").remove("/body/p[3]")

# A transaction: everything or nothing.
with doc.edit() as tx:
    added = tx.add("/body", ElementKind.Paragraph, {"text": "Summary"})
    tx.set(added, {"align": "center"})
doc = tx.commit().file

# Or run a function in one; its result is the commit's typed value.
commit = doc.edit(lambda tx: tx.add("/body", ElementKind.Paragraph, {"text": "Notes"}))
print(commit.value)                 # the new paragraph's Path

# OfficeCLI batch items, as dicts or as JSON text; BatchMode.BestEffort
# reports failed items in commit.results instead of raising.
batch = commit.file.batch(
    [
        {"command": "set", "path": "/body/p[1]", "props": {"align": "right"}},
        {"command": "get", "path": "/body/p[1]", "depth": 0},
        {"command": "add", "parent": "/body", "type": "paragraph", "props": {"text": "End"}},
    ],
    mode=BatchMode.BestEffort,
)
for result in batch.results or []:
    print(result.index, result.success, result.output, result.path, result.code)
doc = batch.file
doc.save_as("copy.docx")            # atomic; save() writes back to the opened path
data = doc.to_bytes()               # or the bytes

book = litchi_py.create(FileFormat.Xlsx).set("/Sheet1/A1", {"value": 42})

# A kind known only at run time: add_dynamic takes any element's properties.
kind = ElementKind("paragraph")
doc, _ = doc.add_dynamic("/body", kind, {"text": "Dynamic"})
```

`set`, `add`, `remove`, `move`, `swap`, `edit`, `batch`, `save` and `create`
work on .docx, .xlsx, .pptx, .xlsb and .rtf, and on the subsets of .doc, .xls
and .ppt that `capabilities()` lists; a verb or element a format does not
support raises `UnsupportedError` with the code the report gives. A signed
file refuses edits (`ProtectedError`) until `unsign()` returns a `File` whose
first write drops the signature. An encrypted file opens locked.
Call `file.unlock(password)` to get a readable snapshot. The original
handle stays locked.

For DOCX, XLSX, XLSB and PPTX, edits, `save()`, `save_as()` and `to_bytes()`
keep the original password and encryption settings. Pass `new_password=`
or `remove_password=True` to either save method to change or remove the
password on that output. Dumps contain readable content and omit the password.

```python
import os
import litchi_py as L

book = L.open("budget.xlsx").unlock(os.environ["INPUT_KEY"])
edited = book.set("/Sheet1/A1", {"value": "Updated"})
edited.save_as("revised.xlsx", new_password=os.environ["OUTPUT_KEY"])
```

An unedited, source-backed `File` can raise `IoError` with code `io_error` if
it detects a change to its input. Edited DOCX, PPTX and XLSX files can
still save their own snapshots. **Calling `save()` on the edited file
replaces any changes another program made at that path.** Use `save_as()`
with a different path to keep both versions.

When editing a DOCX or PPTX opened from a path requires a recovery copy,
the entire file stays in memory up to 64 KiB. Larger files use a private
file in the system temporary directory (`TMPDIR` on Unix), falling back to
memory if temporary storage fails. The copy may contain confidential data
and uses memory on tmpfs. It lasts until all handles sharing it are closed
or released. Keeping the original file or an undo patch can keep both file
descriptors open.

## Import, merge, refresh and evaluation

These verbs return a `Commit` whose `value` is a typed summary.

For Numbers, `import_csv` uses the native cell writer. Inferred numbers and
numeric formula literals must round-trip through binary64 and its shortest
decimal display. Otherwise the import fails with `ErrorCode.InvalidValue`.
To keep numeric fields as text, pass `infer=False` and leave formulas off.
The [CLI guide](cli.md) describes native readback and verification.

```python
import datetime

import litchi_py
from litchi_py import CsvEncoding, ElementKind, FileFormat, MissingPolicy, PageNumbers

# CSV or TSV into a worksheet.
book = litchi_py.create(FileFormat.Xlsx)
imported = book.import_csv("/Sheet1", "name,amount\nTea,3\nCake,4.5\n", header=True,
                           encoding=CsvEncoding.Auto)
print(imported.value.rows, imported.value.numbers)    # an ImportSummary

# Formulas: one cell, or every formula compared with its cached value.
book = imported.file.set("/Sheet1/C2", {"formula": "B2*2"})
print(book.evaluate("/Sheet1/C2").value)              # an Evaluated: value and origin
report = book.recalculate()
print(report.formulas, [cell.status for cell in report.cells])

# A template's {{key}} placeholders, filled from one record.
template, _ = litchi_py.create(FileFormat.Docx).add(
    "/body", ElementKind.Paragraph, {"text": "Dear {{name}},"}
)
merged = template.merge({"name": "Ada"}, missing=MissingPolicy.Keep)
print(merged.value.replacements, merged.value.unresolved)    # a MergeSummary
print(merged.file.text())

# Derived fields and formula caches, at a fixed clock.
refreshed = merged.file.refresh(clock=datetime.date(2024, 1, 2), page_numbers=PageNumbers.Keep)
print(refreshed.value.refreshed, [field.status for field in refreshed.value.fields])
```

## Dump, raw parts and validation

```python
import litchi_py
from litchi_py import FileFormat, RawAction

doc = litchi_py.open("report.docx")

# The document as OfficeCLI batch items that rebuild it on a created file.
items = doc.dump()
rebuilt = litchi_py.create(FileFormat.Docx).batch(items).file
print(rebuilt.text() == doc.text())

# Package parts, their bytes, and an XPath edit of one part.
print([part.name for part in doc.parts()][:3])
xml = doc.raw("/document").decode()
edited = doc.raw_set("/document", "//w:body/w:p[1]", RawAction.SetAttr, "w:rsidR=00000001")
print(edited.value.matched)                          # a RawSetResult

# Structural validation, as a typed report.
report = doc.validate()
print(report["valid"], [issue["code"] for issue in report["issues"]][:3])
```

## Reading Word Documents

```python
from litchi_py import Document

# Open any Word document (.doc or .docx) - format auto-detected
doc = Document.open("document.docx")

# Extract all text
text = doc.text()
print(text)

# Access paragraphs
for para in doc.paragraphs():
    print(f"Paragraph: {para.text()}")
    
    # Access runs with formatting
    for run in para.runs():
        print(f"  Text: {run.text()}")
        if run.bold():
            print("    (bold)")

# Access tables
for table in doc.tables():
    print(f"Table with {table.row_count()} rows")
    for row in table.rows():
        for cell in row.cells():
            print(f"  Cell: {cell.text()}")
```

## Reading PowerPoint Presentations

```python
from litchi_py import Presentation

# Open any PowerPoint presentation (.ppt or .pptx)
pres = Presentation.open("presentation.pptx")

# Extract all text
text = pres.text()
print(text)

# Get slide count
print(f"Total slides: {pres.slide_count()}")

# Access individual slides
for i, slide in enumerate(pres.slides()):
    print(f"Slide {i + 1}: {slide.text()}")
```

## Reading Excel Workbooks

```python
from litchi_py import Workbook

# Open a workbook (.xls, .xlsx, .xlsb, .ods, .numbers)
wb = Workbook.open("workbook.xlsx")

# Get worksheet count and names
print(f"Worksheets: {wb.worksheet_count()}")
for name in wb.worksheet_names():
    print(f"Sheet: {name}")

# Cell values, one row per line with tab-separated cells
# (.numbers lists each sheet, table and cell on its own line)
print(wb.text())
```

There is no per-worksheet or per-cell API yet: `Worksheet` is a placeholder
that no method returns.

## Handling Errors

```python
from litchi_py import Document, LitchiError, UnsupportedError

try:
    doc = Document.open("slides.pptx")
except UnsupportedError as error:
    print(error.code)        # ErrorCode.UnsupportedFormat; .value is "unsupported_format"
    print(error.message)     # "detected Pptx, which this operation does not handle"
    print(error.suggestion)  # "open it with Presentation.open"
except OSError as error:     # IoError is an OSError
    print(f"cannot read the file: {error}")
except LitchiError as error:
    print(f"{error.code.value}: {error}")
```

## Format Detection

```python
from litchi_py import FileFormat, detect_file_format, detect_file_format_from_bytes

# Detect format from file path
fmt = detect_file_format("document.docx")
print(fmt)  # FileFormat.Docx

# Detect format from bytes
with open("presentation.pptx", "rb") as f:
    data = f.read()
    fmt = detect_file_format_from_bytes(data)
    print(fmt)  # FileFormat.Pptx
```

## API Reference

### Unified API

- **`open(path, xls_max_external_sheets=None, xls_max_cached_cells=None)`**: Open a file through the unified API. The keywords raise the bounds on the external links of an .xls workbook: the sheet names of one linked workbook (default 256, at most 65,535) and the cached cell values of the linked workbooks (default 65,536, at most 16,777,216). A `limit_exceeded` error past one names its keyword in its suggestion.
- **`open_bytes(data, xls_max_external_sheets=None, xls_max_cached_cells=None)`**: Open in-memory bytes through the unified API, with the keywords of `open`
- **`File.get(path, depth=1)`**: The node view of the element at a path (`PathError` when nothing is there)
- **`File.find(path, depth=1)`**: The node view at a path, or `None`
- **`File.query(selector, limit=None, depth=0)`**: The node views of every match, in document order
- **`File.view(mode, json=False)`**: The `ViewMode.Text`, `Annotated`, `Outline` or `Stats` view, or `Issues` when the format has a validator, as text or as a typed dict
- **`File.capabilities()`**: What the file's format answers (OfficeCLI's help schema), as a typed dict
- **`File.convert_to(target, ...)`**: Convert an immutable snapshot to target
  bytes and return a typed `Converted` record with a `ConversionReport`
- **`File.export(path, ...)`**: Convert and atomically publish to the target
  extension. Use `OnLoss.Fail` to refuse degraded or dropped content. Both
  conversion methods accept `verify_output=False` to skip the output fidelity
  check. For DOC to DOCX, it also skips the read-back that can reject unreadable
  generated DOCX content.
- Word sources can target DOC, DOCX, ODT and RTF. For example,
  `open("draft.odt").convert_to("rtf").output` contains the RTF bytes.
  The target accepts a `FileFormat` member or text understood by `FileFormat.parse`.
- Export XLS, XLSX or XLSB workbooks to ODS with
  `open("budget.xlsx").convert_to("ods")`. Check `report.findings` on the
  result before using its `output` bytes.
- Pass `upgrade_biff8=True` to `File.convert_to(FileFormat.Xls, ...)` or
  `File.export("editable.xls", ...)` to upgrade an Excel 4.0 worksheet or Excel
  5.0/95 workbook. The export requires a new path. Inspect `report.findings`
  for losses and `report.converted` for translated constructs. A
  `LocationKind.BiffRecords` location gives the first source byte offset, an
  occurrence count, and the record type when known.
- **`OnLoss`**: `OnLoss.Degrade` records representability findings and
  continues; `OnLoss.Fail` refuses the first degraded or dropped construct.
- **`Converted`**: `output` (`bytes`), `target` (`FileFormat`) and `report`
  (`ConversionReport`).
- **`Exported`**: `path` (`str`), `target` (`FileFormat`) and `report`
  (`ConversionReport`).
- **`ConversionReport`**: `lossless`, `has_dropped`, `omitted_findings`,
  `findings` and `converted` (a typed `Category`-to-count mapping).
  For a `ReasonKind.RequiresXlsm` finding, `finding.reason.extension` is `".xlsm"`.
  A `ReasonKind.ChartFeature` finding identifies the affected `ChartFeature` in
  `finding.reason.chart_feature`. Lost scenarios use `Category.Scenarios` and lost
  comment threads use `ReasonKind.ThreadedConversation`.
- **`ConversionFinding`**: `category`, `severity`, `location`, `reason` and
  `detail`. `ConversionLocation` exposes `kind`, optional story/index/sheet,
  table/row/column and range coordinates, shape-container metadata, slide and
  detail fields.
  For a `LocationKind.SheetObject` finding, `location.sheet` is the zero-based
  worksheet index. Within that sheet, `location.index` counts objects of
  the affected category in source order, starting at zero.
- **`ConversionReason`**: typed `kind`, optional target `limit`, `value`,
  `maximum`, producer `field`, the unreadable `stream` and the
  `PropertyGroup` it `dropped`, source/target image kinds and detail.
  For `ReasonKind.XlsbValidationOrigin`, spreadsheet readers disagree about
  the origin of a relative validation formula. For a missing PivotTable,
  `ReasonKind.PivotTable` gives the cause in `reason.detail`. PivotTable
  formatting and selection findings expose the affected rule `count`.
  `ReasonKind.PivotCacheRecordsAttributeLimit` identifies the source
  `cache_index`, the required XML attribute count in `value` and the
  configured `maximum`.
- `ReasonKind.CommentAuthorNormalized`: an XLSX note had no author. XLS output
  retains its text and cell coordinates while using one neutral space for the
  required BIFF author field. `OnLoss.Fail` refuses this degraded conversion.
- Conversion limits include `max_input_bytes`, `max_output_bytes`,
  `max_findings`, and `max_xml_attributes`; the output limit bounds retained
  serialized bytes while decoded and intermediate model memory remains bounded
  by the family reader's own limits
- **`File.text()`**: Extract all text
- **`File.metadata()`**: The document properties, as a dict
- **`File.close()`**: Close the file (also on leaving a `with` block)
- `File.format`, `File.closed`, `File.signed`, `File.locked`: The detected format; whether the file is closed, signed or locked
- **`create(format)`**: A new, empty document of a `FileFormat`
- **`schema(format)`**: The property registry of a `FileFormat`, as a typed dict
- **`File.replace(target, find, replacement, *, match_case=True, whole_word=False)`**
  returns a new file with literal matches replaced in the target.
- **`File.set(target, props)`** returns the new `File`. For DOCX,
  `doc.set("/revision", {"action": "accept"})` and the corresponding
  `"reject"` call require the main story to succeed. Each header, footer,
  notes or comments part is reviewed in full or left unchanged. Use
  `doc.query("revision")` on the returned file to list pending main-story
  changes. Use `File.apply` or `File.batch` for warnings about all stories.
- **`File.add(parent, type, props=None, index=, after=, before=)`**: Add an element of an `ElementKind`; returns `(File, Path)`
- **`File.add_dynamic(parent, type, props=None, ...)`**: `add` for a kind known only at run time
- **`File.remove(target)`**, **`File.move(path, to=None, index=, after=, before=)`**, **`File.swap(path, path2)`**: Structural edits; each returns the new `File`
- For tracked DOCX removal, use `File.batch` or `File.apply`. The
  `File.remove` and `Edit.remove` methods take only the target.
  For example, `doc.apply({"command": "remove", "path": "/body/p[1]", "props": {"revision.author": "Ada"}}).file`
  marks the first body paragraph for deletion.
- **`File.edit(fn=None)`**: A transaction: an `Edit` (a context manager), or run `fn(edit)` and return its `Commit`
- Use `deck.add("/", from_="/slide[1]", props={"name": "Summary"})` to copy
  a PPTX slide. Both `File.add` and `Edit.add` also accept a top-level
  drawing path with a slide as the parent. In a batch dictionary use
  `"from"` in place of `"type"`. See [PPTX copies](cli.md#copy-slides-and-drawings-in-a-pptx-presentation).
- **`File.batch(items, mode=BatchMode.Atomic)`** and **`File.apply(item)`** return
  a `Commit` with one `ItemResult` per command. A successful `get`, `query`,
  `view`, `raw`, `validate` or `dump` has the [standalone JSON value](cli.md#output)
  in `output` and sees earlier successful edits. Other items have `output=None`.
  In atomic mode a failed read raises and discards the edits. Best effort
  reports the failure and continues, subject to the same limits as writes.
  The `warnings` list contains
  an `ItemWarning` for each notice, with `code`, `message`, `property`,
  `suggestion` and `item`. Changing an embedded PPT chart keeps its old
  preview. `File.set`, `File.apply` and committing an `Edit` also emit a
  `UserWarning` when a chart needs refreshing.
- **`File.import_csv(target, data, ...)`**, **`File.merge(data, ...)`**, **`File.refresh(...)`**: Import CSV/TSV, fill a template, recompute derived fields; return a `Commit` with an `ImportSummary`, `MergeSummary` or `RefreshSummary`
- **`File.evaluate(path)`**, **`File.recalculate()`**: Evaluate one cell (an `Evaluated`), or every formula (a `Recalculation`)
- **`File.dump(strict=False)`**: The document as batch items that rebuild it
- **`File.parts()`**, **`File.raw(part)`**, **`File.raw_set(part, xpath, action, xml=None)`**, **`File.add_part(parent, type=None, ...)`**: Package parts (`PartInfo`), their bytes, XPath edits (`RawAction`) and new parts (`PartType`)
- **`File.validate()`**: The structural validation report, as a typed dict
- **`File.save(path=None, overwrite=True, xlsx_xml_attribute_limit=None)`**, **`File.save_as(path, xlsx_xml_attribute_limit=None)`**, **`File.to_bytes()`**: Publish in the file's own format, atomically. The optional ceiling applies only to the authored XLSX per-part XML attribute audit. Omission keeps the default (250,000); a save past it fails with `limit_exceeded` and a suggestion naming the keyword.
- **`File.unsign()`**: A `File` that may edit a signed document
- **`Edit.set(...)`**, **`Edit.add(...)`**, **`Edit.remove(...)`**, **`Edit.move(...)`**, **`Edit.swap(...)`**, **`Edit.get(...)`**, **`Edit.query(...)`**, **`Edit.commit()`**: The transaction's verbs
- `Commit.file`, `Commit.changed`, `Commit.operations`, `Commit.results`, `Commit.value`: A write's result; `Commit[T]` types `value`
- **`Path.parse(text)`**, **`Path.root()`**, **`Path.sheet(name)`**, **`Path.child(kind, ordinal=None)`**, **`Path.last(kind)`**, **`Path.named(name)`**, **`Path.cell(reference)`**: Typed paths
- **`Selector.parse(text)`**, **`Selector.of(kind)`**, **`Selector.where(key, op, value)`**, **`Selector.within(path)`**: Typed selectors
- **`FileFormat.parse(name)`**, **`ViewMode.parse(name)`**, **`BatchMode.parse(name)`**, **`RawAction.parse(name)`**: Enum members from text
- `Commit.patch`: The change's reversible `Patch` (None for `add_part` and `raw_set`): `Patch.apply(file)` replays it, `Patch.inverse()` undoes it, `Patch.is_noop()`; the original File and clones use the fast identity path, while a same-format independently opened File is accepted when its published base passes the bounded content proof; changed content, protected state and stale sources raise the corresponding typed error

### Document API

- **`Document.open(path)`**: Open a Word document
- **`Document.text()`**: Extract all text
- **`Document.paragraphs()`**: Get all paragraphs
- **`Document.tables()`** includes Pages body tables with their saved formula results.
- **`Paragraph.text()`**: Get paragraph text
- **`Paragraph.runs()`**: Get text runs
- **`Run.text()`**: Get run text
- **`Run.bold()`**: Check if text is bold
- **`Run.italic()`**: Check if text is italic
- **`Run.underline()`**: Check if text is underlined
- **`Table.row_count()`**: Get number of rows
- **`Table.rows()`**: Get all rows
- **`TableRow.cells()`**: Get all cells
- **`TableCell.text()`**: Get cell text

### Presentation API

- **`Presentation.open(path)`**: Open a PowerPoint presentation
- **`Presentation.text()`**: Extract all text
- **`Presentation.slide_count()`**: Get number of slides
- **`Presentation.slides()`**: Get all slides
- **`Slide.text()`** includes Keynote table cells in body order and speaker notes at the end.

### Workbook API

- **`Workbook.open(path)`**: Open a workbook
- **`Workbook.worksheet_count()`**: Get number of worksheets
- **`Workbook.worksheet_names()`**: Get worksheet names
- **`Workbook.text()`**: Extract all cell text

### Utility Functions

- **`detect_file_format(path)`**: Detect file format from path
- **`detect_file_format_from_bytes(data)`**: Detect format from bytes

### Exceptions

Every error is a `LitchiError` with `code` (an `ErrorCode`), `message`, `suggestion` and `item`
attributes (`item` is the zero-based batch item or transaction operation that
failed, else `None`); `str(error)` is the message followed by the suggestion. Each
family also derives from the built-in exception that fits it:

| Class | Also a | Codes |
|-------|--------|-------|
| `LitchiError` | `Exception` | the base class; raised itself for `limit_exceeded`, `internal_error`, `cancelled` and the other codes outside a family |
| `IoError` | `OSError` | `file_not_found`, `io_error` (including a change to an input still needed by the handle), `file_locked`, `file_exists`, `file_required` |
| `UnsupportedError` | `ValueError` | `unsupported_format` (not an Office file, or another opener's format), `unsupported_capability` (for example flat OpenDocument), `unsupported_element`, `unsupported_type`, `unsupported_command` |
| `CorruptFileError` | `ValueError` | `corrupt_file`, `invalid_input` |
| `ProtectedError` | `ValueError` | `document_protected` (encrypted, password-protected or signed; a save that would drop encryption) |
| `PropertyError` | `ValueError` | `invalid_value`, `unsupported_property`, `missing_property`, `duplicate_name`, `invalid_argument`, `missing_argument`, `invalid_json`, `corrupt_batch` |
| `PathError` | `LookupError` | `not_found`, `path_not_found`, `zero_matches`, `out_of_range`, `range_target_not_found`, `invalid_path`, `invalid_selector`, `invalid_xpath`, `unsupported_path`, `bare_selector_rejected` |

`Document`, `Presentation` and `Workbook` raise the first five. `File` also
raises `PathError` for paths and selectors (malformed: `invalid_path`,
`invalid_selector`; nothing there: `path_not_found`; not in the format:
`unsupported_path`), `PropertyError` (`invalid_argument`) for an argument
of the wrong enum type, a negative count or an integer out of range, `IoError` (`file_required`) after `close()`, and
`LitchiError` itself for `output_too_large` and `limit_exceeded` (a batch of
more than 10,000 operations). The write verbs raise `PropertyError` for an
unknown property (with a did-you-mean suggestion), an invalid value or a
malformed batch item (`corrupt_batch`), `ProtectedError` for a signed or
locked file, and `IoError` for `file_exists`, `file_required` (a file with no
path to save to) or a source that changed. Errors keep the message and the
suggestion Litchi gives, such as `did you mean "paragraph"?` or the elements
that do exist at a path.

## Supported Formats

"Family classes" are `Document`, `Presentation` and `Workbook`. In the
`File` column, "paths" means `get`, `find`, `query` and `view`; every format
`File` opens also answers `text()`, `metadata()` and `capabilities()`.

| Format | Extension | Family classes | `File` |
|--------|-----------|----------------|--------|
| Microsoft Word 97-2003 | .doc | ✅ | ✅ paths; edits: paragraph text, create, save |
| Microsoft Word 2007+ | .docx | ✅ | ✅ paths and edits |
| Microsoft PowerPoint 97-2003 | .ppt | ✅ | ✅ paths; edits: shapes, slide order and removal, create, save |
| Microsoft PowerPoint 2007+ | .pptx | ✅ | ✅ paths and edits |
| Microsoft Excel 97-2003 | .xls | ✅ | ✅ paths; edits: cells, sheet names, create, save |
| Microsoft Excel 2007+ | .xlsx | ✅ | ✅ paths and edits |
| Microsoft Excel Binary | .xlsb | ✅ | ✅ paths and edits |
| OpenDocument Text | .odt | ✅ | ✅ paths and edits |
| OpenDocument Spreadsheet | .ods | ✅ | ✅ paths and edits |
| OpenDocument Presentation | .odp | ✅ | ✅ paths and edits |
| OpenDocument HTML template and master document | .oth, .odm | ✅ | ✅ paths and edits |
| Other OpenDocument formats | .odg, .odc, .odi, .odb, .odf | — | ✅ paths and edits |
| Apple Pages | .pages | ✅ | ✅ paths and edits |
| Apple Keynote | .key | ✅ | ✅ paths; edits: slides (add from a layout or as a copy, remove, move, swap, hidden), texts, paragraphs, notes, frames, text boxes, shapes, pictures, z-order, create, save |
| Apple Numbers | .numbers | ✅ | ✅ paths and edits |
| Rich Text Format | .rtf | ✅ | ✅ paths and edits |

Each format's `capabilities()` lists exactly which elements and properties
each verb supports.

## Threads and the GIL

Handles are immutable, so a `File`, `Document`, `Presentation` or `Workbook`
and the paragraphs, runs, tables and slides read from it can be shared between
threads. Opening a file and the document-wide reads (`text()`, `paragraphs()`,
`tables()`, `slides()`, `slide_count()`, `worksheet_names()`,
`worksheet_count()`) and the detection functions release the GIL while they
run, so other Python threads keep running. Litchi starts no threads of its
own.

`File`'s reads release the GIL for all of Litchi's work (`open`, `get`, `find`
and `query` resolve, walk and read every node with the GIL released; `view`,
`text` and `metadata` render with it released) and hold it only to build the
returned Python objects, which are made directly, without JSON text in
between. `capabilities()` reads only static tables, so all its cost is
building the dict, which needs the GIL. `close()` drops the handle's reference
to the document; a read already running on another thread finishes on its
own reference.

The write verbs convert their arguments (property dicts, batch items) to Rust
once with the GIL held, then edit, run the batch, save or publish with the GIL
released. An `Edit` can be shared between threads: its calls run one at a
time.

The package ships its type stubs and `py.typed`, so mypy, pyright and IDEs
see these signatures.

## Acknowledgements

This software is based in part on the work of the Independent JPEG Group.
