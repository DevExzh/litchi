# Spreadsheets

XLS, XLSX, XLSB and ODS files read through the workbook view. Numbers files
are covered in [Apple iWork](iwork.md).

XLS covers Excel 97 and later, and Excel 5.0/95 workbooks and Excel 4.0
worksheets read-only: their edits return `unsupported_capability`, a save
writes the original bytes unchanged, and `File::export` converts them to XLSX.
Their formula cells keep their cached results.

Before sharing an edited XLS workbook, see
[Confidential content in DOC, PPT and XLS files](editing.md#confidential-content-in-doc-ppt-and-xls-files).

## Cells and sheets by path

A worksheet is `/SheetName` and a cell is `/SheetName/B2` (OfficeCLI's
`Sheet1!B2` form is accepted too). Cells take `value` and `formula`
properties. Write a formula with or without its initial `=`. For example,
`formula==A1+1` and `formula=A1+1` both store `A1+1` in Excel workbooks.

In XLS and XLSB, you can change or remove one cell in a shared formula.
The other cells keep their formulas, even in shared columns with more
than 255 cells.

In XLS, inserting or removing rows or columns moves hyperlinks with
their cells. The destination text stays the same. For example, inserting
a row above A4 moves a link in A4 to A5. A link to `Sheet1!A4` still
points to A4, while a formula that refers to the old A4 now uses A5.
Deleting a populated line removes its cells. A formula that loses its
entire input gets a `#REF!` reference. Select a line outside an array
formula or what-if table to avoid splitting its results.

Insert or remove a line within an XLS frozen heading to resize it.
At least one line stays frozen. To unfreeze the sheet, set `freeze=none`.
Split panes keep their screen positions.

In XLS, when you shift cells through a shared formula, surviving formulas
follow their inputs. If a referenced cell is deleted, Excel shows `#REF!`
for that reference.

In XLS and XLSB, to replace an array or a what-if data table
with ordinary values or formulas, select its entire output range, such as
`/Sheet1/C4:C7`. Use the same range to clear or remove the results.
Selecting only part of the group reports the range to use.

Removing a formula without shifting cells leaves references to that address
in place. When you change an XLS value, formula or defined name, Litchi
clears stored results that may be out of date and keeps unrelated results.
For example, changing A5 clears the result of `A5*2` in B5 and the total
`SUM(B1:B10)`. Changing the date system also clears calendar results.
Hiding a row affects `SUBTOTAL(109,A1:A3)` when the row is in the range,
while `SUBTOTAL(9,A1:A3)` still includes it.

For a formula with no saved result, `get` reports `evaluated=false` and
omits `cachedValue`. Use `query` with `cell[evaluated=false]` to find these
cells. Excel recalculates them on open with automatic calculation enabled.
In manual mode, recalculate the workbook in Excel.

In XLSX, changing an input clears stored results of dependent formulas,
including formulas in worksheets encoded in UTF-16, ISO-8859-1,
Windows-1252 or US-ASCII. Litchi saves changed worksheets as UTF-8 and
keeps the original bytes of untouched worksheets.

To set XLS cell colors, use `font.color=#123456` or `fill=#332255`.
Litchi uses a free entry in the workbook's 56-color palette when needed.
If all entries are in use, the command warns which nearest color it used.

For an XLSX cell with a theme-colored border, `get` reports the line
style, such as `border.right=thin`, and omits `border.right.color`.
An absent color key alone does not mean the cell has no border.

In XLS, a formula such as `FutureTax+1` keeps the name even if it has
no definition. Excel evaluates the missing name as `#NAME?`. Set
`ref=5` on `/namedrange[FutureTax]` to define it for all formulas using it.

In XLS, set `arrayformula=A4:A7*B4:B7` on `/Sheet1/C4:C7` to enter a
classic array. You can also select C4 with `ref=C4:C7`, or add a `cell`
with those properties to an empty range. Each member reports
`arrayformula=true` and the result range in `arrayref`.

To create or change an XLS what-if table, select its results and set
`formula=TABLE(,H4)` for a column input, `formula=TABLE(H5,)` for a row
input or `formula=TABLE(H5,H4)` for both. Leave the model and trial values
above and to the left of the selection. Choose input cells on the same
sheet outside the table and its headings. Excel calculates the results.
A dump keeps existing calculated what-if results as values and warns
when it omits a table or an array.

In XLSX, set `arrayformula` to an expression without a leading `=` to
enter a classic Excel array. For example, set `arrayformula=A1:A3*2` on
`/Sheet1/B1:B3`, or use `/Sheet1/B1` with `ref=B1:B3`. For a single
cell, omit `ref`. You can also add a `cell` with these properties if the
entire range is vacant. The anchor reports `arrayformula=true`, the
expression in `formula` and the range in `arrayref`. Use the entire range
to replace the formula, set `clear=true` or remove the cells. Litchi
preserves existing dynamic arrays with Excel cell metadata. Automatic cell
placement skips every position in an array, including cells with no stored
result. CSV and TSV imports that would overwrite part of an array fail
before any fields are applied.

With `eval`, Litchi stores results for supported expressions when it can
verify the inputs and the entire result fits. When a later edit changes
an input, Litchi discards the affected array results and requests
recalculation in Excel, even if you set the same array formula again in
the same batch. If a dump cannot reproduce an array, it
keeps the available cached values and warns about the omitted formula.

The Rust cell key takes formula text on write and returns a boolean on read.

```rust
use litchi::{FileFormat, keys, props};

fn main() -> litchi::Result<()> {
    let book = litchi::create(FileFormat::Xlsx)?
        .set("/Sheet1/A1:A3", props! { keys::cell::VALUE => 5 })?
        .set("/Sheet1/B1:B3", props! { keys::cell::ARRAYFORMULA => "A1:A3*2" })?;
    assert_eq!(book.get("/Sheet1/B1")?.get(keys::cell::ARRAYFORMULA)?, Some(true));
    Ok(())
}
```

ODS files store formulas in the OpenFormula syntax, with brackets around
references and `;` between arguments, such as `SUM([.A1:.A3];[$Sheet2.B1])`.
You can write a formula in this syntax or the way Excel shows it:

- A formula in OpenFormula syntax keeps its meaning. If references have no
  brackets, they get them; nothing else changes.
- A formula with `,` between its arguments is in Excel syntax and is
  translated. `SUM(A1:A3,Sheet2!B1)` is stored as
  `SUM([.A1:.A3];[$Sheet2.B1])`, and `get` returns the stored form.
- With `;` between the arguments, arrays and functions have their OpenFormula
  meaning: `{1;2|3;4}` has two rows, and `CEILING(-7;-2)` is -6. With `,` they
  have that of Excel: `{1,2;3,4}` is the same array, and `CEILING(-7,-2)` is
  -8. Functions that only Excel has, such as `XLOOKUP`, are translated in both.
- Excel statistics use the names that Excel and Calc both read from ODS.
  For example, `STDEV.S(A1:A3)` and `STDEV(A1:A3)` both become
  `STDEV([.A1:.A3])`. For cell formulas, `get` keeps the stored
  `of:=` prefix and any `COM.MICROSOFT.` function names.
- An array such as `{1;2}` in a formula without `,` has two columns, as in
  OpenFormula.
- `!` after the name of a sheet belongs to the reference. After any other name
  it is the intersection of two ranges, as in OpenFormula. A named range wins
  over a sheet of the same name, unless the sheet name is in quotes or the
  arguments are separated by `,`.
- The same holds for the formulas of validations and conditions. There `get`
  returns references without brackets, and `,` between arguments if that
  means the same.
- References to tables, such as `Sales[Total]`, are not translated.

When you change an ODS cell, import data, replace text or change the worksheet
layout, litchi clears stored formula results that may be out of date. This
includes formulas that read other formulas or named ranges. Affected cells
show an empty value until a spreadsheet application recalculates and saves
the file. To supply a known result when setting a formula, set `value` and
`formula` together.
When the inputs cannot be determined, litchi clears the stored result as a
precaution. This can happen with unresolved names, including parameters of
`LAMBDA` and `LET`, relative named expressions and calculated addresses.

```rust
use litchi::{FileFormat, NewNode, props};

fn main() -> litchi::Result<()> {
    let book = litchi::create(FileFormat::Xlsx)?
        .set("/Sheet1/A1", props! { litchi::keys::cell::VALUE => 20 })?
        .set("/Sheet1/A2", props! { litchi::keys::FORMULA => "A1*2" })?;
    let book = book.add("/", NewNode::new(litchi::ElementKind::Sheet).prop(litchi::keys::NAME, "Summary"))?.file;

    let cell = book.get("/Sheet1/A1")?;
    assert_eq!(cell.view().text()?.as_deref(), Some("20"));
    assert_eq!(book.workbook()?.worksheet_names()?, ["Sheet1", "Summary"]);
    Ok(())
}
```

On XLS, XLSX, XLSB and ODS cell nodes the `display` property contains formatted
text. XLS also exposes this value through its native cell node’s `display()` accessor.
Excel applies the cell’s number format to the stored value or cached formula
result. ODS supplies the text saved by the producer. An XLSX hyperlink edit
can set `display` to change the hyperlink label.

## The workbook view

`File::workbook()` lists the worksheets. It also implements the generic
`litchi::sheet::WorkbookTrait`, so code written against the sheet traits,
and the formula evaluator, work on XLS, XLSX, XLSB, ODS and Numbers alike. The traits report
boxed errors. An ODS worksheet ends at its last content cell: the padding runs
of empty, styled cells that producers write are not cells. A Numbers sheet can
hold several tables; [Apple iWork](iwork.md) describes how they map to
worksheets.

```rust
use litchi::sheet::{WorkbookTrait, Worksheet as _};

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let file = litchi::open("../../test-data/ooxml/xlsx/ExcelTables.xlsx")?;
    let workbook = file.workbook()?;
    println!("{} sheets: {:?}", workbook.worksheet_count()?, workbook.worksheet_names()?);

    let sheet = WorkbookTrait::worksheet_by_index(&workbook, 0)?;
    println!("first sheet: {}", sheet.name());
    Ok(())
}
```

## ODS and FODS worksheet layout

Use `query` with `sheet > *` to list worksheet contents, including conditional
formats (`cf`) and validation rules (`dataValidation`). For example, to change
the threshold of a single comparison rule and remove the first validation
from the same sheet, run

```sh
litchi query grades.fods 'sheet > *'
litchi set grades.fods '/Grades/cf[1]' --prop value=5
litchi remove grades.fods '/Grades/dataValidation[1]'
```

Removing a conditional format removes all its rules. Removing a validation
keeps any bindings on other sheets. Use Calc to change a multi-rule format
or a validation shared by several sheets. A dump warns when it skips these
worksheet features.

Use `/namedrange[Rate]` for a unique name or `/namedrange[2]` for the
second definition when two sheets use the same name. Add a `namedrange`
under `/` with `name=Rate` and a range such as `ref=Data!$B$2` or a formula
such as `ref==1+2`. Set `scope` to a sheet name or `workbook`. For relative
references, `baseCell` gives the address from which to measure the offset.
New expressions default to A1 on their sheet or on the first sheet.
In cell formulas intended for Excel and Calc, write `of:=$$Rate*2`.

Set `freeze=B2`, `zoom=125` or `gridlines=false` on a sheet in ODS or
FODS. Use `freeze=none` to unfreeze the panes. These are Calc view settings.

You can format a range that contains several cell styles. Each cell keeps
its other style properties. Examples of `numberformat` include `#,##0.000`,
`0.0000%`, `mm/dd/yyyy`, `dd-mmm-yy`, `hh:mm` and `yyyy-mm-dd hh:mm`.
Changing the code keeps the display text stored by the last application.

In a packaged ODS workbook, set a sheet's `name` to update references in
formulas, named ranges, validations, form bindings and linked chart series, including
charts on other sheets. Moving a sheet keeps these references. You can copy
a sheet that supplies data to a chart on another sheet. To duplicate a sheet
that contains a chart, copy the cells and add a separate chart. Before
removing a sheet, retarget any references to it on the remaining sheets.

When you insert, copy, move or remove sheets, recorded cell changes stay
with the original sheet. Resolve the changes before deleting their sheet
or splitting a tracked range. Copy the cells separately if the sheet owns
a form control. Detach any script whose target cannot be updated.

Calc can store values and formulas in the cells under a merge. ODS keeps
these contents hidden until you unmerge the range. Excel can discard them
when it saves the file, so unmerge before saving in Excel to retain them.

Inserting a blank row or column inside a merged range extends the merge.
Deleting the row or column containing the top-left cell removes that cell
and unmerges the remaining cells. Removing another line or moving it out
of the range shortens the merge. For example, deleting row 3 from B2:D4
leaves B2:D3 merged. Deleting row 2 from B2:D4 leaves B2:D3 unmerged.
In XLSX workbooks the remaining cells stay merged, as in Excel.
Unmerge first to move the top-left cell away or move another line into
the merge. Sheets padded to the grid limit use the trailing blank rows
or columns to make room.
If the last line contains data, clear or move that data first.

Cell notes move with their cells. When a note has a saved position, litchi
uses the visible row heights or column widths to shift its caption.
Hidden and filtered lines take up no space when moved or removed.
Showing or resizing a row also adjusts captions below it.
If a size cannot be determined, set an explicit height or width first.
When a row or column is removed, its directly anchored pictures stay
at the same cell address on the next line. Shapes and groups on the
removed line are deleted with a warning. Charts keep their worksheet
references through line edits as long as the anchor and data ranges survive.

When a row or column removal deletes the entire input of a cell formula,
litchi replaces that reference with `#REF!`. For example, deleting row 2
changes `IFERROR([.B2];0)` to `IFERROR([.#REF!];0)`. A range with surviving
cells shrinks to cover those cells.

Calc uses the cell markers of an anchored ODS picture or shape, while Excel
uses its saved physical size, so changes to the grid can produce different
positions or sizes, especially after rotation.

Direct pictures keep their existing positions, including preview images of
charts and other objects. Preview frames retain their original properties.
They do not accept image replacement, crop, rotation or cell moves. The
picture list in files with the usual ODS namespace prefixes continues
with pictures inside groups and shapes.
Files with unusual prefixes retain the original direct picture properties
and page edits. A move requires the same XML namespace bindings at the new
cell for every name used by the drawing.

A dump keeps the grid and writes pictures in their original positions.
It names skipped grouped pictures and stops adding pictures on a sheet
when a missing frame would change later picture numbers. Replay limits
also account for the cost of applying each cell in best-effort mode.

Set `printTitleRows` to `1:2` and `printTitleCols` to `A:C` on a sheet to
repeat those rows and columns on each printed page. Set `autoFilter` to
an A1 range such as `A1:D20` to show filter buttons. Clear the filter
with `none`, `false` or an empty value.

Excel shows the series of ordinary and percent-stacked ODS area charts
in reverse order.

On a single row or column, set `outline` to a level from 0 through 7 and
read it back as `outlineLevel`. Adjacent lines at the same level form a
group. Set `collapsed` on a group member or on the summary row below
the group or column to its right. A summary controls the innermost
group that ends immediately before it, even inside a larger group.
Use `hidden` for the line's own visibility.

To group whole ranges, set `rowGroups` or `colGroups` on the sheet. List
outer groups before their children and add `!` after a collapsed group.
For example, `rowGroups=2:10,4:6!` groups rows 2 through 10 and collapses
the subgroup from 4 through 6. Each list replaces the groups on that axis.
Use `none` to clear a group list or a print title range.

## Copying, moving and removing XLS sheets

Use `litchi add book.xls / --from /Data --prop name=Budget` to copy a sheet within
the workbook. The copy retains cell formatting, formulas, local names,
notes and drawings. A workbook name that refers only to the source sheet
becomes a local name on the copy unless a local definition already takes
precedence. Names that refer to several sheets or none stay shared.
References to other sheets keep their targets. The copy goes at the end unless you
give a position. An ordinary table receives a new name. Copy sheets
with linked tables, pivot reports or embedded OLE objects in Excel.

You can set `name`, `hidden` and `visibility` on chart and macro tabs.
In a workbook without a VBA project you can remove a macro sheet or a
worksheet beside it.

A formula such as `SUM(Jan:Mar!A1)` includes the sheets between the two
endpoints. Swapping sheets keeps both named endpoints. Moving Jan past
Mar leaves Jan’s former neighbour at the start of the range. Removing an
endpoint also shortens the range.

Removing a sheet turns a reference to that sheet alone into `#REF!`.
In a surviving chart, Excel replaces each lost value or category range
with one point of value 1 and linked text with `#REF!`, keeping typed labels.
Internal hyperlinks keep their destination text. Excel can follow them
again if you recreate the sheet. A local name used by a surviving formula
becomes a workbook name. If a workbook name already has that spelling,
the formula uses its definition. Other local names disappear with the sheet.

Use Excel for removals involving pivot connections, embedded objects,
shared drawing resources or a VBA project. Unlock the workbook structure
before changing the tab order. If Excel is tracking changes, stop sharing
the workbook in Excel before removing a sheet.

## XLS worksheet tables

In an editable BIFF8 workbook, add a `table` under a worksheet with
`ref=A1:B5`, `name=Sales` and `columns=Item,Price`. Without `columns`, the
first row supplies the headings. Blank headings receive names such as
`Column1`. Use `headerRow=false` to treat the first row as data. The filter
arrows require a header row and can be hidden with `autoFilter=false`.
A worksheet filter must stay outside the table. A dump of an older file
with overlapping filters keeps the worksheet filter and warns about the
omitted table.

Use `row[Price>20]` to select data rows by column heading. The query
checks Excel tables first, then looks for a block of cells with a header
row. Use `Sheet1!row[col.Price>20]` to specify the sheet and to distinguish
a heading from a row property. A bare row property such as `height` keeps
its usual meaning even if a column has the same name.

Editing a heading cell renames the column, including during import and
find and replace. An existing pivot report keeps its cached field names
until you refresh the report in Excel. Numbers in a new header row become their displayed
text. Headings must be unique and cannot be empty or contain formulas.

Address the table by name at `/table[@name=Sales]` or by position at
`/Sheet1/table[1]`. Set `name` or `displayName` to rename it. Set `columns`
to update the headings together. A new `ref` can move the table or change
its height while keeping the same number of columns. The cells stay in
place. Removing the table also keeps its cells.

On creation, `totalRow=true` adds an empty totals row below the range.
When setting `ref` on an existing table, include the totals row in the
range. The new totals row must be empty. You can then set a label, a
number or a formula such as `SUM(B2:B5)` in it. Litchi writes a numeric
total as a constant formula.

Whole rows inserted inside an ordinary table extend its range. Removing
empty data rows shrinks it. Shifting the whole table moves its range
with the cells. A shift that would split a column, change a pivot source
or invalidate a totals formula is refused.

Use `style` for an Excel table style, such as `TableStyleMedium2`,
and `bandedRows`, `bandedCols`, `firstCol` and `lastCol` for its options.
Use `style=none` to clear the style.
Edit linked or mapped tables in Excel.

## XLSX tables

Add a `table` under a worksheet. Give `ref` (also accepted as `range`) the
rectangle of the header row and at least one data row. `autoExpand=true`
extends the rectangle through consecutive populated rows.

`totalRow=true` adds a totals row below that rectangle. For example, use
`ref=A1:B5`, `columns=Item,Price`, `totalRow=true` and
`totalsRowFunction=none,sum` to total the prices in B2 through B5 in B6.
The row below must be empty, or already hold the totals that
`totalsRowFunction` lists. In the second case its cells stay as they are, and
columns with `none` can hold anything.

Use `totalFunction` and `totalLabel` on a table such as `/Sheet1/table[1]`
to read or replace the lists in column order. For example,
`totalLabel=Total,` and `totalFunction=none,sum` put a label in the first
column and a sum in the second. Use `\,` for a literal comma in a label
and `\\` for a backslash. Empty label slots and `none` functions clear
their previous values. A label and a function cannot occupy the same cell.
Hiding the totals row leaves its cells in place. On a free row,
`totalRow=true` restores the saved labels and functions. To change them
when showing the row, include the new lists in the same edit.

Editing a totals cell also updates its table column. A matching `SUBTOTAL`
sets the corresponding function. Other formulas such as `SUM(B2:B5)` become
`custom` totals. A number becomes a `custom` total without a formula.
Text sets a label, and clearing the cell removes the declaration.
To replace a custom formula, edit its cell directly.

If an existing file has a different value in the cell than the table
declares, changing the declaration can report the occupied cell. Clear
the cell first or restore the declared total. With `--unsupported warn`,
Litchi skips the conflicting list and applies the other supported properties.

A query such as `row[Price>20]` returns the table name as `matchedTable`.
When the query uses a detected header block, the row reports its range
as `matchedTable` and `detected` as `tableSource`.

Without `columns`, the first row supplies the headings. Litchi converts
the headings to text, fills blanks and numbers duplicates. Set
`headerRow=false` to keep the first row as data. The default style is
`TableStyleMedium2` with banded rows. Use `style=none` to omit the style
name. Set `showRowStripes`, `showColumnStripes`, `showFirstColumn` and
`showLastColumn` to choose which parts of the style apply.

A value set in a heading cell of a table also renames its column. Headings
are text, must differ from each other and cannot be cleared. A heading
that a formula uses cannot be changed before that formula.

Set `ref` on an existing table to move or resize it. If its first cell
changes, the new header cells name the columns, and formulas in those cells
become text. `headerRow=true` shows a hidden header row again. The column
names then return to their cells, which must be empty or hold these names.

Remove a table such as `/Sheet1/table[1]` to turn it back into ordinary
cells. References to the table in formulas prevent its removal.

Set `name` or `displayName` on an existing table such as `/Sheet1/table[1]`
to rename it. If you supply both, use the same name. Litchi checks formulas
for both the old and new names. A matching sheet name or text inside a
formula string can also prevent a rename.

## Moving and removing XLSX sheets

`SUM(Jan:Mar!A1)` includes every sheet from Jan through Mar in tab order.
With Jan, Feb and Mar in that order, moving Jan after Mar changes the
formula to `SUM(Feb:Mar!A1)`. Moving Mar before Jan instead gives
`SUM(Jan:Feb!A1)`. Swapping Jan and Mar keeps both endpoints.

Inserting a sheet between the endpoints includes it in the range.
Removing an endpoint shortens the range to the remaining sheets.
Excel recalculates changed ranges when it opens the workbook.
New sheet names must fit in 31 UTF-16 code units and cannot contain tabs.
When legacy change tracking is on, make structural edits in Excel to record
them in the workbook’s revision history. To edit a copy without tracking,
turn off Share Workbook (Legacy) in the copy first.

Use `remove` with a sheet name or a tab position such as `/sheet[3]` to
delete a worksheet or a chart sheet. Removing a chart sheet keeps its source
cells and removes the chart and drawing parts that no other tab uses.
Local names on the remaining sheets keep their scope. If the deleted tab
was active, the next visible tab becomes active, or the previous one if
there is no next tab.
Keep at least one visible tab. Use Excel to delete macro and dialog sheets.

## Shifting XLSX cells

Use `move` with `/Sheet1/row[2]` and `--index 4` to cut row 2 and insert it
as row 5. The index is the final position, counting from zero. Use `swap`
with `/Sheet1/col[B]` and `/Sheet1/col[D]` to exchange columns B and D.
Both lines must be on the same sheet. Keep merged cells and array formulas
together. A move that would split a relative rule can require editing the
rule in Excel first.

Hyperlinks follow their cells and keep their original destination text.
You can also read cell hyperlinks on sheets stored as UTF-16.

Deleting a cell normally leaves a gap. To move the cells below it up,
supply `shift=up` on the removal. Use `shift=left` to move cells from
the right. For a range, only the selected columns or rows move.

```rust
use litchi::{BatchItem, FileFormat, Key, Props, keys, props};

fn main() -> litchi::Result<()> {
    let book = litchi::create(FileFormat::Xlsx)?
        .set("/Sheet1/A4", props! { keys::cell::VALUE => 7 })?
        .set("/Sheet1/B1", props! { keys::FORMULA => "A4*10" })?;
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/Sheet1/A2".into());
    remove.props = Some(Props::new().with(Key::wire("shift"), "up"));
    let edit = book.apply(remove)?;
    assert_eq!(edit.file().get("/Sheet1/A3")?.view().text()?.as_deref(), Some("7"));
    Ok(())
}
```

The formula in B1 becomes `A3*10`. References to deleted cells become
`#REF!` and ranges shrink when an entire edge is removed. If an array
formula or table would be split, the command leaves the workbook unchanged.

Inserting or deleting rows and columns and shifting cells moves form and
ActiveX controls according to their placement settings. Linked cells and
list ranges follow the cells they refer to, including on another sheet.
Deleting the linked cell leaves
a `#REF!` link. On an unprotected sheet, editable ranges shrink with the
grid and disappear when their last cell is deleted. Inserting a line
immediately after an editable range, conditional format or validation
extends it to include the inserted line. Saved custom views
keep their original selections and page breaks.

## Sorting XLSX rows

Set `sort=B desc,C` on `/Sheet1/A1:D50` to order the rows by column B
from highest to lowest, then by column C from lowest to highest. Add
`sortHeader=true` to keep the first row in place. A sheet path uses the
stored cells' extent and assumes a header when the sheet has an auto-filter.
A range includes its first row by default. For a table, select its entire
data range, excluding the header and totals.

Hidden rows, including rows excluded by a filter, keep their positions.
Visible rows with equal keys retain their original order. Numbers and dates
sort together. Text comparisons ignore case and compare base letters before
accents. Punctuation and locale-specific ordering can differ from Excel.
Blanks come last in either direction. If a formula used as a key has no
cached result, recalculate and save the workbook before sorting.

If an earlier command in the same batch cleared a key's result, the sort
can use the last saved result for that formula. It follows the cell through
row and column edits, shifts, sheet renames and earlier sorts. Replacing the
formula or its cell discards the key. Litchi warns when it uses a saved key.
The result stays cleared.
To order rows by the updated values, recalculate before sorting.

Values, styles, notes, comment threads, hyperlinks and
validation rules follow their cells. Relative references in moved formulas
adjust to the new location. Formulas that may give a different result lose
their saved value. Row heights move only when the selection covers
all stored cells in those rows. Cell-bound pictures, shapes and charts that
fit in one row follow it. The command warns once if a drawing spans rows or
its anchor cannot move safely.

A sort is refused if it would tear apart a validation rule whose formula has
relative references, because the cell that the formula counts from would
no longer be certain. Merged cells and shared or array formulas in the
selection are refused too.

Formulas outside the selection, fixed-position drawings, conditional formats,
sparklines, protected ranges, ignored errors and cell watches keep their
addresses.
The saved `sort` value reads back as `B:desc,C:asc`. Reapply it to sort
again after editing the data. Set `sort=none` or pass an empty `sort`
value to clear the saved setting without rearranging the rows.

## Filling XLSX rows and columns

Set `value` or `formula` on a row or column to fill the span used by the
worksheet, including gaps. For example, if the stored cells run from B2
through E8, `/Sheet1/row[3]` fills B3:E3 and `/Sheet1/col[F]` fills F2:F8.
Stored blank cells count. An empty sheet starts with just column A for
a row fill or row 1 for a column fill.

Enter a formula as it should appear in the first selected cell on each
sheet. With the same bounds, `formula=B2*$A$1` on column F writes
`B2*$A$1` in F2 and `B8*$A$1` in F8. Read the results on the individual
cells. You can set layout properties such as `width` or `height` in the
same command.

Use `type` with `value` to choose how Excel stores it. For example,
`type=string` keeps the leading zeros in `value=007`. Other choices include
`number`, `boolean` and `date`. Giving only `type` converts the existing
values individually and leaves empty cells alone. Replace formulas with
values before converting them. For more than 65,536 cells, split the fill
into smaller ranges such as `/Sheet1/C2:C5000`.

The fill replaces headings and hidden cells in the span too. It is refused
without any change if it would write into the covered part of a merged
range, a part of an array formula or a protected or validated cell.

## XLSX cell formats

A number format ending in a literal unit such as `0.00" kg` gets its
missing closing quote. Include both quotes when the suffix has digits,
punctuation or more than one possible ending. For incomplete codes, the
error identifies a missing quote, bracket or character after an operator.

Excel drops a border color when the side has no line. Setting
`border.left.color=#2370BA` adds a thin line where needed and keeps each
cell’s existing line style. You can choose a different line in the same
edit. A new diagonal created by a color alone runs from the top left to
the bottom right. Use `border.left.color=none` to clear just the color.
If you clear a line and set its color together, the edit fails. With
`--unsupported warn`, the line clears and the color is skipped.

Use `border.start` and `border.end` as aliases for `border.left` and
`border.right`, including their `.style` and `.color` properties. Reads
and dumps use the left and right names. Strict workbooks store the
corresponding start and end edges.

When you switch between a pattern and a gradient, the new fill keeps
extension attributes and children on the pattern or gradient. Recoloring
a pattern or a gradient stop at the same position keeps its extensions.
When a color or stop disappears, its extensions stay with the original
fill in the style table. Other cells that use that fill keep their formatting.

## XLSX merged cells

Set `merge=true` on a range such as `/Sheet1/A1:C2` to keep the top-left
cell and clear the other values and formulas. The CLI and batch commands
name up to four cleared cells in a warning and give the total for longer
lists. When cells are cleared, the CLI saves the workbook and exits 9.
Cell formatting stays in place.
In Rust, use `File::apply` to receive the warning. Direct `File::set` and
`Edit::set` calls require the other cells to be empty.

If the top-left cell is empty and another cell holds data, the command
names the first filled cell in row order. Move that cell to the top left
in Excel first, or set a value on the top-left cell in the merge command.

Set `merge=false` on the exact range to unmerge it. A command can also
select any single cell in the merge. A partially overlapping range fails
with the address to select. Use `merge=sweep` to unmerge all ranges fully
inside a larger selection. Unmerging leaves cleared cells blank.

## XLSX column widths

Use `width=12` for a column in character units or `height=18` for a row in
points. Both also accept `cm`, `mm`, `in`, `pt` and `px`. A column width
such as `width=1in` includes padding. Litchi rounds the length to whole
pixels at 96 dpi and stores the width in character units using the
workbook’s Normal style. This works on new files and with Calibri or
Aptos Narrow at 11 or 12 points, Arial at 10 points and Verdana at 10
points. Give the width as a plain number of characters if Normal is bold,
uses another font, has incomplete font information or names a different
font from the one its theme specifies.

Set `autofit=true` on a column such as `/Sheet1/col[B]` to estimate its width
from the longest line of formatted text or cached formula results. Wide
characters count twice. The estimate includes two characters of padding
and stops at 255. Empty columns keep their width. Set `autofit=false` to
clear the best-fit marker. A fixed `width` can accompany `autofit=false`.

## Editing sheets and formulas in XLSB

To copy a worksheet within an XLSB workbook, use
`litchi add book.xlsb / --type sheet --prop duplicateFrom=2 --prop name=Budget`.
The number counts tabs from one, including chart sheets, before the new
sheet is inserted. The source must be a worksheet. The copy goes at the
end unless you give an insertion position.

The copy keeps cells, formatting, formulas, local names, merges, validation
rules, notes, drawings and charts. A workbook name that refers only to the
source sheet becomes a local name on the copy unless a local definition
already takes precedence. Tables receive new names and IDs. The copy
has its own query outputs, including those in tables, and uses the original
workbook connections and their parameters. Use Excel to copy a worksheet
with a VBA code name, XML mappings, a table linked directly to a connection,
pivot reports or embedded objects. Turn off shared-workbook revision
tracking before changing the tab order.

For an array in C4:C7, select `/Sheet1/C4:C7` or a larger range containing
all four cells. Use `clear=true` to keep cell formats or `remove` to delete
the selected cells. An ordinary `formula` or `value` replaces the group
with individual cells. The same rule applies to the output of a what-if
table. Each batch command and each import must cover the whole output.

To change a what-if table’s inputs, set `formula` on its exact output
range. For example, set `formula=TABLE(,H5)` on `/Sheet1/J4:J7` for a
column input, or `formula=TABLE(H5,H4)` on `/Sheet1/M4:P7` for a row input
and a column input. Keep the existing orientation and use cells on the same
sheet outside the table and its headings. This changes an existing table
only. Changing an input, a heading or the formula under test clears the
table’s stored results and the results of formulas that read them. Excel
recalculates them when it opens the workbook.

Moving or renaming a sheet keeps its shared and array formulas together.
When a sheet is removed, references to it in surviving groups become
`#REF!`. A shared formula can move with its inputs. When a row or
column edit splits the group or requires different references for
individual cells, each member gets its own formula. Keep an array
together and keep a what-if table with its headings. Change the
table’s inputs before deleting their cells.
When a worksheet table moves as a whole, references in calculated columns
and totals follow the moved cells.
If a row contains an unrecognized cell record, you can still replace an
existing ordinary number in the row or remove cells in other rows when
shared strings do not need to be renumbered. You can shift the row as a
whole or edit columns to the right of all its recorded column spans.

Removing a defined name or clearing a print area updates references in
calculated columns and totals. If a formula could refer to a name whose
index changes and its references cannot be read, make the edit in Excel.

Changing formulas or removing a group discards Excel’s optional calculation
chain. Excel recalculates on opening the workbook. Removing a plain value
keeps the chain. Adding, moving, swapping or removing a sheet discards it.

A dump writes the cells individually and warns about array ranges and
what-if tables that it cannot recreate.

Renaming, moving and swapping worksheets preserve their VBA code names.
You can insert a blank worksheet or remove a worksheet without a code name
while keeping the VBA project intact. To remove a worksheet with a VBA
code name, use Excel so it can update the corresponding module. A dump
warns that it leaves out the VBA project.
Connections, the data model, slicers and timelines can stay in place when
you insert or reorder sheets.

Chart sheets count in paths such as `/sheet[2]` and in positions for
inserting, moving and swapping tabs. You can move or remove a chart sheet
and rename the worksheet that supplies its data. Removing a worksheet with
XML-mapped cells removes those bindings and keeps the workbook’s XML map.

Removing a sheet also removes its own printer settings, notes, pictures
and simple charts. Pictures and printer settings used by another sheet stay
in the workbook. You can remove a sheet with an unreferenced table, including
a table backed by a query. Both standalone queries and table queries go
with their sheet. Excel import connections go with the last query that
uses them. Power Query connections and connections used by other tables
or XML maps stay in the workbook.
Direct cell parameters in connections follow sheet changes and row or
column edits. Deleting the input cell or its sheet leaves a broken
reference. A standalone query with a simple named output range follows
that range. Use Excel to remove the entire output or change a query with
its own sort or an unrecognized extension.
References to a removed table in cells, defined names and calculated
columns become `#REF!`. Excel recalculates the results on opening.
Remove cell parameters in Excel before deleting a Power Query's last output.
Use Excel for complex parameter formulas and worksheet rules that refer
to a removed table.

For a 3-D reference such as `SUM(Jan:Mar!A1)`, inserting a tab between
the endpoints includes it in the sum. Moving an interior tab outside the span excludes it. Moving an
endpoint normally moves the boundary with it. If it crosses the other
endpoint, its former neighbor becomes the new boundary. Removing an
endpoint shortens the span to the remaining tabs. Excel recalculates affected references when it opens the workbook.

Removing a sheet leaves references to its cells in formulas and workbook
names as `#REF!`, with the original addresses. Unused local names and print
areas disappear with the sheet. A local name still needed by a formula
becomes a workbook name if its spelling is available. If a workbook name
already has that spelling, the formula uses the existing workbook definition.
Internal hyperlinks keep their original destination text, so a link to a
deleted sheet stops working. Calculated columns and totals in other tables
follow the same rules as cell formulas. A chart range on the deleted sheet
becomes `#REF!` and its cached data is cleared or replaced. Redirect complex
chart formulas in Excel first.

An XLSB dump warns when a formula needs sheet links or defined names that
replay cannot create. It keeps the cached value when available.

## XLSB worksheet layout

On a worksheet, read or set `gridlines` and `headings` to control the
on-screen view. Use `paperSize` for the Excel paper code and `fitToPage`
for the printed width and height in pages. For example, `2x0` fits two
pages across with no height limit. Fitting without explicit dimensions
reads as `1x1`. Set `false`, `0` or `none` to turn fitting off.
The six `margin.*` values use the same inches and defaults as XLSX.

Read `rowBreaks` and `colBreaks` as comma-separated break positions.
Add a `pagebreak` with either `row` or `col`. A dump warns once per
worksheet when it leaves out view switches, page setup or protection.

On a sheet such as `/Sheet1`, set `printTitleRows` to `1:2` and
`printTitleCols` to `A:C` to repeat those bands on every printed page.
You can set either band independently. Both keys are write-only.

On `/Sheet1/picture[1]`, set `src` to an image file path or a base64
data URI to replace an embedded image while keeping its anchor. The edit
refuses linked images and shared raster-only image relationships.

Use `set` with a single row or column path, such as `/Sheet1/row[3]` or
`/Sheet1/col[B]`. Layout edits require an unprotected worksheet with full
cell data. They are unavailable on sheets that expose only cached values.

| Property | Value |
|---|---|
| `height` on a row | 0 to 409.6 points, rounded to the nearest twentieth of a point |
| `width` on a column | 0 to 255 characters, rounded to the nearest 1/256 character |
| `hidden`, `collapsed` | Boolean |
| `outline` | Group level from 0 through 7, read back as `outlineLevel` |
| `autofit` on a column | Set to `true` to estimate the width from the current cell text |
| `numberformat` on a column | Excel format code, up to 255 UTF-16 code units |

Autofit uses the longest line of formatted cell text plus two characters of padding, up to 255.
It counts wide characters such as Japanese kana and Chinese ideographs
as two and does not measure fonts. Choose either `width` or `autofit=true`.

The column number format belongs to the column. Existing cells keep their
formats, and cells added with Litchi do not inherit the column format.
To format a cell, set `numberformat` on the cell itself.

An XLSB dump skips row and column layout and reports one warning per
affected sheet. It restores non-default date and calculation settings
together in one workbook command when the batch has room.

An XLSB or XLS dump does not write notes, conditional formats, data
validation or page breaks, nor, in XLSB, panes and page settings. An XLSX
dump writes these except conditional formats, of which it writes data bars.
A dump names each kind it leaves out once per sheet in `Dump::warnings`.

An XLSX dump that comes near the batch limits is replayed in memory first.
If the replay fails, the dump leaves out notes, page breaks, column widths
and other optional content, the least important first. Each warning gives
the number of omitted items and the path of the first one. If the dump could
not count all of them, it says "at least" and gives the path of one.

In XLSB, set document properties such as `title` and `author` on `/` and set
worksheet `direction` to `ltr` or `rtl`. Use `add` with type `cell` under a
sheet, row or cell. Use `ref` to choose an address. In a merged range, only
the top-left cell can accept an addition.

## XLS worksheet defaults and printed text

Set `defaultRowHeight` and `defaultColWidth` on a worksheet such as
`/Sheet1`. Height is in points (0.05 to 408.95). Width uses the same
character units as `width` on a column (1/256 to 255). Excel subtracts
cell padding when it displays widths. Stored rows and columns keep their
own sizes. To restore a row's automatic height, set its `height` to
`auto` or JSON `null`.

A sheet reports its stored default height and any explicit standard column
width. For example, query
`sheet[defaultRowHeight=21pt]` to select sheets with that height.

Use `header` and `footer` for the ordinary pages. Setting `firstHeader`
or `firstFooter` enables a separate first page. Setting `evenHeader` or
`evenFooter` enables separate even pages. Each pair starts blank.
Use Excel's formatting codes in the whole string, or append `.left`,
`.center` or `.right` to edit just that section. For example, set
`footer.right` to `Page &P` or query `sheet[evenHeader.left=Sales]`.
Use `&&` for a literal ampersand. Write either the whole string or its
sections in one command.

## XLS outlines and column widths

Set `outline` on a row such as `/Sheet1/row[3]` or a column such as
`/Sheet1/col[B]`. Levels run from 0 (ungrouped) through 7. Read the level
as `outlineLevel`. Set `collapsed` on the summary row or column and
`hidden` on the detail rows or columns separately. Use `null` to clear
either the level or the collapsed marker.

An XLS dump keeps row and column outline markers ahead of cell values.
It restores column widths and hidden columns so Excel can fit row heights
to wrapped text. If a width cannot be restored, the dump warns and uses
the saved row heights in points on that sheet. It also warns if the batch
item limit leaves no room for heights on empty rows.

Set `autofit` to `true` on a column to estimate its width from the longest
line of a formatted value or cached formula result. The estimate counts wide
characters twice and adds two characters of padding, up to 255. Set
`autofit` to `false` to keep the width and clear the best-fit marker.
Choose either a fixed `width` or `autofit=true` in one edit.

Set `numberformat` on a column to change its default Excel format code.
Existing cells keep their individual formats.

## XLS worksheet filters

Set `autoFilter` on a worksheet to an A1 range such as `B2:D50`. Use
`true` for the used range and `false` or `none` to remove the filter.
The first row contains the headings. Resize a range with active criteria
on its `autofilter` node to keep the conditions on their column offsets.

To filter the data, add an `autofilter` with `range=B2:D50`, or set
criteria on `/Sheet1/autofilter`. Column offsets start at zero, so
`criteria0.contains=West` and `criteria2.gte=50` keep rows where column
B contains West and column D is at least 50. A filter uses stored cell
values, including the stored results of formulas. A row that depends on a
formula without a stored result stays as it is, and the command warns with
the number of such rows.

- Compare with `equals`, `notEquals`, `gt`, `gte`, `lt` or `lte`.
- Match text with `contains`, `doesNotContain`, `beginsWith` or `endsWith`.
- Use `between=10,20` for an inclusive interval or `notBetween=10,20`
  for values outside it. Two separate comparisons on one column match
  if either holds.
- Use `top`, `bottom`, `topPercent` or `bottomPercent` for numeric rankings.
  Use `blanks=true` or `nonBlanks=true` to test for empty cells.
- `notEquals` and `doesNotContain` also show empty cells. Add a second
  condition to hide them: `["and","notEquals=Red","nonBlanks=true"]`.
- Text matches such as `contains` do not find numbers. A formula with an
  empty text as its result, such as `=""`, counts as blank.
- Give dates as serial numbers: `criteria0.gte=45296` for 2024-01-05.

Read back `criteria0`, `criteria1` and so on. A single condition uses
`operator=value`, with Excel wildcards for text matches. Two conditions
use a JSON string such as `["and","gte=10","lte=20"]`. You can pass
either form back to the same key. An empty value such as `criteria0=`
clears the condition of one column. Extended filters such as color and
icon filters are read-only.

Changing a condition or the range applies the filter to every row of the
range. Setting what the filter already holds changes nothing. Use
`reapply=true` to apply the filter again after cell edits, and
`reapply=false` to change a condition without showing or hiding rows.

## XLS merged cells

Set `merge` to `true` on a range such as `/Sheet1/A1:C2`. The top-left
cell holds the value. Other cells may keep their formatting, but a value
or formula there prevents the merge. You can also supply a comma-separated
list such as `A1:C2,E1:F1` on a cell or sheet. Merges cannot overlap
each other, a table, or the range of an array formula, shared formula or
data table.

Read `merge` on a cell for its merged address, or on a range to check
for an exact match. The top-left cell reports `mergeAnchor=true`.
Set `merge` to `false` on that cell or the exact range to unmerge it.
Use `sweep` on a larger range to remove every merge wholly inside it.

## Dates and times

Use `type=date` with `set` or `add` in XLSX, XLSB, XLS and ODS. Giving
only the type converts the stored values in a cell or range.

| Value | Default number format |
|---|---|
| `2024-03-05` | `yyyy-mm-dd` |
| `14:30:15` | `hh:mm:ss` |
| `2024-03-05T14:30:15.125` | `yyyy-mm-dd hh:mm:ss` |

Each cell keeps its existing number format unless it is General. This
includes a default applied by an earlier edit. When you replace a date
with a time, set `numberformat=hh:mm:ss` in the same command to show the
clock. Use `numberformat=hh:mm:ss.000` in Excel workbooks to show
milliseconds. XLSX, XLSB and ODS keep existing number formats when
importing dates from CSV or TSV.

Single-digit months, days and hours are padded with zeros. Use local
times or a UTC timestamp ending in `Z`. Numeric time zone offsets cannot
be written as cell dates. Give the local time without the offset, or use
`type=string` to preserve it. CSV import keeps timestamps with numeric
offsets or invalid seconds as text.

XLSX retains the ISO date in the cell, so `get` returns the original
date text. Dates before the first day of the workbook's 1900 or 1904
calendar are kept as text in XLSX. XLS and XLSB store serial numbers
and require `type=string` for earlier dates. ODS stores native date
and time values. For dates before 1900 in an ODS file intended for
Excel, use `type=string` to avoid an Excel error.

## XLS cell formats and dates

Write the cell value or formula first. A separate `set` on a stored BIFF8
cell or a range of stored cells can combine `font.name`, `font.size`,
`font.color`, `font.bold`, `font.italic`, `strike`, `underline` and
`numberformat` with alignment, fill, border and protection settings.
Set `quotePrefix` to `true` to mark prefixed text without changing the stored value.
A range with cells that are not stored accepts `fill` and
`alignment.horizontal`, which create blank cells, but no font or number format.
Include the top-left cell when formatting a merged region.
Use `null` to clear an underline or restore the General number format.

Font sizes use points in increments of 0.05, from 1 through 409.55.
Colors must match the workbook palette. Font names and number format codes
can contain up to 31 and 255 UTF-16 code units respectively. Font changes
require plain text for string cells. Edits refuse ambiguous records and
extended styles. Number formats accept up to four sections. Close quoted
literals and use recognized bracket directives such as `[Red]` or `[h]`.

You can format worksheet cells in a workbook that also contains chart
sheets. A chart sheet has no editable cells. Adding a workbook font is
refused if it could change text in a chart sheet or embedded chart, or if
the chart’s font references cannot be read reliably.

An XLS dump preserves the typeface and size of stored cells, including
those that use the source workbook’s default font. It includes built-in
number formats unless the workbook supplies its own code for that ID.
When a font name or format code cannot be written, or a color is outside
the standard palette, the dump omits that property and records a warning
in `Dump::warnings`.

A dump groups standalone quote prefixes into one range per column. If
those cells form separate runs within a column, the dump keeps the cell
values, skips those prefixes and reports a warning. Column formats, quote
prefixes and merges are also left out, with a warning per sheet, when they
would take the replay beyond the batch item limit or, in a workbook with
much text, the default history limit.

Set `workbook.date1904` on `/` to switch the date system in a workbook
with a stored date setting. Serial numbers stay the same, so displayed
dates can change.

On an existing worksheet, set `freeze` to the first scrollable cell. For
example, `B2` freezes the first row and column. Set `freeze` to `none` to
unfreeze the panes.

## XLS, XLSX and XLSB workbook settings

Use `set` on `/` to change these settings together. Submit other document
properties such as `title` in a separate set in the same transaction.

| Property | Value |
|---|---|
| `workbook.date1904` | Boolean. Changes the date system while keeping stored cell numbers, so displayed dates can change. |
| `calc.mode` | `auto`, `manual` or `autoExceptTables` |
| `calc.iterate` | Boolean. Enables iterative calculation. |
| `calc.iterateCount` | Maximum iterations from 1 through 32767 |
| `calc.iterateDelta` | Finite, non-negative convergence threshold |
| `calc.fullPrecision` | Boolean. Set to false to calculate with displayed precision. |

In XLSB, `firstSheet` is read-only. It gives the zero-based position of
the leftmost tab in the primary window, including chart tabs. It can differ
from `activeTab` and is absent if there is no workbook view.

### Additional XLSB settings

| Property | Value |
|---|---|
| `workbook.filterPrivacy` | Boolean. Remove personal information when Excel saves the workbook. |
| `workbook.showObjects` | `all`, `placeholders` or `none` |
| `workbook.lockStructure` | Boolean. Lock or unlock the workbook structure without a password. |
| `workbook.lockWindows` | Boolean. Lock or unlock the workbook windows without a password. |
| `theme.color.` with `dk1`, `lt1`, `dk2`, `lt2`, `accent1` to `accent6`, `hlink` or `folHlink` | Opaque RGB colour such as `#1177AA` |
| `theme.font.` with `major.latin`, `major.eastAsia`, `minor.latin` or `minor.eastAsia` | Heading and body typefaces |

A theme colour can only be set where the theme states a direct RGB colour,
and only in a workbook that has a theme. Cells and drawings that refer to
the slot show the new colour, and fonts that follow a changed typeface get
its name. A new XLSB workbook has a theme; a dump repeats only the values
that differ from it.

A worksheet accepts `password`, which stores the short verifier of Excel's
legacy sheet protection for up to 15 ASCII characters. It does not encrypt
anything, and reads do not return it. A defined name accepts `comment` and
reports `volatile`, and a list validation accepts `showDropDown`.

### Cell types, rich text and merges in XLSB

XLSB cells and ranges accept these properties with the same values as in XLSX:

- `type` converts the supplied or stored value to `string`, `number`,
  `boolean`, `date`, `error` or `richtext`. For `date`, supply an ISO date,
  a time or a serial number. See [dates and times](#dates-and-times).
- `runs` replaces the value by formatted text. It takes a JSON array such as
  `[{"text":"Total "},{"text":"due","bold":true}]`. Runs that replace earlier
  ones keep a theme colour, a double underline and phonetic text, which
  `runs` cannot state. If a cell has phonetic text, `runs` cannot change its
  text.
- `merge` is `true`, `false` or `sweep` on a range. A cell or worksheet takes
  a list such as `A1:B1,D4:E5`, and `false` on the first cell of a merge
  removes it. You can set other properties in the same command, but not
  content for a cell that the merge covers. A merge cannot touch a table.

Dumps replay rich text, error values and merged ranges.

### Additional XLS settings

| Property | Value |
|---|---|
| `activeTab` | Zero-based position of a visible tab, including chart sheets. Changing it selects that tab alone. |
| `workbook.showObjects` | `all`, `placeholders` or `none` |
| `workbook.lockStructure` | Boolean. Lock or unlock the workbook structure without a password. |
| `workbook.lockWindows` | Boolean. Lock or unlock the workbook windows without a password. |

In BIFF8 XLS, `get /` reports calculation values from the first worksheet.
Setting a reported value updates any worksheets that disagree with it.
Once they all agree, repeating that set leaves the file unchanged. A locked
workbook or a protected sheet prevents changes to calculation and view
settings. Clear passwordless workbook locks in a separate command before
changing these settings. The editor cannot clear a workbook password.

Use a separate `set` on `/` for metadata. Writable fields include `title`,
`author`, `keywords`, `revisionNumber`, `extended.company` and `extended.manager`.
An XLS dump warns when it omits a workbook password, calculation values
that differ between sheets or workbook settings that would risk exceeding
the replay limits.

### Additional XLSX settings

Read or set `numberformat` (also `numfmt` or `format`) on a column such
as `/Sheet1/col[B]` or set it across `/Sheet1/B:D`. Use an Excel format
code such as `0.00%`, or a cell format keyword such as `date`. Supply a
`width` in the same edit if the column has no stored width.

Cells using General or the previous column number format follow the
change. Cells with a different number format keep it. Fonts, fills and
other formatting stay in place. Use `General` or `null` to reset the
column and the cells that follow it. When `set` or `add` creates a
value in the column, an explicit cell format takes precedence, followed
by a custom row style and then the column number format. A blank cell
with its own style keeps its number format, including General.

When a dump restores a column number format, it writes General explicitly
on cells that need it. Near replay limits, the dump gives widths, heights
and cell formatting priority and warns about omitted column formats.
When the dump restores array formulas, it also omits column number formats
to preserve the verified array results.

On a worksheet picture, `anchoredTo` gives the cell or range path
from the drawing markers. Absolute positions have no cell address. Set `src` to replace the image file.

| Property | Value |
|---|---|
| `firstSheet` | Zero-based position of the leftmost tab. The active tab stays unchanged. |
| `theme.color.dk1`, `lt1`, `dk2`, `lt2`, `accent1` through `accent6` | Opaque RGB colour such as `#1177AA` |
| `theme.font.major.latin`, `theme.font.minor.latin` | Heading and body typefaces. Use `eastAsia` in place of `latin` for East Asian text. |
| `theme.color.hlink`, `theme.color.folHlink` | Opaque RGB colours for unvisited and visited links |
| `extended.application` | Producing application name |
| `extended.applicationVersion`, `extended.lines`, `extended.paragraphs` | Version and counts saved by the producer, read-only |
| `extended.pages`, `extended.words`, `extended.characters` | Producer-reported counts from 0 through 2147483647 |
| `extended.totalTime` | Editing time in minutes from 0 through 2147483647 |

Workbook settings require a single direct view when views are present.
Edits refuse ambiguous markup and shared property parts. For Strict
workbooks, the application-properties part must already exist to set
`extended.*` statistics. Setting the iteration count or threshold leaves
`calc.iterate` unchanged.

The first theme edit on a workbook without a theme starts from Excel 2024's
default colours and its Aptos Display and Aptos Narrow fonts. Earlier Excel
versions can display different defaults for a workbook without a theme.
For example, `litchi set book.xlsx / --prop
theme.color.accent1=1177AA --prop theme.font.major.latin=Georgia` changes
the first accent and the heading font. Existing themes must have a single
owner. Colours must be direct RGB values or system colours with a stored RGB
value. Changing a slot affects every reference to it, including cell styles,
charts, drawings and `&K` header and footer codes. The references stay intact.
A dump includes readable theme colours and typefaces.

The dump omits default iteration and precision values. When these are the
only workbook settings to restore, their command goes immediately after
the dump header, while the workbook is still empty. Otherwise they share
the final workbook command with settings such as `calc.mode` or `firstSheet`
after all tabs exist. The dump can also combine repeated font assignments
into one range command to reduce snapshot size.

Large XLSX dumps can use batch `import` items with `type` set to `cells`
and a sheet path. Each property starts with a cell address, such as
`A1.value`, `A1.font.bold` or `B1.formula`. Keep the assignments for each
cell together. A block replays as one edit. A dump warns when it omits
cell formatting to fit the worksheet XML attribute limit. Array formulas,
what-if tables and formulas that need an external workbook replay as
their cached values when available, with a warning. A cell without a
cached result loses that formula.

Check `dump.warnings()` before replay. If adding settings would exceed
the default 10,000-item limit or the estimated snapshot budget, the dump
can omit some or all iteration and precision settings with a warning.
It keeps `calc.mode`. The snapshot estimate covers some formatted text
edits. For other edits, including formulas and fills, replay can reach
the actual snapshot limit without an advance warning.

When adding an XLSX `namedrange` under `/`, use `scope` for the sheet name
or omit it for a workbook name. The optional `comment` is text. Set
`hidden` to true on creation to hide the name. Dumps restore supported
names before formulas and validations that use them.

## XLSX worksheet layout

To add a worksheet, run `litchi add book.xlsx / --type sheet --prop
name=Sales --prop position=0 --prop tabColor=#357DBB --prop freeze=A2`.
The zero-based `position` works like `--index`. Use one placement option
per command or omit it to append. You can include the view, filter,
protection and print settings below in the same command. Use
`hidden=true` to hide the tab or `visibility=veryHidden` to keep it
out of Excel’s Unhide dialog.

By default, a duplicate name fails (`ifExists=error`). With
`ifExists=skip`, a matching name returns the existing tab’s path and
leaves the entire workbook unchanged. Use `set` to change that tab.

Removing an XLSX worksheet also removes the parts only that sheet used,
including its drawings, charts and their cached values. Shared parts and
parts that were already unlinked stay in the file. The shared string
table can retain cell text, and `docProps/app.xml` can retain the sheet
name. Before sharing the file, also check for pictures from cells in
`xl/richData`, connection details in `xl/connections.xml` and Power Query
data in `customXml`. These can outlive the sheet.

Set these properties together on a worksheet such as `/sheet[1]`.
For example, `litchi set book.xlsx /Sheet1 --prop orientation=landscape
--prop paperSize=9 --prop fitToPage=1x0 --prop margin.left=0.5in` prints
on landscape A4 paper, one page wide and as many pages tall as needed.
Sheet protection restricts editing. It does not encrypt the file.

| Property | Value |
|---|---|
| `paperSize` | Excel paper code such as 1 for Letter or 9 for A4 |
| `fitToPage` | Width and height in pages, each from 0 to 32767. Zero leaves an axis unconstrained. Use `0x1` to fit one page tall, `true` for `1x1`, or `false` or `none` to disable fitting. Both `x` and `X` separate the counts. |
| `direction` | `ltr` or `rtl` for the direction of the sheet view |
| `gridlines`, `headings` | Booleans controlling on-screen gridlines and row and column labels |
| `margin.left`, `margin.right`, `margin.top`, `margin.bottom`, `margin.header`, `margin.footer` | Inches, from zero up to but excluding 49 |
| `printTitleRows`, `printTitleCols` | Inclusive bands such as `1:2` and `A:C` to repeat on each printed page |
| `protection.formatCells`, `protection.insertRows`, `protection.sort`, `protection.autoFilter` | Set to true to restrict the operation or false to allow it |

Each restriction changes only its own flag. It leaves protection off on a
new sheet and preserves any existing protection switch and credentials.
To activate the restrictions, set `protect` to true in a separate command
after editing cells. If the sheet has no page margins, setting one
creates the complete set with defaults of 0.7 inches left and right,
0.75 top and bottom and 0.3 for the header and footer.

A print-title edit preserves the other band. It requires a simple
sheet-local reference when titles already exist. Quote sheet names that
contain spaces, commas or operators. A carriage return or a SpreadsheetML
escape in a sheet name prevents a safe title assignment. An existing title
reference can vary in letter case when the change works in both directions
one character at a time. A sheet rename rewrites print titles like any
other defined name. Layout edits refuse shared parts and conditional or
duplicate targets.

## XLSX and XLSB shape and picture effects

Use these properties when adding or editing a shape or picture, for example
at `/Sheet1/shape[1]` or `/Sheet1/picture[1]`. Reads report direct effects.
Set an effect to `none`, `false` or null to clear it.

| Property | Example | Meaning |
| --- | --- | --- |
| `glow` | `accent1-8-75` | Theme or RGB color, radius in points and opacity in percent |
| `shadow` | `000000-4-45-3-40` | Outer shadow color, blur in points, angle in degrees, distance in points and opacity in percent |
| `reflection` | `half` | `tight`, `half` or `full` |
| `softEdge` | `2pt` | Radius in points |

For `glow` and `shadow`, a color alone uses the default dimensions. Use
`true` for the default color as well. Shapes also accept a linear
`gradientFill` such as `FF0000-0000FF:45` or
`FF0000@0,accent1@30,0000FF@100,angle=90deg`. Use either `fill` or
`gradientFill` in a command. Each replaces the other. Set `hyperlink` on
a shape to an external target. Use `none` or null to clear the link or
gradient.

An XLSX dump can replay preset shapes and embedded pictures with their
position and size. It includes a shared image part only once. Check the
warnings for omitted objects, extra uses of an image, drawing effects and
links. Anchors with offsets inside a cell cannot be recreated exactly.
An XLSB dump omits shapes and pictures.

## XLSX and XLSB charts

Add a `chart` to a worksheet, change it at a path such as `/Sheet1/chart[1]`,
and remove it with its data. Both formats take the same properties.

- `dataRange=Sheet1!A1:C5` reads the names from the first row, the
  categories from the first column and one series from each other column.
- `data=North:1,2,3;South:4,5,6` stores the values in the chart, with
  `categories=Q1,Q2,Q3`.
- `series1.values=Sheet1!B2:B5`, `series1.name` and `series1.color` describe
  one series.
- `chartType` selects the type, for example `column`, `line`, `pie`,
  `scatter` or `waterfall`.
- `anchor=D2:K16`, or `x`, `y`, `width` and `height` in cells, place the chart.

The chart keeps a copy of the cell values that it read. Changing the cells
later does not change that copy; a spreadsheet program refreshes it. Add a
`series` below a chart to append data. Set names, values and colours at
`/Sheet1/chart[1]/series[1]`, and scales and gridlines at
`/Sheet1/chart[1]/axis[1]`. Renaming a worksheet updates the ranges.

For `waterfall`, `funnel`, `boxWhisker`, `histogram`, `pareto`, `treemap`
and `sunburst`, use `chartFill` or `chartareafill` for the whole chart and
`plotFill` or `plotareafill` for its plot. Both accept an opaque colour such as
`FAFAFA`, a gradient such as `FFFFFF-CCDDFF:45`, or `none`. Use
`chartArea.border=4472C4:2` and `plotArea.border=A5A5A5:1:dash` for borders.
The width is in points. Read them as `chartborder` and `plotborder` and
set either to `none` to remove it. On a chart with a title, use
`title.font=Georgia`, `title.size=16pt`, `title.color=114477` and
`title.bold=true`.

An XLSB dump replays the charts that `add` can build with exactly the same
content. It warns once per sheet about others, such as charts from another
program or with values from formulas. An XLSX dump also replays extended
charts and ordinary charts with a [manual layout](editing.md#chart-layout)
when they use inline data and it can reproduce their markup and placement.
It warns about other charts.

## Excel rule formulas

Conditional formats accept an optional leading `=` in the formula, comparison
values and formula thresholds. For data bars, `min=10` sets a number,
`min=10%` a percentage, `min=percentile:10` a percentile and
`min=formula:=$A$1` a formula. The same applies to `max`.
Repeating the text of a stored formula threshold keeps its formula kind,
so use `num:10`, `percentile:10` or `percent:50` to change the kind.

For a list validation, use `formula1=Red,Green` for literal choices or
`formula1==$A$1:$A$5` for a reference. A bare area such as `A1:B2` can
also be a condition. In XLSX, a `time` validation accepts clock bounds such
as `09:00:00` and returns the fraction of a day Excel stores, here `0.375`.

Excel cannot open some formulas in conditional formats, their thresholds
and data validations. Litchi checks both operands of a comparison.

- Use `SUM(A1,B1)` to add two cells. XLS and XLSX reject the union
  `(A1,B1)` and the intersection `A1:B2 B1:B3`, even inside a function.
  XLSB can pass these references to `SUM` but rejects either as the
  entire formula.
- Avoid array constants and macro functions in all three formats.
  In XLSX, put a structured reference such as `Sales[Total]` or a range
  expression such as `A1:INDEX(A1:A5,3)` in a defined name and use the
  name in the rule.
- In XLSX, use A1 notation and put the sheet name on the first endpoint
  only, as in `Sheet2!A1:A5`. A workbook reference such as
  `[1]Sheet1!A1` needs an existing external link at that index.
  Write a function name immediately before its opening parenthesis,
  as in `AND(A1>1)`.

Conversion omits a rule the destination cannot store and reports a
conditional formatting or data validation loss. You can still read existing
rules, edit another operand or move the cells they refer to. Litchi checks
new and changed rule operands. Cell formulas have separate rules.

## XLSX and XLSB data bars

Add a `databar` under a worksheet or range, or add `conditionalFormatting`
with `type=dataBar`. For example, set `ref=B2:B20`, `color=#4472C4` and
`negativeColor=#C0504D` to distinguish positive and negative values.

On an existing rule such as `/Sheet1/cf[1]`, set the following properties
together or individually, separately from classic rule properties.

- `negativeColor` and `axisColor` accept opaque RGB colours.
- `axisPosition` accepts `automatic`, `middle` or `none`. Hiding the axis
  removes its colour. To colour a hidden axis, also set a visible position.
- `direction` accepts `context`, `leftToRight` or `rightToLeft`.

When adding these settings to a classic bar, the defaults are red for
negative values, a black automatic axis and contextual direction. In XLSX, add
other conditional formats to a worksheet before its first bar with these
settings; later classic additions and removals on that sheet are refused. An
XLSX dump replays classic conditional formats and supported linked bars in
priority order, including multiple rules on the same range. Warnings identify
sheets with skipped rule settings or data bars. An XLSB dump warns that it leaves conditional
formatting out.

## XLSX embedded objects

Use `query ole` to list worksheet attachments. Each `/Sheet1/ole[N]` has a
`shapeId` and a relationship ID (`relId`). For a resolved attachment, `get`
reports the stored `partName`, `contentType`, `fileSize` in bytes,
`oleKind` and `embedExt`. The preview image has its own `previewPart`.
Pass either part name to `raw` with `--out` to extract that part.

```sh
litchi add book.xlsx /Sheet1 --type ole --prop src=memo.docx --prop anchor=B2:F7
litchi get book.xlsx '/Sheet1/ole[1]'
litchi set book.xlsx '/Sheet1/ole[1]' --prop src=totals.xlsx --prop ref=C4:G9
litchi remove book.xlsx '/Sheet1/ole[1]'
```

The element aliases are `object`, `oleobject` and `embed`. Supply a local
file or base64 data URI as `src` (alias `path`). Litchi stores unprotected
Office files directly. Older formats such as `.xls` and `.doc` also keep
their original bytes when password-protected.
Password-protected Office Open XML files, ZIP archives and OpenDocument
files go inside a named OLE Package. Set `progId` to override the program
recorded in the worksheet. Excel still identifies a packaged workbook
as `Package`. Use `preview` on add to supply an image. Replacing the file
keeps the existing image.

Use an inclusive cell range for `anchor` (alias `ref`), or give zero-based
`x` and `y` and positive `width` and `height` in cells. The default is four
columns and two rows at A1. A range reports all covered cells, including
partial cells. A dump carries the file and preview as data URIs with
`oleKind` and `embedExt`. When several objects share an image, replay uses
that preview once and the default icon for the other files. The dump warns
about omitted previews, settings such as icon display or alternative text,
and parts beyond the replay budget. Dumps omit native macro-enabled
attachments, including `.xlsb` files. Extract them with `raw` before replay.

When you insert or delete rows or columns, or shift cells up or left,
new attachments follow their top-left cell and keep their physical size.
An existing object set to move and size with cells grows or shrinks with
its range. To shift a resizable object up, select its full width. To
shift it left, select its full height. If the edit would erase the object,
move or remove it first. Objects set to a fixed position stay in place.

Remove each `ole` node before deleting its worksheet to remove the stored
files as well.

## XLS, XLSX and XLSB pictures

In XLSX and XLSB, `src` accepts SVG files and base64 SVG data URIs.
Setting `src` replaces the image Excel displays and keeps the anchor, crop,
alt text and link. A raster source removes the old SVG from the picture.
A new SVG includes a transparent PNG for readers without SVG support.
Setting the same SVG again keeps its existing preview. Other pictures that
use the old image keep it. When the images would exceed the replay limit,
an XLSX dump keeps the PNG preview and warns that it omitted the SVG.

When adding a worksheet picture or editing a path such as `/Sheet1/picture[1]`,
use `crop` (alias `srcRect`) with one percentage for all edges, two for vertical
and horizontal edges, or four in left, top, right, bottom order. For example,
`10,0,5,0` crops 10% from the left and 5% from the right. To keep the other
edges, use a named list such as `srcRect=l=10,r=5` or set `crop.l`, `crop.t`,
`crop.r` or `crop.b` individually. These are
aliases for `cropLeft`, `cropTop`, `cropRight` and `cropBottom`. Opposite edges
must leave some of the picture visible.

Set `hyperlink` to an external target or clear it with `none` or null.
Litchi stores the target without opening it. An existing workbook jump can be
left in place, replaced with an external link, or cleared. XLS picture links
accept up to 2,048 UTF-16 units. Clearing a link also removes its tooltip.

Reads return numeric crop percentages. Setting `crop=0` removes the crop
in XLS unless the picture needs to override a workbook default. A picture
without a crop returns no crop properties in XLS. XLSX and XLSB report `0,0,0,0`
after clearing. Both support `opacity` (a fraction from 0 to 1 or a
percentage such as `75%`) and `decorative` (whether assistive technology
should skip the image). Both report opacity as a fraction.

An XLS dump replays embedded PNG and JPEG pictures within the replay limits.
If several pictures share an image, the first add embeds it. Later adds use a
`cid:` reference to that image in the workbook. Keep those adds in order.
The add command uses whole cells for position and size. The dump warns once
per sheet when it omits pictures, offsets within cells, unsupported links or
other formatting. XLSX and XLSB dumps skip pictures and warn once per sheet
whose drawing references images, including fills and fallbacks.

## XLSX and XLSB sparklines

Add a `sparkline` under a worksheet with a destination `location` such as
`F2` and a `dataRange` such as `B2:E2` or `'Sales Data'!B2:E2`. The source
must be one row or one column on an existing worksheet. Each destination
holds one sparkline. Each addition creates a separate group.

`/Sheet1/sparkline[2]` selects the second sparkline across all groups in
worksheet order. Setting `location` or `dataRange` changes only that member.
All other settings, including `type` (`line`, `column` or `winloss`), markers,
axis options and colours, apply to its whole group. Colours accept RGB or
a theme with an optional tint, for example `#4472C4` or `accent2+tint-25`.
Use null to reset an individual group setting. XLSB stores a colour for
every marker, so resetting a colour restores its default. Removing a
member leaves the rest of its group in place.

`dateAxis` toggles use of an existing date range. Litchi preserves the
range but cannot create or change it. Without a range, XLSB refuses to
enable the date axis and XLSX stores the flag without a visible effect.
A batch dump omits sparklines and warns once for each affected worksheet.

## XLSX cell selection

The XLSX handle has a selector API that reads one sheet, cell or range
without loading the rest of the workbook. Sheet names match
case-insensitively, as in Excel; positions are zero-based. A1 references are
one-based; raw `(row, column)` tuples are zero-based, and raw range bounds
are half-open.

```rust
use litchi::File;
use litchi::format::xlsx::SelectedCellView;

fn main() -> litchi::Result<()> {
    let File::Xlsx(workbook) = litchi::open("../../test-data/ooxml/xlsx/ExcelTables.xlsx")? else {
        return Ok(());
    };
    let Some(sheet) = workbook.sheet("data")? else {
        return Ok(());
    };
    assert_eq!(sheet.cell("A1")?, sheet.cell((0_u32, 0_u32))?);

    match sheet.cell("B2")? {
        SelectedCellView::Missing => println!("no stored cell"),
        SelectedCellView::Covered(range) => println!("inside merged range {range}"),
        SelectedCellView::Stored(cell) => println!("{cell:?}"),
        _ => println!("another cell state"),
    }

    // Only stored cells are returned; empty cells are not synthesized.
    println!("{} stored cells", sheet.cells("A1:F3")?.len());
    Ok(())
}
```

## Importing CSV and TSV

`File::import` writes delimited text into a worksheet, starting at a sheet
(`/Sheet1`) or at an origin cell (`/Sheet1/B2`). Numbers, booleans and dates
are inferred unless the options turn inference off; fields starting with `=`
become formulas only when `formulas(true)` is set. Import is supported for
XLSX, XLSB, XLS, ODS and Numbers.

For Numbers, choose an existing table such as `/sheet[1]/table[1]` or an
origin cell inside it. The imported fields must fit in that table. An
inferred number or a formula literal must retain its decimal value in the
shortest decimal representation of the stored number. Otherwise the whole
import fails with `InvalidValue`. Use `infer_numbers(false)` to keep
numeric fields as text.

```rust
use litchi::FileFormat;
use litchi::import::Options;

fn main() -> litchi::Result<()> {
    let book = litchi::create(FileFormat::Xlsx)?;
    let commit = book.import("/Sheet1/B2", b"1,2\n3,4\n", &Options::csv())?;
    assert_eq!((commit.value().rows(), commit.value().columns()), (2, 2));
    assert_eq!(commit.file().get("/Sheet1/C3")?.view().text()?.as_deref(), Some("4"));
    Ok(())
}
```

## Formulas

When a cell value changes in XLSX or XLSB, Litchi clears saved results
that may depend on it and asks Excel to recalculate on open. This includes
formulas on other worksheets and formulas whose inputs cannot be determined,
such as an unresolved name. In XLSX, inserting or deleting rows and columns
also clears results that depend on a changed position or range. For example,
a moved `ROW()` needs a new result, while `=A1*2` can keep its result when the
reference follows the same input.

With the `eval` feature, `File::evaluate` returns one cell's value: its
cached formula result, or a computed result when there is no cache or
`recalculate(true)` is set. `File::recalculate` evaluates every formula and
compares it with its cached value. Both work on XLSX, XLSB and XLS.
`Formula::sheet` indexes the full list returned by `Report::sheet_names`,
including chart sheets and other tabs with no cells.

```rust
use litchi::calc::Options;
use litchi::{FileFormat, props};

fn main() -> litchi::Result<()> {
    let book = litchi::create(FileFormat::Xlsx)?
        .set("/Sheet1/A1", props! { litchi::keys::cell::VALUE => 20 })?
        .set("/Sheet1/A2", props! { litchi::keys::FORMULA => "A1*2" })?;
    let result = book.evaluate("/Sheet1/A2", &Options::new())?;
    println!("{:?}", result.value());

    let report = book.recalculate(&Options::new())?;
    for formula in report.formulas() {
        let tab = &report.sheet_names()[formula.sheet()];
        println!("{tab} row {} contains {}", formula.row() + 1, formula.text());
    }
    println!("{} formulas, {} unsupported", report.formulas().len(), report.unsupported());
    Ok(())
}
```

A formula the engine cannot evaluate, or a volatile formula (`NOW`, `RAND`,
...) without a cached value, fails with `unsupported_capability`.

`File::refresh` with `write_cache(true)` writes recalculated results back as
cached values (see [Editing](editing.md#refreshing-derived-content)).
Spreadsheet errors such as `#DIV/0!` are valid results. If a calculation
needs an unresolved name, an unavailable function or an unsupported array
operation, refresh skips that calculation. In XLSX a changed input can
clear a dependent result even when refresh cannot calculate it. To include a newly calculated value in Markdown, export the
file returned by the refresh.

Numbers can export simple arithmetic such as `B2*C2` as an XLSX array
formula. Refresh can update an array formula when its output range is
exactly its own cell and the inputs can be evaluated as follows.

- Literals and single cells support arithmetic, comparisons, `IF`, `ATAN2`,
  `IFERROR`, `DATE`, `PMT`, `IPMT`, `PPMT`, `NPER`, `SQRT`, `ACOS`,
  `LN`, `ROUND`, `ROUNDUP`, `ROUNDDOWN` and `TRUNC`.
- Text functions with scalar inputs include `LEN`, `LEFT`, `RIGHT`,
  `MID`, `REPLACE`, `SUBSTITUTE`, `EXACT`, `REPT`, `FIND`, `SEARCH`
  and `TEXTJOIN`. `COUNTIF` takes a range and a literal criterion.
- `SUM`, `PRODUCT`, `AVERAGE`, `AVERAGEA`, `MIN`, `MINA`, `MAX`, `MAXA`,
  `STDEV` and `STDEV.S` also accept whole ranges.
- `COUNT` and `SUMPRODUCT` take cell or range references. `MODE` and
  `MODE.SNGL` take literals or ranges. `MIRR` takes a cash-flow range
  followed by two rates.

Arrays covering multiple output cells and expressions that combine two
ranges element by element need Excel to calculate new results. In XLSX, recalculation
also skips formulas that read a secondary result of an array or what-if
table. For example, if an array in `A4` fills `A4:B6`, refresh preserves the
cached result of `SUM(B4:B6)`. Refresh also preserves the date attached to
a `TIME` result exported as a single-cell array by Numbers.

In XLS files, `refresh` cannot calculate what-if tables or formulas that
depend on their results. If an edit cleared those cached values, they stay
empty until Excel recalculates the workbook.

For XLS workbooks, `WorkbookTrait::current_country_code` reports the
regional setting. `DOLLAR` uses the pound sign for UK workbooks and the
dollar sign by default.

The `litchi::sheet::FormulaEvaluator` evaluates over any `WorkbookTrait`
implementation:

```rust no_run
use litchi::sheet::FormulaEvaluator;

async fn total(path: &str) -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let file = litchi::open(path)?;
    let workbook = file.workbook()?;
    let evaluator = FormulaEvaluator::new(&workbook);
    println!("{:?}", evaluator.evaluate_cell("Sheet1", 1, 3).await?);
    Ok(())
}

fn main() {
    let _ = total;
}
```

## Text workbooks

With the `sheet-text` feature, `litchi::sheet::text` reads CSV, TSV, PRN,
SYLK, DIF and fixed-width text as workbooks that implement the same sheet
traits.
