# Editing and transactions

## Snapshots

A `File` is an immutable snapshot. The write verbs take `&self` and return a
new `File`; the input stays readable and unchanged, including when a write
fails. Untouched content is preserved as it was read: parts, records and
markup that an edit does not reach are carried over, not regenerated.

## Confidential content in DOC, PPT and XLS files

**Do not use DOC edits to redact confidential content.** Editing or
clearing `title`, `subject`, `keywords`, `author` or `lastModifiedBy`
updates the OLE property sets. Word's separate association table
(`SttbfAssoc`) can still contain the previous values. A reader can use
those values when a summary property is missing, even if `get /` no
longer lists it. Old section, document property and string records
can also remain recoverable in the file.

Replacing a picture or editing text in a PPT or XLS file can leave the old
content recoverable, even after you remove the slide or delete the replacement
picture from the workbook. This also applies to images used as PPT shape fills.
**Do not use these edits to redact confidential
content.** Converting to PPTX or XLSX with `litchi convert` writes the current
slides or sheets to a new file, but it is not a redaction either. It carries
over other data that can still show the old content, for example the preview image of the
first slide (`docProps/thumbnail.*`), the document properties such as the title
(`docProps/core.xml` and `docProps/app.xml`), and the cached source data of
pivot tables (`xl/pivotCache/`). These do not appear on the slides or in the
cells, so inspect the files inside the converted package before sharing it.

## Office templates

Use `Flavor::Template` for DOT, XLT, POT, DOTX, XLTX or POTX. Use
`Flavor::MacroTemplate` for DOTM, XLTM or POTM. The latter allows macros
and starts with no VBA project.

```rust,no_run
use litchi::{CreateOptions, FileFormat, Flavor, create_with};

fn main() -> litchi::Result<()> {
    let options = CreateOptions::new().flavor(Flavor::Template);
    create_with(FileFormat::Xlsx, &options)?.save_as("invoice.xltx")?;
    Ok(())
}
```

Edits preserve the template kind. Keep its extension when saving a copy.
PowerPoint 97–2003 uses the filename to distinguish POT from PPT.
For XML templates, `File::from_template` returns a new document with
the template content and the extension to use when saving it.

## The write verbs

| Verb | Effect |
|---|---|
| `set(path, props)` | Set properties on the element at a path. |
| `add(parent, node)` | Add a new element under a parent; returns the new file and the new element's path. |
| `remove(path)` | Remove an element. |
| `move_to(path, placement)` | Move an element to another position or parent. |
| `swap(a, b)` | Swap two elements. |

Properties are `(key, value)` pairs, most easily written with the `props!`
macro. Typed keys such as `litchi::keys::TEXT` and
`litchi::keys::cell::VALUE` check the property domain at compile time;
`capabilities()` lists the properties each element accepts. A new element is a
`NewNode`: an element type plus its properties. Code that receives an
OfficeCLI or other wire name uses `Key::wire`, `NewNode::wire` and
`Props::from_wire` explicitly at that boundary.

For a property whose `clearable()` flag is true, pass
`props! { litchi::Key::wire("bold") => litchi::PropValue::Null }` to
`set` to remove the direct value. For example, clearing bold on a DOCX
run lets its style determine the weight. The same rule applies to a
table's style, look and direction, a row's height and header flag, and
a cell's preferred width. Required properties need a replacement value.
The [CLI and batch forms](../cli.md#resetting-properties) use the same
property declarations.

For spreadsheet cells, `props! { litchi::keys::cell::VALUE => 3 }` writes
a number and `props! { litchi::keys::cell::VALUE => "3" }` writes text.
Only [command-line cell values](../cli.md#spreadsheet-cell-values) infer
a number from a string of digits. Use the cell's `type` property to
request a conversion explicitly.

```rust
use litchi::{FileFormat, NewNode, Placement, props};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?;
    let file = file.add("/body", NewNode::new(litchi::ElementKind::Paragraph).prop(litchi::keys::TEXT, "Introduction"))?.file;
    let added = file.add("/body", NewNode::new(litchi::ElementKind::Paragraph).prop(litchi::keys::TEXT, "Details"))?;
    println!("added {}", added.path);

    let file = added.file.set("/body/p[1]", props! { litchi::keys::TEXT => "Summary" })?;
    let file = file.move_to("/body/p[1]", Placement::End)?;
    let file = file.swap("/body/p[1]", "/body/p[2]")?;
    let file = file.remove("/body/p[1]")?;
    assert_eq!(file.text()?.trim(), "Details");
    Ok(())
}
```

`Placement` positions an element: `Start`, `End`, a zero-based `Position`,
`Before(path)`, `After(path)` or `Into(parent, position)`.

Not every element supports every verb in every format. An unsupported
request fails with `unsupported_capability` or `unsupported_property` before
anything is written; a write never applies part of a change.

## Creating a pivot table in XLSX or XLSB

Both formats support creating, reading, changing and removing pivot tables.

Add the report to the destination sheet. The source needs a header row
with nonempty headings and at least one data row. A repeated heading is
numbered as in Excel: `Price`, then `Price2`. Name a field by the text its
heading displays, or by its column number, counting from 0. Use a local A1
range, a sheet-qualified range, a table name or a defined name referring
to one worksheet range. The output includes saved cells and a copy of the
source data in the pivot cache, including fields omitted from the report.

```rust
use litchi::{ElementKind, NewNode, keys::pivottable};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/xlsx/Pivot2_Row.xlsx")?;
    let report = NewNode::new(ElementKind::PivotTable)
        .prop(pivottable::SOURCE, "Sheet1!A1:C6")
        .prop(pivottable::POSITION, "E3")
        .prop(pivottable::ROWS, "Type")
        .prop(pivottable::VALUES, "Price:sum,Price:average");
    let added = file.add("/Sheet2", report)?;
    assert_eq!(added.file.query("pivottable")?.count(), 2);
    Ok(())
}
```

Items are sorted in ascending order: numbers and dates, text, logical
values, errors and blanks. List fields in display order, separated by commas.
Use `rows` and `cols` to group values and `filters` to add report filters
initially set to all items. Each field in `values` takes an optional aggregate
after a colon: `sum`, `count`, `avg`, `min`, `max`, `product`, `countNums`,
`stdev`, `stdevp`, `var` or `varp`. Fields without one use `aggregate`, which
is a single name or a list in the order of `values`. The last name of the list
also covers the fields after it. Without `aggregate` they are summed.
LibreOffice may mix up the measures when it refreshes a report with more than
two measures of the same field.

Sorting, label and value filters, `showDataAs` and `mergeLabels` require XLSX.
In XLSB, set `repeatLabels` and `blankRows` after creating the report.

Use `sort=asc` or `sort=desc` on axis labels. The `locale` and `locale-desc`
orders enable Excel's custom lists. The saved grid recognizes English month
and weekday names. Use `value-asc` or `value-desc` to sort the outer row
labels by the first measure, or `none` to clear automatic sorting. Excel can
reorder labels with equal measures on refresh. For example, three cities
with the same average can change from `a1, c3, zz` to `a1, zz, c3`.
Avoid relying on the position of a tied item for a running calculation.

`topN=5` keeps the five largest outer row groups by the first measure,
including ties. A top filter keeps column headings even when all their
values fall outside the selected rows. `labelFilter=Region:beginsWith:N`
selects matching row labels.
The comparisons are `equals`, `notEquals`, `beginsWith`, `endsWith`, `contains`,
`notContains`, `greaterThan`, `greaterThanEqual`, `lessThan`, `lessThanEqual`,
`between` and `notBetween`. Give two bounds as in `Region:between:East:North`.
The bounds cannot contain a comma or colon. `beginsWith`, `endsWith`, `contains`
and `notContains` search the displayed text. The other comparisons follow Excel:

- A number compares by value with number labels, so `Size:greaterThan:9` keeps
  10 and `Size:equals:10.0` keeps 10. `greaterThan`, `lessThan`, `between` and
  the like leave out all other labels, including texts such as `10`. `equals`
  also keeps texts of the same value, and `notEquals` leaves out only the number.
- A text compares with text labels. Every number comes before it.

Date labels, wildcard patterns and values that Excel could read as a date, a
percentage or another number are unsupported. Use an empty string to clear
either filter.

If a saved range filter has a comma or colon in either bound, `get` omits
`labelFilter` because its text would be ambiguous. Other edits preserve
both bounds. Set `labelFilter` to an empty string to clear that filter.

`showDataAs` sets the default calculation for all measures. Choose `normal`,
`percentOfTotal`, `percentOfRow`, `percentOfCol` or `index`. With a single row
field, `runningTotal` accumulates down the rows, and `difference` and
`percentDifference` compare with the first item. For a different calculation
on each measure use `values=Sales:sum,Sales:sum:percentOfTotal`.

Times that round to the same second share one
row or column.
If the same field is also in `values`, each time gets its own.
The subtotal caption of a date with a time can omit the time until Excel
refreshes the report.

The `position` cell includes the filter area. By default the report starts
one empty column after the source or at A1 on a different sheet.
Leave room for headings,
subtotals and grand totals. Output cannot overlap populated cells, merged
ranges, tables or another report. Choose `layout` from `compact`,
`outline` or `tabular`. Use `grandTotals` and `subtotals` to control totals.
Use `repeatLabels` to fill down outer row labels in tabular or outline layout
and repeat outer column labels across each group's data columns.
Use `mergeLabels` to merge the labels of a group in tabular layout.
Use `blankRows` to separate outer row groups.

XLSB dumps retain the displayed cells and warn that the pivot is omitted.
An XLSX dump can recreate a worksheet range pivot with these options. For complex
reports or large batches it retains the displayed cells and warns that it
omitted the pivot.

If an XLSX or XLSB pivot would take a command over its 32 MiB label budget,
only the name, cache ID and location are shown, so filters on other
properties do not match it.

## Changing or removing a pivot table in XLSX or XLSB

In XLSB, you can rebuild a worksheet report after changing its presentation or
editing source cells, also when Excel has saved it. Litchi reads the current
source and keeps the report’s field settings, captions, automatic sorting and
refresh policy. Turn off `blankRows` and `repeatLabels` before rebuilding.
Litchi refuses a change that would lose something, and the message names it.
This concerns grouped and calculated fields, hidden, collapsed and renamed
items, selections in report filters, other filters and calculations, merged
labels, values on rows, formats of single areas and unknown extensions.
Changes to `source`, `rows`, `cols`, `filters`, `values`, `aggregate` or `position`
recalculate the report. Removing a report leaves the source cells, the gap below the filters and
any cache used by another report intact.

While an XLSB workbook has a pivot table, Litchi refuses to insert, remove or
move its rows and columns, and the message names the pivot. Remove the pivot,
edit the rows or columns and create it again. One batch can do all of this.

In XLSX, setting `source`, `rows`, `cols`, `filters`, `values`, `aggregate`, `position`,
`sort`, `topN`, `labelFilter`, `mergeLabels`, `blankRows`, `repeatLabels` or
`showDataAs` writes a supported report again from the present source cells.
Unchanged fields retain their captions and number formats. This also works on
pivots that Excel saved.

In XLSX, a report on which Excel repeats all item labels reads as
`repeatLabels=true`, and a rewrite keeps the labels of its inner fields. Excel can also repeat the
labels of single fields. If these are neither all fields nor just the outer
ones, `get` omits the property. Settings such as `style` keep them. To rewrite
such a report, set `repeatLabels`: `true` repeats the labels of every field and
`false` of none.

In XLSB, `repeatLabels` reads as true as soon as one row or column field
repeats its labels. Setting `true` then changes nothing. On a report without
repeated labels it repeats those of the outer row field and of the outer
column field. `false` clears all of them.

```rust
use litchi::{keys::pivottable, props};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/xlsx/Pivot2_Row.xlsx")?;
    let file = file.set(
        "/Sheet2/pivottable[1]",
        props! { pivottable::ROWS => "Type", pivottable::VALUES => "Price:average" },
    )?;
    let file = file.remove("/Sheet2/pivottable[1]")?;
    assert_eq!(file.query("pivottable")?.count(), 0);
    Ok(())
}
```

Each list replaces the old one, and an empty text removes the row, column or
filter fields. `aggregate` alone changes the functions of the present values.
Together with new `rows` or `cols`, `subtotals` applies to all of these fields.
If the report would grow over a cell that is in use, the change is refused and
the message names the cell. In XLSX, changing only `repeatLabels` or `blankRows` preserves
direct formatting where the cell contents stay the same. Other rewrites
reset formats that you applied by hand.

In XLSX, a change is also refused when the report would lose something. The message
names it. This concerns mixed sort orders, manually hidden, selected, collapsed
and grouped items, other filters and calculations, calculated fields,
hidden drill buttons, values on rows, the classic layout, formats of single
areas and external or OLAP sources. Settings such as `style` and
`layout` can still change on such pivots.

Before rebuilding or removing a pivot, remove any slicers, timelines, pivot
charts and `GETPIVOTDATA` formulas that use it. You can remove XLSX pivot
slicers with Litchi. Remove timelines in Excel.

Removing a pivot also removes its cells, their formats and a cache that no
other pivot uses. Removing an XLSX sheet removes its pivots.

## Pivot slicers in XLSX

Add a slicer under a worksheet. Use the pivot's path or its name on that
sheet. The field must have shared items in the pivot cache. Its name is
case-insensitive and it can be absent from the displayed report.

```rust
use litchi::{ElementKind, NewNode, keys::slicer};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/xlsx/Pivot2_Row.xlsx")?;
    let control = NewNode::new(ElementKind::Slicer)
        .prop(slicer::PIVOT_TABLE, "/Sheet2/pivottable[1]")
        .prop(slicer::FIELD, "Type")
        .prop(slicer::POSITION, "H2");
    let added = file.add("/Sheet2", control)?;
    assert_eq!(added.file.query("slicer")?.count(), 1);
    Ok(())
}
```

Use `set` to change the name, caption, position, button height, column
count or built-in light or dark style. Changing `pivotTable` keeps the
field. Choose another field by adding a new slicer. Removing the last
view releases its pivot slicer cache. Select the visible items in Excel.
When several reports share a slicer cache, adding another view reuses it.
In that case `get` omits `pivotTable` because there is no single target.

Removing a worksheet also removes its pivot slicers. Views on other
sheets keep their shared cache. Table slicers are read-only. A dump
warns when it cannot recreate a slicer, including one resized in Excel.

## Extended charts saved by Office

Word and PowerPoint store some charts with a picture for older readers.
Use `query` with `chart` to find the chart, including a funnel, waterfall,
box-and-whisker chart, histogram, Pareto chart, treemap or sunburst.
Use `title` to replace a literal title and `legend` to move the legend.
Edit linked titles in Office. Removing a chart removes its fallback
picture. After an edit, `stale_preview` means Office must save the file
again to refresh the picture. A dump can recreate these charts using
cached values and warns about omitted links and styling.

## Extended chart axes

On a waterfall, box-and-whisker, histogram or Pareto chart in XLSX, DOCX
or PPTX, use `catTitle` and `axisTitle` for the category and value axis
titles. `axisFont` sets the size in points, color and typeface for the
tick labels and axis titles. For example, to show a scale from 0 to 100
with labels in increments of 20 and minor gridlines every 5 units, use

```sh
litchi set sales.xlsx '/Sheet1/chart[1]' --prop axisTitle=Units \
  --prop axisFont=11:334455:Arial --prop axisNumFmt=0.00 \
  --prop axisMin=0 --prop axisMax=100 --prop majorUnit=20 --prop minorUnit=5 \
  --prop gridlines=true --prop minorGridlines=DDDDDD:0.5
```

Use `catAxisVisible=false` or `valAxisVisible=false` to hide one axis.
Use `axisVisible=false` on its own to hide both. On a Pareto chart the
value settings apply to the primary scale. A funnel has only a category
axis. Treemaps and sunbursts have no axes.

## Chart layout

On ordinary DOCX, PPTX, XLSX and XLSB charts, give positions and sizes as
fractions of the chart frame. For example, place the inner plot 12% from
the left and 18% from the top, with 75% of the width and 60% of the height.

```sh
litchi add sales.xlsx /Sheet1 --type chart --prop title=Sales \
  --prop 'data=East:8,9;West:5,7' --prop plotLayout=0.12,0.18,0.75,0.6
litchi set sales.xlsx '/Sheet1/chart[1]' --prop title.x=0.25 --prop title.y=0.02 \
  --prop legend.x=0.15 --prop legend.y=0.82 --prop legend.w=0.7 --prop legend.h=0.1
```

Use `plotLayout` or its four separate properties `plotArea.x`, `plotArea.y`,
`plotArea.w` and `plotArea.h` in that order. To move the plot horizontally,
supply a width if the chart has none. To move it vertically, supply a height
if needed. Values range from 0 to 1 and sizes must be positive. A title or
legend must be present to position it. Use `titleLayout=x,y` or
`legendLayout=x,y,w,h` to set several coordinates together. Give each
coordinate only once per command.

Use `auto` or `none` on any coordinate to let Office position or size
that part again. For example, `title.x=auto` keeps the vertical position.
To reset a whole element, use `plotLayout=auto`, `titleLayout=auto` or
`legendLayout=auto`. Changing the legend position, for example from
`legend=bottom` to `legend=top`, resets its manual layout unless you also
supply legend coordinates in that command.

In Excel, `plotArea.w=auto` also gives up the horizontal position, and
`plotArea.h=auto` gives up the vertical position. With `legend.w=auto`,
a small manual legend height can hide entries.

Use `get` or `query` to read manual coordinates. For a manually placed plot,
`plotArea.layoutTarget` reports `inner` for the data rectangle or `outer`
for the area including the axis labels. New placements use `inner`.
Editing an existing placement keeps its target.

## Individual points and series markers

On ordinary XLSX, XLSB, DOCX and PPTX charts, use `point1` through `point6`
on the chart to address the first six values of its first series. The number
is the position in the data, including gaps. The position must have a value.

```sh
litchi add sales.xlsx /Sheet1 --type chart --prop chartType=pie \
  --prop 'data=Sales:8,9,7' --prop point2.color=E06030 --prop point2.explosion=20
litchi set sales.xlsx '/Sheet1/chart[1]' --prop point2.line=7A2300
litchi query sales.xlsx 'chart[point2.explosion=20]'
```

- `point2.color` sets the fill and `point2.line` sets the outline of a column,
  bar, bubble or slice. A negative column or bar keeps its explicit point
  fill even when the series uses `invertIfNeg=true`. Excel displays bubbles
  with negative sizes in white, even when the point has an explicit fill.
  Use `RRGGBB`, `AARRGGBB` or `#RRGGBBAA`. Excel also
  saves these settings for individual points on a two-dimensional area
  chart, but displays the area with one continuous fill and outline.
- `point2.explosion` moves a pie or doughnut slice out by a percentage
  from 0 through 400.
- On line, scatter and radar charts the two colors apply to the marker.
  Use `point2.marker=diamond` to change its symbol while keeping the
  marker size and colors. A new point starts with the series formatting.
  Later series edits leave that point’s explicit settings in place. Use
  `series1.marker=circle`, `series2.marker=square` or `series3.marker=triangle`
  for a whole series. Use a separate command for the chart-wide marker.
  A point symbol takes precedence over its series symbol.

Use `get` or `query` to read explicit settings. Worksheet dumps include
charts with these settings when the add command reproduces the original
chart markup. DOCX and PPTX dumps rebuild charts from cached data in
their paragraph or slide. They include titles, axes, legends, colors
and target lines where the chart add command can express them. A warning
names skipped charts or settings that cannot be reproduced. Replay
appends the charts after the other content in their parent.

## Color columns and bars by value

Use `colorRule` or `conditionalcolor` on a chart in DOCX, PPTX, XLSX or
XLSB. The first color applies below the threshold. The second applies
at and above it. This example colors losses red and other values green.

```sh
litchi add sales.xlsx /Sheet1 --type chart --prop chartType=column \
  --prop categories=Jan,Feb,Mar --prop data=Net:-20,0,40 \
  --prop colorRule=0:CC1122:008755
litchi set sales.xlsx '/Sheet1/chart[1]' --prop conditionalcolor=10:CC1122:008755
```

The rule applies to each bar or column series with cached values.
Use fixed colors such as `red`, `#RRGGBBAA` or `AARRGGBB`. Set individual
point fills in a separate command. Office displays ordinary point fills.
The rule is write-only. Use `get` to read the point fills. Changing chart
values in Litchi reapplies the rule, replacing manual point colors.
For a chart linked to worksheet cells, Excel displays the cell values,
which can differ from the cache used to color the points. Editing those
cells in Excel does not run the rule.

Remove the rule and its matching fills with `--clear colorRule` or
`--prop colorRule=none` before switching to a chart type without bars
or columns. Points with different manual colors keep them.

```sh
litchi set sales.xlsx '/Sheet1/chart[1]' --clear colorRule
```

## Chart presets

On DOCX, PPTX, XLSX and XLSB charts, use `preset` with `add` or `set`.
The names are `minimal`, `dark`, `corporate`, `magazine`, `dashboard`,
`colorful` and `monochrome` (also `mono`). The keys `theme` and
`style.preset` are aliases for `preset`.

```sh
litchi add sales.xlsx /Sheet1 --type chart --prop preset=corporate \
  --prop title=Sales --prop categories=Jan,Feb --prop 'data=East:8,9;West:5,7'
litchi set sales.xlsx '/Sheet1/chart[1]' --prop legend=right --prop preset=minimal
```

The second command keeps a right-hand legend even though `minimal` normally
puts it at the bottom. Explicit properties take precedence in either order.
Use `get` or `query` to read the resulting properties. The file stores those
properties without the preset name.

Pass `colors`, colored `gridlines` or `minorGridlines`, `varyColors`, `data`
and `chartType` **in the same command as the preset**. Applying these later
can require a rebuild that would lose existing formatting, so Litchi may
refuse the later command.

Each preset turns off minor gridlines. The tables show the remaining
assignments. Font sizes and line widths are in points. A dash leaves a
setting unchanged. No preset selects a typeface.

| Preset | Gridlines | Axis line | Major and minor ticks | Axis font | Legend and font | Existing title |
|---|---|---|---|---|---|---|
| `minimal` | `E0E0E0:0.3` | none | none, none | `9:808080` | bottom, `9:808080` | — |
| `dark` | `404040:0.3` | `555555:0.5` | none, — | `9:AAAAAA` | bottom, `9:CCCCCC` | 16, `FFFFFF` |
| `corporate` | `D6DCE4:0.4` | `8B949E:0.5` | out, none | `10:44546A` | right, `10:44546A` | bold, 14, `44546A` |
| `magazine` | none | none | none, — | — | none | bold, 20, `333333` |
| `dashboard` | `EEEEEE:0.2` | `CCCCCC:0.3` | none, — | `8:999999` | bottom, `8:999999` | bold, 11, `555555` |
| `colorful` | `E8E8E8:0.3` | none | none, — | `10:666666` | bottom, `10:444444` | — |
| `monochrome` | `E0E0E0:0.3` | `999999:0.4` | out, — | `9:666666` | bottom, `9:666666` | — |

| Preset | Chart and plot fills | Chart and plot borders | Rounded corners | Colors in order |
|---|---|---|---|---|
| `minimal` | none, none | none, none | no | `4472C4,ED7D31,A5A5A5,FFC000,5B9BD5,70AD47` |
| `dark` | `1E1E1E`, `2D2D2D` | `444444:0.5`, none | yes | `5B9BD5,FF6B6B,51CF66,FCC419,CC5DE8,22B8CF` |
| `corporate` | none, none | none, `D6DCE4:0.3` | no | `2E75B6,44546A,4472C4,A5A5A5,5B9BD5,264478` |
| `magazine` | none, none | none, none | no | `E15759,4E79A7,F28E2B,76B7B2,59A14F,EDC948` |
| `dashboard` | none, none | `E0E0E0:0.3`, none | yes | `4CAF50,2196F3,FF9800,9C27B0,F44336,00BCD4` |
| `colorful` | none, none | none, none | yes | `FF6384,36A2EB,FFCE56,4BC0C0,9966FF,FF9F40,C9CBCF,7BC8A4` |
| `monochrome` | none, none | none, none | no | `1A3A5C,2E6B8A,4A9BBF,7BC0E0,B0D9EF,D6EBF5` |

- `minimal` also sets `tickLabelPos=nextTo`.
- `magazine` hides axes and shows value labels with `labelFont=11:555555`.
  It uses `labelPos=outsideEnd` for flat unstacked bars and columns and flat pies.
- `dashboard` also sets `gapWidth=80` for bars and columns.

A chart uses only the settings its type supports. Pie charts and doughnuts
apply the palette by slice number on every ring and skip axis settings.
Stock charts keep their series colors. Visible markers follow the line color
unless the command sets a marker color. Scatter charts with hidden lines
color the markers, and 3D line charts color the bands.

## Chart reference lines

Use `referenceline`, `refline` or `targetline` to draw a target across at
least two categories on a 2D column, line or area chart in XLSX, XLSB,
PPTX or DOCX. A combination of those plots uses the first value axis.

```sh
litchi add sales.xlsx /Sheet1 --type chart --prop chartType=column \
  --prop categories=Jan,Feb,Mar --prop data=Sales:95,130,118 \
  --prop referenceline=100:FF0000:Target:dash
litchi set sales.xlsx '/Sheet1/chart[1]' --prop refline=120:007744:Goal:solid
litchi set sales.xlsx '/Sheet1/chart[1]' --prop referenceline=none
```

A number alone draws a dashed red line. For example, `50` gives the legend
entry `Ref (50)`. Use `value:color:label` with an optional dash pattern, or
`value:color:width:dash:label` for a width in points above 0 and up to 100.
With four fields, a number before the dash pattern sets the width.
For example, `50:FF0000:2.5:dash` sets a 2.5 pt stroke. To use a numeric
label or a label containing a colon, supply the fifth field as in
`50:FF0000::dash:Budget : 2026`. An empty width selects 1.5 pt.

Use a fixed color such as `blue`, `#F00`, `#RRGGBBAA` or `AARRGGBB`.
A label can also precede the color. A chart accepts one target line.
On a percent-stacked chart, use `0.5` for 50%. Values outside −1 to 1
can stretch the axis and produce a warning.
Use `none` to remove the line. The chart reports the line separately from
its data series, so their numbers stay the same when you add or remove it.
When you replace the data and categories, the line spans the new categories.
An OfficeCLI target is recognized by its constant literal values, hidden
markers, explicit dash pattern and lack of categories. A constant series
with categories stays a data series.

## Chart plot options

On classic DOCX, PPTX and XLSX charts, use these properties with `add` or
`set`. XLSB supports `set` on existing charts. In a combo chart, a setting
updates every group that supports it. A query reports the value when those
groups agree.

- `dispBlanksAs` accepts `gap`, `zero` or `span`. Set `plotvisonly` to
  `false` to include hidden cells. Use `dataTable=true` on charts with a
  bar, column, line, area or stock group.
- Line, area and stock charts accept `droplines`. Flat line and stock charts
  also accept `hilowlines` and `updownbars`. Use `true` or `false`, a line
  style such as `808080:0.5:dash`, or a gap and two bar colors such as
  `150:00AA00:FF0000`.
- Use `serlines` on flat bar and column charts or pie-of-pie charts, and
  `leaderlines` on visible pie and doughnut labels. Enable the labels first
  with a setting such as `dataLabels=percent`.
- 3D bar, column, area and line charts accept `gapdepth` from 0 to 500.
  For 3D bars and columns, `shape` accepts `box`, `cone`, `coneToMax`,
  `cylinder`, `pyramid` or `pyramidToMax`.
- Bubble charts accept `bubbleScale` from 0 to 300, `shownegbubbles` and
  `sizerepresents` (`area` or `width`).

On XLSX charts, `anchor=D2:J18` spans the cells D2 through J18
inclusive. The anchor takes precedence over individual
position and size properties. Ranges can include XFD and the last row.

Some edits, including `data`, `chartType` and `dataLabels`, rebuild the chart.
They can be refused if rebuilding would lose settings such as `droplines`,
`updownbars` or `dataTable`. Make those edits before applying plot options.

## Chart axes

DOCX, PPTX and XLSX accept axis settings when adding a classic chart or
editing one with `set`. XLSB supports editing existing charts. To address
one axis, append `/axis[@role=category]`, `/axis[@role=value]` or
`/axis[@role=value2]` to the chart path. The last role selects the second
value axis. On a scatter or bubble chart, `category` selects the horizontal
numeric axis.

| Chart property | Target |
|---|---|
| `axisMin`, `axisMax`, `majorUnit`, `minorUnit`, `logBase`, `dispUnits` | Primary value axis |
| `axisTitle`, `axisNumFmt`, `axisOrientation`, `crosses`, `crossesAt`, `crossBetween` | Primary value axis |
| `catTitle`, `labelOffset`, `tickLabelSkip` | Primary category axis. A date axis accepts the offset but not the skip interval. |
| `axisVisible`, `axisLine`, `axisFont`, `labelRotation` | Both primary axes |
| `catAxisVisible`, `catAxisLine`, `valAxisVisible`, `valAxisLine` | The named primary axis |
| `axisPosition` | `top` or `bottom` for the category axis, `left` or `right` for the value axis |
| `majorTickMark`, `minorTickMark`, `tickLabelPos` | All visible category and value axes, including secondary axes |

The chart reports a shared tick or label setting only when the targeted
axes agree. Write `axisFont` as `size:color:name`, for example
`11:114477:Calibri`. The size is in points and readback gives the typeface.
The font applies to every paragraph in the axis labels.
Use degrees from −90 to 90 for `labelRotation`, a percentage from 0 to 1000
for `labelOffset` and a whole interval from 1 to 65535 for `tickLabelSkip`.
An axis number format can contain up to 255 UTF-16 code units.

A logarithmic scale requires a base from 2 to 1000 and a positive minimum
if one is set. Use `true`, `yes` or `log` for base 10 and `false`, `no`,
`none` or `linear` to switch back to a linear scale. Numeric 0 and 1 are
invalid bases. On an axis path, setting `title` to `none` in any letter case
removes the title.

On existing XLS embedded charts and chart sheets, use `axisMin`, `axisMax`,
`majorUnit` and `minorUnit` for a single linear value axis. On its
`/axis[@role=value]` path, use `min` and `max` for the bounds. Set
`axisOrientation` to `minMax` or `maxMin`. The chart keys `gridlines` and
`minorGridlines` show, hide or style value-axis gridlines. On a category or
value axis, use `majorGridlines` and `minorGridlines`.

XLS axes also take `visible`, `format`, `labelRotation` and `logBase=10` on
their own path. A secondary category axis takes `format` and `labelRotation`
only if its labels already have a text format. On the chart, use `axisVisible`, `catAxisVisible`,
`valAxisVisible`, `axisNumFmt`, `labelRotation`, `logBase`, `crosses` or
`crossesAt`, `crossBetween`, `majorTickMark`, `minorTickMark`,
`tickLabelPos`, `labelOffset` and `tickLabelSkip`. `axisLine`,
`catAxisLine`, `valAxisLine`, `chartborder` and `plotborder` take
`color:width:dash`, or `none` to remove the line. Hiding an axis removes its
line; an axis shown again has no line until you set one. A logarithmic axis
is crossed only at a power of ten, such as `crossesAt=100`, or at its lower
end with `crossesAt=0`.

`legend=none` removes the legend of an XLS chart, and a side adds it again.
`plotvisonly` leaves out hidden cells. Chart keys such as `colors`, `marker`,
`lineWidth`, `smooth` and `series2.name` change one or all series at once.

XLS can replace existing plain text titles with `catTitle` or `axisTitle`
on the chart, or `title` on the selected axis. Use `title=none` on the axis
to remove a plain title. On the chart, `title`, `catTitle` and `axisTitle`
store `none` as literal text.

On an existing two-dimensional XLS chart, select a series with a path such
as `/sheet[1]/chart[1]/series[1]`. Set `name` to a caption or a single
cell reference. For `values` and `categories`, use a single row or column
with the same number of points as the old range, such as `Sheet1!C2:C5`.
Use `nameRef`, `valuesRef` and `categoriesRef` to read the worksheet links.

Where the series has its own editable formatting, use `color`, `lineWidth`
in points, `lineDash`, `marker`, `markerSize` in points, `markerColor` and
`smooth`. On bars and columns, `invertIfNeg` swaps the fill colors of
negative points. Classic colors must exist in the workbook palette.
For a simple extended solid fill or line, XLS stores the exact RGB color
and uses the closest palette entry in the classic records.

## Find and replace

Use `file.replace("/", "draft", "final")` for a literal replacement.
For additional options, use `set` with a `find` property. Without
`replace` the other properties format the matched text; with it, the
replacement.

| Key | Meaning |
|---|---|
| `find` | The literal text to search for. |
| `replace` | The replacement; empty deletes each match. |
| `matchCase` | `false` compares case-insensitively (default `true`). |
| `wholeWord` | `true` keeps only matches not adjacent to a letter, digit or `_`. |

Matches never cross a tab, line break, field or hyperlink boundary, and runs
without a match are left byte-for-byte as they were. Regular expressions are
not supported.

```rust
use litchi::{FileFormat, NewNode, props};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?
        .add("/body", NewNode::new(litchi::ElementKind::Paragraph).prop(litchi::keys::TEXT, "Draft: the draft plan"))?
        .file;
    let file = file.set("/body", litchi::wire_props! { "find" => "draft", "replace" => "final", "matchCase" => false })?;
    assert_eq!(file.text()?.trim(), "final: the final plan");
    Ok(())
}
```

In RTF, `/` searches the body, headers, footers, footnotes and endnotes.
Use `/body` to search just the main text, tables and text boxes. You can
also target one table, row, cell, paragraph or run. A cell search includes
its inner tables. A match stays within one paragraph and takes the style
of its first run. Supply replacement text, including an empty string to
delete matches. RTF cannot apply formatting to a match. Search skips
deleted text and live field results. Accept or reject a tracked insertion
in Word before replacing text inside it.

Pages searches the body, inline shapes and text boxes, tables, headers and
footers. Keynote searches titles, bodies, speaker notes and slide tables.
It also searches shapes and text boxes, including those inside groups.
Numbers searches text cells, shapes and text boxes on the selected sheets.
All three skip formula cells and require a replacement. A match spanning
styles takes the style of its first run.

A match that crosses the edge of a comment or bookmark, touches a smart
field or falls in a read-only drawing such as a floating Pages text box
stops the entire edit. The original document stays unchanged.

## Transactions and patches

`File::edit` stages several operations as one transaction. If the closure
returns an error, nothing is committed. A successful transaction returns a
`Commit` holding the new file, a reversible `Patch` and diagnostics.

```rust
use litchi::{FileFormat, NewNode, props};

fn main() -> litchi::Result<()> {
    let original = litchi::create(FileFormat::Docx)?;
    let commit = original.edit(|edit| {
        edit.add("/body", NewNode::new(litchi::ElementKind::Paragraph).prop(litchi::keys::TEXT, "Hello"))?;
        edit.set("/body/p[1]", props! { litchi::keys::TEXT => "Hello, world" })?;
        Ok(())
    })?;
    assert_eq!(commit.file().text()?.trim(), "Hello, world");

    // The inverse patch undoes the transaction exactly.
    let undone = commit.patch().inverse().apply(commit.file())?;
    assert_eq!(undone.text()?, original.text()?);
    Ok(())
}
```

A patch applies to the snapshot it was made against, or to a byte-identical
copy of it. Applying it to changed content fails with a conflict instead of
guessing.

## Batches

A batch is a list of OfficeCLI batch items, for example decoded from JSON.
`BatchMode::Atomic` (the default) discards every change when any item fails;
`BatchMode::BestEffort` keeps the items that succeed and reports each failure
in input order.

Each `get`, `query`, `view`, `raw`, `validate` or `dump` sees the preceding
successful writes. The `ItemResult::Read` at that position holds the
[standalone JSON value](../cli.md#output). Read errors follow the same
rollback rules as writes. Protection, I/O, cancellation, internal errors
and resource limits abort either mode. The snapshot limit separately
bounds the total bytes retained for read results. A batch requires an
editable file even when all items are reads. Use standalone reads on signed
files and read-only formats. In PPTX files without application properties,
`get /` omits the `extended.*` values that saving the file will generate.

Reading between writes can require a native commit to make the changes
visible. When a new full snapshot replaces an intermediate one, the batch
can reuse its history budget. Each edit still has to fit alongside the
retained undo data. If that limit is reached, group more writes between
reads or split the work into separate batches. Each batch has its own undo
patch.

```rust
use litchi::{BatchMode, FileFormat, ItemResult, batch};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?;
    let items = batch::from_bytes(
        br#"[
          {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Hello"}},
          {"command":"get","path":"/body/p[1]","depth":0},
          {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}}
        ]"#,
        &batch::SourceLimits::default(),
    )?;
    let commit = file.batch(items, BatchMode::Atomic)?;
    let ItemResult::Read(read) = &commit.value()[1] else { unreachable!() };
    assert!(read.json().contains("Hello"));
    assert_eq!(commit.diagnostics().operations(), 2);
    Ok(())
}
```

`File::dump` (DOC, DOCX, PPT, PPTX, RTF, XLS, XLSX, XLSB, ODT, ODS and ODP) writes
a document out as such a batch: replaying it onto
`litchi::create(format)` rebuilds the body, sheets or slides. Content the
write verbs cannot rebuild is listed in the dump's warnings, never dropped
silently.

ODT dumps keep the contents of nested sections in document order.
A named section can retain its hidden and protected states. Check the
warnings before sharing a replay. A section rebuilt as ordinary text,
including one in a header or footer, can expose hidden text. Section
columns, protection keys, conditions and external links are omitted.

The dump reserves space for the original paragraphs and runs, their
formatting, comments, breaks and document settings. When replay limits
leave too little room for a section, its paragraphs may be combined into
plain text, losing formatting, table and list structure, drawings and marks.
The dump warns about these changes and names any sections, headings or
field results that still do not fit.

A batch of consecutive XLS row insertions can store the same workbook
streams in different compound-file sectors than individual commands.
Undo restores the exact original file.

Atomic DOCX batches and `File::edit` check affected headers and footers
when the group finishes. A later command can correct an earlier value
if the target is still addressable. A failed final check discards the
whole group. Best-effort batches check each item independently.

On a direct DOCX body table, set `width` to `auto`, a nonnegative number
of twips or a percentage in increments of 0.02%. Trailing zeros are
optional, so `50.020%` and `50.02%` set the same width. Use signed twips
for `indent` and nonnegative twips for `cellSpacing`. Setting a dimension
writes the exact value even if the previous value rounded to it on read.

The `rowBandSize` and `colBandSize` counts affect styles with banding
enabled. Use `caption` and `description` for nonempty accessible table
text. Each must fit in 1 MiB after XML escaping and any applicable
markup compatibility processing. A cell's `textDirection` sets its text
flow. For vertical text, use `tbRl` in Transitional files and `rl` in
Strict files.

A DOCX dump checks whether the default template can replay table text,
fonts and language tags. The complete font or language tag must fit the
4 MiB XML token limit after escaping. For example, `font.latin` writes
the same value into both the ASCII and high ANSI attributes. New tables
also have a 253-byte style identifier limit. A regular dump warns and
omits an unwritable property while keeping the remaining content. A strict
dump returns `UnsupportedProperty` for that omission.

These properties can share a layout assignment. Use separate commands
in an atomic batch to change text, style or borders as well. A preceding
field marker can make ownership ambiguous and prevent the edit.

DOCX table and cell padding uses signed 64-bit integers in twips (20 twips
per point). Both `set` and batch replay preserve the full range. Other
applications may clamp negative or unusually large values when displaying
or exporting a document.

```rust
use litchi::{BatchMode, FileFormat};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let dump = file.dump()?;
    let copy = litchi::create(FileFormat::Docx)?.batch(dump.items().iter().cloned(), BatchMode::Atomic)?;
    assert_eq!(copy.file().text()?, file.text()?);
    Ok(())
}
```

## Template merge

`File::merge` fills `{{key}}` placeholders, and Word merge fields, from one
record; the template is unchanged. It works on DOC, DOCX, RTF, ODT, OTH, ODM,
PPT, PPTX, ODP, XLS, XLSX, XLSB and ODS.

```rust
use litchi::merge::{FieldName, Options, Record};
use litchi::{FileFormat, props};

fn main() -> litchi::Result<()> {
    let template = litchi::create(FileFormat::Xlsx)?
        .set("/Sheet1/A1", props! { litchi::keys::cell::VALUE => "Invoice for {{client}}" })?;
    let record: Record = [(FieldName::wire("client"), "Acme")].into_iter().collect();
    let commit = template.merge(&record, &Options::new())?;
    assert_eq!(commit.value().replacements(), 1);
    Ok(())
}
```

`litchi::merge::Data` reads many records from JSON or CSV.

## Refreshing derived content

`File::refresh` recomputes derived results: tables of contents and fields in
DOC, DOCX, ODT, OTH and ODM documents, slide numbers and dates in PPTX and
ODP presentations, and cached formula results in XLS, XLSX and XLSB workbooks
(with the `eval` feature). Litchi never
reads the system clock: date and time fields change only when the options
supply a clock.
