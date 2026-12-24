# OpenDocument

Each OpenDocument format has its own cargo feature (see
[Cargo features](../features.md#formats)); `odf` enables them all.

| Format | Opens as | Reads through |
|---|---|---|
| Text (`.odt`) | `File::Odt` | the document view |
| HTML template (`.oth`) | `File::Oth` | the document view |
| Master document (`.odm`) | `File::Odm` | the document view |
| Spreadsheet (`.ods`) | `File::Ods` | the workbook view |
| Presentation (`.odp`) | `File::Odp` | the presentation view |
| Drawing (`.odg`) | `File::Odg` | paths, queries and views |
| Chart (`.odc`) | `File::Odc` | paths, queries and views |
| Image (`.odi`) | `File::Odi` | paths, queries and views |
| Database (`.odb`) | `File::Odb` | paths, queries and views |
| Formula (`.odf`) | `File::Odf` | paths, queries and views |

Every OpenDocument format supports `text()`, `metadata()`, paths, queries,
views and the write verbs; `capabilities()` lists what each can edit. The flat
single-XML forms open as well: `.fodt` and `.fott` text, `.fods`
spreadsheets, `.fodg` drawings (text edits only) and `.fodp` presentations.
Edits that can be represented by the flat projection are saved back in flat
form; edits that require package members or a different root are refused. The
[feature matrices](../FEATURE_MATRIX.md) list which edits each supports.

```rust
use litchi::view::Mode;

fn main() -> litchi::Result<()> {
    let drawing = litchi::open("../../test-data/libreoffice-core/desktop/qa/data/3page.odg")?;
    println!("{}", drawing.view(Mode::Outline)?);
    for page in drawing.query("page")? {
        println!("{}", page?.path());
    }
    Ok(())
}
```

Packaged OpenDocument files also expose their members through the raw read
layer: `parts()` and the explicit wire helper `raw_wire("/content")` (see
[Raw package parts](raw-parts.md)).

The `litchi::odt`, `litchi::ods` and `litchi::odp` modules are the format
crates for text, spreadsheet and presentation documents.

## Embedded spreadsheet charts

Add a chart to a sheet in an ODS or FODS workbook. For example, to plot
two series from a header row and three rows of values, put the category
labels in column A and the series in columns B and C.

```sh
litchi add sales.ods /Sheet1 --type chart --prop dataRange=A1:C4 \
  --prop chartType=stackedColumn --prop title=Sales --prop anchor=E2:L16
litchi remove sales.ods '/Sheet1/chart[1]'
```

For data held inside the chart, use `data=East:3,4;West:8,13` with
`categories=April,May`. You can also give each series separately using
`series1=East:3,4`, `series2.name=West` and `series2.values=8,13`.
Use equal numbers of points in every series. A series can have an opaque
RGB color such as `series1.color=#2266AA`.

The default chart is a column chart. You can also choose `bar`, `line`,
`area`, `pie`, `doughnut`, `scatter`, `bubble`, `radar`, `stock` or
`combo`. Column, bar, line and area support the `stacked` and
`percentStacked` prefixes. A combination chart draws the first series as
columns and the rest as lines. Scatter and bubble charts use numeric X
values. Bubble sizes default to the Y values.

The `anchor` range includes both endpoints. You can instead give zero-based
`x` and `y` coordinates and positive `width` and `height` in cells. Calc
places the chart at a fixed position on the sheet.

Use `/Sheet1/chart[1]` for a chart and
`/Sheet1/chart[1]/axis[@role=value]` for its value axis. You can set the
chart title and its font, size, bold and color, legend position, axis titles,
bounds, intervals, direction, visibility, gridlines and bar spacing. A minor
interval must divide an explicit major interval evenly. Changing the major
interval preserves a specified minor interval. If it would no longer divide
evenly, set both intervals together. Logarithmic axes use base 10.

Replacing a title keeps the formatting of its first run, including plain
text before a styled span. When the runs have different styles, supply new
text and formatting together. Formatting alone is refused even if it matches
the first run. Title font, size and bold edits apply to Western, Asian and
complex scripts. A title that mixes scripts reports the values of its first
script. Setting the reported size or weight again also updates the other
scripts, while setting the reported font again changes nothing.

Use `query("chart")` or `query("axis")` to include embedded charts. General
queries skip them. When the two primary axes have different visibility,
the chart omits `axisVisible`. Setting it shows or hides both axes.

In an ODS package, formatting changes only the chart’s `content.xml`. The package keeps its
replacement image and manifest entry. LibreOffice loads the edited chart,
but preview-only viewers can still display the old image. Removing a chart
also removes its unshared object and preview. Dump warns once per sheet
when it omits charts. Replay does not recreate them.
