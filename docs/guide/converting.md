# Converting within Office families

The `conversion` feature converts between DOC and DOCX, between XLS, XLSX,
XLSB and ODS, and between PPT, PPTX and ODP. Choose a target from the
same family as the source.

```rust
#[cfg(feature = "conversion")]
fn main() -> litchi::Result<()> {
    let source = litchi::open("../../test-data/ooxml/docx/documentProperties.docx")?;
    let directory = tempfile::tempdir()?;
    let destination = directory.path().join("document.doc");
    let exported = source.export(&destination)?;
    assert_eq!(exported.target, litchi::FileFormat::Doc);
    Ok(())
}

#[cfg(not(feature = "conversion"))]
fn main() {}
```

`File::convert_to` returns converted document bytes and a fidelity report.
`File::export` publishes those bytes atomically to a destination whose extension
selects the target format and returns the fidelity report. `File::convert_to_with`
and `File::export_with` accept
`litchi::ConversionOptions`, including `ConversionOnLoss::Fail` and caller-selected input,
output, XML attribute, reopen and equation limits.

For XLS exports, a `.xlsm` destination preserves the workbook's VBA project.
A `.xlsx` destination produces an ordinary workbook and reports a `Macros`
finding when the source contains a project. For macro-enabled bytes in memory,
pass `litchi::FileFormat::Xlsx` and `litchi::ConversionOptions::new().xlsm(true)`
to `File::convert_to_with`.

The default policy records constructs the target cannot preserve exactly.
Use `ConversionOnLoss::Fail` when a conversion must stop at the first degradation.
Unsupported family pairs, disabled conversion features, protected inputs and
resource-limit failures return typed errors before publication.

For DOC → DOCX, use `litchi::ConversionOptions::limits` with
`litchi::ConversionLimits::max_xml_attributes` to choose the XML publication
ceiling. The DOC converter forwards that ceiling to generated OOXML. If it is
exceeded, publication returns the typed `limit_exceeded` error.

With the `litchi-convert` crate’s `ods` feature, `Limits::max_xml_attributes`
bounds the total attributes in the generated `content.xml`. Both the writer
and the ODS reader support up to 1,000,000 attributes per member. Exceeding
the effective ceiling returns `Error::LimitExceeded` with
`LimitKind::XmlAttributes`, the observed count and the maximum.

The ODS reader also limits uncompressed `content.xml` to 16 MiB.
`ReopenLimits::max_entry_bytes` can set a lower member limit. Exceeding
either byte ceiling returns `Error::LimitExceeded` with `LimitKind::EntryBytes`,
the observed uncompressed size and the effective maximum.

For an edited XLSX snapshot, the same `max_xml_attributes` setting also
controls the XLSX snapshot publication and its per-part XML attribute audit
before conversion. The default is 1,000,000 aggregate attributes, the
audit's ceiling, so a workbook the reader accepts can be written; lower it to
bound the audit of untrusted input. The setting applies to `convert_to_with`
and `export_with`; it does not change source-backed exact publication.

An XLS workbook opened with raised external-link bounds
(`OpenOptions::xls_external_link_limits`) uses the same bounds during
conversion. `litchi::ConversionOptions::xls_external_link_limits`
selects other bounds; the converter also applies them to an XLS source given
as bytes.

Converters check the generated output by default. Use
`litchi::ConversionOptions::new().verify_output(false)` to skip the output
fidelity check. The report still includes losses found while reading the source
and writing the target. A loss visible only in the generated output can go
unreported, including under `ConversionOnLoss::Fail`.

For ODS to XLSX, XLS or XLSB and ODP to PPTX, strict conversion checks the
source layout against combinations verified by rendering tests. It then
reopens the written bytes and compares effective properties before publication.
An unknown or changed property can return `Reason::OutputNotEquivalent`.
These checks still run with `verify_output(false)`. Conversion itself does
not launch an office application.

- Fixed Calc grids require a referenced paper size and margins, an explicit
  Default cell style with a known font and size, and explicit column widths,
  row heights and cell formatting. The comparison covers absolute dimensions,
  printed values, formulas, protection and print settings. Locale-dependent
  displays can cause refusal. A grid with text, integers, simple arithmetic,
  ISO dates and a merged heading can pass for XLSX. Binary formats can lose
  default formatting or print settings even on the same grid.
- Impress can export multiple solid-background slides to PPTX on supported
  standard and widescreen pages. Checked combinations include positioned PNG
  pictures and painted rectangular custom shapes. Visible title and body
  text can move vertically on import, so strict export currently refuses
  those layouts even with explicit line spacing.

Support for each feature individually does not guarantee that a combination
will pass. For example, inherited formats, sheet outlines, implicit drawing
styles, bullets, tables and legacy PPT exports can still cause a refusal.
Use the default policy to export these documents and inspect the findings.

For DOC to DOCX, this opt-out also skips re-reading the generated DOCX. A
read-back error normally stops conversion, and the loss policy applies to
findings about unreadable parts. Skipping the read-back can therefore return
unreadable DOCX output. Native writers still validate the packages they build,
including XLSB worksheets. For PPTX to PPT, the shape check precedes equation
edits in both modes.

The CLI accepts `--no-verify-output` and `--fail-on-loss` on
`litchi convert INPUT OUTPUT`.

## Upgrading legacy XLS workbooks

Excel 4.0 worksheets and Excel 5.0/95 workbooks open read-only. To edit a
BIFF8 copy, select the XLS target with `upgrade_biff8(true)`. An export
requires a new destination path.

```rust
#[cfg(feature = "conversion")]
fn main() -> litchi::Result<()> {
    let source = litchi::open("../../test-data/govdocs1/xls/600796.xls")?;
    let options = litchi::ConversionOptions::new().upgrade_biff8(true);
    let converted = source.convert_to_with(litchi::FileFormat::Xls, &options)?;
    for finding in converted.report.findings() {
        println!("{finding}");
    }
    let editable = litchi::open_bytes(converted.output)?;
    assert!(editable.text()?.contains("SPTR S-BAND ANTENNA"));
    Ok(())
}
#[cfg(not(feature = "conversion"))]
fn main() {}
```

The upgrade translates code-page cell text to Unicode, maps fonts, cell
formats and number formats, and carries workbook and sheet protection
verifiers. It translates supported scalar and shared formulas. BIFF5 3-D
references can be translated when they directly identify retained worksheets
by tab index. A reference resolved through the legacy `EXTERNSHEET` table
keeps its stored result, even when it points back into the same workbook.
Formulas using defined names or unsupported tokens also keep their stored
results, which can differ from a fresh recalculation. Notes retain their text
with a neutral author.

The report counts translated constructs and identifies losses such as omitted
defined names, charts, macro sheets, embedded objects, drawings, VBA and
unhandled records. Chart and macro tabs retain their names as empty worksheets.
Grouped BIFF findings include the occurrence count and first source offset.
Use `ConversionOnLoss::Fail` to refuse any fidelity loss.
Password-to-open encryption and unsupported legacy BIFF versions return errors.

## Fidelity findings

Conversion reports distinguish a retained value from a value that had to be
normalized for the target format. For XLSX → XLS, a note with an empty author
keeps its text and cell coordinates. BIFF requires a non-empty author, so the
writer uses one neutral space and records a degraded finding with
`litchi_convert::Reason::CommentAuthorNormalized`. Python exposes the same
finding through `ConversionReason.kind == ReasonKind.CommentAuthorNormalized`.
`ConversionOnLoss::Fail` (or Python's `OnLoss.Fail`) refuses this conversion.
The default policy records the finding and continues.

For ODS and ODP inputs, an `UnmappedOdf` finding identifies the package part,
the expanded element or attribute name, and the number of occurrences. For
settings it also gives the configuration key. Coverage includes content, styles,
master and notes pages, settings, metadata, and imported chart content. Strict
conversion refuses the first loss before publishing the output.

The reader omits findings for the XML document and style containers, namespace
declarations, supported document-version markers, empty script containers,
the source producer name, and derived document statistics. A simple XLink
type is implicit when an href is present. Calc’s disabled precision-as-shown
and automatic label lookup, and its 1930 two-digit-year cutoff, also match
the target defaults. A cell with no diagonal border or rotation alignment,
no repeated content, or alignment selected by value type uses the corresponding
target defaults. Plain formatted text cached beside
a typed Calc value is regenerated by the target. An unreferenced automatic
style has no consumer. A finding for a wholly discarded object covers its
contents. Each other child and attribute is checked independently, including
extension attributes whose value is zero or false.

## XLSB worksheet print settings

Rust XLSB authoring accepts typed settings with
`litchi_xlsb::builder::Worksheet::set_page_setup`, using
`litchi_xlsb::PageSetup` and `litchi_xlsb::Margins`. The facade re-exports
these as `litchi::xlsb::{PageSetup, Margins}`. The typed settings cover paper
size, scale, portrait or landscape orientation, page margins, horizontal and
vertical centering, gridlines, headings, and fit-to-page width and height.
`fit_to_page` distinguishes disabled output from one-page or multi-page fit
counts. Worksheet headers, footers and manual page breaks remain outside this
typed surface.

XLSB column metadata can be authored with
`litchi_xlsb::builder::Worksheet::set_column_span` or
`litchi_xlsb::builder::Worksheet::set_column_span_with` and
`litchi_xlsb::builder::ColumnSpan`. The typed span carries supported width,
hidden, best-fit, outline, collapsed and default cell-style metadata. Its
`style_id` must identify a registered cell XF.
`litchi_xlsb::builder::Builder::build` rejects an unknown reference before
writing. Unsupported style subproperties are reported through the conversion
fidelity report.

The XLSX → XLSB → XLS route retains supported worksheet formatting, column
spans and page/print settings through the intermediate XLSB. The route still
reports details that the target cannot represent, such as unsupported style
subproperties or unmodeled page-break and header/footer data, and the selected
loss policy applies to those findings.

## Word stories and pictures

DOC/DOCX conversion keeps each section's effective header and footer ownership,
including stories inherited from an earlier section and stories explicitly set
on a section. Header and footer tables retain merged cells, and their inline or
floating pictures retain their story and cell placement. Body table-cell inline
pictures retain their cell placement. Their payload bytes remain unchanged
when the target accepts the source encoding. When the selected image policy
transcodes a picture, its bytes can change even when placement is retained.
Body table-cell floating pictures may be emitted as inline and reported as an
approximated `litchi_convert::Category::Images` /
`litchi_convert::Reason::Approximated` finding, so their anchor geometry and
wrapping are not guaranteed. PNG and JPEG pictures are interoperable with
common DOC consumers. Floating DOC images now display in supported consumers.
In supported native cases, Litchi preserves WMF payload bytes and geometry.
External renderers may display those bytes differently.

Large native paragraph and table-row formatting can use DOC's indirect
Data-stream property path when direct paragraph properties are too large. This
keeps valid native formatting in the DOC output.
This native DOC record ceiling is separate from the caller-selected DOCX XML
attribute ceiling described above.

## PowerPoint master pictures

Legacy PPT output keeps ordered master-owned pictures in the shared native
picture store instead of copying them into every slide. BMP/DIB, PNG and JPEG
master pictures are validated and retain shared references. Picture children
inside supported slide groups retain their group placement. Supported animation
targets on top-level emitted slide shapes are bound to those shapes. Other
master group content and unsupported animation forms continue to appear in the
fidelity report and follow the selected loss policy.
