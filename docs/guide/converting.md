# Converting within Office families

The `conversion` feature adds typed DOC/DOCX/ODT/RTF, XLS/XLSX/XLSB and PPT/PPTX
conversion. Conversion is a family operation, so the source and target must
belong to the same family. Word documents can be converted between any two of
DOC, DOCX, packaged ODT and RTF. Flat OpenDocument text (`.fodt`) and text
templates (`.ott`) can also be opened as sources. Use `.odt` for OpenDocument
output. Inspect the report for features that the target could only approximate
or drop, or select `ConversionOnLoss::Fail` to refuse that conversion.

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
The CLI option `--fail-on-loss` also covers small losses such as a dropped
link tooltip. ODT tables use fixed layout. Converting an automatically sized
DOCX, DOC or RTF table to fixed layout in ODT does not produce a finding.
Unsupported family pairs, disabled conversion features, protected inputs and
resource-limit failures return typed errors before publication.

For ODT and RTF imports into DOC or DOCX, strict mode checks the effective
formatting of the paragraph, its mark and each run together. It supports
multiple paragraphs of ordinary text, including Latin, Greek and Cyrillic.
Supported formatting depends on its context and the destination. For
example, indenting a paragraph with tabs can change where the text starts.
List labels must use plain formatting and one numbering instance. Styled
table cells, unverified inline image sizes and visible local hyperlink
results in binary DOC require findings. Strict mode also checks nonvisual
content such as comments and document properties.

After writing the DOC or DOCX in memory, strict mode reopens it and compares
the effective properties against the source. An unknown or different value
refuses publication with `OutputNotEquivalent`. For example, omitted widow
control in ODT can change where Word breaks a page. This comparison still
runs when `verify_output` is disabled. The default policy skips the comparison,
so an empty report alone cannot predict strict publication.

Strict mode also checks which properties the source declares. For ODT,
including flat XML, the first paragraph's style selects the master page
through `style:master-page-name`. Otherwise the body uses `Standard`.
An unrelated master cannot establish the page size. The selected layout
must specify both dimensions, the margins and the writing direction.
Missing values can produce `ImplicitPageSize`, `ImplicitPageMargins`
or `ImplicitWritingDirection`. Specify either `fo:margin` alone or all four
individual side margins. Mixing these forms can change the page layout
in different readers and produces `ImplicitPageMargins`.

For both ODT and RTF, leave at least one inch (2.54 cm) of body text
space in each direction after margins and any gutter. Smaller areas can
change pagination or hide text and produce `InsufficientTextArea`.
Keep ODT style names unique within each family and part to avoid
`DuplicateStyleName`. Different families can share a name.

Use lower-case units such as `1in`, `2.54cm`, `25.4mm` or `72pt` for
ODT page dimensions and margins. Strict export checks the original
spelling. A leading plus sign, surrounding whitespace or exponent notation
can cause another reader to ignore a length. For shorthand, top and bottom
margins, write zero without a sign, such as `0in`. Use whole points for font
sizes, six hexadecimal digits after `#` for colours and explicit language
and country codes.

Declare paragraph direction and alignment separately because a reader's
locale can override the page direction. An omitted alignment produces
`ImplicitParagraphAlignment` in an otherwise supported paragraph.
Supported ODT paragraph styles must also specify uniform pair kerning,
a font family, a size, and a language with its country. Missing declarations
can produce `ImplicitKerning`,
`ImplicitFontFamily`, `ImplicitFontSize` or `ImplicitLanguage`.
Remove trailing whitespace from centred or right-aligned text before
exporting. A collapsed space can shift the visible line.

For RTF, `ImplicitEastAsianSize` means an East Asian run lacks an explicit
font size. Set the size again after a plain formatting reset.
End each colour table entry with a semicolon. Strict export reports
`UnterminatedColorEntry` when a reader could discard the last colour.

For both ODT and RTF, the verified text profile requires a visible Latin,
Greek or Cyrillic letter in each paragraph, including each table-cell
paragraph. A paragraph containing only punctuation, numbers or symbols
can use the reader's Asian or complex-script defaults. Even a Western
language declaration may leave that choice open. Strict mode reports
`ImplicitLanguage` when it cannot establish the paragraph's script.

The RTF profile uses left-to-right text by default. Applications configured
for a right-to-left locale may override the alignment of both ODT and RTF
paragraphs. When exchanging documents across locales, check the result in
the receiving application's locale.

The default policy returns an `UnverifiedRendering` finding for combinations
outside the verified contexts. Check for `AmbiguousUnicodeFallback` before
sharing an RTF conversion. Litchi counts a control in the Unicode fallback
as a skipped character. Readers that apply its formatting may hide text
that remains visible in the converted file.

Cropped bitmaps in RTF files are cut to their visible part in DOCX, ODT and
DOC. The hidden part is not in the new file, so keep the RTF file if you may
need it. The report names each such picture. Metafiles, very large pictures
and pictures beyond a limit for the whole document stay uncropped, which the
report also names.

For DOC → DOCX, use `litchi::ConversionOptions::limits` with
`litchi::ConversionLimits::max_xml_attributes` to choose the XML publication
ceiling. The DOC converter forwards that ceiling to generated OOXML. If it is
exceeded, publication returns the typed `limit_exceeded` error.

With both `conversion` and `ods`, `File::convert_to(FileFormat::Ods)` and
`File::export` can export XLS, XLSX and XLSB workbooks to ODS. The
`litchi-convert` crate also provides this exporter through its `ods` feature.
With `OnLoss::Fail`, the exporter accepts a narrow XLSX subset whose printed
cells fit on a single page. The occupied grid must stay within A1:C16.
Cells must have explicit addresses and short, plain decimal values. Supported
styles include General, the built-in integer format for integers, and
selected direct Calibri font or horizontal alignment settings on a neutral
Normal style. Rows can have the default height or an explicit height of
18 points. Columns must use the default width. Strict exports set an
explicit default master page with headers and footers disabled.
Built-in names, other print settings and unverified parts or
style fields cause a typed loss. `Reason::UnmappedSourceItem` names the
source item outside the supported subset. Strict XLS and XLSB exports to
ODS are refused because the binary style and print records are unverified.

The `ods` and `odp` features recognize ODS imports and ODP conversions. Those routes
return `Unsupported::NotImplemented` in ordinary mode and a typed loss
in strict mode.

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

Direct exports from Excel 4.0 and Excel 5.0/95 to XLSX, XLSB and ODS use
the saved formula results. The report identifies formula records replaced
by their cached values and omitted content such as chart tabs and defined
names. A shared formula definition and its member cells count as separate
records. To keep supported formulas, upgrade to BIFF8 first.

## Fidelity findings

Conversions between DOCX, DOC, RTF and ODT keep the character, paragraph,
list, table and page formatting that both formats have. A property that the
target cannot hold gives one `litchi_convert::Reason::FormattingProperty`
finding for the document, with the `name` of the property and the `count` of
places that lost it.

Conversions between XLS, XLSX and XLSB preserve the calculation mode and
the position of the leftmost tab independently of the active sheet. If
worksheets in an XLS file specify different calculation modes, the
converter uses the first worksheet's mode and reports each conflicting
sheet. ODS export reports the loss of a non-default calculation mode.

If an XLSX shared formula has no usable source expression, conversion
keeps its saved result when available and reports the lost formula.
Strict conversion refuses the loss. Cells with their own usable
expressions can still be exported as individual formulas.

Excel conversions preserve supported character formatting in shared and
inline strings. An unformatted prefix stays separate from later font changes.
Between XLSX and XLSB, formatted text and pronunciation guides keep their
choice of a fixed typeface, the theme heading font or the theme body font.
XLSB export reports approximations such as a double underline rendered as
a single underline.

XLSX and XLSB can exchange pronunciation guides. Each guide ties a reading
to a range of the base text, and each cell controls whether to show it.
Reading text stays separate from the cell value. If an XLSB reading has
no mapping to the base text, XLSX export reports a `CharacterFormatting`
loss. XLS and ODS exports also report omitted readings. Use
`ConversionOnLoss::Fail` to refuse those conversions.

Conversion reports distinguish a retained value from a value that had to be
normalized for the target format. For XLSX → XLS, a note with an empty author
keeps its text and cell coordinates. BIFF requires a non-empty author, so the
writer uses one neutral space and records a degraded finding with
`litchi_convert::Reason::CommentAuthorNormalized`. Python exposes the same
finding through `ConversionReason.kind == ReasonKind.CommentAuthorNormalized`.
`ConversionOnLoss::Fail` (or Python's `OnLoss.Fail`) refuses this conversion.
The default policy records the finding and continues.

## XLSB worksheet print settings

Rust XLSB authoring accepts typed settings with
`litchi_xlsb::builder::Worksheet::set_page_setup`, using
`litchi_xlsb::PageSetup` and `litchi_xlsb::Margins`. The facade re-exports
these as `litchi::xlsb::{PageSetup, Margins}`. The typed settings cover paper
size, scale, portrait or landscape orientation, page margins, horizontal and
vertical centering, gridlines, headings, fit-to-page width and height, page
order, black-and-white and draft printing, copies, print resolution and the
first page number. Start from `PageSetup::default()` and assign the fields to
set. `fit_to_page` distinguishes disabled output from one-page or multi-page
fit counts.

For headers and footers, use `litchi::xlsb::sheet::settings::HeaderFooterSettings`
with `builder::Worksheet::set_header_footer_settings` or
`sheet::settings::Edit::set_header_footer_settings`. Start with the default
or call `settings()` on the value returned by `Workbook::sheet_header_footer`.
Set `different_odd_even` or `different_first` to `Some(true)` to print the
corresponding text. You can also control scaling and alignment with the
margins. When editing, `None` leaves a field alone and `Some("")` clears a
section. Each new string can contain up to 255 UTF-16 code units.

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
