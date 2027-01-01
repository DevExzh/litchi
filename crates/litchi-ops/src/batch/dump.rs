//! `File::dump`: a document written out as an OfficeCLI v2 batch, the
//! inverse of [`File::batch`].
//!
//! The dump walks the node view and emits the commands that rebuild it on
//! a [`create`](crate::create)d document of the same format: `add` for the
//! elements the target lacks, `set` for the ones `create` (or an earlier
//! `add`) already made, and `remove` for the ones the source does not have.
//! Each command carries the node's readable properties that the registry
//! marks as writable by that command, so a dump never names a property the
//! replay would refuse. A DOCX dump may include a batch-only `import`
//! of type `wordStories` for the document's related parts and the blocks
//! containing pictures, fields, comments and other anchors. Keep this item
//! with its preceding commands and replay it once on a new document.
//! [`Dump::warnings`] lists content the batch cannot rebuild.

#[cfg(feature = "doc")]
mod doc;
#[cfg(feature = "doc")]
mod doc_styles;
#[cfg(feature = "docx")]
mod docx;
#[cfg(any(feature = "docx", feature = "pptx"))]
mod embedded;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "ppt",
    feature = "pptx",
    feature = "ods",
    feature = "odp"
))]
mod metadata;
#[cfg(feature = "odp")]
mod odp;
#[cfg(feature = "ods")]
mod ods;
#[cfg(feature = "odt")]
mod odt;
#[cfg(feature = "ppt")]
mod ppt;
mod presentation;
#[cfg(feature = "rtf")]
mod rtf;
use presentation::presentation;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "ods"))]
mod charts;
#[cfg(feature = "xlsx")]
mod data_bars;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
mod omissions;
#[cfg(feature = "xlsx")]
mod pivots;
#[cfg(feature = "xlsx")]
mod sorts;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "ppt",
    feature = "pptx",
    feature = "odt",
    feature = "ods",
    feature = "odp"
))]
mod trial;
#[cfg(feature = "xlsb")]
mod xlsb;
#[cfg(feature = "xlsx")]
mod xlsx;
#[cfg(feature = "xlsx")]
mod xlsx_tables;

use crate::vocab::ElementKind;
use std::borrow::Cow;
use std::fmt;

use litchi_core::FileFormat;
use serde::ser::{Serialize, SerializeSeq, Serializer};

use super::BatchItem;
use crate::capabilities::{Capabilities, Support};
use crate::node::{Node, Value, ViewOptions};
use crate::{Code, Error, File, PropValue, Props, Result};

#[cfg(feature = "xls")]
mod replay_cost;
mod sheet;
#[cfg(feature = "xls")]
mod xls;
#[cfg(feature = "xls")]
mod xls_pictures;

/// A document as OfficeCLI v2 batch items.
///
/// The first item declares `"command":"meta"` and `"dumpVersion":2`.
/// A DOC dump can also include `docFonts` in this item to restore custom
/// font records on a blank DOC. Soft line breaks in run text are `\u{b}` (OfficeCLI's `\v`), and a `\n` in a
/// shape's `text` separates paragraphs. Serialized, a dump is the JSON
/// array [`File::batch`] and `litchi batch` read.
///
/// ```
/// # #[cfg(feature = "docx")]
/// # {
/// use litchi_core::FileFormat;
/// use litchi_ops::{BatchMode, props};
///
/// let file = litchi_ops::create(FileFormat::Docx)?;
/// let file = file.add("/body", litchi_ops::NewNode::new(litchi_ops::ElementKind::Paragraph))?.file;
/// let file = file
///     .add("/body/p[1]", litchi_ops::NewNode::new(litchi_ops::ElementKind::Run).with_props(props! { litchi_ops::keys::TEXT => "Hi", litchi_ops::keys::BOLD => true })?)?
///     .file;
/// let dump = file.dump()?;
/// assert!(dump.warnings().is_empty());
///
/// let replay = litchi_ops::create(FileFormat::Docx)?.batch(dump.items(), BatchMode::Atomic)?;
/// assert_eq!(replay.file().text()?, file.text()?);
/// assert_eq!(replay.file().dump()?.items(), dump.items());
/// # }
/// # Ok::<(), litchi_ops::Error>(())
/// ```
#[derive(Clone)]
pub struct Dump {
    #[cfg(feature = "doc")]
    doc_header_drawings: bool,
    #[cfg(feature = "doc")]
    doc_pictures: doc::pictures::Plan,
    #[cfg(feature = "doc")]
    doc_picture_locations: doc::pictures::Locations,
    items: Vec<BatchItem<'static>>,
    warnings: Vec<Error>,
}

impl Dump {
    /// The items, the `meta` item first.
    #[must_use]
    pub fn items(&self) -> &[BatchItem<'static>] {
        &self.items
    }

    /// The items, without a copy.
    #[must_use]
    pub fn into_items(self) -> Vec<BatchItem<'static>> {
        self.items
    }

    /// Elements and properties omitted from the batch. Each sheet gets one
    /// warning for omitted XLSB or ODS row and column layout and one for
    /// omitted XLSX, XLSB or ODS charts. XLSX also warns once per sheet whose
    /// drawing refers to images, including picture fills and fallbacks.
    /// XLSX, XLSB and XLS name each further kind of content they leave out
    /// once per sheet, such as conditional formatting.
    #[must_use]
    pub fn warnings(&self) -> &[Error] {
        &self.warnings
    }
}

impl fmt::Debug for Dump {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Dump")
            .field("items", &self.items.len())
            .field("warnings", &self.warnings.len())
            .finish()
    }
}

impl Serialize for Dump {
    fn serialize<S: Serializer>(&self, serializer: S) -> std::result::Result<S::Ok, S::Error> {
        let mut seq = serializer.serialize_seq(Some(self.items.len()))?;
        for item in &self.items {
            seq.serialize_element(item)?;
        }
        seq.end()
    }
}

/// The families the dump rebuilds, and the formats in each.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Plan {
    Document,
    Workbook,
    Presentation,
}

const fn plan(format: FileFormat) -> Option<Plan> {
    match format {
        FileFormat::Docx | FileFormat::Odt | FileFormat::Rtf | FileFormat::Doc => {
            Some(Plan::Document)
        },
        FileFormat::Xlsx | FileFormat::Xlsb | FileFormat::Ods | FileFormat::Xls => {
            Some(Plan::Workbook)
        },
        FileFormat::Ppt | FileFormat::Pptx | FileFormat::Odp => Some(Plan::Presentation),
        _ => None,
    }
}

/// Whether `format` can be dumped, for `capabilities()`.
pub(crate) const fn support(format: FileFormat) -> Support {
    if plan(format).is_some() {
        Support::Supported
    } else {
        Support::Unsupported {
            code: Code::UnsupportedCapability,
            follow_up: "follow-up: dump plans for the remaining formats",
            reason: "this format's write verbs cannot yet rebuild its node tree on a created document",
        }
    }
}

impl File {
    /// Write the document out as an OfficeCLI v2 batch that rebuilds it on
    /// a [`create`](crate::create)d document of the same format (OfficeCLI
    /// `dump`). See [`Dump`].
    ///
    /// Supported: DOCX, ODT, RTF and DOC body paragraphs, runs (with
    /// hyperlinks, breaks and tabs) and tables; XLSX, XLSB, ODS and XLS
    /// sheets and cells, with row layout in XLSX and XLS. PPTX slides (by layout name),
    /// placeholders and shapes. PPT slide names, layouts, titles and body text. ODP slides, text boxes and connectors.
    ///
    /// # Errors
    /// Returns `unsupported_capability` naming the format for the other
    /// formats, `document_protected` for a locked file, and read errors.
    pub fn dump(&self) -> Result<Dump> {
        let mut dump = self.dump_with(true, Some(usize::MAX))?;
        #[cfg(feature = "doc")]
        if self.format() == Some(FileFormat::Doc) {
            dump = doc::limits::settle(dump, &|sections| self.dump_with(true, Some(sections)))?;
            if dump.doc_pictures == doc::pictures::Plan::Retry {
                dump = doc::pictures::retry(self, dump)?;
            }
            std::mem::take(&mut dump.doc_picture_locations).report(&mut dump);
            if let File::Doc(doc) = match self {
                File::Signed(signed) => signed.file(),
                file => file,
            } {
                doc::limits::watermark(&mut dump, doc);
            }
        }
        if crate::create::template::has_vba(self)? {
            dump.warnings.push(Error::new(
                Code::UnsupportedElement,
                "dump skips the template's VBA project. Edit a copy of the template to preserve it",
            ));
        }
        Ok(dump)
    }

    // A DOC dump over the batch item limit is repeated without styles, so
    // that the references to them go too, and one over the replay limits
    // with fewer `doc_sections`. The last resort is `None`, without fields,
    // notes, headers and footers. `None` also leaves out the headers, notes
    // and other parts of a DOCX. For DOCX, zero keeps the original anchors
    // without the extra body blocks.
    fn dump_with(&self, doc_styles: bool, doc_sections: Option<usize>) -> Result<Dump> {
        self.dump_content(doc_styles, doc_sections, true)
    }

    fn dump_content(
        &self,
        doc_styles: bool,
        doc_sections: Option<usize>,
        doc_pictures: bool,
    ) -> Result<Dump> {
        #[cfg(not(feature = "doc"))]
        let _ = (doc_styles, doc_sections, doc_pictures);
        let Some(format) = self.format() else {
            return Err(refused(self));
        };
        if let File::Locked(locked) = self {
            return Err(locked.read_error());
        }
        #[cfg(feature = "doc")]
        if let Some(refusal) = crate::format::doc::flat_file_refusal(self, "dumping") {
            return Err(refusal);
        }
        let Some(plan) = plan(format) else {
            return Err(refused(self));
        };
        let mut out = Out::new(format);
        out.items.push(meta());
        #[cfg(feature = "doc")]
        {
            out.doc_styles = doc_styles && format == FileFormat::Doc;
            out.doc_marks.skip = doc_sections.is_none();
            if !doc_pictures {
                out.doc_marks.tables.plan = doc::pictures::Plan::Without(0);
            }
            out.doc_marks.sections = doc_sections.unwrap_or(0);
        }
        #[cfg(feature = "rtf")]
        if let File::Rtf(rtf) = self {
            out.limit_rtf_scripts = rtf.near_replay_limit();
        }
        let root = self.root()?;
        match (plan, self) {
            // A dump is one synchronous read. As in a query step, check
            // the retained source around the walk and let a change observed
            // at the end take precedence over any intermediate result.
            #[cfg(feature = "docx")]
            (Plan::Document, File::Docx(docx)) => {
                let owner = docx.owner();
                owner.ensure_current()?;
                let result = {
                    let _scope = crate::path::fence::Scope::enter(owner.fence_key());
                    docx::document(&mut out, docx, &root, doc_sections)
                };
                owner.ensure_current()?;
                result?;
                if let Some(body) = docx.cached_body() {
                    docx::finish(&mut out, body, docx)?;
                }
            },
            (Plan::Document, _) => {
                #[cfg(feature = "docx")]
                if let File::Signed(signed) = self
                    && let File::Docx(docx) = signed.file()
                {
                    docx::document(&mut out, docx, &root, doc_sections)?;
                } else {
                    document(&mut out, &root, format)?;
                }
                #[cfg(not(feature = "docx"))]
                document(&mut out, &root, format)?;
                #[cfg(feature = "odt")]
                while let Some(cache) = out.marks.retry.take() {
                    out = Out::new(format);
                    out.items.push(meta());
                    out.marks.cache = cache;
                    document(&mut out, &root, format)?;
                }
                // Nested table paths are final only after all body blocks.
                #[cfg(feature = "odt")]
                if format == FileFormat::Odt {
                    odt::values::finish(&mut out);
                }
                #[cfg(feature = "doc")]
                if out.doc_styles
                    && out.items.len()
                        > crate::transaction::SemanticLimits::default().max_operations()
                {
                    return self.dump_content(false, doc_sections, doc_pictures);
                }
                #[cfg(feature = "docx")]
                if let File::Signed(signed) = self
                    && let File::Docx(docx) = signed.file()
                    && let Some(body) = docx.cached_body()
                {
                    docx::finish(&mut out, body, docx)?;
                }
            },
            (Plan::Workbook, _) => workbook(&mut out, &root, self, format)?,
            #[cfg(feature = "ppt")]
            (Plan::Presentation, _) if format == FileFormat::Ppt => ppt::slides(&mut out, self)?,
            (Plan::Presentation, _) => match &root {
                #[cfg(feature = "odp")]
                Node::Odp(slides) => odp::presentation(&mut out, slides)?,
                _ => presentation(&mut out, &root, format)?,
            },
        }
        #[cfg(feature = "doc")]
        if let File::Doc(doc) = match self {
            File::Signed(signed) => signed.file(),
            file => file,
        } {
            doc::lists::emit(&mut out, doc)?;
            // The text of headers and notes can name fonts that do not replay
            // beside those of the body.
            match doc_fonts(&mut out, doc) {
                Err(error)
                    if doc_sections.is_some() && error.code() == Code::UnsupportedCapability =>
                {
                    return self.dump_content(doc_styles, None, doc_pictures);
                },
                result => result?,
            }
            doc::settings(&mut out, doc);
            if !doc::marks::finish(&mut out, doc) {
                return self.dump_content(doc_styles, None, doc_pictures);
            }
            if let Some(key) = out.doc_border_effect {
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        "DOC borders replay without shadow or frame effects",
                    )
                    .with_format(FileFormat::Doc)
                    .with_property_wire(key),
                );
            }
        }
        #[cfg(feature = "docx")]
        let stories = {
            let stories = out.docx_stories.as_ref().map(|s| s.bytes());
            if let Some(keep_anchors) = docx::publish(&mut out) {
                return self.dump_with(doc_styles, keep_anchors.then_some(0));
            }
            if let File::Docx(doc) = self {
                docx::locale(&mut out, doc, stories)?;
            }
            stories.unwrap_or(0)
        };
        #[cfg(any(
            feature = "doc",
            feature = "docx",
            feature = "xls",
            feature = "xlsx",
            feature = "xlsb",
            feature = "ppt",
            feature = "pptx",
            feature = "ods",
            feature = "odp"
        ))]
        if format != FileFormat::Ppt {
            #[cfg(not(feature = "docx"))]
            let stories = 0;
            metadata::emit(&mut out, self, stories);
            #[cfg(any(feature = "docx", feature = "pptx"))]
            embedded::finish(&mut out, stories);
        }
        Ok(Dump {
            #[cfg(feature = "doc")]
            doc_header_drawings: out.doc_marks.header_drawings,
            #[cfg(feature = "doc")]
            doc_pictures: out.doc_marks.tables.plan,
            #[cfg(feature = "doc")]
            doc_picture_locations: out.doc_marks.tables.locations,
            items: out.items,
            warnings: out.warnings,
        })
    }
}

#[cfg(feature = "doc")]
fn doc_fonts(out: &mut Out, doc: &crate::format::doc::Doc) -> Result<()> {
    use base64::{Engine, engine::general_purpose::STANDARD};
    if !out.doc_inherited_slots.contains(&true) && out.doc_font_indices.is_empty() {
        return Ok(());
    }
    let refused = || {
        Error::new(
            Code::UnsupportedCapability,
            "the DOC font assignments do not resolve to unique replayable font records",
        )
        .with_format(FileFormat::Doc)
    };
    let reader = doc.reader()?;
    let mut defaults = [0_i16; 4];
    if let Some(sheet) = reader.stylesheet() {
        // [MS-DOC] 2.6.1 and 2.9.272. Each absent slot consults its own
        // stylesheet default. Older STSHI records can omit ftcBi.
        let header = sheet.header();
        let complex = sheet
            .stshi_tail()
            .first_chunk::<2>()
            .map_or(header.ascii_font, |bytes| i16::from_le_bytes(*bytes));
        defaults = [
            header.ascii_font,
            header.east_asian_font,
            header.other_font,
            complex,
        ];
    }
    let fonts = reader.font_table()?.ok_or_else(refused)?;
    // The blank template has a single shared fallback. If the source
    // needs distinct fallbacks, expose the loss to strict callers.
    let mut inherited = None;
    for (needed, index) in out.doc_inherited_slots.into_iter().zip(defaults) {
        if needed {
            let index = u16::try_from(index).map_err(|_error| refused())?;
            let record = fonts.get(index).ok_or_else(refused)?;
            if *inherited.get_or_insert(record) != record {
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        "DOC replay cannot retain distinct inherited script fonts",
                    )
                    .with_property_wire("font"),
                );
            }
        }
    }
    // A DOC can have multiple FFNs with the same primary name but
    // different charsets. Only the records referenced by emitted runs
    // belong to the dump. Reject conflicting definitions among those.
    let selected = out
        .doc_font_indices
        .iter()
        .map(|&index| fonts.get(index).ok_or_else(refused))
        .collect::<Result<Vec<_>>>()?;
    let table = litchi_doc::writer::font_table::replay_font_table_with_default(inherited, selected)
        .ok_or_else(refused)?;
    doc.check_source()?;
    if !table.is_empty() {
        out.items[0].doc_fonts = Some(Cow::Owned(STANDARD.encode(table)));
    }
    Ok(())
}

fn refused(file: &File) -> Error {
    #[cfg(feature = "ppt")]
    if let Some(refusal) = crate::format::ppt::powerpoint95_refusal(file, "dumping") {
        return refusal;
    }
    let error = Error::new(
        Code::UnsupportedCapability,
        "dump is not available for this format",
    )
    .with_suggestion("dump covers DOCX, ODT, RTF, DOC, XLSX, XLSB, ODS, XLS, PPT, PPTX and ODP");
    match file.format() {
        Some(format) => error.with_format(format),
        None => error,
    }
}

fn meta() -> BatchItem<'static> {
    let mut item = BatchItem::new("meta");
    item.dump_version = Some(2);
    item
}

struct Out {
    #[cfg(feature = "xlsx")]
    external_sheet: usize,
    #[cfg(feature = "xlsx")]
    xlsx_drawings: xlsx::Drawings,
    #[cfg(feature = "xlsx")]
    xlsx_core: bool,
    #[cfg(feature = "xlsx")]
    xlsx_verified: bool,
    #[cfg(feature = "xlsx")]
    omitted_arrays: bool,
    #[cfg(feature = "xlsx")]
    arrays: Vec<xlsx::arrays::Array>,
    #[cfg(feature = "docx")]
    docx_tables: docx::Tables,
    #[cfg(feature = "docx")]
    docx_frames: docx::Frames,
    #[cfg(feature = "docx")]
    docx_breaks: docx::Breaks,
    #[cfg(feature = "docx")]
    docx_lists: docx::Lists,
    #[cfg(feature = "docx")]
    docx_stories: Option<Box<crate::format::docx::stories::Stories>>,
    /// Whether footnotes and endnotes travel or are in a warning already.
    #[cfg(feature = "docx")]
    docx_notes: [bool; 2],
    /// A story or metadata trial exhausted history in the required prefix.
    #[cfg(feature = "docx")]
    docx_prefix_full: Option<crate::BatchMode>,
    #[cfg(feature = "odt")]
    frames: odt::drawing::Frames,
    #[cfg(feature = "odt")]
    marks: odt::marks::Marks,
    #[cfg(feature = "odt")]
    values: odt::values::Values,
    #[cfg(feature = "odt")]
    omitted_odt_urls: bool,
    #[cfg(feature = "rtf")]
    rtf_tables: rtf::Tables,
    #[cfg(feature = "odt")]
    omitted_odt: u8,
    #[cfg(feature = "odt")]
    list_counts: (Vec<u32>, Option<u32>),
    #[cfg(feature = "xlsb")]
    xlsb_styles: xlsb::Styles,
    #[cfg(feature = "xlsb")]
    xlsb_formulas: xlsb::Formulas,
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    charts: charts::Charts,
    #[cfg(any(feature = "docx", feature = "pptx"))]
    embedded: embedded::Charts,
    #[cfg(any(feature = "ods", feature = "xls"))]
    omitted_cell_styles: bool,
    #[cfg(feature = "ods")]
    ods_numbers: ods::Numbers,
    #[cfg(any(feature = "ods", feature = "xlsx"))]
    omitted_date_types: bool,
    #[cfg(feature = "rtf")]
    omitted_paragraph_properties: bool,
    #[cfg(feature = "rtf")]
    warned_rtf_scripts: bool,
    #[cfg(feature = "rtf")]
    limit_rtf_scripts: bool,
    #[cfg(feature = "xls")]
    prefixes: sheet::Prefixes,
    #[cfg(feature = "xls")]
    xls_runs: xls::Runs,
    format: FileFormat,
    capabilities: Capabilities,
    /// The registry's writable properties per element kind, looked up once
    /// per kind instead of once per node.
    writable: Vec<(ElementKind, Option<Writable>)>,
    /// Whether the dump writes the styles of a DOC.
    #[cfg(feature = "doc")]
    doc_styles: bool,
    #[cfg(feature = "doc")]
    doc_font_indices: std::collections::BTreeSet<u16>,
    #[cfg(feature = "doc")]
    doc_inherited_slots: [bool; 4],
    #[cfg(feature = "doc")]
    doc_lists: doc::lists::Bindings,
    #[cfg(feature = "doc")]
    doc_marks: doc::marks::Marks,
    #[cfg(feature = "doc")]
    doc_border_effect: Option<&'static str>,
    items: Vec<BatchItem<'static>>,
    warnings: Vec<Error>,
}

/// One element's properties a dump may write, by key.
struct Writable {
    props: std::collections::HashMap<&'static str, Writes>,
}

#[derive(Clone, Copy)]
struct Writes {
    add: bool,
    set: bool,
    not_empty: bool,
    ty: crate::value::ValueType,
}

/// Which command a node's properties are filtered for.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Command {
    Add,
    Set,
}

impl Out {
    fn new(format: FileFormat) -> Self {
        Self {
            format,
            #[cfg(feature = "xlsx")]
            external_sheet: 0,
            #[cfg(feature = "xlsx")]
            xlsx_drawings: Default::default(),
            #[cfg(feature = "xlsx")]
            xlsx_core: false,
            #[cfg(feature = "xlsx")]
            xlsx_verified: false,
            #[cfg(feature = "xlsx")]
            omitted_arrays: false,
            #[cfg(feature = "xlsx")]
            arrays: Vec::new(),
            #[cfg(feature = "docx")]
            docx_tables: docx::Tables::default(),
            #[cfg(feature = "docx")]
            docx_frames: Default::default(),
            #[cfg(feature = "docx")]
            docx_breaks: docx::Breaks::default(),
            #[cfg(feature = "docx")]
            docx_lists: docx::Lists::default(),
            #[cfg(feature = "docx")]
            docx_stories: None,
            #[cfg(feature = "docx")]
            docx_notes: [false; 2],
            #[cfg(feature = "docx")]
            docx_prefix_full: None,
            #[cfg(feature = "odt")]
            frames: Default::default(),
            #[cfg(feature = "odt")]
            marks: Default::default(),
            #[cfg(feature = "odt")]
            values: Default::default(),
            #[cfg(feature = "odt")]
            omitted_odt_urls: false,
            #[cfg(feature = "rtf")]
            rtf_tables: rtf::Tables::default(),
            #[cfg(feature = "odt")]
            omitted_odt: 0,
            #[cfg(feature = "odt")]
            list_counts: Default::default(),
            #[cfg(feature = "xlsb")]
            xlsb_styles: xlsb::Styles::default(),
            #[cfg(feature = "xlsb")]
            xlsb_formulas: xlsb::Formulas::default(),
            #[cfg(any(feature = "xlsx", feature = "xlsb"))]
            charts: charts::Charts::default(),
            #[cfg(any(feature = "docx", feature = "pptx"))]
            embedded: embedded::Charts::default(),
            #[cfg(any(feature = "ods", feature = "xls"))]
            omitted_cell_styles: false,
            #[cfg(feature = "ods")]
            ods_numbers: ods::Numbers::default(),
            #[cfg(any(feature = "ods", feature = "xlsx"))]
            omitted_date_types: false,
            #[cfg(feature = "rtf")]
            omitted_paragraph_properties: false,
            #[cfg(feature = "rtf")]
            warned_rtf_scripts: false,
            #[cfg(feature = "rtf")]
            limit_rtf_scripts: false,
            #[cfg(feature = "xls")]
            prefixes: sheet::Prefixes::default(),
            #[cfg(feature = "xls")]
            xls_runs: xls::Runs::default(),
            capabilities: Capabilities::of(format),
            writable: Vec::new(),
            #[cfg(feature = "doc")]
            doc_styles: false,
            #[cfg(feature = "doc")]
            doc_font_indices: std::collections::BTreeSet::new(),
            #[cfg(feature = "doc")]
            doc_inherited_slots: [false; 4],
            #[cfg(feature = "doc")]
            doc_lists: Default::default(),
            #[cfg(feature = "doc")]
            doc_marks: Default::default(),
            #[cfg(feature = "doc")]
            doc_border_effect: None,
            items: Vec::new(),
            warnings: Vec::new(),
        }
    }

    // Many callers share one copy.
    #[inline(never)]
    fn skip(&mut self, node: &Node<'_>) {
        #[cfg(feature = "odt")]
        if self.format == FileFormat::Odt
            && node.kind() == ElementKind::Heading
            && odt::marks::heading(self, node)
        {
            return;
        }
        self.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!(
                "dump skipped the {} at {}",
                node.kind(),
                node.positional_path()
            ),
        ));
    }

    #[cfg(any(feature = "xls", feature = "ods", feature = "xlsx"))]
    fn skip_sheet_format(&mut self, index: usize, what: &str) {
        self.warnings.push(Error::new(
            Code::UnsupportedProperty,
            format!("dump skipped {what} on /sheet[{index}]"),
        ));
    }

    /// The node's readable properties that `command` can write to its
    /// element, in property-table order, minus `exclude`.
    fn props(
        &mut self,
        node: &Node<'_>,
        element: ElementKind,
        command: Command,
        exclude: &[&str],
    ) -> Result<Props<'static>> {
        self.props_from(node, element, command, exclude, None)
    }

    fn props_from<'a>(
        &mut self,
        node: &'a Node<'_>,
        element: ElementKind,
        command: Command,
        exclude: &[&str],
        format: Option<crate::node::Format<'a>>,
    ) -> Result<Props<'static>> {
        let mut props = Props::new();
        let index = match self.writable.iter().position(|(kind, _)| *kind == element) {
            Some(index) => index,
            None => {
                let writable = self.capabilities.element(element).map(|element| Writable {
                    props: element
                        .properties()
                        // Dumped keys come from reads, so write-only
                        // properties never match.
                        .filter(|property| property.get() && property.write_gap().is_none())
                        .map(|property| {
                            (
                                property.name(),
                                Writes {
                                    add: property.add(),
                                    set: property.set(),
                                    not_empty: matches!(
                                        property.constraint(),
                                        crate::registry::Constraint::NotEmpty
                                    ),
                                    ty: property.value_type(),
                                },
                            )
                        })
                        .collect(),
                });
                self.writable.push((element.to_owned(), writable));
                self.writable.len() - 1
            },
        };
        #[cfg(feature = "xlsb")]
        let format = if let Node::Xlsb(sheet) = node
            && element == ElementKind::Sheet
        {
            let mut content = Default::default();
            let props = sheet.dump_sheet_props(&mut content)?;
            omissions::warn(self, &node.positional_path().to_string(), &content);
            Some(props)
        } else {
            format
        };
        let Some(writable) = &self.writable[index].1 else {
            return Ok(props);
        };
        let mut dropped: Vec<&'static str> = Vec::new();
        #[cfg(feature = "docx")]
        let mut effects = None;
        #[cfg(feature = "ods")]
        let format = if let Some(ods) = node.as_ods()
            && matches!(element, ElementKind::Cell | ElementKind::Sheet)
        {
            let mut code = None;
            let props = ods.dump_props(&mut self.omitted_cell_styles, &mut code)?;
            if let (Some(code), Some(cell)) = (code, ods.cell()) {
                self.ods_numbers.push(ods.sheet_position(), cell, code);
            }
            Some(props)
        } else {
            format
        };
        #[cfg(feature = "doc")]
        let format = if element == ElementKind::Paragraph
            && let Node::Doc(doc) = node
        {
            Some(doc.dump_paragraph(&mut dropped, &mut self.doc_border_effect)?)
        } else if element == ElementKind::Run
            && let Node::Doc(doc) = node
        {
            Some(doc.dump_run(&mut dropped, &mut self.doc_border_effect))
        } else {
            format
        };
        let format = match format {
            Some(format) => format,
            None => own_format(
                node,
                #[cfg(feature = "docx")]
                &mut self.docx_frames.read,
            )?,
        };
        #[cfg(feature = "rtf")]
        let format = if self.format == FileFormat::Rtf && element == ElementKind::Paragraph {
            format.without(&["text", "style"])
        } else {
            format
        };
        for prop in format {
            let key = prop.key();
            // The compound shading value already includes the background.
            if self.format == FileFormat::Rtf
                && element == ElementKind::Paragraph
                && key == "fill"
                && props.get(crate::Key::wire("shd")).is_some()
            {
                continue;
            }
            #[cfg(feature = "xlsb")]
            if element == ElementKind::Cell
                && let Node::Xlsb(cell) = node
                && cell.omit_dump_property(
                    &prop,
                    &props,
                    &mut dropped,
                    &mut self.xlsb_styles.omitted_default_lock,
                    &mut self.xlsb_styles.omitted_number_format,
                )?
            {
                continue;
            }
            if exclude.contains(&key) {
                continue;
            }
            #[cfg(feature = "rtf")]
            if let Node::Rtf(rtf) = node
                && element == ElementKind::Run
                && rtf.skip_script_property(
                    key,
                    self.limit_rtf_scripts,
                    &mut self.warned_rtf_scripts,
                    &mut self.warnings,
                )
            {
                continue;
            }
            if self.format == FileFormat::Odt
                && matches!(element, ElementKind::Run | ElementKind::Paragraph)
                && (matches!(key, "font.latin" | "vertAlign")
                    || element == ElementKind::Run && matches!(key, "fill" | "shading"))
            {
                // Font, baseline flags and highlight already carry these values.
                continue;
            }
            // Emit just one spelling for each DOCX run or style property.
            if self.format == FileFormat::Docx
                && matches!(
                    (element, key),
                    (
                        ElementKind::Table,
                        "firstRow"
                            | "lastRow"
                            | "firstCol"
                            | "lastCol"
                            | "bandedRows"
                            | "bandedCols"
                    ) | (ElementKind::Run, "rtl" | "fill")
                        | (ElementKind::Style, "bidi")
                        | (
                            ElementKind::Run | ElementKind::Style,
                            "superscript" | "subscript"
                        )
                )
            {
                continue;
            }
            // DOC views expose effective values after style inheritance.
            // Surface formatting that the batch has no assignment for.
            if self.format == FileFormat::Doc
                && command == Command::Set
                && matches!(element, ElementKind::Paragraph | ElementKind::Run)
                && !writable.props.get(key).is_some_and(|p| p.set)
                && !matches!(prop.value(), Value::Bool(false))
            {
                dropped.push(key);
                continue;
            }
            let Some(property) = writable.props.get(key).copied() else {
                continue;
            };
            let allowed = match command {
                Command::Add => property.add,
                Command::Set => property.set,
            };
            if !allowed {
                continue;
            }
            #[cfg(feature = "xls")]
            if self.format == FileFormat::Xls
                && element == ElementKind::Cell
                && key == "numberformat"
                && let Value::Text(code) = prop.value()
                && !litchi_xls::NumberFormat::is_valid_code(code)
            {
                dropped.push(key);
                continue;
            }
            #[cfg(feature = "xls")]
            if self.format == FileFormat::Xls
                && element == ElementKind::Cell
                && matches!(key, "font.color" | "fill" | "fillBg")
                && let Value::Color(color) = prop.value()
                && !crate::format::xls::default_palette_color(*color)
            {
                self.xls_runs
                    .colors
                    .pending
                    .push(crate::Key::wire(key), prop.to_string());
                continue;
            }
            #[cfg(feature = "odt")]
            if self.format == FileFormat::Odt
                && !crate::format::odt::write::replayable(key, prop.value())
            {
                dropped.push(key);
                continue;
            }
            let value = match prop.value() {
                Value::Bool(value) => PropValue::Bool(*value),
                Value::Int(value) => PropValue::Int(*value),
                Value::Number(value) => PropValue::Number(*value),
                Value::List(items) => PropValue::List(Cow::Owned(items.to_vec())),
                _ => {
                    let mut text = prop.to_string();
                    // ODT replays padding separately, including fractional points.
                    if self.format == FileFormat::Odt
                        && element == ElementKind::Paragraph
                        && key.starts_with("border.")
                        && let Some((at, _)) = text.match_indices(';').nth(2)
                    {
                        text.truncate(at);
                    }
                    #[cfg(feature = "docx")]
                    if self.format == FileFormat::Docx
                        && key == "shading"
                        && matches!(element, ElementKind::Run | ElementKind::Style)
                    {
                        use crate::format::docx::setters::character::{Replay, replay_shading};
                        match replay_shading(&text) {
                            Replay::Exact => {},
                            Replay::Colors(colors) => {
                                self.warnings.push(
                                    Error::new(
                                        Code::UnsupportedProperty,
                                        format!(
                                            "dump kept the shading colors of the {} at {} without their theme references",
                                            node.kind(),
                                            node.positional_path()
                                        ),
                                    )
                                    .with_property_wire(key),
                                );
                                text = colors.to_owned();
                            },
                            Replay::Unwritable => {
                                dropped.push(key);
                                continue;
                            },
                        }
                    }
                    // Producers can leave names empty. Omit the assignment so
                    // replay can keep the generated name.
                    if property.not_empty && text.is_empty() {
                        continue;
                    }
                    // A read form the write coercion does not accept (a
                    // colour with its theme annotation) is dropped and
                    // reported rather than failing the replay. PPTX writes
                    // opaque RGB colours only, not scheme colours.
                    let scheme_colour = self.format == FileFormat::Pptx
                        && matches!(property.ty, crate::value::ValueType::Color(_))
                        && !text.starts_with('#');
                    #[cfg(feature = "rtf")]
                    if self.format == FileFormat::Rtf
                        && (key == "font" || key.starts_with("font."))
                        && !litchi_rtf::edit::RunTables::can_append_font(&text)
                    {
                        dropped.push(key);
                        continue;
                    }
                    if scheme_colour || property.ty.coerce(&text).is_err() {
                        dropped.push(key);
                        continue;
                    }
                    PropValue::Text(Cow::Owned(text))
                },
            };
            #[cfg(feature = "docx")]
            let value = if self.format == FileFormat::Docx && key == "numId" {
                self.docx_lists.number(value)
            } else {
                value
            };
            #[cfg(feature = "docx")]
            if self.format == FileFormat::Docx {
                if let Node::Docx(docx) = node
                    && !docx.replays_effect(key, &mut effects)?
                {
                    self.warnings.push(
                        Error::new(
                            Code::UnsupportedProperty,
                            format!(
                                "dump kept the values of {key} at {} without its less common attributes",
                                node.positional_path()
                            ),
                        )
                        .with_property_wire(key),
                    );
                }
                // The table add already supplies automatic width.
                if element == ElementKind::Table
                    && key == "width"
                    && value.as_text() == Some("auto")
                {
                    continue;
                }
                if !crate::format::docx::setters::replayable_property(&props, element, key, &value)
                {
                    dropped.push(key);
                    continue;
                }
                if element == ElementKind::Paragraph && key.starts_with("framePr.") {
                    self.docx_frames.current.push(crate::Key::wire(key), value);
                    continue;
                }
            }
            props.push(crate::Key::wire(key), value);
        }
        #[cfg(feature = "odt")]
        if self.format == FileFormat::Odt && element == ElementKind::Paragraph {
            odt::omitted(node, &mut props, &mut dropped, self);
        }
        for key in dropped {
            #[cfg(feature = "odt")]
            if self.format == FileFormat::Odt && key == "listStyle" {
                self.warnings.push(Error::new(Code::UnsupportedProperty, "dump cannot preserve the original list numbering. Replay may restart or omit the list.").with_property_wire(key));
                continue;
            }
            self.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump dropped a property of the {} at {}: its read form is not writable",
                        node.kind(),
                        node.positional_path()
                    ),
                )
                .with_property_wire(key),
            );
        }
        Ok(props)
    }

    /// `props` without the style references (`style`, `styleId`, `rStyle`)
    /// that name a style the replay target will not have, each reported.
    fn known_styles(
        &mut self,
        node: &Node<'_>,
        props: Props<'static>,
        styles: &[String],
    ) -> Props<'static> {
        let reference =
            |key: &str| matches!(key, "style" | "styleId" | "rStyle" | "markRPr.rStyle");
        if !props.iter().any(|(key, value)| {
            reference(key.as_str())
                && value
                    .as_text()
                    .is_some_and(|id| !styles.iter().any(|style| style == id))
        }) {
            return props;
        }
        let mut kept = Props::new();
        for (key, value) in props.iter() {
            let unknown = reference(key.as_str())
                && value
                    .as_text()
                    .is_some_and(|id| !styles.iter().any(|style| style == id));
            if unknown {
                self.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        format!(
                            "dump dropped a style reference of the {} at {}: the replay target has no such style",
                            node.kind(),
                            node.positional_path()
                        ),
                    )
                    .with_property_wire(key.as_str().to_owned()),
                );
            } else {
                kept.push(key.clone(), value.clone());
            }
        }
        kept
    }

    /// The properties `add` takes, and the remaining writable ones as the
    /// `set` that follows it.
    fn split(
        &mut self,
        node: &Node<'_>,
        element: ElementKind,
        exclude: &[&str],
    ) -> Result<(Props<'static>, Props<'static>)> {
        let before = self.warnings.len();
        let add = self.props(node, element, Command::Add, exclude)?;
        // These elements accept all writable properties on add.
        if matches!(self.format, FileFormat::Rtf | FileFormat::Odt)
            && matches!(element, ElementKind::Run | ElementKind::Paragraph)
            || self.format == FileFormat::Odt && element == ElementKind::Hyperlink
        {
            return Ok((add, Props::new()));
        }
        let middle = self.warnings.len();
        let set = self.props(node, element, Command::Set, exclude)?;
        // A read form dropped by both filters is reported once.
        let reported: Vec<Option<String>> = self.warnings[before..middle]
            .iter()
            .map(|warning| warning.property_wire().map(str::to_owned))
            .collect();
        let mut index = middle;
        while index < self.warnings.len() {
            let property = self.warnings[index].property_wire().map(str::to_owned);
            if reported.contains(&property) {
                self.warnings.remove(index);
            } else {
                index += 1;
            }
        }
        let mut rest = Props::new();
        for (key, value) in set.iter() {
            if add.get(crate::Key::wire(key.as_str())).is_none() {
                rest.push(key.clone(), value.clone());
            }
        }
        Ok((add, rest))
    }

    fn add(&mut self, parent: &str, kind: ElementKind, props: Props<'static>) {
        let mut item = BatchItem::new("add");
        item.parent = Some(Cow::Owned(parent.to_owned()));
        item.kind = Some(Cow::Borrowed(kind.as_str()));
        if !props.is_empty() {
            item.props = Some(props);
        }
        self.items.push(item);
    }

    fn set(&mut self, path: &str, props: Props<'static>) {
        if props.is_empty() {
            return;
        }
        let mut item = BatchItem::new("set");
        item.path = Some(Cow::Owned(path.to_owned()));
        item.props = Some(props);
        self.items.push(item);
    }

    fn remove(&mut self, path: &str) {
        let mut item = BatchItem::new("remove");
        item.path = Some(Cow::Owned(path.to_owned()));
        self.items.push(item);
    }
}

/// A node's children, each projected with its own format: some adapters
/// leave the format of a child the view lists at depth 0 unread (PPTX
/// slides), so the walk asks for one more level.
fn children<'n, 'f>(node: &'n Node<'f>) -> crate::node::Children<'n, 'f> {
    node.view_with(ViewOptions::DEFAULT.depth(2)).children()
}

fn text(node: &Node<'_>) -> Result<String> {
    Ok(node.view().text()?.map(Cow::into_owned).unwrap_or_default())
}

// ---------------------------------------------------------------------------
// Word processing: styles, body paragraphs, runs and tables.

/// What the format's write verbs can rebuild of a word-processing body.
struct Doc {
    #[cfg(feature = "docx")]
    blank_section: Option<litchi_docx::IndexedBlock>,
    /// Runs are added one by one (DOCX, ODT, RTF). Otherwise a paragraph is
    /// added with its text and its first run takes the run formatting
    /// (DOC).
    runs: bool,
    /// Paragraphs the created document's body already holds (DOC: one).
    existing: usize,
    /// The style ids a replay can reference: the created document's and
    /// the ones the dump adds.
    styles: Vec<String>,
    /// Whether a paragraph takes a `set` right after its `add` (RTF's
    /// created body has no literal source to splice into, so it does not).
    paragraph_sets: bool,
    /// Layout supplied by the blank DOC paragraph or a fresh RTF paragraph.
    paragraph_defaults: Props<'static>,
}

fn document(out: &mut Out, root: &Node<'_>, format: FileFormat) -> Result<()> {
    let blank = crate::create(format)?;
    #[cfg(feature = "docx")]
    let mut blank_section = None;
    let existing = match blank.get("/body") {
        Ok(body) => {
            let mut count = 0;
            for child in children(&body) {
                let child = child?;
                #[cfg(feature = "docx")]
                if child.kind() == ElementKind::Section
                    && let Some(node) = child.as_docx()
                {
                    blank_section = node.block()?;
                }
                if child.kind() == ElementKind::Paragraph {
                    count += 1;
                }
            }
            count
        },
        Err(_) => 0,
    };
    let mut doc = Doc {
        #[cfg(feature = "docx")]
        blank_section,
        // DOC replay needs whole paragraphs before layout. Adding runs
        // individually splits the text pieces and inherits adjacent formatting.
        runs: format != FileFormat::Doc
            && out
                .capabilities
                .element(ElementKind::Run)
                .is_some_and(|run| run.operations().add),
        existing,
        styles: Vec::new(),
        paragraph_sets: format != FileFormat::Rtf,
        paragraph_defaults: Props::new(),
    };
    if format == FileFormat::Doc {
        let paragraph = blank.get("/body/p[1]")?;
        doc.paragraph_defaults = out.props(
            &paragraph,
            ElementKind::Paragraph,
            Command::Set,
            paragraph_excluded(out),
        )?;
    } else if !doc.paragraph_sets {
        if let Ok(added) = blank.add("/body", crate::NewNode::wire("paragraph")) {
            let probe = added.file.get(&added.path)?;
            let excluded = paragraph_excluded(out);
            doc.paragraph_defaults = out.split(&probe, ElementKind::Paragraph, excluded)?.1;
        }
    }
    if let Ok(node) = blank.get("/styles") {
        for style in children(&node) {
            doc.styles.push(style_id(&style?)?);
        }
    }
    #[cfg(feature = "doc")]
    if let Node::Doc(source) = root {
        if out.doc_styles {
            doc_styles::emit(out, source, &mut doc.styles)?;
            out.doc_styles = out.items.len() > 1;
        } else {
            doc::warn(out, "dump skipped DOC styles at the batch item limit");
        }
    }
    let document_children = || {
        #[cfg(feature = "odt")]
        if let Node::Odt(node) = root {
            return node.dump_children();
        }
        children(root)
    };
    // Styles first, so the body's style references resolve on replay.
    for child in document_children() {
        let child = child?;
        if child.kind() == ElementKind::Styles {
            #[cfg(feature = "docx")]
            if let Node::Docx(node) = &child
                && out.docx_stories.as_ref().is_some_and(|s| s.has_styles())
            {
                node.document().imported_style_ids(&mut doc.styles)?;
                continue;
            }
            styles(out, &child, &mut doc.styles)?;
            #[cfg(feature = "docx")]
            if let (Node::Docx(node), File::Docx(blank)) = (&child, &blank) {
                out.docx_lists.keep(node, blank)?;
            }
        }
    }
    for child in document_children() {
        let child = child?;
        if child.kind() == ElementKind::Body {
            body(out, &child, "/body", &doc, format == FileFormat::Odt)?;
            #[cfg(feature = "rtf")]
            if let Node::Rtf(node) = &child {
                let file = node.file();
                if !rtf::compact(out, file) {
                    rtf::definitions::lists(out, file);
                    rtf::objects::append(out, file, "/body");
                    rtf::stories::append(out, file, &doc)?;
                }
                rtf::properties(out, root, file)?;
            }
        } else if format == FileFormat::Docx
            && matches!(child.kind(), ElementKind::Footnotes | ElementKind::Endnotes)
        {
            #[cfg(feature = "docx")]
            if out.docx_notes[usize::from(child.kind() == ElementKind::Endnotes)] {
                continue;
            }
            out.skip(&child);
        }
        #[cfg(feature = "doc")]
        if format == FileFormat::Doc
            && matches!(
                child.kind(),
                ElementKind::Header
                    | ElementKind::Footer
                    | ElementKind::Footnote
                    | ElementKind::Endnote
            )
        {
            doc::marks::story(out, &child, &doc)?;
        }
        // Other resources and stories (numbering, headers, notes,
        // comments) are not rebuilt; the created document has its own.
    }
    #[cfg(feature = "odt")]
    if format == FileFormat::Odt {
        odt::drawing::budget(out, &blank)?;
        odt::document_properties(out, root, &blank)?;
        odt::marks::finish(out);
        odt::blocks::finish(out, root, &doc)?;
    }
    Ok(())
}

/// The style definitions the created document lacks. Styles it already
/// has keep the created definitions: `set` cannot clear the properties the
/// source style leaves unset, so rewriting them would not reproduce the
/// source either.
fn styles(out: &mut Out, styles: &Node<'_>, defaults: &mut Vec<String>) -> Result<()> {
    #[cfg(feature = "rtf")]
    if let Node::Rtf(native) = styles {
        return rtf::definitions::styles(out, styles, native.file(), defaults);
    }
    // The flat batch has no style catalogue operation. ODT names are
    // family-scoped and may refer forward. Emit inherited formatting on
    // body nodes instead of replaying dangling or ambiguous references.
    if out.format == FileFormat::Odt {
        if children(styles).next().transpose()?.is_some() {
            out.skip(styles);
        }
        return Ok(());
    }
    let style_add = out
        .capabilities
        .element(ElementKind::Style)
        .is_some_and(|style| style.operations().add);
    if !style_add {
        return Ok(());
    }
    for style in children(styles) {
        let style = style?;
        if style.kind() != ElementKind::Style {
            continue;
        }
        let id = style_id(&style)?;
        if id.is_empty() {
            out.skip(&style);
        } else if !defaults.contains(&id) {
            let mut props = out.props(&style, ElementKind::Style, Command::Add, &[])?;
            if props.get(crate::Key::wire("name")).is_none() {
                // `add` names an unnamed style after its id, right after it.
                let mut named = Props::new();
                for (key, value) in props.iter() {
                    named.push(key.clone(), value.clone());
                    if key.as_str() == "id" {
                        named.push(crate::Key::wire("name"), id.clone());
                    }
                }
                props = named;
            }
            out.add("/styles", ElementKind::Style, props);
            defaults.push(id);
        }
    }
    Ok(())
}

fn style_id(style: &Node<'_>) -> Result<String> {
    Ok(style
        .view()
        .format()?
        .find(|prop| prop.key() == "id")
        .map(|prop| prop.to_string())
        .unwrap_or_default())
}

/// The properties of `node`, without those a DOCX paragraph only repeats from
/// its runs.
fn own_format<'n>(
    node: &'n Node<'_>,
    #[cfg(feature = "docx")] frames: &mut crate::format::docx::setters::frame::Dump,
) -> Result<crate::node::Format<'n>> {
    match node {
        #[cfg(feature = "docx")]
        Node::Docx(node) => node.dump_format(frames),
        _ => node.view().format(),
    }
}

/// Paragraph keys the dump does not write: the text (runs carry it) and
/// the two other spellings of the style reference (`styleId` carries it,
/// or `style` where the format has no `styleId`).
fn paragraph_excluded(out: &Out) -> &'static [&'static str] {
    if out.format == FileFormat::Odt {
        return &[
            "text",
            "pbdr.top",
            "pbdr.bottom",
            "pbdr.left",
            "pbdr.right",
            "fill",
            "shading.fill",
        ];
    }
    let has_id = out
        .capabilities
        .element(ElementKind::Paragraph)
        .and_then(|paragraph| paragraph.property(crate::Key::wire("styleId")))
        .is_some_and(|property| property.add() || property.set());
    if matches!(out.format, FileFormat::Doc | FileFormat::Rtf) {
        // The signed first-line indent already represents hanging indents.
        return &[
            "text",
            "style",
            "styleName",
            "numId",
            "numLevel",
            "listStyle",
            "start",
            "hangingIndent",
            "rtl",
        ];
    }
    if has_id {
        // `numId` and `numLevel` carry the list of a paragraph, and its runs
        // their own formatting.
        &[
            "text",
            "style",
            "styleName",
            "listStyle",
            "start",
            "font.latin",
            "font.ea",
            "font.cs",
            "font.asciiTheme",
            "font.hAnsiTheme",
            "font.eaTheme",
            "font.csTheme",
            "size.cs",
            "bold.cs",
            "italic.cs",
            "underline.color",
            "rStyle",
        ]
    } else {
        &[
            "text",
            "styleName",
            "numId",
            "numLevel",
            "listStyle",
            "start",
        ]
    }
}

fn doc_layout(key: &str) -> bool {
    if key.starts_with("pbdr.") {
        return true;
    }
    matches!(
        key,
        "align"
            | "styleId"
            | "indent"
            | "rightIndent"
            | "firstLineIndent"
            | "spaceBefore"
            | "spaceAfter"
            | "keepNext"
            | "keepLines"
            | "pageBreakBefore"
            | "outlineLvl"
            | "widowControl"
            | "contextualSpacing"
            | "spaceBeforeAuto"
            | "spaceAfterAuto"
            | "suppressLineNumbers"
            | "suppressAutoHyphens"
            | "kinsoku"
            | "wordWrap"
            | "overflowPunct"
            | "topLinePunct"
            | "autoSpaceDE"
            | "autoSpaceDN"
            | "mirrorIndents"
            | "suppressOverlap"
            | "direction"
            | "lineRule"
            | "lineSpacing"
            | "spaceBeforeLines"
            | "spaceAfterLines"
            | "firstLineChars"
            | "hangingChars"
            | "leftChars"
            | "rightChars"
            | "textAlignment"
            | "textboxTightWrap"
            | "shading.pattern"
            | "shading.fill"
            | "shading.color"
            | "tabs"
            | "snapToGrid"
            | "adjustRightInd"
            | "fill"
    )
}

fn body(out: &mut Out, body: &Node<'_>, path: &str, doc: &Doc, _lists: bool) -> Result<()> {
    #[cfg(feature = "odt")]
    let warnings = out.warnings.len();
    #[cfg(feature = "odt")]
    let mut native = false;
    #[cfg(feature = "odt")]
    let mut blocks = odt::blocks::Blocks::default();
    let first_item = out.items.len();
    let mut single_runs = std::collections::BTreeSet::new();
    let mut paragraphs = 0_usize;
    let mut tables = 0_usize;
    #[cfg(feature = "docx")]
    let mut warned_layout = false;
    #[cfg(feature = "odt")]
    if out.format == FileFormat::Odt {
        out.marks.contents = odt::toc::Plan::start(body, out.marks.cache, &mut out.warnings);
    }
    for child in children(body) {
        let child = child?;
        #[cfg(feature = "odt")]
        if let Some(plan) = &mut out.marks.contents
            && plan.block(&child, paragraphs, tables, &mut out.warnings)?
        {
            continue;
        }
        #[cfg(feature = "docx")]
        if let Some(stories) = &mut out.docx_stories
            && let Some(native) = child.as_docx()
            && let Some(block) = native.block()?
            && stories.take(block.position().get(), paragraphs + tables)
        {
            continue;
        }
        match child.kind() {
            ElementKind::Paragraph => {
                #[cfg(feature = "odt")]
                blocks.anchor(out, ElementKind::Paragraph);
                let paragraph_path = format!("{path}/p[{}]", paragraphs + 1);
                #[cfg(feature = "doc")]
                if let Node::Doc(node) = &child
                    && doc::marks::covers(out, node, &paragraph_path, paragraphs, &doc.styles)?
                {
                    continue;
                }
                paragraphs += 1;
                if paragraph(
                    out,
                    &child,
                    path,
                    &paragraph_path,
                    paragraphs <= doc.existing,
                    doc,
                )? {
                    single_runs.insert(paragraph_path);
                }
            },
            #[cfg(feature = "rtf")]
            ElementKind::Table if let Node::Rtf(node) = &child => rtf::table(out, node, path),
            #[cfg(feature = "doc")]
            ElementKind::Table if let Node::Doc(node) = &child => {
                out.doc_marks.tables.queue(node, paragraphs)
            },
            ElementKind::Table => {
                let before = out.items.len();
                table(out, &child, path, tables + 1, doc)?;
                #[cfg(feature = "odt")]
                if out.items.len() != before {
                    blocks.anchor(out, ElementKind::Table);
                }
                tables += usize::from(out.format != FileFormat::Docx || out.items.len() != before);
            },
            #[cfg(feature = "odt")]
            ElementKind::List | ElementKind::Section | ElementKind::Heading
                if out.format == FileFormat::Odt =>
            {
                if child.kind() == ElementKind::List && !_lists {
                    if !native {
                        out.skip(&child);
                    }
                } else {
                    blocks.body(out, &child, doc, &mut paragraphs, &mut tables)?;
                }
                native |= child.kind() == ElementKind::List;
            },
            // Avoid loading the section inventory or adding a replay
            // operation when the template already supplies this layout.
            ElementKind::Section => {
                #[cfg(feature = "docx")]
                if !warned_layout
                    && let Some(node) = child.as_docx()
                    && let Some(section) = node.block()?
                    && doc
                        .blank_section
                        .as_ref()
                        .is_none_or(|blank| blank.xml_bytes() != section.xml_bytes())
                    && [b"pgSz".as_slice(), b"pgMar", b"cols", b"docGrid"]
                        .iter()
                        .any(|name| memchr::memmem::find(section.xml_bytes(), name).is_some())
                {
                    out.warnings.push(Error::new(
                        Code::UnsupportedElement,
                        "the page layout of the final section is not replayed",
                    ));
                    warned_layout = true;
                }
            },
            _ => out.skip(&child),
        }
    }
    #[cfg(feature = "docx")]
    if let Some(stories) = &mut out.docx_stories {
        stories.take(usize::MAX, paragraphs + tables);
    }
    #[cfg(feature = "rtf")]
    if !out.rtf_tables.pending.is_empty() {
        rtf::order(out, first_item);
    }
    #[cfg(feature = "doc")]
    if out.format == FileFormat::Doc {
        // Identify the blank tail before deferred layout commands move
        // behind it. Each appended section creates one of those paragraphs.
        doc::marks::group_trailing_breaks(out);
    }
    if out.format == FileFormat::Doc
        && out.items[first_item..].iter().any(|item| {
            item.props
                .as_ref()
                .is_some_and(|props| props.iter().any(|(key, _)| doc_layout(key.as_str())))
        })
    {
        // New binary Word paragraphs inherit the preceding paragraph's
        // formatting. Create them from the blank template before setting
        // any layout, so absent indents and spacing stay absent on replay.
        group_doc_settings(out, first_item, paragraphs, &single_runs);
    }
    #[cfg(feature = "doc")]
    if out.format == FileFormat::Doc {
        doc::limit_run_settings(out);
    }
    #[cfg(feature = "odt")]
    if out.format == FileFormat::Odt {
        let start = (first_item, warnings);
        if let Some(lists) = odt::complete(out, start, _lists, native) {
            return self::body(out, body, path, doc, lists);
        }
    }
    #[cfg(feature = "odt")]
    if out.format == FileFormat::Odt {
        odt::blocks::compact(out, body, first_item, warnings)?;
    }
    Ok(())
}

/// Preserve wire order within each group. Layout must precede the first
/// text replacement (which can split its piece), and character overrides
/// must follow the text they format.
fn group_doc_settings(
    out: &mut Out,
    first: usize,
    paragraphs: usize,
    single_runs: &std::collections::BTreeSet<String>,
) {
    use litchi_core::selector::limits::MAX_ALTERNATIVES;

    let mut sets = out.items.split_off(first);
    let mut groups = std::collections::BTreeMap::new();
    let mut characters = std::collections::BTreeMap::new();
    for (index, item) in sets.iter().enumerate() {
        let (Some(props), Some(path)) = (&item.props, item.path.as_deref()) else {
            continue;
        };
        if let Some(paragraph) = path.strip_suffix("/r[1]") {
            if single_runs.contains(paragraph) {
                // Font names can contain the separators used by list
                // display. Compare the individual slots, including gaps.
                let signature = props
                    .iter()
                    .map(|(key, value)| {
                        let parts = match value {
                            PropValue::List(names) => names.to_vec(),
                            _ => vec![value.to_string()],
                        };
                        (key.as_str().to_owned(), parts)
                    })
                    .collect::<Vec<_>>();
                let (_, targets) = characters
                    .entry(signature)
                    .or_insert_with(|| (props.clone(), Vec::new()));
                let step = paragraph.trim_start_matches("/body/").to_owned();
                // These effects are writable only on a run. Address the
                // reconstructed run in every alternative of the selector.
                #[cfg(feature = "doc")]
                let step = if props
                    .iter()
                    .any(|(key, _)| crate::format::doc::run_effect_key(key.as_str()))
                {
                    format!("{step} > r[1]")
                } else {
                    step
                };
                targets.push((index, step));
            }
            continue;
        }
        // Keep style and layout together when the style influences defaults.
        if !props
            .iter()
            .all(|(key, _)| key == "text" || doc_layout(key.as_str()))
        {
            continue;
        }
        let layout = props.iter().filter(|(key, _)| doc_layout(key.as_str()));
        let signature = layout
            .clone()
            .map(|(key, value)| (key.as_str().to_owned(), value.to_string()))
            .collect::<Vec<_>>();
        if !signature.is_empty() {
            let (_, targets) = groups.entry(signature).or_insert_with(|| {
                let values = layout
                    .map(|(key, value)| (key.clone(), value.clone()))
                    .collect::<Props<'_>>();
                (values, Vec::new())
            });
            targets.push((index, path.trim_start_matches("/body/").to_owned()));
        }
    }
    // Both kinds of selector retain snapshots of the entire document.
    // Keep compact selectors only for small batches. Bound the sum of
    // paragraph counts across all such edits, including selector chunks.
    // Otherwise use one append run and one consecutive layout run.
    let character_edits = characters
        .values()
        .map(|(_, targets)| targets.len().div_ceil(MAX_ALTERNATIVES))
        .sum::<usize>();
    let layout_edits = groups
        .values()
        .filter(|(_, targets)| targets.len() > 1)
        .map(|(_, targets)| {
            if targets.len() == paragraphs {
                1
            } else {
                targets.len().div_ceil(MAX_ALTERNATIVES)
            }
        })
        .sum::<usize>();
    let edits = character_edits.saturating_add(layout_edits);
    let interleave = edits.saturating_mul(paragraphs) > MAX_ALTERNATIVES * MAX_ALTERNATIVES;
    for item in &mut sets {
        if item.command != "set"
            || (interleave
                && item
                    .path
                    .as_deref()
                    .and_then(|path| path.strip_suffix("/r[1]"))
                    .is_some_and(|path| path != "/body/p[1]" && single_runs.contains(path)))
        {
            out.items
                .push(std::mem::replace(item, BatchItem::new("set")));
        }
    }
    if interleave {
        characters.clear();
        groups.clear();
    }
    for (props, targets) in groups
        .into_values()
        .filter(|(_, targets)| targets.len() > 1)
    {
        if targets.len() == paragraphs {
            out.set("/body > p", props);
        } else {
            doc_selectors(out, &props, &targets);
        }
        for (index, _) in targets {
            let item = &mut sets[index];
            item.props = item.props.take().map(|props| {
                props
                    .into_iter()
                    .filter(|(key, _)| !doc_layout(key.as_str()))
                    .collect()
            });
        }
    }
    // Repeated overrides on a single run can address the whole paragraph.
    // Leave assignments that require a run path in their original form.
    characters.retain(|_, (_, targets)| targets.len() > 1);
    for (_, targets) in characters.values() {
        for (index, _) in targets {
            sets[*index].props = None;
        }
    }
    sets.sort_by_key(|item| {
        item.path
            .as_deref()
            .is_some_and(|path| path.ends_with("/r[1]"))
    });
    out.items.extend(
        sets.into_iter()
            .filter(|item| item.props.as_ref().is_some_and(|props| !props.is_empty())),
    );
    for (props, targets) in characters.into_values() {
        doc_selectors(out, &props, &targets);
    }
}

fn doc_selectors(out: &mut Out, props: &Props<'static>, targets: &[(usize, String)]) {
    for chunk in targets.chunks(litchi_core::selector::limits::MAX_ALTERNATIVES) {
        let selector = chunk
            .iter()
            .map(|(_, step)| step.as_str())
            .collect::<Vec<_>>()
            .join(", ");
        out.set(&format!("/body/{selector}"), props.clone());
    }
}

/// One paragraph: `add` under `parent` (or `set`, when the target already
/// holds it), the properties `add` cannot take as a `set`, then its
/// inline content.
fn paragraph(
    out: &mut Out,
    node: &Node<'_>,
    parent: &str,
    path: &str,
    existing: bool,
    doc: &Doc,
) -> Result<bool> {
    #[cfg(feature = "odt")]
    let first = out.items.len();
    #[cfg(feature = "odt")]
    if out.format == FileFormat::Odt
        && !existing
        && doc.runs
        && parent == "/body"
        && odt::plain_item(out, node)
    {
        return Ok(false);
    }
    let excluded = paragraph_excluded(out);
    // A plain DOCX paragraph has no formatting to split between add
    // and set.
    #[cfg(feature = "docx")]
    let (plain_docx, framed) = if let Node::Docx(docx) = node {
        let mut format = docx.dump_format(&mut out.docx_frames.read)?;
        if out.docx_frames.read.present {
            (false, Some(format))
        } else {
            (format.next().is_none(), None)
        }
    } else {
        (false, None)
    };
    #[cfg(not(feature = "docx"))]
    let (plain_docx, framed) = (false, None);
    let numbered = match node {
        #[cfg(feature = "rtf")]
        Node::Rtf(native) => {
            if !out.omitted_paragraph_properties
                && native.dump_loses_paragraph_properties(&doc.styles)
            {
                out.omitted_paragraph_properties = true;
                out.warnings.push(Error::new(Code::UnsupportedProperty,"dump omits RTF paragraph style references or formatting outside the replayable values").with_format(FileFormat::Rtf));
            }
            false
        },
        _ if out.format == FileFormat::Odt => false,
        #[cfg(feature = "doc")]
        Node::Doc(p) => {
            if let Some(binding) = p.list_binding()? {
                out.doc_lists.record(path, binding);
            }
            false
        },
        _ => false,
    };
    if numbered {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            format!(
                "dump dropped the list numbering of the {} at {}: numbering ids are native identities of the source",
                node.kind(),
                node.positional_path()
            ),
        ).with_property_wire("numId"));
    }
    #[cfg(feature = "doc")]
    let lead = out.doc_marks.lead.take();
    #[cfg(feature = "doc")]
    let marked = lead.as_ref().map(|lead| lead.text.clone());
    #[cfg(not(feature = "doc"))]
    let marked = None;
    let text = match marked {
        _ if doc.runs => None,
        Some(text) => Some(text),
        None => Some(text(node)?),
    }
    .filter(|text| !text.is_empty());
    // Only the blank template's actual values are redundant. In particular,
    // a zero-length indent is distinct from an absent indent. Keep overrides
    // if the paragraph will acquire a different style on replay.
    let settings = |out: &mut Out, props| {
        let props = out.known_styles(node, props, &doc.styles);
        #[cfg(feature = "doc")]
        let props = doc::marks::paragraph_end(out, path, props);
        if out.format != FileFormat::Doc || props.get(crate::Key::wire("styleId")).is_some() {
            return props;
        }
        // In RTL, an explicit logical left aligns at the right edge.
        // Omitting it would leave the blank template's physical left.
        let rtl = props
            .get(crate::Key::wire("direction"))
            .and_then(PropValue::as_text)
            == Some("rtl");
        props
            .into_iter()
            .filter(|(key, value)| {
                (rtl && key == "align")
                    || !doc_layout(key.as_str())
                    || doc.paragraph_defaults.get(key.clone()) != Some(value)
            })
            .collect()
    };
    if existing {
        let mut props =
            out.props_from(node, ElementKind::Paragraph, Command::Set, excluded, framed)?;
        #[cfg(feature = "odt")]
        if out.format == FileFormat::Odt {
            odt::marks::defer_break(out, node, path, &mut props);
        }
        props = settings(out, props);
        if let Some(text) = text {
            props.push(crate::Key::wire("text"), break_lines(&text));
        }
        out.set(path, props);
    } else {
        // Keep DOC insertion separate so replay can batch the plain text
        // before applying layout. Otherwise each add inherits the last PAPX.
        let (add, rest) = if plain_docx {
            (Props::new(), Props::new())
        } else if framed.is_some() {
            // DOCX accepts all direct paragraph settings on add. Reuse
            // the frame attributes parsed during the plain-text check.
            (
                out.props_from(node, ElementKind::Paragraph, Command::Add, excluded, framed)?,
                Props::new(),
            )
        } else if out.format == FileFormat::Doc {
            (
                Props::new(),
                out.props(node, ElementKind::Paragraph, Command::Set, excluded)?,
            )
        } else {
            out.split(node, ElementKind::Paragraph, excluded)?
        };
        let mut add = out.known_styles(node, add, &doc.styles);
        #[cfg(feature = "odt")]
        if out.format == FileFormat::Odt {
            odt::marks::defer_break(out, node, path, &mut add);
        }
        let rest = settings(out, rest);
        #[cfg(feature = "rtf")]
        if let Node::Rtf(native) = node {
            if parent == "/body"
                && !doc.styles.is_empty()
                && let Some(name) = node.view().style()?
                && doc.styles.iter().any(|n| n == &name)
            {
                add.push(crate::Key::wire("style"), name.into_owned());
            }
            rtf::number(out, native, &mut add);
        }
        if let Some(text) = text {
            add.push(crate::Key::wire("text"), break_lines(&text));
        }
        out.add(parent, ElementKind::Paragraph, add);
        if doc.paragraph_sets {
            out.set(path, rest);
        } else if rest != doc.paragraph_defaults {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!(
                    "dump dropped the paragraph formatting of the {} at {}: the format cannot set it on an added paragraph",
                    node.kind(),
                    node.positional_path()
                ),
            ));
        }
    }
    #[cfg(feature = "docx")]
    if out.format == FileFormat::Docx {
        embedded::paragraph(out, node, path);
        out.docx_frames.defer(path, existing);
    }
    if doc.runs {
        #[cfg(feature = "rtf")]
        let first_run = out.items.len();
        inlines(out, node, path, doc)?;
        #[cfg(feature = "rtf")]
        if let Node::Rtf(native) = node
            && parent == "/body"
        {
            rtf::objects::bookmarks::record(out, native, first_run);
        }
        #[cfg(feature = "odt")]
        if out.format == FileFormat::Odt
            && (existing
                || parent == "/body" && out.marks.packs()
                || node
                    .as_odt()
                    .and_then(|n| n.leaf())
                    .is_some_and(|n| n.is_numbered()))
        {
            odt::pack_text(out, first, existing);
        }
        #[cfg(feature = "odt")]
        if out.format == FileFormat::Odt && !existing && parent == "/body" {
            odt::values::record_plain(out, first, path);
        }
        Ok(false)
    } else {
        #[cfg(feature = "doc")]
        if let Some(lead) = lead {
            doc::marks::format(out, path, lead);
            return Ok(false);
        }
        #[cfg(feature = "doc")]
        return doc::runs::first(out, node, path, &doc.styles);
        #[cfg(not(feature = "doc"))]
        Ok(false)
    }
}

/// Emit inline content and report whether it accounts for the full text.
fn inlines(out: &mut Out, paragraph: &Node<'_>, path: &str, doc: &Doc) -> Result<bool> {
    #[cfg(feature = "odt")]
    if out.format == FileFormat::Odt && odt::single_text_run(out, paragraph, path)? {
        return Ok(true);
    }
    let mut any = false;
    let mut runs = 0_usize;
    let mut rebuilt = String::new();
    #[cfg(feature = "odt")]
    let first = out.items.len();
    #[cfg(feature = "odt")]
    let mut run_end = 0;
    #[cfg(feature = "odt")]
    let mut notes = [0usize; 2];
    for child in children(paragraph) {
        let child = child?;
        any = true;
        #[cfg(feature = "odt")]
        if child.kind() == ElementKind::Run
            && let Some(leaf) = child.as_odt().and_then(|run| run.leaf())
        {
            run_end = leaf.content_range().end;
        }
        match child.kind() {
            ElementKind::Hyperlink | ElementKind::Picture | ElementKind::Break
                if out.format == FileFormat::Rtf => {},
            kind @ (ElementKind::Run | ElementKind::Hyperlink) => {
                // A move source can have ordinary w:t runs. They must never
                // become live text when the checked block could not travel.
                #[cfg(feature = "docx")]
                if let Node::Docx(node) = &child
                    && node.as_run()?.is_some_and(litchi_docx::Run::is_removed)
                {
                    continue;
                }
                #[cfg_attr(not(feature = "odt"), allow(unused_mut))]
                let (mut add, rest) = out.split(&child, kind, &["text"])?;
                #[cfg(feature = "odt")]
                if kind == ElementKind::Hyperlink && out.format == FileFormat::Odt {
                    odt::marks::link(out, &child, &mut add, &doc.styles);
                }
                let mut add = out.known_styles(&child, add, &doc.styles);
                let rest = out.known_styles(&child, rest, &doc.styles);
                let text = text(&child)?;
                rebuilt.push_str(&text);
                #[cfg(feature = "odt")]
                if kind == ElementKind::Hyperlink
                    && out.format == FileFormat::Odt
                    && odt::plain_link(out, &child, path, &add, &text)
                {
                    runs += 1;
                    continue;
                }
                #[cfg(feature = "docx")]
                if kind == ElementKind::Run
                    && out.format == FileFormat::Docx
                    && docx::split_run(out, path, &text, &add, &rest, &mut runs)
                {
                    continue;
                }
                if !text.is_empty() {
                    // v2: a soft line break inside a run is `\v`.
                    add.push(crate::Key::wire("text"), break_lines(&text));
                }
                out.add(path, kind, add);
                if kind == ElementKind::Run {
                    runs += 1;
                    out.set(&format!("{path}/r[{runs}]"), rest);
                }
            },
            #[cfg(feature = "odt")]
            ElementKind::Frame if out.format == FileFormat::Odt => {
                odt::drawing::emit(out, &child, path)?
            },
            #[cfg(feature = "odt")]
            kind if out.format == FileFormat::Odt && odt::marks::is_mark(kind) => {
                odt::marks::mark(out, &child, path, run_end, doc, &mut notes)?;
            },
            #[cfg(feature = "docx")]
            ElementKind::Chart if out.format == FileFormat::Docx => {},
            // RTF tab children are stops already carried by the paragraph's tabs.
            ElementKind::Tab if out.format == FileFormat::Rtf => {},
            kind @ (ElementKind::Break | ElementKind::Tab) => {
                rebuilt.push_str(&text(&child)?);
                let props = out.props(&child, kind, Command::Add, &[])?;
                out.add(path, kind, props);
            },
            _ => out.skip(&child),
        }
    }
    #[cfg(feature = "docx")]
    docx::Breaks::note(out, paragraph, path, &rebuilt)?;
    if any
        && let content = text(paragraph)?
        && rebuilt != content
    {
        #[cfg(feature = "odt")]
        if out.format == FileFormat::Odt
            && odt::blocks::field_text(out, first, paragraph, path, &content)
        {
            return Ok(true);
        }
        // Text without a child node of its own (a field result, a content
        // control's runs) is not rebuilt.
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!(
                "dump skipped content of the {} at {} that has no node of its own",
                paragraph.kind(),
                paragraph.positional_path()
            ),
        ));
        return Ok(false);
    }
    if !any {
        // A format without run nodes keeps the paragraph's text itself.
        let text = text(paragraph)?;
        if !text.is_empty() {
            out.add(
                path,
                ElementKind::Run,
                Props::new().with(crate::Key::wire("text"), break_lines(&text)),
            );
        }
    }
    Ok(true)
}

fn table(out: &mut Out, table: &Node<'_>, parent: &str, index: usize, doc: &Doc) -> Result<()> {
    if !out
        .capabilities
        .element(ElementKind::Table)
        .is_some_and(|table| table.operations().add)
    {
        out.skip(table);
        return Ok(());
    }
    let mut rows: Vec<Node<'_>> = Vec::new();
    for child in children(table) {
        let child = child?;
        if child.kind() == ElementKind::Row {
            rows.push(child);
        } else {
            out.skip(&child);
        }
    }
    let mut cells: Vec<Vec<Node<'_>>> = Vec::with_capacity(rows.len());
    #[cfg(feature = "odt")]
    let mut merged_odt = false;
    for row in &rows {
        let mut row_cells = Vec::new();
        for cell in children(row) {
            let cell = cell?;
            if cell.kind() == ElementKind::Cell {
                #[cfg(feature = "odt")]
                if !merged_odt && out.format == FileFormat::Odt {
                    merged_odt = cell
                        .as_odt()
                        .and_then(|node| node.leaf())
                        .is_some_and(|n| n.kind() == litchi_odt::body::Kind::CoveredCell);
                }
                row_cells.push(cell);
            } else {
                out.skip(&cell);
            }
        }
        cells.push(row_cells);
    }
    let columns = cells.iter().map(Vec::len).max().unwrap_or(0);
    if rows.is_empty() || columns == 0 {
        out.skip(table);
        return Ok(());
    }
    let path = format!("{parent}/tbl[{index}]");
    let (mut add, rest) = out.split(
        table,
        ElementKind::Table,
        &["rows", "cols", "data", "colWidths"],
    )?;
    #[cfg(feature = "odt")]
    if let Some(odt) = table.as_odt() {
        // The empty document has no table styles. Paragraph style names
        // are not interchangeable with table style names.
        add = out.known_styles(table, add, &[]);
        if merged_odt {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump flattened merged cells and kept one copy of each repeated row or cell at {path}"),
            ));
        }
        if odt.leaf().is_some_and(|node| node.has_table_layout()) {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump omitted column, row or cell formatting at {path}"),
            ));
        }
    }
    add.push(
        crate::Key::wire("rows"),
        i64::try_from(rows.len()).unwrap_or(i64::MAX),
    );
    add.push(
        crate::Key::wire("cols"),
        i64::try_from(columns).unwrap_or(i64::MAX),
    );
    #[cfg(feature = "docx")]
    let grid = match table.as_docx() {
        Some(node) => docx::Tables::grid(out, node, index, rows.len(), columns)?,
        None => Vec::new(),
    };
    out.add(parent, ElementKind::Table, add);
    out.set(&path, rest);
    for (r, row_cells) in cells.iter().enumerate() {
        #[cfg(feature = "odt")]
        let mut skipped = 0usize;
        for (c, cell) in row_cells.iter().enumerate() {
            #[cfg(feature = "odt")]
            let c = if merged_odt && row_cells.len() < columns {
                let position = c + skipped;
                skipped = (skipped.saturating_add(odt::extra_columns(cell)))
                    .min(columns - row_cells.len());
                position
            } else {
                c
            };
            let cell_path = format!("{path}/tr[{}]/tc[{}]", r + 1, c + 1);
            #[cfg(feature = "odt")]
            let first_item = out.items.len();
            #[cfg(feature = "docx")]
            if let Some(docx) = cell.as_docx() {
                // The table add created this cell. Keep layout separate from
                // its paragraphs so no cell text replacement is needed.
                let width = grid
                    .get(c)
                    .copied()
                    .unwrap_or_else(|| (9360 / columns).max(1) as u32);
                docx::Tables::cell(out, docx, &cell_path, width)?;
            }
            #[cfg(feature = "odt")]
            let mut blocks = odt::blocks::Blocks::with_blank();
            let mut paragraphs = 0_usize;
            for child in children(cell) {
                let child = child?;
                #[cfg(feature = "odt")]
                if out.format == FileFormat::Odt {
                    blocks.block(out, &child, &cell_path, doc, 0)?;
                    continue;
                }
                if child.kind() != ElementKind::Paragraph {
                    out.skip(&child);
                    continue;
                }
                paragraphs += 1;
                let paragraph_path = format!("{cell_path}/p[{paragraphs}]");
                // The created cell holds one empty paragraph.
                paragraph(
                    out,
                    &child,
                    &cell_path,
                    &paragraph_path,
                    paragraphs == 1,
                    doc,
                )?;
            }
            #[cfg(feature = "odt")]
            if out.format == FileFormat::Odt {
                odt::values::collect(out, cell, &cell_path, merged_odt, first_item)?;
            }
        }
        // A repeated covered cell can make the stored row shorter than
        // the grid. ODT cannot remove the spare cells individually.
        #[cfg(feature = "odt")]
        if merged_odt {
            continue;
        }
        // A short row: the created table has a cell the source lacks.
        for c in (row_cells.len()..columns).rev() {
            out.remove(&format!("{path}/tr[{}]/tc[{}]", r + 1, c + 1));
        }
        #[cfg(feature = "docx")]
        if out.format == FileFormat::Docx {
            docx::Tables::row(out, &rows[r])?;
        }
    }
    Ok(())
}

// ---------------------------------------------------------------------------
// Workbooks: sheets, cells and row layout.

fn workbook(out: &mut Out, root: &Node<'_>, file: &File, format: FileFormat) -> Result<()> {
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    let workbook_start = out.items.len();
    #[cfg(feature = "xlsx")]
    let mut bars = data_bars::Bars::default();
    #[cfg(feature = "xlsx")]
    let mut sorted = false;
    #[cfg(feature = "xlsx")]
    let mut tables = xlsx_tables::Tables::default();
    #[cfg(feature = "xlsx")]
    let mut extras = xlsx::Sheets::default();
    #[cfg(feature = "xlsx")]
    let mut pivots = pivots::Pivots::default();
    // XLS sets a cell's formatting apart from its value or formula.
    let separate = format == FileFormat::Xls;
    #[cfg(feature = "xlsb")]
    if let File::Xlsb(book) = file {
        out.xlsb_formulas.has_names = book.defined_names().is_ok_and(|names| !names.is_empty());
    }
    #[cfg(feature = "xlsb")]
    if let Node::Xlsb(book) = root
        && book.dump_omits_vba()?
    {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skips the VBA project. Edit a copy of the workbook to preserve it",
        ));
    }
    let mut sheets = 0_usize;
    #[cfg(feature = "xls")]
    let mut blank_sheet = None;
    #[cfg(feature = "xls")]
    let mut sheet_settings = Vec::new();
    #[cfg(feature = "xls")]
    let mut filters = Vec::new();
    #[cfg(feature = "xls")]
    let mut layout = sheet::XlsLayout::default();
    #[cfg(feature = "ods")]
    let mut bands = ods::Layout::default();
    let mut hidden = Vec::new();
    for child in children(root) {
        let child = child?;
        if child.kind() != ElementKind::Sheet {
            out.skip(&child);
            continue;
        }
        sheets += 1;
        // XLS replays tab color with the other sheet settings. Renames use
        // the tab editor and must remain separate, including on the first tab.
        let exclude: &[&str] = if separate {
            &["hidden", "tabColor", "autoFilter"]
        } else {
            &["hidden"]
        };
        #[cfg(feature = "xlsx")]
        let (props, sort) = if format == FileFormat::Xlsx {
            let mut view = child.view().format()?;
            let sort = view.take_xlsx_sort();
            extras.layout(&child, sheets, &view);
            let all = out.props_from(
                &child,
                ElementKind::Sheet,
                Command::Set,
                exclude,
                Some(view),
            )?;
            (extras.split(sheets, all, &mut hidden), sort)
        } else {
            (
                out.props(&child, ElementKind::Sheet, Command::Add, exclude)?,
                None,
            )
        };
        #[cfg(not(feature = "xlsx"))]
        let props = out.props(&child, ElementKind::Sheet, Command::Add, exclude)?;
        if sheets == 1 {
            // The created workbook has its first sheet already.
            out.set("/sheet[1]", props);
        } else {
            out.add("/", ElementKind::Sheet, props);
        }
        #[cfg(feature = "xlsx")]
        if let Some(sort) = sort {
            sorted |= sorts::emit(out, sheets, sort);
        }
        if !separate && format != FileFormat::Xlsx && sheet_hidden(&child)? {
            hidden.push((sheets, Props::new().with(crate::Key::wire("hidden"), true)));
        }
        #[cfg(feature = "xls")]
        if let Some(node) = child.as_xls() {
            layout.emit(out, node, sheets)?;
        }
        #[cfg(feature = "ods")]
        if let Some(node) = child.as_ods() {
            bands.collect(out, node, sheets);
        }
        #[cfg(any(feature = "xlsx", feature = "xlsb", feature = "ods"))]
        charts::warn_skipped(out, &child, sheets);
        sheet(out, &child, sheets, separate)?;
        #[cfg(feature = "xlsb")]
        if let Node::Xlsb(node) = &child {
            for list in node.dump_merges()? {
                out.set(
                    &format!("/sheet[{sheets}]"),
                    Props::new().with(crate::Key::wire("merge"), list),
                );
            }
        }
        #[cfg(feature = "xlsx")]
        {
            extras.grid(&child, sheets, out, &mut bars);
            tables.collect(&child, sheets, out);
            pivots.collect(&child, sheets);
        }
        #[cfg(feature = "xls")]
        if let Some(node) = child.as_xls() {
            layout.after_cells(out, node, sheets);
            let path = format!("/sheet[{sheets}]");
            let mut props = Props::new();
            let (projection, damaged) = node.dump_sheet_props()?;
            if damaged {
                out.skip_sheet_format(sheets, "unreadable XLS header or footer");
            }
            for (key, value) in out.props_from(
                &child,
                ElementKind::Sheet,
                Command::Set,
                &["name", "hidden"],
                Some(projection),
            )? {
                if key.as_str() == "autoFilter" {
                    filters.push((sheets, value));
                } else if key.as_str() == "visibility" {
                    hidden.push((sheets, Props::new().with(key, value)));
                } else {
                    props.push(key, value);
                }
            }
            let width = crate::Key::wire("defaultColWidth");
            let needs_width = layout.needs_default_width || props.get(width.clone()).is_some();
            let settings = crate::format::xls::write::dump_sheet_settings(
                &mut blank_sheet,
                props,
                &path,
                &mut out.warnings,
            )?;
            if needs_width && settings.get(width).is_none() {
                out.xls_runs.widths.omit(sheets);
            }
            if !settings.is_empty() {
                sheet_settings.push((path, settings));
            }
        }
    }
    #[cfg(feature = "xls")]
    layout.after_sheets(out);
    if format == FileFormat::Xlsx {
        for link in file.query("hyperlink")? {
            let link = link?;
            let path = link.positional_path().to_string();
            if let Some((sheet, _)) = path.rsplit_once('/') {
                let props = out.props(&link, ElementKind::Hyperlink, Command::Add, &[])?;
                #[cfg(feature = "xlsx")]
                if props
                    .get(crate::Key::wire("url"))
                    .and_then(PropValue::as_text)
                    .is_some_and(|url| {
                        crate::format::workbook::links::target("url", url, format).is_err()
                    })
                {
                    if let Some(index) = sheet
                        .strip_prefix("/sheet[")
                        .and_then(|s| s.strip_suffix(']'))
                        .and_then(|s| s.parse().ok())
                    {
                        extras.omit_link(index, &path);
                    }
                    continue;
                }
                out.add(sheet, ElementKind::Hyperlink, props);
            }
        }
    }
    if format == FileFormat::Ods && sheets > 0 && hidden.len() == sheets {
        hidden.pop();
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump left one ODS sheet visible for replay",
            )
            .with_property_wire("hidden"),
        );
    }
    for (index, props) in hidden {
        out.set(&format!("/sheet[{index}]"), props);
    }
    #[cfg(feature = "ods")]
    bands.finish(out, sheets);
    #[cfg(feature = "ods")]
    if let File::Ods(book) = file {
        ods::extras(out, book);
    }
    #[cfg(feature = "xlsb")]
    if format == FileFormat::Xlsb {
        let locks = xlsb_settings(out, root, workbook_start)?;
        if let File::Xlsb(book) = file {
            // Unreadable names must not stop a dump that has no use for them.
            let names = book.defined_names().unwrap_or_default();
            omissions::names(out, &mut names.iter().map(String::as_str));
        }
        std::mem::take(&mut out.xlsb_styles).emit(out);
        std::mem::take(&mut out.charts).emit(out, usize::from(!locks.is_empty()));
        out.set("/", locks);
    }
    #[cfg(feature = "xls")]
    if let File::Xls(book) = file {
        let source = if book.owner().is_source_backed() {
            book.retained_source_len()
        } else {
            book.owner().reader_ref()?.get_ref().get_ref().len()
        };
        omissions::xls(out, book, sheets, &sheet_settings);
        xls::workbook(out, root, sheet_settings, source, layout, book, sheets)?;
        let filters = xls::filters::emit(out, book, filters, source);
        xls::names::emit(out, book, source);
        xls::tables::emit(out, book, source, &filters);
        xls::widths::emit(out, book, source)?;
        std::mem::take(&mut out.xls_runs.colors).emit(out, source);
    }
    // firstSheet is a catalog position. Emit it only after creating
    // all tabs, and keep workbook assignments separate from metadata.
    #[cfg(feature = "xlsx")]
    if format == FileFormat::Xlsx {
        let mut settings = Props::new();
        let workbook = root.as_xlsx().ok_or_else(|| refused(file))?;
        let (properties, palette) = workbook.workbook_dump_props()?;
        let mut theme = Props::new();
        if out.xlsx_core {
            extras.names(out, workbook);
            extras.titles(workbook);
        } else {
            extras.titles(workbook);
            extras.names(out, workbook);
        }
        let mut calculation = Props::new();
        let defaults = litchi_xlsx::calculation_properties::Properties::new();
        for prop in properties {
            let key = prop.key();
            if crate::format::xlsx::WORKBOOK_WRITE_TABLE
                .lookup(key)
                .is_none()
            {
                continue;
            }
            let value = match prop.value() {
                Value::Int(n) if key == "firstSheet" && (*n < 0 || *n as usize >= sheets) => {
                    out.warnings.push(
                        Error::new(
                            Code::UnsupportedProperty,
                            "dump skipped a firstSheet outside the sheet catalog",
                        )
                        .with_property_wire("firstSheet"),
                    );
                    continue;
                },
                Value::Int(n) => PropValue::Int(*n),
                Value::Bool(b) => PropValue::Bool(*b),
                _ => PropValue::Text(Cow::Owned(prop.to_string())),
            };
            let implicit = match (key, prop.value()) {
                ("calc.iterate", Value::Bool(v)) => *v == defaults.iterative_calculation(),
                ("calc.iterateCount", Value::Int(v)) => *v == i64::from(defaults.iteration_count()),
                ("calc.iterateDelta", Value::Number(v)) => *v == defaults.iteration_delta(),
                ("calc.fullPrecision", Value::Bool(v)) => *v == defaults.full_precision(),
                _ => false,
            };
            if implicit {
                continue;
            }
            if key.starts_with("theme.") {
                theme.push(crate::Key::wire(key), value);
                continue;
            }
            if key.starts_with("calc.") {
                calculation.push(crate::Key::wire(key), value);
                continue;
            }
            settings.push(crate::Key::wire(key), value);
        }
        if palette {
            extras.theme(theme);
        }
        if let Some(warning) = crate::format::xlsx::write::dump::plan_calculation(
            &mut out.items,
            workbook_start,
            &mut settings,
            calculation,
        ) {
            out.warnings.push(warning);
        }
        out.set("/", settings);
        if out.xlsx_core {
            std::mem::take(&mut bars).emit_core(out);
            std::mem::take(&mut tables).emit_core(out);
        }
        if sorted {
            sorts::check_limit(out);
        }
        // A workbook without slicers uses the original grid replay.
        // Controls follow the complete worksheet plan and its charts.
        extras.omit_pivot_merges(&pivots.ordinary(out, file));
        let (room, formats) =
            extras.finish(out, workbook, pivots.has_controls(), tables, bars, &|| {
                let mut core = Out::new(format);
                core.xlsx_core = true;
                core.items.push(meta());
                self::workbook(&mut core, root, file, format).ok()?;
                Some(core)
            });
        let growth = if out.xlsx_core {
            0
        } else {
            std::mem::take(&mut out.charts).emit(out, 0);
            pivots.emit(out, file, room)
        };
        let arrays = !out.arrays.is_empty() && xlsx::arrays::finish(out, file);
        if !out.xlsx_core {
            xlsx::Drawings::emit_attachments(out);
        }
        if arrays {
            formats.keep_array_results(out);
        } else if !out.xlsx_core {
            formats.apply(out, growth, false);
        }
    }
    Ok(())
}

#[cfg(feature = "xlsb")]
fn xlsb_settings(out: &mut Out, root: &Node<'_>, start: usize) -> Result<Props<'static>> {
    use litchi_xlsb::calc::{Opts, Props as Calculation};
    let defaults = Calculation::default();
    let mut settings = Props::new();
    // A locked structure takes no more sheets, so the locks come last.
    let mut locks = Props::new();
    for prop in root.view().format()? {
        let key = prop.key();
        let Some((_, entry)) = crate::format::xlsb::WORKBOOK_TABLE.lookup(key) else {
            continue;
        };
        if key.starts_with("theme.") {
            // A new workbook has the default theme.
            let slot = crate::format::workbook::settings::THEME_PROPS
                .iter()
                .position(|spec| spec.name == key);
            if slot.and_then(|slot| xlsb::THEME.get(slot)) == Some(&prop.to_string().as_str()) {
                continue;
            }
        }
        let value = match (key, prop.value()) {
            ("calc.mode", Value::Token("auto")) => continue,
            ("calc.iterate", Value::Bool(v)) if *v == defaults.has(Opts::ITERATE) => continue,
            ("calc.fullPrecision", Value::Bool(v)) if *v == defaults.has(Opts::FULL_PRECISION) => {
                continue;
            },
            ("calc.iterateCount", Value::Int(n)) if *n == i64::from(defaults.iters()) => continue,
            ("calc.iterateDelta", Value::Number(v)) if *v == defaults.delta().get() => continue,
            (_, Value::Bool(v)) => PropValue::Bool(*v),
            (_, Value::Int(n)) => PropValue::Int(*n),
            (_, Value::Number(v)) => PropValue::Number(*v),
            _ => PropValue::Text(Cow::Owned(prop.to_string())),
        };
        // The reader admits iteration counts and deltas outside the setter's domain.
        if entry
            .prepare(crate::registry::Operation::Set, &value, |_, _| Ok(()))
            .is_err()
        {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!("dump skipped {key} outside the XLSB write range"),
                )
                .with_property_wire(key),
            );
            continue;
        }
        match key {
            "workbook.lockStructure" | "workbook.lockWindows" => &mut locks,
            _ => &mut settings,
        }
        .push(crate::Key::wire(key), value);
    }
    if !settings.is_empty() {
        if out.items.len() >= crate::transaction::SemanticLimits::default().max_operations() {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                "dump skipped XLSB workbook settings at the batch item limit",
            ));
        } else {
            // Apply the settings to the empty workbook, before replay grows the sheets.
            let mut item = BatchItem::new("set");
            item.path = Some("/".into());
            item.props = Some(settings);
            out.items.insert(start, item);
        }
    }
    Ok(locks)
}

fn sheet_hidden(child: &Node<'_>) -> Result<bool> {
    #[cfg(feature = "ods")]
    if let Some(node) = child.as_ods() {
        return node.dump_hidden();
    }
    #[cfg(feature = "xlsb")]
    if let Node::Xlsb(sheet) = child {
        return Ok(sheet
            .props_for(Some("hidden"))?
            .any(|p| p.key() == "hidden" && matches!(p.value(), Value::Bool(true))));
    }
    #[cfg(feature = "xlsx")]
    if let Some(node) = child.as_xlsx() {
        return node.dump_hidden();
    }
    Ok(child
        .view()
        .format()?
        .any(|prop| prop.key() == "hidden" && matches!(prop.value(), Value::Bool(true))))
}

fn sheet(out: &mut Out, sheet: &Node<'_>, index: usize, separate: bool) -> Result<()> {
    #[cfg(feature = "xlsb")]
    if let Node::Xlsb(node) = sheet
        && node.dump_omits_tables()
    {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped XLSB tables on /sheet[{index}]"),
        ));
    }
    #[cfg(feature = "xlsb")]
    let (xlsb_sparklines, xlsb_layout) = match sheet {
        Node::Xlsb(node) => node.dump_omissions()?,
        _ => (false, false),
    };
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    if match sheet {
        #[cfg(feature = "xlsx")]
        Node::Xlsx(node) => node.dump_omits_sparklines(),
        #[cfg(feature = "xlsb")]
        Node::Xlsb(_) => xlsb_sparklines,
        _ => false,
    } {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped sparklines on /sheet[{index}]"),
        ));
    }
    // A source style name need not exist on a fresh workbook. A set per
    // row would also split the consecutive cell writes into separate edits.
    #[cfg(feature = "ods")]
    if let Some(node) = sheet.as_ods()
        && let Some(skipped) = node.omitted_sheet_properties()?
    {
        out.skip_sheet_format(index, skipped);
    }
    #[cfg(feature = "ods")]
    if let Some(node) = sheet.as_ods()
        && node.dump_omits_runs()
    {
        out.skip_sheet_format(index, "ODS rich text formatting");
    }
    #[cfg(feature = "xlsb")]
    if xlsb_layout {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            format!("dump skipped XLSB row and column layout on /sheet[{index}]"),
        ));
    }
    sheet::rows_and_cells(out, sheet, index, separate)?;
    #[cfg(any(feature = "ods", feature = "xlsx"))]
    if std::mem::take(&mut out.omitted_date_types) {
        out.skip_sheet_format(
            index,
            if out.format == FileFormat::Xlsx {
                "XLSX date types that Excel cannot read, keeping their text"
            } else {
                "ODS date or time types that cannot be restored from the displayed text"
            },
        );
    }
    #[cfg(feature = "xlsx")]
    if std::mem::take(&mut out.omitted_arrays) {
        out.skip_sheet_format(
            index,
            "XLSX array or data table formulas, retaining available cached values",
        );
    }
    #[cfg(feature = "xlsb")]
    if let Node::Xlsb(node) = sheet
        && node.dump_omits_pivots()
    {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped XLSB pivot tables on /sheet[{index}]"),
        ));
    }
    #[cfg(feature = "xlsb")]
    if out.format == FileFormat::Xlsb {
        out.xlsb_styles
            .end_sheet(index, &mut out.items, &mut out.warnings);
    }
    #[cfg(feature = "xls")]
    if std::mem::take(&mut out.xls_runs.skipped) {
        out.skip_sheet_format(index, "XLS rich text with unavailable fonts or colors");
    }
    // A formatting item per cell would split consecutive values into
    // separate workbook commits and could exhaust the replay budget.
    #[cfg(any(feature = "ods", feature = "xls"))]
    if std::mem::take(&mut out.omitted_cell_styles) {
        let omitted = if out.format == FileFormat::Xls {
            "XLS text rotation, reading order, diagonals and border colors"
        } else {
            "extended ODS cell formatting"
        };
        out.skip_sheet_format(index, omitted);
    }
    Ok(())
}

/// The last step of a node's positional path (`A1`, `row[3]`).
fn last_step(node: &Node<'_>) -> String {
    let path = node.positional_path().to_string();
    path.rsplit('/').next().unwrap_or_default().to_owned()
}

type CellProperties = (Option<String>, Option<String>, Props<'static>);

fn cell_properties(out: &mut Out, cell: &Node<'_>, _path: &str) -> Result<CellProperties> {
    // Writing display would set a hyperlink's display text. The cell value
    // and format assignments already reproduce the formatted value.
    const EXCLUDE: &[&str] = &[
        "value", "formula", "type", "clear", "display", "link", "tooltip",
    ];
    #[cfg(feature = "xls")]
    if let Some(node) = cell.as_xls() {
        let source = node.dump_cell()?;
        let xf = source.dump_run_xf();
        let (kind, formula, mut props) = if xf.is_some() && xf == out.xls_runs.xf {
            (None, None, out.xls_runs.props.clone())
        } else {
            let warnings = out.warnings.len();
            let (kind, formula, builtin) = source.dump_content();
            if formula.is_some() && !source.standalone_formula() {
                out.xls_runs.formulas = true;
            }
            let format = source.dump_format(&mut out.omitted_cell_styles);
            let mut props =
                out.props_from(cell, ElementKind::Cell, Command::Set, EXCLUDE, Some(format))?;
            if let Some(code) = builtin {
                props.push(crate::Key::wire("numberformat"), code);
            }
            source.dump_font(&mut props, &mut out.warnings, _path);
            out.xls_runs.colors.collect(_path, &mut props, xf.is_some());
            if xf.is_some() {
                out.xls_runs.fonts.properties.clear();
                out.xls_runs.xf = xf.filter(|_| warnings == out.warnings.len());
                out.xls_runs.props = props.clone();
            }
            (kind, formula, props)
        };
        if xf.is_some() {
            if let Some(json) = source.dump_runs(&mut out.xls_runs.fonts) {
                if props.len() == 1
                    && props.get(crate::Key::wire("quotePrefix")).is_some()
                    && let Some((col, row)) = node.cell()
                {
                    out.prefixes.record(col, row);
                    props = Props::new();
                }
                out.xls_runs.present = true;
                if props.is_empty() {
                    // A run array is the entire assignment in this case.
                    props = Props::with_capacity(1);
                }
                props.push(crate::Key::wire("runs"), json);
            } else {
                out.xls_runs.skipped = true;
            }
        }
        return Ok((kind, formula, props));
    }
    let (kind, formula) = cell_content(out, cell)?;
    // The list of the sheet follows its cells, because a merge and content
    // of a cell it covers cannot be one assignment.
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    const EXCLUDE_MERGES: &[&str] = &[
        "value",
        "formula",
        "arrayformula",
        "type",
        "clear",
        "display",
        "link",
        "tooltip",
        "merge",
    ];
    let exclude = match cell {
        #[cfg(feature = "xlsb")]
        Node::Xlsb(_) => EXCLUDE_MERGES,
        #[cfg(feature = "xlsx")]
        Node::Xlsx(_) => EXCLUDE_MERGES,
        _ => EXCLUDE,
    };
    #[cfg(feature = "xlsx")]
    if let Some(node) = cell.as_xlsx() {
        let props = out.props_from(
            cell,
            ElementKind::Cell,
            Command::Set,
            exclude,
            Some(node.dump_format()?),
        )?;
        return Ok((kind, formula, props));
    }
    let props = out.props(cell, ElementKind::Cell, Command::Set, exclude)?;
    Ok((kind, formula, props))
}

fn cell_content(_out: &mut Out, cell: &Node<'_>) -> Result<(Option<String>, Option<String>)> {
    #[cfg(feature = "ods")]
    if let Some(node) = cell.as_ods() {
        return Ok(node.dump_content());
    }
    #[cfg(feature = "xlsx")]
    if let Some(node) = cell.as_xlsx() {
        let mut omitted = false;
        let content = node.dump_content(&mut omitted, _out.xlsx_core)?;
        if omitted {
            if let Some(array) = node.dump_array()? {
                _out.arrays.push(array);
            } else {
                _out.omitted_arrays = true;
            }
        }
        return Ok(content);
    }
    let mut kind = None;
    let mut formula = None;
    for prop in cell.view().format()? {
        match prop.key() {
            "type" => kind = Some(prop.to_string()),
            "formula" => formula = Some(prop.to_string()),
            _ => {},
        }
    }
    Ok((kind, formula))
}

fn cell_item(out: &mut Out, cell: &Node<'_>, sheet: usize, separate: bool) -> Result<()> {
    let path = format!("/sheet[{sheet}]/{}", last_step(cell));
    let (kind, formula, mut props) = cell_properties(out, cell, &path)?;
    if props
        .get(crate::Key::wire("numberformat"))
        .and_then(PropValue::as_text)
        .is_some_and(|format| format.eq_ignore_ascii_case("General"))
    {
        // The default format reads back as no format at all.
        props = props
            .iter()
            .filter(|(key, _)| key.as_str() != "numberformat")
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect();
    }
    #[cfg(feature = "xls")]
    if separate && props.get(crate::Key::wire("runs")).is_some() {
        out.set(&path, props);
        return Ok(());
    }
    let text = text(cell)?;
    let mut content = Props::new();
    #[cfg(feature = "xlsb")]
    let xlsb_runs = match cell {
        Node::Xlsb(node) if !text.is_empty() && kind.as_deref() == Some("SharedString") => {
            node.dump_runs()?
        },
        _ => None,
    };
    #[cfg(not(feature = "xlsb"))]
    let xlsb_runs: Option<String> = None;
    #[cfg(feature="xlsx")]
    let formula=formula.filter(|f|{
        if out.format!=FileFormat::Xlsx || !crate::format::xlsx::write::dump::external(f){return true;}
        if out.external_sheet!=sheet{
            out.external_sheet=sheet;
            out.warnings.push(Error::new(Code::UnsupportedProperty,format!("dump skipped external workbook formulas starting at {path}, keeping cached values where available")));
        }
        false
    });
    #[cfg(feature = "xlsb")]
    let formula =
        formula.filter(|f| out.format != FileFormat::Xlsb || xlsb::replayable(out, sheet, f));
    if let Some(formula) = formula.filter(|formula| !formula.is_empty()) {
        content.push(crate::Key::wire("formula"), formula);
    } else if let Some(runs) = xlsb_runs {
        content.push(crate::Key::wire("runs"), runs);
    } else if !text.is_empty() || {
        #[cfg(feature = "xlsx")]
        {
            out.format == FileFormat::Xlsx
                && !out.xlsx_core
                && matches!(kind.as_deref(), Some("String" | "SharedString"))
        }
        #[cfg(not(feature = "xlsx"))]
        {
            false
        }
    } {
        #[cfg(feature = "xlsx")]
        if out.format == FileFormat::Xlsx {
            if out.xlsx_core {
                if kind.as_deref() == Some("Error") {
                    content.push(crate::Key::wire("type"), "error");
                }
            } else if kind.as_deref() == Some("Date")
                && litchi_xlsx::Value::date(text.as_str()).is_err()
            {
                out.omitted_date_types = true;
            } else {
                xlsx::cached_type(&mut content, kind.as_deref(), &text);
            }
        }
        #[cfg(feature = "ods")]
        if matches!(kind.as_deref(), Some("Date" | "Time"))
            && let Some(node) = cell.as_ods()
        {
            if node.dump_date(&text) {
                content.push(crate::Key::wire("type"), "date");
            } else {
                out.omitted_date_types = true;
            }
        }
        #[cfg(feature = "xlsb")]
        if matches!(cell, Node::Xlsb(_)) && kind.as_deref() == Some("Error") {
            content.push(crate::Key::wire("type"), "error");
        }
        let value = match kind.as_deref() {
            Some("Date") if separate => text
                .parse::<f64>()
                .map_or_else(|_| PropValue::from(text.clone()), PropValue::Number),
            Some("Number" | "number" | "float" | "currency" | "percentage") => text
                .parse::<f64>()
                .map_or_else(|_| PropValue::from(text.clone()), PropValue::Number),
            Some("Boolean" | "boolean" | "Bool") => match text.as_str() {
                "TRUE" | "true" | "1" => PropValue::Bool(true),
                "FALSE" | "false" | "0" => PropValue::Bool(false),
                _ => PropValue::from(text.clone()),
            },
            _ => PropValue::from(text),
        };
        content.push(crate::Key::wire("value"), value);
    }
    if separate {
        if content.is_empty() && !props.is_empty() {
            // A formatting-only BIFF8 Blank needs a physical record before
            // the following font or number format assignment.
            content.push(crate::Key::wire("value"), PropValue::Null);
        }
        out.set(&path, content);
        #[cfg(feature = "xls")]
        if props.len() == 1
            && props.get(crate::Key::wire("quotePrefix")).is_some()
            && let Some((col, row)) = cell.as_xls().and_then(|node| node.cell())
        {
            out.prefixes.record(col, row);
            return Ok(());
        }
        out.set(&path, props);
    } else {
        #[cfg(feature = "xlsb")]
        if !props.is_empty()
            && let Node::Xlsb(node) = cell
            && let Some(at) = node.cell()
        {
            out.xlsb_styles
                .defer(sheet, at, !content.is_empty(), &mut props, &mut out.items);
        }
        for (key, value) in content.iter() {
            props.push(key.clone(), value.clone());
        }
        out.set(&path, props);
    }
    Ok(())
}

/// `text` with its line breaks as U+000B, the form that commands take.
#[inline(never)]
pub(crate) fn break_lines(text: &str) -> String {
    text.replace('\n', "\u{b}")
}
