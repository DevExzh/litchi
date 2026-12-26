//! Serializes the neutral model as a SpreadsheetML (XLSX) package.

use std::collections::{BTreeMap, HashMap};
use std::fmt::Write as _;
use std::io::Write;

use super::formula::{Expr, text};
use super::model::{
    Border, Cell, Color, Fill, Font, FormulaKind, Line, LineStyle, NameScope, Pane, Pattern,
    RichText, Script, Sheet, SheetKind, Styles, Underline, VAlign, Value, Visibility, Workbook, Xf,
};
use super::objects::PhoneticFormat;
use super::opc::{self, PartSpec, Rel, escape};
use crate::style::cell_format::Scheme;

const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HEADER: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

const CT_WORKBOOK: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const CT_WORKSHEET: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const CT_STYLES: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
const CT_SST: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
const CT_EXTERNAL_LINK: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
const CT_COMMENTS: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const CT_VML: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";

/// Limits applied while authoring one workbook.
#[derive(Debug, Clone, Copy)]
#[non_exhaustive]
pub struct Options {
    /// Aggregate XML attribute budget; by default
    /// [`crate::XML_ATTRIBUTE_CEILING`].
    pub max_xml_attributes: usize,
}

impl Default for Options {
    fn default() -> Self {
        Self::new()
    }
}

impl Options {
    /// The default authoring limits.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            max_xml_attributes: crate::XML_ATTRIBUTE_CEILING,
        }
    }

    /// Sets the aggregate XML attribute budget.
    #[must_use]
    pub const fn max_xml_attributes(mut self, value: usize) -> Self {
        self.max_xml_attributes = value;
        self
    }
}

/// Writes `workbook` as XLSX package bytes.
pub fn write(workbook: &Workbook, options: &Options) -> std::io::Result<Vec<u8>> {
    let mut output = Vec::new();
    write_to(workbook, options, &mut output)?;
    Ok(output)
}

/// Streams `workbook` as an XLSX package.
pub fn write_to<W: Write>(
    workbook: &Workbook,
    options: &Options,
    output: &mut W,
) -> std::io::Result<()> {
    write_to_with_pivots(workbook, options, super::PivotParts::default(), output)
}

/// Streams a workbook with registered PivotTable views and caches.
///
/// # Errors
///
/// Returns an error when a table refers to a missing worksheet or the package
/// exceeds the authoring limits or cannot be written.
pub fn write_to_with_pivots<W: Write>(
    workbook: &Workbook,
    options: &Options,
    pivots: super::PivotParts,
    output: &mut W,
) -> std::io::Result<()> {
    write_to_with_parts(
        workbook,
        options,
        pivots,
        super::ObjectParts::default(),
        output,
    )
}

/// Streams a workbook with its PivotTable and drawing, conditional-format and VBA parts.
///
/// # Errors
///
/// Returns an error when a part refers to an absent sheet or rule position, or the
/// package exceeds the authoring limits or cannot be written.
pub fn write_to_with_parts<W: Write>(
    workbook: &Workbook,
    options: &Options,
    mut pivots: super::PivotParts,
    mut objects: super::ObjectParts,
    output: &mut W,
) -> std::io::Result<()> {
    let audit_limits =
        crate::writer::authored_xml_limits(options.max_xml_attributes).map_err(|error| {
            std::io::Error::other(crate::Error::InvalidLimit {
                kind: crate::error::LimitKind::XmlAttributes,
                value: u64::try_from(error.requested()).unwrap_or(u64::MAX),
                maximum: u64::try_from(error.ceiling()).unwrap_or(u64::MAX),
            })
        })?;
    let mut parts = Vec::new();
    let mut strings = SharedStrings {
        formats: std::mem::take(&mut objects.phonetic_formats),
        ..Default::default()
    };
    let mut workbook_rels = Vec::new();
    let mut dxfs = workbook.styles.dxfs.clone();
    let mut drawings = super::drawing::Parts::default();
    for (index, sheet) in workbook.sheets.iter().enumerate() {
        let number = index + 1;
        let mut sheet_rels = Vec::new();
        let extra = objects.sheets.remove(&index).unwrap_or_default();
        if extra
            .visuals
            .last_key_value()
            .is_some_and(|(priority, _)| *priority > sheet.conditional_formats.len())
        {
            return Err(std::io::Error::other(
                "visual conditional-format priority exceeds the sheet rule count",
            ));
        }
        drawings.append(&extra.drawings, number, &mut parts);
        check_blank_runs(sheet, &extra.blank_runs)?;
        let mut previous = None;
        for (i, _, _) in &extra.formulas {
            if previous.is_some_and(|p| *i <= p)
                || sheet
                    .cells
                    .get(*i)
                    .is_none_or(|cell| cell.formula.is_some())
                || extra
                    .blank_runs
                    .binary_search_by_key(i, |&(index, _)| index)
                    .is_ok()
            {
                return Err(std::io::Error::other(
                    "missing or conflicting worksheet formula cell",
                ));
            }
            previous = Some(*i);
        }
        let chart_sheet = sheet.kind == SheetKind::Chart && !extra.drawings.is_empty();
        let xml = if chart_sheet {
            let mut xml = format!("{HEADER}<chartsheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">");
            if let Some(code_name) = &extra.code_name {
                let _ = write!(xml, "<sheetPr codeName=\"{}\"/>", escape(code_name));
            }
            let _ = write!(
                xml,
                "<sheetViews><sheetView workbookViewId=\"0\" tabSelected=\"{}\"/></sheetViews>",
                u8::from(index == workbook.active_sheet)
            );
            super::drawing::reference(&mut xml, number, &mut sheet_rels);
            xml.push_str("</chartsheet>");
            xml
        } else {
            sheet_xml(
                workbook,
                index,
                sheet,
                &extra,
                &mut strings,
                &mut sheet_rels,
                &mut dxfs,
            )?
        };
        if !sheet.comments.is_empty() {
            let (comments, vml) = comments_xml(sheet);
            parts.push(PartSpec {
                name: format!("/xl/comments{number}.xml"),
                content_type: CT_COMMENTS,
                data: comments.into_bytes().into(),
                rels: Vec::new(),
            });
            parts.push(PartSpec {
                name: format!("/xl/drawings/vmlDrawing{number}.vml"),
                content_type: CT_VML,
                data: vml.into_bytes().into(),
                rels: Vec::new(),
            });
            sheet_rels.push(Rel {
                id: format!("rId{}", sheet_rels.len() + 1),
                kind: opc::REL_COMMENTS,
                target: format!("../comments{number}.xml"),
                external: false,
            });
        }
        pivots.take_tables(index, &mut parts, &mut sheet_rels);
        let directory = if chart_sheet {
            "chartsheets"
        } else {
            "worksheets"
        };
        let target = format!("{directory}/sheet{number}.xml");
        parts.push(PartSpec {
            name: format!("/xl/{target}"),
            content_type: if chart_sheet {
                "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
            } else {
                CT_WORKSHEET
            },
            data: xml.into_bytes().into(),
            rels: sheet_rels,
        });
        workbook_rels.push(Rel {
            id: format!("rId{number}"),
            kind: if chart_sheet {
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet"
            } else {
                opc::REL_WORKSHEET
            },
            target,
            external: false,
        });
    }
    if !objects.sheets.is_empty() {
        return Err(std::io::Error::other(
            "workbook object refers to a missing sheet",
        ));
    }
    let mut next = workbook.sheets.len() + 1;
    let mut external_ids = Vec::new();
    for (index, book) in workbook.external_books.iter().enumerate() {
        let number = index + 1;
        parts.push(PartSpec {
            name: format!("/xl/externalLinks/externalLink{number}.xml"),
            content_type: CT_EXTERNAL_LINK,
            data: objects
                .external_links
                .remove(&index)
                .unwrap_or_else(|| external_link_xml(book).into_bytes())
                .into(),
            rels: vec![Rel {
                id: "rId1".to_owned(),
                kind: opc::REL_EXTERNAL_LINK_PATH,
                target: book.target.clone(),
                external: true,
            }],
        });
        let id = format!("rId{next}");
        next += 1;
        workbook_rels.push(Rel {
            id: id.clone(),
            kind: opc::REL_EXTERNAL_LINK,
            target: format!("externalLinks/externalLink{number}.xml"),
            external: false,
        });
        external_ids.push(id);
    }
    parts.push(PartSpec {
        name: "/xl/styles.xml".to_owned(),
        content_type: CT_STYLES,
        data: styles_xml(
            &workbook.styles,
            &dxfs,
            workbook.palette.as_deref(),
            &objects,
        )
        .into_bytes()
        .into(),
        rels: Vec::new(),
    });
    workbook_rels.push(Rel {
        id: format!("rId{next}"),
        kind: opc::REL_STYLES,
        target: "styles.xml".to_owned(),
        external: false,
    });
    next += 1;
    if !strings.list.is_empty() {
        parts.push(PartSpec {
            name: "/xl/sharedStrings.xml".to_owned(),
            content_type: CT_SST,
            data: strings.xml(workbook, &objects).into_bytes().into(),
            rels: Vec::new(),
        });
        workbook_rels.push(Rel {
            id: format!("rId{next}"),
            kind: opc::REL_SHARED_STRINGS,
            target: "sharedStrings.xml".to_owned(),
            external: false,
        });
    }
    if objects.macro_enabled
        && let Some(project) = objects.vba_project
    {
        use litchi_opc::constants::{content_type, relationship_type};
        parts.push(PartSpec {
            name: "/xl/vbaProject.bin".into(),
            content_type: content_type::OFC_VBA_PROJECT,
            data: project,
            rels: Vec::new(),
        });
        workbook_rels.push(Rel {
            id: format!("rId{}", workbook_rels.len() + 1),
            kind: relationship_type::VBA_PROJECT,
            target: "vbaProject.bin".into(),
            external: false,
        });
    }
    let pivot_caches = pivots.finish(workbook, &mut parts, &mut workbook_rels)?;
    parts.push(PartSpec {
        name: "/xl/workbook.xml".to_owned(),
        content_type: if objects.macro_enabled {
            litchi_opc::constants::content_type::SML_SHEET_MACRO_MAIN
        } else {
            CT_WORKBOOK
        },
        data: workbook_xml(
            workbook,
            objects.workbook_code_name.as_deref(),
            objects.calculation_mode,
            &external_ids,
            &pivot_caches,
        )
        .into_bytes()
        .into(),
        rels: workbook_rels,
    });
    parts.push(PartSpec {
        name: "/docProps/core.xml".to_owned(),
        content_type: opc::CT_CORE,
        data: opc::core_xml(&workbook.properties).into_bytes().into(),
        rels: Vec::new(),
    });
    parts.push(PartSpec {
        name: "/docProps/app.xml".to_owned(),
        content_type: opc::CT_APP,
        data: opc::app_xml(&workbook.properties).into_bytes().into(),
        rels: Vec::new(),
    });
    let package_rels = [
        Rel {
            id: "rId1".to_owned(),
            kind: opc::REL_OFFICE_DOCUMENT,
            target: "xl/workbook.xml".to_owned(),
            external: false,
        },
        Rel {
            id: "rId2".to_owned(),
            kind: opc::REL_CORE,
            target: "docProps/core.xml".to_owned(),
            external: false,
        },
        Rel {
            id: "rId3".to_owned(),
            kind: opc::REL_APP,
            target: "docProps/app.xml".to_owned(),
            external: false,
        },
    ];
    opc::build_to(output, parts, &package_rels, audit_limits).map_err(std::io::Error::other)
}

/// The shared string table, deduplicated.
#[derive(Default)]
struct SharedStrings<'a> {
    list: Vec<u32>,
    index: HashMap<&'a RichText, usize>,
    formats: BTreeMap<u32, PhoneticFormat>,
    with_format: HashMap<(&'a RichText, PhoneticFormat), usize>,
    count: usize,
}

fn text_of(workbook: &Workbook, index: u32) -> &RichText {
    static EMPTY: RichText = RichText {
        text: String::new(),
        runs: Vec::new(),
        phonetic: None,
    };
    workbook.strings.get(index as usize).unwrap_or(&EMPTY)
}

impl<'a> SharedStrings<'a> {
    fn add(&mut self, source: u32, text: &'a RichText) -> usize {
        self.count += 1;
        // Keep the common key small. Two otherwise identical strings with
        // different reading styles require separate shared-string items.
        let insert = || {
            self.list.push(source);
            self.list.len() - 1
        };
        if text.phonetic.is_some()
            && let Some(&format) = self.formats.get(&source)
        {
            *self
                .with_format
                .entry((text, format))
                .or_insert_with(insert)
        } else {
            *self.index.entry(text).or_insert_with(insert)
        }
    }

    fn xml(&self, workbook: &Workbook, objects: &super::ObjectParts) -> String {
        let mut xml = format!(
            "{HEADER}<sst xmlns=\"{MAIN_NS}\" count=\"{}\" uniqueCount=\"{}\">",
            self.count,
            self.list.len()
        );
        for &source in &self.list {
            xml.push_str("<si>");
            rich_text_xml(
                &mut xml,
                text_of(workbook, source),
                &workbook.styles,
                self.formats.get(&source).copied(),
                objects,
            );
            xml.push_str("</si>");
        }
        xml.push_str("</sst>");
        xml
    }
}

/// The `<t>` or `<r>` runs (and phonetic runs) of a string item.
fn rich_text_xml(
    xml: &mut String,
    text: &RichText,
    styles: &Styles,
    format: Option<PhoneticFormat>,
    objects: &super::ObjectParts,
) {
    if text.runs.is_empty() {
        push_t(xml, &text.text);
    } else {
        let units: Vec<u16> = text.text.encode_utf16().collect();
        let mut runs = text.runs.clone();
        litchi_core::sort::by_key(&mut runs, |run| run.start);
        let first = runs.first().map_or(0, |run| run.start as usize);
        if first > 0 {
            xml.push_str("<r>");
            push_t(
                xml,
                &String::from_utf16_lossy(&units[..first.min(units.len())]),
            );
            xml.push_str("</r>");
        }
        for (index, run) in runs.iter().enumerate() {
            let start = (run.start as usize).min(units.len());
            let end = runs
                .get(index + 1)
                .map_or(units.len(), |next| (next.start as usize).min(units.len()));
            if end <= start {
                continue;
            }
            xml.push_str("<r>");
            if let Some(font) = styles.fonts.get(run.font as usize) {
                xml.push_str("<rPr>");
                font_body(xml, font, true, objects.font_scheme(run.font));
                xml.push_str("</rPr>");
            }
            push_t(xml, &String::from_utf16_lossy(&units[start..end]));
            xml.push_str("</r>");
        }
    }
    if let Some(phonetic) = &text.phonetic {
        let units: Vec<u16> = phonetic.text.encode_utf16().collect();
        for (base_start, base_end, start, end) in &phonetic.runs {
            let piece = units
                .get(*start as usize..(*end as usize).min(units.len()))
                .map(String::from_utf16_lossy)
                .unwrap_or_default();
            let _ = write!(xml, "<rPh sb=\"{base_start}\" eb=\"{base_end}\">");
            push_t(xml, &piece);
            xml.push_str("</rPh>");
        }
        let _ = write!(xml, "<phoneticPr fontId=\"{}\"", phonetic.font);
        if let Some((kind, alignment)) = format {
            let _ = write!(
                xml,
                " type=\"{}\" alignment=\"{}\"",
                kind.as_str(),
                alignment.as_str()
            );
        }
        xml.push_str("/>");
    }
}

fn push_t(xml: &mut String, text: &str) {
    if text.starts_with(char::is_whitespace) || text.ends_with(char::is_whitespace) {
        xml.push_str("<t xml:space=\"preserve\">");
    } else {
        xml.push_str("<t>");
    }
    opc::push_cell_text(xml, text);
    xml.push_str("</t>");
}

fn workbook_xml(
    workbook: &Workbook,
    code_name: Option<&str>,
    calculation_mode: crate::calculation_properties::Mode,
    external_ids: &[String],
    pivot_caches: &str,
) -> String {
    let mut xml = format!("{HEADER}<workbook xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">");
    xml.push_str("<workbookPr");
    if workbook.date1904 {
        xml.push_str(" date1904=\"1\"");
    }
    if let Some(name) = code_name {
        let _ = write!(xml, " codeName=\"{}\"", escape(name));
    }
    xml.push_str("/>");
    let protection = &workbook.protection;
    if protection.structure || protection.windows {
        xml.push_str("<workbookProtection");
        if let Some(hash) = protection.password_hash {
            let _ = write!(xml, " workbookPassword=\"{hash:04X}\"");
        }
        if protection.structure {
            xml.push_str(" lockStructure=\"1\"");
        }
        if protection.windows {
            xml.push_str(" lockWindows=\"1\"");
        }
        xml.push_str("/>");
    }
    let _ = write!(
        xml,
        "<bookViews><workbookView activeTab=\"{}\"{}/></bookViews><sheets>",
        workbook.active_sheet,
        if workbook.first_visible_sheet > 0 {
            format!(" firstSheet=\"{}\"", workbook.first_visible_sheet)
        } else {
            String::new()
        }
    );
    for (index, sheet) in workbook.sheets.iter().enumerate() {
        let state = match sheet.visibility {
            Visibility::Visible => "",
            Visibility::Hidden => " state=\"hidden\"",
            Visibility::VeryHidden => " state=\"veryHidden\"",
        };
        let _ = write!(
            xml,
            "<sheet name=\"{}\" sheetId=\"{}\"{state} r:id=\"rId{}\"/>",
            escape(&sheet.name),
            index + 1,
            index + 1
        );
    }
    xml.push_str("</sheets>");
    if !external_ids.is_empty() {
        xml.push_str("<externalReferences>");
        for id in external_ids {
            let _ = write!(xml, "<externalReference r:id=\"{id}\"/>");
        }
        xml.push_str("</externalReferences>");
    }
    let names: Vec<_> = workbook
        .names
        .iter()
        .enumerate()
        .filter_map(|(i, name)| name.formula.as_ref().map(|formula| (i, name, formula)))
        .collect();
    if !names.is_empty() {
        xml.push_str("<definedNames>");
        for (ordinal, name, formula) in names {
            let display = name.binding(ordinal).formula_spelling();
            let _ = write!(xml, "<definedName name=\"{}\"", escape(&display));
            if let NameScope::Sheet(sheet) = name.scope {
                let _ = write!(xml, " localSheetId=\"{sheet}\"");
            }
            if name.hidden {
                xml.push_str(" hidden=\"1\"");
            }
            if name.function {
                xml.push_str(" function=\"1\"");
            }
            if let Some(comment) = &name.comment {
                let _ = write!(xml, " comment=\"{}\"", escape(comment));
            }
            let _ = write!(xml, ">{}</definedName>", escape(&text::print(formula)));
        }
        xml.push_str("</definedNames>");
    }
    xml.push_str("<calcPr calcId=\"191029\"");
    if calculation_mode != crate::calculation_properties::Mode::Automatic {
        let _ = write!(xml, " calcMode=\"{}\"", calculation_mode.xml_name());
    }
    xml.push_str("/>");
    xml.push_str(pivot_caches);
    xml.push_str("</workbook>");
    xml
}

fn external_link_xml(book: &super::model::ExternalBook) -> String {
    let mut xml = format!(
        "{HEADER}<externalLink xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\"><externalBook r:id=\"rId1\">"
    );
    if !book.sheets.is_empty() {
        xml.push_str("<sheetNames>");
        for sheet in &book.sheets {
            let _ = write!(xml, "<sheetName val=\"{}\"/>", escape(sheet));
        }
        xml.push_str("</sheetNames>");
    }
    if !book.names.is_empty() {
        xml.push_str("<definedNames>");
        for name in &book.names {
            let _ = write!(xml, "<definedName name=\"{}\"/>", escape(name));
        }
        xml.push_str("</definedNames>");
    }
    xml.push_str("</externalBook></externalLink>");
    xml
}

pub(crate) fn color_attributes(color: &Color) -> String {
    match color {
        Color::Auto => " auto=\"1\"".to_owned(),
        Color::Indexed(index) => format!(" indexed=\"{index}\""),
        Color::Rgb(rgb) => format!(" rgb=\"FF{:02X}{:02X}{:02X}\"", rgb.r, rgb.g, rgb.b),
        Color::Theme { slot, tint } => {
            if *tint == 0 {
                format!(" theme=\"{slot}\"")
            } else {
                format!(" theme=\"{slot}\" tint=\"{}\"", f64::from(*tint) / 1000.0)
            }
        },
    }
}

/// The child elements of a font (`<font>` or `<rPr>`).
fn font_body(xml: &mut String, font: &Font, run: bool, scheme: Scheme) {
    if font.bold {
        xml.push_str("<b/>");
    }
    if font.italic {
        xml.push_str("<i/>");
    }
    if font.strike {
        xml.push_str("<strike/>");
    }
    if font.outline {
        xml.push_str("<outline/>");
    }
    if font.shadow {
        xml.push_str("<shadow/>");
    }
    match font.underline {
        Underline::None => {},
        Underline::Single => xml.push_str("<u/>"),
        Underline::Double => xml.push_str("<u val=\"double\"/>"),
        Underline::SingleAccounting => xml.push_str("<u val=\"singleAccounting\"/>"),
        Underline::DoubleAccounting => xml.push_str("<u val=\"doubleAccounting\"/>"),
    }
    match font.script {
        Script::Baseline => {},
        Script::Superscript => xml.push_str("<vertAlign val=\"superscript\"/>"),
        Script::Subscript => xml.push_str("<vertAlign val=\"subscript\"/>"),
    }
    let _ = write!(xml, "<sz val=\"{}\"/>", f64::from(font.height) / 20.0);
    if font.color != Color::Auto {
        let _ = write!(xml, "<color{}/>", color_attributes(&font.color));
    }
    let tag = if run { "rFont" } else { "name" };
    let _ = write!(xml, "<{tag} val=\"{}\"/>", escape(&font.name));
    if font.family != 0 {
        let _ = write!(xml, "<family val=\"{}\"/>", font.family);
    }
    if font.charset != 0 {
        let _ = write!(xml, "<charset val=\"{}\"/>", font.charset);
    }
    if scheme != Scheme::None {
        let _ = write!(xml, "<scheme val=\"{scheme}\"/>");
    }
}

fn fill_xml(xml: &mut String, fill: &Fill) {
    xml.push_str("<fill>");
    if fill.pattern == Pattern::None {
        xml.push_str("<patternFill patternType=\"none\"/>");
    } else {
        let _ = write!(xml, "<patternFill patternType=\"{}\">", fill.pattern.xml());
        if fill.foreground != Color::Auto || fill.pattern == Pattern::Solid {
            let _ = write!(xml, "<fgColor{}/>", color_attributes(&fill.foreground));
        }
        if fill.background != Color::Auto {
            let _ = write!(xml, "<bgColor{}/>", color_attributes(&fill.background));
        } else if fill.pattern != Pattern::Gray125 {
            xml.push_str("<bgColor indexed=\"64\"/>");
        }
        xml.push_str("</patternFill>");
    }
    xml.push_str("</fill>");
}

fn line_xml(xml: &mut String, tag: &str, line: &Line) {
    if line.style == LineStyle::None {
        let _ = write!(xml, "<{tag}/>");
    } else {
        let _ = write!(
            xml,
            "<{tag} style=\"{}\"><color{}/></{tag}>",
            line.style.xml(),
            color_attributes(&line.color)
        );
    }
}

fn border_xml(xml: &mut String, border: &Border) {
    xml.push_str("<border");
    if border.diagonal_up {
        xml.push_str(" diagonalUp=\"1\"");
    }
    if border.diagonal_down {
        xml.push_str(" diagonalDown=\"1\"");
    }
    xml.push('>');
    line_xml(xml, "left", &border.left);
    line_xml(xml, "right", &border.right);
    line_xml(xml, "top", &border.top);
    line_xml(xml, "bottom", &border.bottom);
    line_xml(xml, "diagonal", &border.diagonal);
    xml.push_str("</border>");
}

fn xf_xml(xml: &mut String, xf: &Xf, cell: bool) {
    let _ = write!(
        xml,
        "<xf numFmtId=\"{}\" fontId=\"{}\" fillId=\"{}\" borderId=\"{}\"",
        xf.number_format, xf.font, xf.fill, xf.border
    );
    if cell {
        let _ = write!(xml, " xfId=\"{}\"", xf.parent.unwrap_or(0));
    }
    if xf.quote_prefix {
        xml.push_str(" quotePrefix=\"1\"");
    }
    let alignment = &xf.alignment;
    let default_alignment = *alignment == super::model::Alignment::default();
    let default_protection = xf.locked && !xf.hidden;
    xml.push_str(
        " applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\" applyAlignment=\"1\" applyProtection=\"1\"",
    );
    if default_alignment && default_protection {
        xml.push_str("/>");
        return;
    }
    xml.push('>');
    if !default_alignment {
        xml.push_str("<alignment");
        if alignment.horizontal != super::model::HAlign::General {
            let _ = write!(xml, " horizontal=\"{}\"", alignment.horizontal.xml());
        }
        if alignment.vertical != VAlign::Bottom {
            let _ = write!(xml, " vertical=\"{}\"", alignment.vertical.xml());
        }
        if alignment.rotation != 0 {
            let _ = write!(xml, " textRotation=\"{}\"", alignment.rotation);
        }
        if alignment.wrap {
            xml.push_str(" wrapText=\"1\"");
        }
        if alignment.indent != 0 {
            let _ = write!(xml, " indent=\"{}\"", alignment.indent);
        }
        if alignment.shrink {
            xml.push_str(" shrinkToFit=\"1\"");
        }
        if alignment.reading_order != 0 {
            let _ = write!(xml, " readingOrder=\"{}\"", alignment.reading_order);
        }
        xml.push_str("/>");
    }
    if !default_protection {
        let _ = write!(
            xml,
            "<protection locked=\"{}\" hidden=\"{}\"/>",
            u8::from(xf.locked),
            u8::from(xf.hidden)
        );
    }
    xml.push_str("</xf>");
}

fn styles_xml(
    styles: &Styles,
    dxfs: &[super::model::Dxf],
    palette: Option<&[litchi_core::RGBColor]>,
    objects: &super::ObjectParts,
) -> String {
    let mut xml = format!("{HEADER}<styleSheet xmlns=\"{MAIN_NS}\">");
    if !styles.number_formats.is_empty() {
        let _ = write!(xml, "<numFmts count=\"{}\">", styles.number_formats.len());
        for (id, code) in &styles.number_formats {
            let _ = write!(
                xml,
                "<numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>",
                escape(code)
            );
        }
        xml.push_str("</numFmts>");
    }
    let _ = write!(xml, "<fonts count=\"{}\">", styles.fonts.len());
    for (index, font) in styles.fonts.iter().enumerate() {
        xml.push_str("<font>");
        font_body(&mut xml, font, false, objects.font_scheme(index as u32));
        xml.push_str("</font>");
    }
    let _ = write!(xml, "</fonts><fills count=\"{}\">", styles.fills.len());
    for fill in &styles.fills {
        fill_xml(&mut xml, fill);
    }
    let _ = write!(xml, "</fills><borders count=\"{}\">", styles.borders.len());
    for border in &styles.borders {
        border_xml(&mut xml, border);
    }
    let _ = write!(
        xml,
        "</borders><cellStyleXfs count=\"{}\">",
        styles.style_xfs.len()
    );
    for xf in &styles.style_xfs {
        xf_xml(&mut xml, xf, false);
    }
    let _ = write!(
        xml,
        "</cellStyleXfs><cellXfs count=\"{}\">",
        styles.cell_xfs.len()
    );
    for xf in &styles.cell_xfs {
        xf_xml(&mut xml, xf, true);
    }
    let _ = write!(
        xml,
        "</cellXfs><cellStyles count=\"{}\">",
        styles.cell_styles.len()
    );
    for style in &styles.cell_styles {
        let _ = write!(
            xml,
            "<cellStyle name=\"{}\" xfId=\"{}\"",
            escape(&style.name),
            style.xf
        );
        if let Some((id, level)) = style.builtin {
            let _ = write!(xml, " builtinId=\"{id}\"");
            if id == 1 || id == 2 {
                let _ = write!(xml, " iLevel=\"{level}\"");
            }
        }
        if style.hidden {
            xml.push_str(" hidden=\"1\"");
        }
        xml.push_str("/>");
    }
    xml.push_str("</cellStyles>");
    let _ = write!(xml, "<dxfs count=\"{}\">", dxfs.len());
    for dxf in dxfs {
        dxf_xml(&mut xml, dxf);
    }
    xml.push_str("</dxfs>");
    if let Some(palette) = palette {
        xml.push_str("<colors><indexedColors>");
        for index in 0..64 {
            let color = if index >= 8 {
                palette.get(index - 8).copied()
            } else {
                None
            }
            .or_else(|| super::numfmt::default_color(index))
            .unwrap_or(litchi_core::RGBColor::new(0, 0, 0));
            let _ = write!(
                xml,
                "<rgbColor rgb=\"FF{:02X}{:02X}{:02X}\"/>",
                color.r, color.g, color.b
            );
        }
        xml.push_str("</indexedColors></colors>");
    }
    xml.push_str("</styleSheet>");
    xml
}

fn dxf_xml(xml: &mut String, dxf: &super::model::Dxf) {
    xml.push_str("<dxf>");
    let has_font = dxf.font_color.is_some()
        || dxf.bold.is_some()
        || dxf.italic.is_some()
        || dxf.strike.is_some()
        || dxf.underline.is_some();
    if has_font {
        xml.push_str("<font>");
        if let Some(bold) = dxf.bold {
            let _ = write!(xml, "<b val=\"{}\"/>", u8::from(bold));
        }
        if let Some(italic) = dxf.italic {
            let _ = write!(xml, "<i val=\"{}\"/>", u8::from(italic));
        }
        if let Some(strike) = dxf.strike {
            let _ = write!(xml, "<strike val=\"{}\"/>", u8::from(strike));
        }
        if let Some(underline) = dxf.underline {
            let value = match underline {
                Underline::None => "none",
                Underline::Single => "single",
                Underline::Double => "double",
                Underline::SingleAccounting => "singleAccounting",
                Underline::DoubleAccounting => "doubleAccounting",
            };
            let _ = write!(xml, "<u val=\"{value}\"/>");
        }
        if let Some(color) = &dxf.font_color {
            let _ = write!(xml, "<color{}/>", color_attributes(color));
        }
        xml.push_str("</font>");
    }
    if let Some((id, code)) = &dxf.number_format {
        let _ = write!(
            xml,
            "<numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>",
            escape(code)
        );
    }
    if let Some(fill) = &dxf.fill {
        xml.push_str("<fill>");
        let _ = write!(xml, "<patternFill patternType=\"{}\">", fill.pattern.xml());
        if fill.foreground != Color::Auto {
            let _ = write!(xml, "<fgColor{}/>", color_attributes(&fill.foreground));
        }
        if fill.background != Color::Auto {
            let _ = write!(xml, "<bgColor{}/>", color_attributes(&fill.background));
        }
        xml.push_str("</patternFill></fill>");
    }
    if let Some(border) = &dxf.border {
        border_xml(xml, border);
    }
    xml.push_str("</dxf>");
}

fn cell_ref(row: u32, column: u32) -> String {
    litchi_core::text_output::format_cell_reference(row + 1, column + 1, false, false)
}

fn check_blank_runs(sheet: &Sheet, runs: &[(usize, u32)]) -> std::io::Result<()> {
    let mut previous = None;
    for &(i, last) in runs {
        if previous.is_some_and(|p| i <= p)
            || !sheet.cells.get(i).is_some_and(|cell| {
                cell.formula.is_none()
                    && cell.value == Value::Blank
                    && cell.column < last
                    && last < litchi_sheet::COLUMNS
                    && sheet
                        .cells
                        .get(i + 1)
                        .is_none_or(|next| (next.row, next.column) > (cell.row, last))
            })
        {
            return Err(std::io::Error::other(
                "invalid or overlapping worksheet blank run",
            ));
        }
        previous = Some(i);
    }
    Ok(())
}

fn sheet_xml<'a>(
    workbook: &'a Workbook,
    index: usize,
    sheet: &Sheet,
    extra: &super::objects::SheetObjects,
    strings: &mut SharedStrings<'a>,
    rels: &mut Vec<Rel>,
    dxfs: &mut Vec<super::model::Dxf>,
) -> std::io::Result<String> {
    let columns = super::columns::ordered(&sheet.columns).map_err(std::io::Error::other)?;
    let mut xml = format!("{HEADER}<worksheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">");
    // sheetPr
    let outline_default = sheet.outline_below && sheet.outline_right;
    if extra.code_name.is_some()
        || sheet.tab_color.is_some()
        || !outline_default
        || sheet.page_setup.fit_to_page
    {
        xml.push_str("<sheetPr");
        if let Some(name) = &extra.code_name {
            let _ = write!(xml, " codeName=\"{}\"", escape(name));
        }
        xml.push('>');
        if let Some(color) = &sheet.tab_color {
            let _ = write!(xml, "<tabColor{}/>", color_attributes(color));
        }
        if !outline_default {
            let _ = write!(
                xml,
                "<outlinePr summaryBelow=\"{}\" summaryRight=\"{}\"/>",
                u8::from(sheet.outline_below),
                u8::from(sheet.outline_right)
            );
        }
        if sheet.page_setup.fit_to_page {
            xml.push_str("<pageSetUpPr fitToPage=\"1\"/>");
        }
        xml.push_str("</sheetPr>");
    }
    let dimension = sheet.extent().map_or_else(
        || "A1".to_owned(),
        |mut range| {
            for &(_, last) in &extra.blank_runs {
                range.last_column = range.last_column.max(last);
            }
            range.text()
        },
    );
    let _ = write!(xml, "<dimension ref=\"{dimension}\"/>");
    sheet_view_xml(&mut xml, sheet, index == workbook.active_sheet);
    let row_height = f64::from(sheet.default_row_height.unwrap_or(300)) / 20.0;
    let _ = write!(xml, "<sheetFormatPr defaultRowHeight=\"{row_height}\"");
    if let Some(width) = sheet.default_column_width {
        let _ = write!(xml, " baseColWidth=\"{width}\"");
    }
    let max_row_outline = sheet
        .rows
        .values()
        .map(|row| row.outline)
        .max()
        .unwrap_or(0);
    let max_column_outline = columns
        .iter()
        .map(|column| column.outline)
        .max()
        .unwrap_or(0);
    if max_row_outline > 0 {
        let _ = write!(xml, " outlineLevelRow=\"{max_row_outline}\"");
    }
    if max_column_outline > 0 {
        let _ = write!(xml, " outlineLevelCol=\"{max_column_outline}\"");
    }
    xml.push_str("/>");
    if !columns.is_empty() {
        xml.push_str("<cols>");
        for column in columns.iter() {
            let width = column
                .width
                .unwrap_or_else(|| sheet.default_column_width.unwrap_or(8.0) + 0.7109375);
            let _ = write!(
                xml,
                "<col min=\"{}\" max=\"{}\" width=\"{width}\" customWidth=\"1\"",
                column.first + 1,
                column.last + 1
            );
            if let Some(xf) = column.xf {
                let _ = write!(xml, " style=\"{xf}\"");
            }
            if column.hidden {
                xml.push_str(" hidden=\"1\"");
            }
            if column.outline > 0 {
                let _ = write!(xml, " outlineLevel=\"{}\"", column.outline);
            }
            if column.collapsed {
                xml.push_str(" collapsed=\"1\"");
            }
            xml.push_str("/>");
        }
        xml.push_str("</cols>");
    }
    sheet_data_xml(&mut xml, workbook, sheet, strings, extra);
    let protection = &sheet.protection;
    if protection.protected {
        xml.push_str("<sheetProtection");
        if let Some(hash) = protection.password_hash {
            let _ = write!(xml, " password=\"{hash:04X}\"");
        }
        xml.push_str(" sheet=\"1\"");
        if protection.objects {
            xml.push_str(" objects=\"1\"");
        }
        if protection.scenarios {
            xml.push_str(" scenarios=\"1\"");
        }
        xml.push_str("/>");
    }
    if let Some(range) = &sheet.autofilter {
        let _ = write!(xml, "<autoFilter ref=\"{}\"/>", range.text());
    }
    if !sheet.merges.is_empty() {
        let _ = write!(xml, "<mergeCells count=\"{}\">", sheet.merges.len());
        for merge in &sheet.merges {
            let _ = write!(xml, "<mergeCell ref=\"{}\"/>", merge.text());
        }
        xml.push_str("</mergeCells>");
    }
    let format_groups = extra.format_groups(sheet);
    conditional_formats_xml(&mut xml, &format_groups, index, dxfs);
    validations_xml(&mut xml, sheet);
    if !sheet.hyperlinks.is_empty() {
        xml.push_str("<hyperlinks>");
        for link in &sheet.hyperlinks {
            let _ = write!(xml, "<hyperlink ref=\"{}\"", link.range.text());
            if let Some(target) = &link.target {
                let id = format!("rId{}", rels.len() + 1);
                rels.push(Rel {
                    id: id.clone(),
                    kind: opc::REL_HYPERLINK,
                    target: target.clone(),
                    external: true,
                });
                let _ = write!(xml, " r:id=\"{id}\"");
            }
            if let Some(location) = &link.location {
                let _ = write!(xml, " location=\"{}\"", escape(location));
            }
            if let Some(tooltip) = &link.tooltip {
                let _ = write!(xml, " tooltip=\"{}\"", escape(tooltip));
            }
            if let Some(display) = &link.display {
                let _ = write!(xml, " display=\"{}\"", escape(display));
            }
            xml.push_str("/>");
        }
        xml.push_str("</hyperlinks>");
    }
    page_setup_xml(&mut xml, sheet, extra.first_page);
    if !extra.drawings.is_empty() {
        super::drawing::reference(&mut xml, index + 1, rels);
    }
    if !sheet.comments.is_empty() {
        let id = format!("rId{}", rels.len() + 1);
        rels.push(Rel {
            id: id.clone(),
            kind: opc::REL_VML_DRAWING,
            target: format!("../drawings/vmlDrawing{}.vml", index + 1),
            external: false,
        });
        let _ = write!(xml, "<legacyDrawing r:id=\"{id}\"/>");
    }
    super::visual::extensions(&mut xml, &format_groups, index);
    xml.push_str("</worksheet>");
    Ok(xml)
}

fn sheet_view_xml(xml: &mut String, sheet: &Sheet, active: bool) {
    let view = &sheet.view;
    xml.push_str("<sheetViews><sheetView");
    if view.selected || active {
        xml.push_str(" tabSelected=\"1\"");
    }
    if !view.gridlines {
        xml.push_str(" showGridLines=\"0\"");
    }
    if !view.headers {
        xml.push_str(" showRowColHeaders=\"0\"");
    }
    if !view.zeros {
        xml.push_str(" showZeros=\"0\"");
    }
    if view.right_to_left {
        xml.push_str(" rightToLeft=\"1\"");
    }
    if view.formulas {
        xml.push_str(" showFormulas=\"1\"");
    }
    if view.page_layout_break {
        xml.push_str(" view=\"pageBreakPreview\"");
    }
    if let Some(zoom) = view.zoom.filter(|zoom| *zoom != 100) {
        let _ = write!(xml, " zoomScale=\"{zoom}\"");
    }
    if view.top_row != 0 || view.left_column != 0 {
        let _ = write!(
            xml,
            " topLeftCell=\"{}\"",
            cell_ref(view.top_row, view.left_column)
        );
    }
    xml.push_str(" workbookViewId=\"0\">");
    let mut active_pane = None;
    match view.pane {
        Some(Pane::Frozen {
            rows,
            columns,
            top_row,
            left_column,
        }) if rows > 0 || columns > 0 => {
            let pane = match (rows > 0, columns > 0) {
                (true, true) => "bottomRight",
                (true, false) => "bottomLeft",
                _ => "topRight",
            };
            xml.push_str("<pane");
            if columns > 0 {
                let _ = write!(xml, " xSplit=\"{columns}\"");
            }
            if rows > 0 {
                let _ = write!(xml, " ySplit=\"{rows}\"");
            }
            let _ = write!(
                xml,
                " topLeftCell=\"{}\" activePane=\"{pane}\" state=\"frozen\"/>",
                cell_ref(top_row.max(rows), left_column.max(columns))
            );
            active_pane = Some(pane);
        },
        Some(Pane::Split {
            x,
            y,
            top_row,
            left_column,
        }) if x > 0.0 || y > 0.0 => {
            let pane = match (y > 0.0, x > 0.0) {
                (true, true) => "bottomRight",
                (true, false) => "bottomLeft",
                _ => "topRight",
            };
            xml.push_str("<pane");
            if x > 0.0 {
                let _ = write!(xml, " xSplit=\"{x}\"");
            }
            if y > 0.0 {
                let _ = write!(xml, " ySplit=\"{y}\"");
            }
            let _ = write!(
                xml,
                " topLeftCell=\"{}\" activePane=\"{pane}\"/>",
                cell_ref(top_row, left_column)
            );
            active_pane = Some(pane);
        },
        _ => {},
    }
    if let Some((row, column)) = view.active_cell {
        xml.push_str("<selection");
        if let Some(pane) = active_pane {
            let _ = write!(xml, " pane=\"{pane}\"");
        }
        let sqref: Vec<String> = if view.selection.is_empty() {
            vec![cell_ref(row, column)]
        } else {
            view.selection.iter().map(|range| range.text()).collect()
        };
        let _ = write!(
            xml,
            " activeCell=\"{}\" sqref=\"{}\"/>",
            cell_ref(row, column),
            sqref.join(" ")
        );
    }
    xml.push_str("</sheetView></sheetViews>");
}

fn sheet_data_xml<'a>(
    xml: &mut String,
    workbook: &'a Workbook,
    sheet: &Sheet,
    strings: &mut SharedStrings<'a>,
    extra: &super::objects::SheetObjects,
) {
    xml.push_str("<sheetData>");
    let mut rows = sheet.rows.iter().peekable();
    let mut cells = sheet.cells.iter().enumerate().peekable();
    let mut runs = extra.blank_runs.iter().peekable();
    let mut formulas = extra.formulas.iter().peekable();
    let mut letters = Vec::new();
    loop {
        let next_cell_row = cells.peek().map(|(_, cell)| cell.row);
        let next_info_row = rows.peek().map(|(row, _)| **row);
        let row = match (next_cell_row, next_info_row) {
            (None, None) => break,
            (Some(a), Some(b)) => a.min(b),
            (Some(a), None) => a,
            (None, Some(b)) => b,
        };
        let info = if next_info_row == Some(row) {
            rows.next().map(|(_, info)| *info)
        } else {
            None
        };
        let _ = write!(xml, "<row r=\"{}\"", row + 1);
        if let Some(info) = info {
            if let Some(height) = info.height {
                let _ = write!(
                    xml,
                    " ht=\"{}\" customHeight=\"1\"",
                    f64::from(height) / 20.0
                );
            }
            if info.hidden {
                xml.push_str(" hidden=\"1\"");
            }
            if info.outline > 0 {
                let _ = write!(xml, " outlineLevel=\"{}\"", info.outline);
            }
            if info.collapsed {
                xml.push_str(" collapsed=\"1\"");
            }
            if let Some(xf) = info.xf {
                let _ = write!(xml, " s=\"{xf}\" customFormat=\"1\"");
            }
        }
        xml.push('>');
        while let Some((i, cell)) = cells.next_if(|(_, cell)| cell.row == row) {
            if let Some(&(_, last)) = runs.next_if(|(index, _)| *index == i) {
                while letters.len() <= last as usize {
                    letters.push(text::column_letters(letters.len() as u32));
                }
                let number = (row + 1).to_string();
                for column in &letters[cell.column as usize..=last as usize] {
                    xml.push_str("<c r=\"");
                    xml.push_str(column);
                    xml.push_str(&number);
                    xml.push('"');
                    if cell.xf != 0 {
                        let _ = write!(xml, " s=\"{}\"", cell.xf);
                    }
                    xml.push_str("/>");
                }
            } else {
                let prepared = formulas.next_if(|(index, _, _)| *index == i);
                cell_xml(
                    xml,
                    workbook,
                    cell,
                    strings,
                    prepared,
                    extra.visible_guides.contains(&(row, cell.column)),
                );
            }
        }
        xml.push_str("</row>");
    }
    xml.push_str("</sheetData>");
}

fn cell_xml<'a>(
    xml: &mut String,
    workbook: &'a Workbook,
    cell: &Cell,
    strings: &mut SharedStrings<'a>,
    prepared: Option<&(usize, FormulaKind, String)>,
    show_guide: bool,
) {
    let _ = write!(xml, "<c r=\"{}\"", cell_ref(cell.row, cell.column));
    if cell.xf != 0 {
        let _ = write!(xml, " s=\"{}\"", cell.xf);
    }
    if show_guide {
        xml.push_str(" ph=\"1\"");
    }
    let rendered;
    let formula = if let Some((_, kind, text)) = prepared {
        Some((kind, text.as_str()))
    } else if let Some(formula) = &cell.formula {
        rendered = text::print(&formula.expr);
        Some((&formula.kind, rendered.as_str()))
    } else {
        None
    };
    match (formula, &cell.value) {
        (Some(_), Value::Text(_)) => xml.push_str(" t=\"str\""),
        (None, Value::Text(_)) => xml.push_str(" t=\"s\""),
        (_, Value::Bool(_)) => xml.push_str(" t=\"b\""),
        (_, Value::Error(_)) => xml.push_str(" t=\"e\""),
        _ => {},
    }
    if formula.is_none() && cell.value == Value::Blank {
        xml.push_str("/>");
        return;
    }
    xml.push('>');
    if let Some((kind, body)) = formula {
        match kind {
            FormulaKind::Normal => xml.push_str("<f>"),
            FormulaKind::Array(range) => {
                let _ = write!(xml, "<f t=\"array\" ref=\"{}\">", range.text());
            },
        }
        xml.push_str(&escape(body));
        xml.push_str("</f>");
    }
    match &cell.value {
        Value::Blank => {},
        Value::Number(number) => {
            let _ = write!(xml, "<v>{}</v>", opc::number(*number));
        },
        Value::Text(index) => {
            let text = text_of(workbook, *index);
            if formula.is_some() {
                xml.push_str("<v>");
                opc::push_cell_text(xml, &text.text);
                xml.push_str("</v>");
            } else {
                let _ = write!(xml, "<v>{}</v>", strings.add(*index, text));
            }
        },
        Value::Bool(flag) => {
            let _ = write!(xml, "<v>{}</v>", u8::from(*flag));
        },
        Value::Error(error) => {
            let _ = write!(xml, "<v>{}</v>", error.text());
        },
    }
    xml.push_str("</c>");
}

fn page_setup_xml(
    xml: &mut String,
    sheet: &Sheet,
    first_page: Option<litchi_sheet::print::PageNumber>,
) {
    let setup = &sheet.page_setup;
    if setup.print_gridlines
        || setup.print_headings
        || setup.center_horizontally
        || setup.center_vertically
    {
        xml.push_str("<printOptions");
        if setup.center_horizontally {
            xml.push_str(" horizontalCentered=\"1\"");
        }
        if setup.center_vertically {
            xml.push_str(" verticalCentered=\"1\"");
        }
        if setup.print_headings {
            xml.push_str(" headings=\"1\"");
        }
        if setup.print_gridlines {
            xml.push_str(" gridLines=\"1\"");
        }
        xml.push_str("/>");
    }
    let [left, right, top, bottom, header, footer] =
        setup.margins.unwrap_or([0.7, 0.7, 0.75, 0.75, 0.3, 0.3]);
    let _ = write!(
        xml,
        "<pageMargins left=\"{left}\" right=\"{right}\" top=\"{top}\" bottom=\"{bottom}\" header=\"{header}\" footer=\"{footer}\"/>"
    );
    let has_setup = setup.paper_size.is_some()
        || first_page.is_some()
        || setup.scale.is_some()
        || setup.fit_width.is_some()
        || setup.fit_height.is_some()
        || setup.landscape.is_some();
    if has_setup {
        xml.push_str("<pageSetup");
        if let Some(size) = setup.paper_size {
            let _ = write!(xml, " paperSize=\"{size}\"");
        }
        if let Some(scale) = setup.scale {
            let _ = write!(xml, " scale=\"{scale}\"");
        }
        if let Some(first_page) = first_page {
            let number = crate::page_setup::FirstPage::from(first_page).wire();
            let _ = write!(
                xml,
                " firstPageNumber=\"{number}\" useFirstPageNumber=\"1\""
            );
        }
        if let Some(width) = setup.fit_width {
            let _ = write!(xml, " fitToWidth=\"{width}\"");
        }
        if let Some(height) = setup.fit_height {
            let _ = write!(xml, " fitToHeight=\"{height}\"");
        }
        if let Some(landscape) = setup.landscape {
            let _ = write!(
                xml,
                " orientation=\"{}\"",
                if landscape { "landscape" } else { "portrait" }
            );
        }
        xml.push_str("/>");
    }
    if setup.header.is_some() || setup.footer.is_some() {
        xml.push_str("<headerFooter>");
        if let Some(header) = &setup.header {
            let _ = write!(xml, "<oddHeader>{}</oddHeader>", escape(header));
        }
        if let Some(footer) = &setup.footer {
            let _ = write!(xml, "<oddFooter>{}</oddFooter>", escape(footer));
        }
        xml.push_str("</headerFooter>");
    }
    for (tag, breaks, maximum) in [
        ("rowBreaks", &setup.row_breaks, 16_383),
        ("colBreaks", &setup.column_breaks, 1_048_575),
    ] {
        if breaks.is_empty() {
            continue;
        }
        let _ = write!(
            xml,
            "<{tag} count=\"{}\" manualBreakCount=\"{}\">",
            breaks.len(),
            breaks.len()
        );
        for position in breaks {
            let _ = write!(xml, "<brk id=\"{position}\" max=\"{maximum}\" man=\"1\"/>");
        }
        let _ = write!(xml, "</{tag}>");
    }
}

fn comments_xml(sheet: &Sheet) -> (String, String) {
    let mut authors: Vec<&str> = Vec::new();
    for comment in &sheet.comments {
        if !authors.contains(&comment.author.as_str()) {
            authors.push(&comment.author);
        }
    }
    let mut xml = format!("{HEADER}<comments xmlns=\"{MAIN_NS}\"><authors>");
    for author in &authors {
        let _ = write!(xml, "<author>{}</author>", escape(author));
    }
    xml.push_str("</authors><commentList>");
    let mut vml = String::from(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" \
         xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>\
         <v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">\
         <v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>",
    );
    for (index, comment) in sheet.comments.iter().enumerate() {
        let author = authors
            .iter()
            .position(|author| *author == comment.author)
            .unwrap_or(0);
        let _ = write!(
            xml,
            "<comment ref=\"{}\" authorId=\"{author}\"><text>",
            cell_ref(comment.row, comment.column)
        );
        push_t(&mut xml, &comment.text);
        xml.push_str("</text></comment>");
        let _ = write!(
            vml,
            "<v:shape id=\"_x0000_s{}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:{};visibility:{}\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">\
             <v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/>\
             <v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox>\
             <x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{}, 15, {}, 2, {}, 31, {}, 1</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{}</x:Row><x:Column>{}</x:Column>{}</x:ClientData></v:shape>",
            1025 + index,
            index + 1,
            if comment.visible { "visible" } else { "hidden" },
            comment.column + 1,
            comment.row,
            comment.column + 3,
            comment.row + 4,
            comment.row,
            comment.column,
            if comment.visible { "<x:Visible/>" } else { "" }
        );
    }
    xml.push_str("</commentList></comments>");
    vml.push_str("</xml>");
    (xml, vml)
}

pub(super) fn sqref(ranges: &[super::model::Range]) -> String {
    ranges
        .iter()
        .map(super::model::Range::text)
        .collect::<Vec<_>>()
        .join(" ")
}

fn conditional_formats_xml(
    xml: &mut String,
    groups: &[super::objects::FormatGroup<'_>],
    index: usize,
    dxfs: &mut Vec<super::model::Dxf>,
) {
    use super::model::CfRule;
    for group in groups {
        let _ = write!(
            xml,
            "<conditionalFormatting sqref=\"{}\">",
            sqref(group.ranges)
        );
        for (priority, format) in &group.rules {
            let format = match format {
                super::objects::Format::Classic(format) => format,
                super::objects::Format::Visual(format) => {
                    super::visual::core(xml, format, index, *priority);
                    continue;
                },
            };
            let dxf = dxfs
                .iter()
                .position(|held| *held == format.style)
                .unwrap_or_else(|| {
                    dxfs.push(format.style.clone());
                    dxfs.len() - 1
                });
            let _ = write!(xml, "<cfRule dxfId=\"{dxf}\" priority=\"{priority}\"");
            if format.stop_if_true {
                xml.push_str(" stopIfTrue=\"1\"");
            }
            let formulas: Vec<&Expr> = match &format.rule {
                CfRule::CellIs { operator, formulas } => {
                    let _ = write!(xml, " type=\"cellIs\" operator=\"{}\">", operator.xml());
                    formulas.iter().collect()
                },
                CfRule::Expression(formula) => {
                    xml.push_str(" type=\"expression\">");
                    vec![formula]
                },
                CfRule::Top { top, percent, rank } => {
                    let _ = write!(xml, " type=\"top10\" rank=\"{rank}\"");
                    if !top {
                        xml.push_str(" bottom=\"1\"");
                    }
                    if *percent {
                        xml.push_str(" percent=\"1\"");
                    }
                    xml.push('>');
                    Vec::new()
                },
            };
            for formula in formulas {
                let _ = write!(xml, "<formula>{}</formula>", escape(&text::print(formula)));
            }
            xml.push_str("</cfRule>");
        }
        xml.push_str("</conditionalFormatting>");
    }
}

fn validations_xml(xml: &mut String, sheet: &Sheet) {
    if sheet.validations.is_empty() {
        return;
    }
    let _ = write!(
        xml,
        "<dataValidations count=\"{}\">",
        sheet.validations.len()
    );
    for validation in &sheet.validations {
        let _ = write!(xml, "<dataValidation type=\"{}\"", validation.kind.xml());
        match validation.error_style {
            1 => xml.push_str(" errorStyle=\"warning\""),
            2 => xml.push_str(" errorStyle=\"information\""),
            _ => {},
        }
        if validation.operator != super::model::CompareOp::Between {
            let _ = write!(xml, " operator=\"{}\"", validation.operator.xml());
        }
        for (flag, name) in [
            (validation.allow_blank, "allowBlank"),
            // SpreadsheetML's showDropDown hides the in-cell list.
            (!validation.show_dropdown, "showDropDown"),
            (validation.show_input, "showInputMessage"),
            (validation.show_error, "showErrorMessage"),
        ] {
            if flag {
                let _ = write!(xml, " {name}=\"1\"");
            }
        }
        for (value, name) in [
            (&validation.error_title, "errorTitle"),
            (&validation.error, "error"),
            (&validation.prompt_title, "promptTitle"),
            (&validation.prompt, "prompt"),
        ] {
            if let Some(value) = value {
                let _ = write!(xml, " {name}=\"{}\"", escape(value));
            }
        }
        let _ = write!(xml, " sqref=\"{}\">", sqref(&validation.ranges));
        if let Some(formula) = &validation.formula1 {
            let _ = write!(
                xml,
                "<formula1>{}</formula1>",
                escape(&text::print(formula))
            );
        }
        if let Some(formula) = &validation.formula2 {
            let _ = write!(
                xml,
                "<formula2>{}</formula2>",
                escape(&text::print(formula))
            );
        }
        xml.push_str("</dataValidation>");
    }
    xml.push_str("</dataValidations>");
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reading_styles_distinguish_strings_while_visibility_belongs_to_cells() {
        use crate::authoring::{ObjectParts, Phonetic};
        let mut text = RichText::plain("風");
        text.phonetic = Some(Phonetic {
            text: "かぜ".to_owned(),
            font: 0,
            runs: vec![(0, 1, 0, 2)],
        });
        let mut sheet = Sheet::new("Readings");
        for (column, index) in [2, 0, 1, 2].into_iter().enumerate() {
            sheet.cells.push(Cell {
                row: 0,
                column: column as u32,
                value: Value::Text(index),
                xf: 0,
                formula: None,
            });
        }
        let workbook = Workbook {
            sheets: vec![sheet],
            strings: vec![text; 3],
            ..Default::default()
        };
        let mut parts = ObjectParts::default();
        for index in [1, 2] {
            parts.set_phonetic_format(
                index,
                crate::PhoneticType::Hiragana,
                crate::PhoneticAlignment::Center,
            );
        }
        parts.show_phonetic(0, 0, 0);
        let mut output = Vec::new();
        write_to_with_parts(
            &workbook,
            &Options::new(),
            Default::default(),
            parts,
            &mut output,
        )
        .unwrap();
        let package = litchi_opc::OpcPackage::from_bytes(&output, Default::default()).unwrap();
        let xml = |path: &str| {
            let part = package
                .get_part(&litchi_opc::PackURI::new(path).unwrap())
                .unwrap();
            String::from_utf8(part.blob().to_vec()).unwrap()
        };
        let strings = xml("/xl/sharedStrings.xml");
        assert!(strings.contains(r#"count="4" uniqueCount="2""#));
        assert_eq!(
            strings
                .matches(r#"type="Hiragana" alignment="center""#)
                .count(),
            1
        );
        let cells = xml("/xl/worksheets/sheet1.xml");
        assert!(cells.contains(r#"<c r="A1" ph="1" t="s"><v>0</v>"#));
        assert!(cells.contains(r#"<c r="B1" t="s"><v>1</v>"#));
        for cell in ["C1", "D1"] {
            assert!(cells.contains(&format!(r#"<c r="{cell}" t="s"><v>0</v>"#)));
        }
        let reopened = crate::Package::from_bytes(&output).unwrap();
        let sheet = reopened.workbook().sheet("Readings").unwrap().unwrap();
        let readings = sheet.readings().unwrap();
        let at = |column| {
            readings
                .get(crate::Address::at(0, column).unwrap())
                .unwrap()
                .unwrap()
        };
        assert_eq!(at(0).guide.text, "かぜ");
        assert_eq!(at(0).guide.runs, [(0, 1, 0, 2)]);
        assert_eq!(at(0).shared_key, at(2).shared_key);
        assert_ne!(at(0).shared_key, at(1).shared_key);
        assert!(at(0).visible && !at(2).visible);
        assert_eq!(at(2).alignment, crate::PhoneticAlignment::Center);
        assert_eq!(at(1).alignment, crate::PhoneticAlignment::Left);
        assert_eq!(at(3).kind, crate::PhoneticType::Hiragana);
    }

    #[test]
    fn rendered_formulas_keep_cache_types_escaping_and_array_ranges() {
        use crate::authoring::{Formula, ObjectParts, Range};
        let mut sheet = Sheet::new("Data");
        for (column, value) in [
            (0, Value::Blank),
            (1, Value::Text(0)),
            (2, Value::Number(3.0)),
        ] {
            sheet.cells.push(Cell {
                row: 0,
                column,
                xf: 0,
                value,
                formula: Some(Box::new(Formula {
                    expr: text::parse("IF(A3<4,1,0)").unwrap(),
                    kind: if column == 2 {
                        FormulaKind::Array(Range::new(0, 2, 5, 2))
                    } else {
                        FormulaKind::Normal
                    },
                })),
            });
        }
        let mut book = Workbook {
            sheets: vec![sheet],
            strings: vec![RichText::plain("<value>")],
            ..Default::default()
        };
        let expected = write(&book, &Options::new()).unwrap();
        let mut objects = ObjectParts::default();
        for (index, cell) in book.sheets[0].cells.iter_mut().enumerate() {
            objects.push_cell_formula(0, index, *cell.formula.take().unwrap());
        }
        let mut output = Vec::new();
        write_to_with_parts(
            &book,
            &Options::new(),
            Default::default(),
            objects,
            &mut output,
        )
        .unwrap();
        assert_eq!(output, expected);
    }

    #[test]
    fn blank_runs_preserve_dimensions_styles_and_shared_string_order() {
        let mut sheet = Sheet::new("Data");
        for row in 0..2 {
            sheet.cells.push(Cell {
                row,
                column: 1,
                value: Value::Text(0),
                formula: None,
                xf: 0,
            });
            sheet.cells.push(Cell {
                row,
                column: 25,
                value: Value::Blank,
                formula: None,
                xf: row,
            });
        }
        let mut book = Workbook {
            sheets: vec![sheet],
            strings: vec![RichText::plain("value")],
            ..Default::default()
        };
        let encode = |book: &Workbook, runs| {
            let mut objects = crate::authoring::ObjectParts::default();
            objects.set_blank_runs(0, runs);
            let mut out = Vec::new();
            write_to_with_parts(book, &Options::new(), Default::default(), objects, &mut out)?;
            Ok::<_, std::io::Error>(out)
        };
        assert!(encode(&book, vec![(0, 2)]).is_err());
        assert!(encode(&book, vec![(1, 27), (1, 28)]).is_err());
        let compact = encode(&book, vec![(1, 27), (3, 28)]).unwrap();
        let sheet = &mut book.sheets[0];
        for (i, end) in [(3, 28), (1, 27)] {
            for column in 26..=end {
                sheet.cells.push(Cell {
                    column,
                    ..sheet.cells[i].clone()
                });
            }
        }
        sheet.normalize();
        assert_eq!(compact, write(&book, &Options::new()).unwrap());
    }
}
