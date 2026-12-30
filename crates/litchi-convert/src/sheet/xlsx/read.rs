//! Reads a `litchi_xlsx::Package` into the neutral model.

#![allow(
    clippy::mutable_key_type,
    reason = "a style handle hashes and compares by its immutable format index"
)]

use std::collections::HashMap;

use litchi_core::{FileFormat, RGBColor};
use litchi_xlsx::style::cell_format as cf;
use litchi_xlsx::{Cell as XCell, Package, Value as XValue};

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::formula::{ErrorValue, text};
use crate::sheet::model::{
    Alignment, Border, Cell, Color, ColumnInfo, DefinedName, Fill, Font, Formula, FormulaKind,
    HAlign, Line, LineStyle, Pane, Pattern, Range, RichText, RowInfo, Run, Script, Sheet,
    SheetKind, SheetView, Styles, Underline, VAlign, Value, Visibility, Workbook, Xf,
};

/// The extension audit already visits the admitted worksheet XML. Negative
/// matches let the converter skip full rule and style parses. A prefix or a
/// false positive still takes the typed parser path.
#[derive(Default)]
struct RuleSources {
    to_xlsb: bool,
    to_xls: bool,
    sheet_pivots: bool,
    #[cfg(feature = "ods")]
    to_ods: bool,
    validations: bool,
    formats: bool,
    filters: bool,
    dxfs: Vec<(crate::sheet::model::Dxf, bool)>,
}

// Only worksheet members already read for their grids can own these
// features. Resolve the workbook's sheet relationships before opening them.
// Thread payloads are unnecessary to report a lost conversation.
fn audit_extensions(
    package: &Package,
    to_xlsb: bool,
    recorder: &mut Recorder<'_>,
) -> Result<RuleSources> {
    let mut rules = RuleSources::default();
    use litchi_opc::constants::relationship_type as rt;
    let opc = package.clone().into_plain_opc();
    let read = |e| Error::read(FileFormat::Xlsx, litchi_xlsx::Error::from(e));
    let main = opc.main_document_part().map_err(read)?;
    let mut sheets: Vec<_> = main
        .rels()
        .iter()
        .filter(|r| !r.is_external() && matches!(r.reltype(), rt::WORKSHEET | rt::STRICT_WORKSHEET))
        .collect();
    // Findings, including the first loss in strict mode, follow a stable order.
    sheets.sort_unstable_by(|a, b| a.r_id().cmp(b.r_id()));
    // Use the admitted catalog to exclude unlisted worksheet relationships.
    let catalog = || {
        let parsed = litchi_xlsx::raw::parse_catalog(main.blob(), &package.source_limits())
            .map_err(|e| Error::read(FileFormat::Xlsx, e))?;
        Ok::<_, Error>(
            parsed
                .sheets
                .into_iter()
                .enumerate()
                .map(|(sheet, s)| (s.relationship_id, Location::Sheet { sheet }))
                .collect::<HashMap<_, _>>(),
        )
    };
    let linked = if sheets.len()
        > package
            .workbook_ref()
            .sheets()
            .filter(|s| s.kind() == litchi_xlsx::WorksheetKind::Worksheet)
            .count()
    {
        Some(catalog()?)
    } else {
        None
    };
    let positions = std::cell::OnceCell::new();
    for rel in sheets {
        if linked
            .as_ref()
            .is_some_and(|ids| !ids.contains_key(rel.r_id()))
        {
            continue;
        }
        let uri = rel.target_partname().map_err(read)?;
        let part = opc.get_part(&uri).map_err(read)?;
        // Relationship order need not match tab order. Resolve tab ordinals
        // only on the first sheet that actually has something to report.
        let location = || {
            if !to_xlsb {
                return Location::Document;
            }
            linked
                .as_ref()
                .or_else(|| positions.get_or_init(|| catalog().ok()).as_ref())
                .and_then(|tabs| tabs.get(rel.r_id()))
                .copied()
                .unwrap_or(Location::Document)
        };
        if part
            .rels()
            .iter()
            .any(|r| !r.is_external() && r.reltype() == rt::THREADED_COMMENTS)
        {
            recorder.dropped(Category::Comments, location(), Reason::ThreadedConversation)?;
        }
        if to_xlsb {
            for category in super::objects::omitted(&opc, part.rels()) {
                rules.sheet_pivots |= category == Category::Pivots;
                recorder.dropped(category, location(), Reason::NotYetSupported)?;
            }
        }
        let bytes = part.blob();
        let Ok(xml) = std::str::from_utf8(bytes) else {
            rules.formats = true;
            rules.validations = true;
            rules.filters = true;
            continue;
        };
        rules.formats |= xml.contains("conditionalFormatting");
        rules.validations |= xml.contains("dataValidation");
        rules.filters |= xml.contains("autoFilter");
        if xml.contains("sparklineGroups") {
            match litchi_xlsx::sheet::sparklines::parse_groups(xml) {
                Ok(groups) if !groups.is_empty() => {
                    recorder.dropped(Category::Sparklines, location(), Reason::NotYetSupported)?
                },
                Err(_) => {
                    recorder.degraded(Category::Sparklines, location(), Reason::UnreadableSource)?
                },
                _ => {},
            }
        }
        if xml.contains("scenarios") {
            match litchi_xlsx::scenarios::parse_worksheet_scenarios(bytes) {
                Ok(Some(s)) if !s.scenarios().is_empty() => {
                    recorder.dropped(Category::Scenarios, location(), Reason::NotYetSupported)?
                },
                Err(_) => {
                    recorder.degraded(Category::Scenarios, location(), Reason::UnreadableSource)?
                },
                _ => {},
            }
        }
    }
    Ok(rules)
}

/// Reads `package` into a workbook.
pub(crate) fn read(
    package: &Package,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
) -> Result<crate::sheet::ir::Model> {
    read_workbook(package, target, recorder, |_| {})
}

/// ODS needs both the effective cell format and the original type of ISO date strings.
#[cfg(feature = "ods")]
pub(in crate::sheet) fn read_for_ods(
    package: &Package,
    recorder: &mut Recorder<'_>,
    record_date: impl FnMut(u32),
) -> Result<crate::sheet::ir::Model> {
    read_workbook(package, FileFormat::Ods, recorder, record_date)
}

fn read_workbook(
    package: &Package,
    target: FileFormat,
    recorder: &mut Recorder<'_>,
    mut record_date: impl FnMut(u32),
) -> Result<crate::sheet::ir::Model> {
    // Both binary formats share plain strings.
    let mut plain_indices = matches!(target, FileFormat::Xls | FileFormat::Xlsb).then(HashMap::new);
    let mut storage = Vec::new();
    let mut objects = litchi_xlsx::authoring::ObjectParts::default();
    let mut styles = StyleReader {
        resolve_defaults: target == FileFormat::Ods,
        keep_text_metadata: target == FileFormat::Xlsb,
        formatted: HashMap::new(),
    };
    let source = package.workbook();
    objects.set_full_calculation_on_load(source.full_calculation_on_load());
    match source.calculation_mode() {
        Ok(Some(mode)) => objects.set_calculation_mode(mode),
        Ok(None) => {},
        Err(_) => recorder.degraded(
            Category::Calculation,
            Location::Document,
            Reason::UnreadableSource,
        )?,
    }
    let mut workbook = Workbook {
        date1904: source.date_system() == litchi_xlsx::DateSystem::Excel1904,
        ..Workbook::default()
    };
    workbook.properties = package.metadata().unwrap_or_default();
    // The converted workbook is authored by litchi, not the source
    // application.
    workbook.properties.application = Some(litchi_core::producer::NAME.to_owned());
    if let Ok(app) = package.app_props()
        && let Some(app) = app
    {
        let _ = app;
    }
    if let Some(active) = source.active_sheet() {
        workbook.active_sheet = active.position();
    }
    match source.first_sheet() {
        Ok(Some(first)) => workbook.first_visible_sheet = first as usize,
        Ok(None) => {},
        Err(_) => recorder.degraded(
            Category::SheetViews,
            Location::Document,
            Reason::UnreadableSource,
        )?,
    }
    if let Ok(Some(protection)) = source.workbook_protection_metadata() {
        workbook.protection.structure = protection.structure_locked();
        workbook.protection.windows = protection.windows_locked();
    }
    let mut rules = audit_extensions(package, target == FileFormat::Xlsb, recorder)?;
    rules.to_xlsb = target == FileFormat::Xlsb;
    rules.to_xls = target == FileFormat::Xls;
    #[cfg(feature = "ods")]
    {
        rules.to_ods = target == FileFormat::Ods;
    }
    if rules.formats {
        rules.dxfs = source
            .differential_formats()
            .unwrap_or_default()
            .iter()
            .map(differential)
            .collect();
    }
    let positions = styles.read(&source, &mut workbook.styles, &mut objects);
    let xf_index: HashMap<litchi_xlsx::Style, u32> = source
        .styles()
        .map(|table| {
            table
                .iter()
                .enumerate()
                .filter_map(|(position, style)| {
                    let position = u32::try_from(position).ok()?;
                    Some((style, positions.get(&position).copied().unwrap_or(0)))
                })
                .collect()
        })
        .unwrap_or_default();
    for worksheet in source.sheets() {
        let index = worksheet.position();
        let mut data = crate::sheet::model::SheetStorage::default();
        let mut sheet = Sheet::new(worksheet.name());
        sheet.visibility = match worksheet.visibility() {
            litchi_xlsx::Visibility::Hidden => Visibility::Hidden,
            litchi_xlsx::Visibility::VeryHidden => Visibility::VeryHidden,
            _ => Visibility::Visible,
        };
        sheet.kind = match worksheet.kind() {
            litchi_xlsx::WorksheetKind::Worksheet => SheetKind::Worksheet,
            litchi_xlsx::WorksheetKind::Chart => SheetKind::Chart,
            litchi_xlsx::WorksheetKind::Dialog => SheetKind::Dialog,
            litchi_xlsx::WorksheetKind::Macro => SheetKind::Macro,
            _ => SheetKind::Worksheet,
        };
        if sheet.kind == SheetKind::Worksheet {
            read_sheet(
                &worksheet,
                index,
                &mut sheet,
                &mut data,
                &mut objects,
                &mut workbook.strings,
                plain_indices.as_mut(),
                &mut record_date,
                &xf_index,
                &mut styles,
                &mut workbook.styles,
                &rules,
                recorder,
            )
            .map_err(|error| match error {
                ReadError::Leaf(error) => Error::read(FileFormat::Xlsx, error),
                ReadError::Convert(error) => error,
            })?;
        } else {
            recorder.dropped(
                Category::SheetKinds,
                Location::Sheet { sheet: index },
                Reason::NotYetSupported,
            )?;
        }
        if target == FileFormat::Xlsb || (cfg!(feature = "ods") && target == FileFormat::Ods) {
            storage.push(data);
        }
        workbook.sheets.push(sheet);
    }
    let bindings = read_names(&source, &mut workbook, recorder)?;
    for index in 0..workbook.sheets.len() {
        let location = Location::Sheet { sheet: index };
        let charts = package.chart_count(index).unwrap_or(0);
        if target == FileFormat::Ods {
            if charts != 0 {
                recorder.dropped(Category::Charts, location, Reason::NotYetSupported)?;
            }
        } else {
            for ordinal in 0..charts {
                recorder.dropped(
                    Category::Charts,
                    Location::SheetObject {
                        sheet: index,
                        index: ordinal,
                    },
                    Reason::NotYetSupported,
                )?;
            }
        }
        let elements = package.drawing_elements(index).unwrap_or_default();
        if target == FileFormat::Xlsb {
            use litchi_xlsx::drawing::edit::ElementKind;
            if charts == 0 && workbook.sheets[index].kind == SheetKind::Chart {
                recorder.dropped(Category::Charts, location, Reason::NotYetSupported)?;
            }
            if elements.iter().any(|e| {
                e.kind != ElementKind::Picture && !(e.kind == ElementKind::Frame && charts > 0)
            }) {
                recorder.dropped(Category::Shapes, location, Reason::NotYetSupported)?;
            }
        } else if !elements.is_empty() {
            recorder.dropped(Category::Shapes, location, Reason::NotYetSupported)?;
        }
    }
    if matches!(
        source.flavor(),
        litchi_xlsx::Flavor::MacroWorkbook | litchi_xlsx::Flavor::MacroTemplate
    ) {
        recorder.dropped(
            Category::Macros,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    if !rules.sheet_pivots && !source.pivot_caches().is_empty() {
        recorder.dropped(
            Category::Pivots,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    let mut external_links = Vec::new();
    if let Ok(mut links) = package.edit_external_links()
        && let Ok(entries) = links.entries()
    {
        let mut entries: Vec<_> = entries.iter().collect();
        entries.sort_by_key(|entry| entry.index);
        for entry in entries {
            let link = match (&entry.link, target) {
                (litchi_xlsx::external_links::Link::Workbook(book), FileFormat::Xls) => {
                    super::external::prepare(book)
                },
                _ => None,
            };
            if target != FileFormat::Ods
                && link.is_none()
                && matches!(entry.link, litchi_xlsx::external_links::Link::Workbook(_))
            {
                recorder.dropped(
                    Category::ExternalLinks,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            }
            external_links.push(link);
            let book = match &entry.link {
                litchi_xlsx::external_links::Link::Workbook(book) => {
                    if target == FileFormat::Xls && book.alternate_urls.is_some() {
                        recorder.degraded(
                            Category::ExternalLinks,
                            Location::Document,
                            Reason::NotRepresentable,
                        )?;
                    }
                    crate::sheet::model::ExternalBook {
                        target: book.target.target.clone(),
                        sheets: book.sheet_names.clone(),
                        names: book
                            .defined_names
                            .iter()
                            .map(|name| name.name.clone())
                            .collect(),
                    }
                },
                _ => {
                    recorder.dropped(
                        Category::ExternalLinks,
                        Location::Document,
                        Reason::NotYetSupported,
                    )?;
                    crate::sheet::model::ExternalBook::default()
                },
            };
            workbook.external_books.push(book);
        }
    }
    use crate::sheet::names::{Target, check_consumers};
    let destination = if target == FileFormat::Ods {
        Target::OpenFormula
    } else {
        Target::Excel(&external_links)
    };
    check_consumers(&mut workbook, &bindings, destination, recorder)?;
    let mut model = crate::sheet::ir::Model::from(workbook);
    model.objects = objects;
    model.external_links = external_links;
    model.storage = storage;
    Ok(model)
}

enum ReadError {
    Leaf(litchi_xlsx::Error),
    Convert(Error),
}

impl From<litchi_xlsx::Error> for ReadError {
    fn from(error: litchi_xlsx::Error) -> Self {
        Self::Leaf(error)
    }
}

impl From<Error> for ReadError {
    fn from(error: Error) -> Self {
        Self::Convert(error)
    }
}

pub(crate) fn color(color: &cf::Color) -> Color {
    let tint = |tint: &Option<cf::Tint>| {
        tint.map_or(0, |tint| {
            (tint.get() * 1000.0).round().clamp(-1000.0, 1000.0) as i16
        })
    };
    match color {
        cf::Color::Default { .. } => Color::Auto,
        cf::Color::Auto { .. } => Color::Auto,
        cf::Color::Rgb { value, tint: t } => {
            let rgb = RGBColor::new(value.red(), value.green(), value.blue());
            let t = tint(t);
            if t == 0 {
                Color::Rgb(rgb)
            } else {
                Color::Rgb(crate::sheet::numfmt::apply_tint(rgb, t))
            }
        },
        cf::Color::Theme { index, tint: t } => Color::Theme {
            slot: u8::try_from(*index).unwrap_or(0),
            tint: tint(t),
        },
        cf::Color::Indexed { index, .. } => Color::Indexed(u16::try_from(*index).unwrap_or(64)),
    }
}

fn font_color(color: &litchi_xlsx::style::stylesheet::font::FontColor) -> Color {
    use litchi_xlsx::style::stylesheet::font::FontColorKind as K;
    let tint = color.tint().map_or(0, |tint| {
        (tint.get() * 1000.0).round().clamp(-1000.0, 1000.0) as i16
    });
    match color.kind() {
        K::Default | K::Auto(_) => Color::Auto,
        K::Rgb(rgb) => {
            let value = RGBColor::new(rgb.red(), rgb.green(), rgb.blue());
            Color::Rgb(crate::sheet::numfmt::apply_tint(value, tint))
        },
        K::Theme(index) => Color::Theme {
            slot: u8::try_from(index).unwrap_or(0),
            tint,
        },
        K::Indexed(index) => Color::Indexed(u16::try_from(index).unwrap_or(64)),
    }
}

fn underline(value: Option<cf::Underline>) -> Underline {
    match value {
        None | Some(cf::Underline::None) => Underline::None,
        Some(cf::Underline::Single) => Underline::Single,
        Some(cf::Underline::Double) => Underline::Double,
        Some(cf::Underline::SingleAccounting) => Underline::SingleAccounting,
        Some(cf::Underline::DoubleAccounting) => Underline::DoubleAccounting,
    }
}

fn script(value: Option<cf::Script>) -> Script {
    match value {
        Some(cf::Script::Superscript) => Script::Superscript,
        Some(cf::Script::Subscript) => Script::Subscript,
        _ => Script::Baseline,
    }
}

fn height(size: Option<f64>) -> u16 {
    size.map_or(220, |size| (size * 20.0).round().clamp(20.0, 8191.0) as u16)
}

fn cell_font(font: &cf::Font) -> Font {
    Font {
        name: font.name().unwrap_or("Calibri").to_owned(),
        height: height(font.size()),
        bold: font.bold().unwrap_or(false),
        italic: font.italic().unwrap_or(false),
        strike: font.strike().unwrap_or(false),
        outline: font.outline().unwrap_or(false),
        shadow: font.shadow().unwrap_or(false),
        underline: underline(font.underline()),
        script: script(font.script()),
        color: font.color().map_or(Color::Auto, |value| color(&value)),
        family: font
            .family()
            .and_then(|family| u8::try_from(family).ok())
            .unwrap_or(0),
        charset: font
            .charset()
            .and_then(|charset| u8::try_from(charset).ok())
            .unwrap_or(0),
    }
}

fn run_font(font: &litchi_xlsx::style::stylesheet::font::Font) -> Font {
    Font {
        name: font.name.clone().unwrap_or_else(|| "Calibri".to_owned()),
        height: height(font.size),
        bold: font.bold,
        italic: font.italic,
        strike: font.strike,
        outline: false,
        shadow: false,
        underline: underline(font.underline),
        script: script(font.script),
        color: font.color.as_ref().map_or(Color::Auto, font_color),
        family: font
            .family
            .and_then(|family| u8::try_from(family).ok())
            .unwrap_or(0),
        charset: font
            .charset
            .and_then(|charset| u8::try_from(charset).ok())
            .unwrap_or(0),
    }
}

fn line(side: Option<&cf::Side>) -> Line {
    let Some(side) = side else {
        return Line::default();
    };
    Line {
        style: LineStyle::from_xml(side.line.as_str()),
        color: side.color.as_ref().map_or(Color::Auto, color),
    }
}

fn border(border: &cf::Border) -> Border {
    let diagonal = border.diagonal.as_ref();
    let direction = diagonal.and_then(cf::Diagonal::dir);
    Border {
        left: line(border.left.as_ref().or(border.start.as_ref())),
        right: line(border.right.as_ref().or(border.end.as_ref())),
        top: line(border.top.as_ref()),
        bottom: line(border.bottom.as_ref()),
        diagonal: line(diagonal.and_then(cf::Diagonal::side)),
        diagonal_up: matches!(direction, Some(cf::Dir::Up | cf::Dir::Both)),
        diagonal_down: matches!(direction, Some(cf::Dir::Down | cf::Dir::Both)),
    }
}

fn pattern(value: Option<cf::Pattern>) -> Pattern {
    value
        .and_then(|value| cf::Pattern::ALL.iter().position(|held| *held == value))
        .and_then(|index| Pattern::ALL.get(index).copied())
        .unwrap_or(Pattern::None)
}

fn fill(fill: &cf::Fill) -> Fill {
    match fill {
        cf::Fill::Pattern(pattern_fill) => {
            let pattern = pattern(pattern_fill.pattern());
            Fill {
                pattern,
                foreground: pattern_fill
                    .foreground()
                    .map_or(Color::Auto, |value| color(&value)),
                background: pattern_fill
                    .background()
                    .map_or(Color::Auto, |value| color(&value)),
                gradient: false,
            }
        },
        cf::Fill::Gradient(gradient) => Fill {
            pattern: Pattern::Solid,
            foreground: gradient
                .stops()
                .first()
                .map_or(Color::Auto, |stop| color(&stop.color())),
            background: Color::Auto,
            gradient: true,
        },
        #[allow(unreachable_patterns, reason = "the fill enum may grow")]
        _ => Fill::default(),
    }
}

fn alignment(alignment: Option<&cf::Alignment>) -> Alignment {
    let Some(alignment) = alignment else {
        return Alignment::default();
    };
    Alignment {
        horizontal: alignment
            .horizontal
            .map_or(HAlign::General, |value| HAlign::from_xml(value.as_str())),
        vertical: alignment
            .vertical
            .map_or(VAlign::Bottom, |value| VAlign::from_xml(value.as_str())),
        wrap: alignment.wrap_text,
        shrink: alignment.shrink_to_fit,
        rotation: alignment.text_rotation.map_or(0, cf::Rotation::get),
        indent: alignment.indent.map_or(0, cf::Indent::get),
        reading_order: alignment.reading_order.map_or(0, cf::Reading::get),
    }
}

fn intern<T: PartialEq>(table: &mut Vec<T>, value: T) -> u32 {
    let index = table
        .iter()
        .position(|held| *held == value)
        .unwrap_or_else(|| {
            table.push(value);
            table.len() - 1
        });
    u32::try_from(index).unwrap_or(0)
}

/// Converts the shared cell formats.
#[derive(Default)]
struct StyleReader {
    resolve_defaults: bool,
    keep_text_metadata: bool,
    formatted: HashMap<litchi_xlsx::workbook::readings::SharedTextKey, u32>,
}

impl StyleReader {
    /// Intern a guide independently of the plain-string index. Its font
    /// refers to the source font table, not to the table of cell XFs.
    fn reading(
        &mut self,
        source: &litchi_xlsx::workbook::readings::CellReading<'_>,
        text: &str,
        strings: &mut Vec<RichText>,
        styles: &mut Styles,
        objects: &mut litchi_xlsx::authoring::ObjectParts,
    ) -> u32 {
        if let Some(index) = source.shared_key.and_then(|key| self.formatted.get(&key)) {
            return *index;
        }
        let index = u32::try_from(strings.len()).unwrap_or(0);
        let mut value = source.rich_text.map_or_else(
            || RichText::plain(text),
            |r| rich_text(r, styles, self.keep_text_metadata.then_some(&mut *objects)),
        );
        if self.keep_text_metadata {
            let mut guide = source.guide.clone();
            guide.font = source
                .font
                .map_or(0, |f| text_font(styles, objects, cell_font(f), f.scheme()));
            value.phonetic = Some(guide);
            objects.set_phonetic_format(index, source.kind, source.alignment);
        }
        strings.push(value);
        if let Some(key) = source.shared_key {
            self.formatted.insert(key, index);
        }
        index
    }

    /// Fills `styles` and returns the model XF of each source XF index.
    fn read(
        &mut self,
        workbook: &litchi_xlsx::Workbook,
        styles: &mut Styles,
        objects: &mut litchi_xlsx::authoring::ObjectParts,
    ) -> HashMap<u32, u32> {
        let mut map = HashMap::new();
        let Ok(source) = workbook.styles() else {
            return map;
        };
        styles.fonts.clear();
        styles.cell_xfs.clear();
        for (index, style) in source.iter().enumerate() {
            let Ok(format) = style.format() else {
                styles.cell_xfs.push(Xf::default());
                continue;
            };
            let font = format.font().map(cell_font).unwrap_or_default();
            let number_format = format.number_format();
            let id = cf::raw::number_format_id(&number_format);
            let id = u16::try_from(id).unwrap_or(0);
            if !crate::sheet::numfmt::is_builtin_id(id)
                && let Some(code) = number_format.code()
                && !styles.number_formats.iter().any(|(held, _)| *held == id)
            {
                styles.number_formats.push((id, code.to_owned()));
            }
            let protection = format.protection();
            let xf = Xf {
                // An unformatted run can switch back to the default font.
                font: if self.keep_text_metadata {
                    text_font(
                        styles,
                        objects,
                        font,
                        format.font().and_then(cf::Font::scheme),
                    )
                } else {
                    intern(&mut styles.fonts, font)
                },
                number_format: id,
                fill: format
                    .fill()
                    .map_or(0, |value| intern(&mut styles.fills, fill(value))),
                border: format
                    .border()
                    .map_or(0, |value| intern(&mut styles.borders, border(value))),
                alignment: alignment(format.alignment()),
                locked: protection.and_then(|value| value.locked()).unwrap_or(true),
                hidden: protection.and_then(|value| value.hidden()).unwrap_or(false),
                quote_prefix: format.quote_prefix(),
                parent: Some(0),
            };
            map.insert(
                u32::try_from(index).unwrap_or(0),
                u32::try_from(styles.cell_xfs.len()).unwrap_or(0),
            );
            styles.cell_xfs.push(xf);
        }
        if styles.fonts.is_empty() {
            styles.fonts.push(Font::default());
        }
        if styles.cell_xfs.is_empty() {
            styles.cell_xfs.push(Xf::default());
        }
        map
    }

    fn style_index(
        &self,
        worksheet: &litchi_xlsx::Worksheet,
        styles: &HashMap<litchi_xlsx::Style, u32>,
        at: litchi_xlsx::Address,
        sheet: &Sheet,
    ) -> u32 {
        match worksheet.local_style(at) {
            Ok(Some(litchi_xlsx::LocalStyle::Shared(style))) => {
                styles.get(&style).copied().unwrap_or(0)
            },
            Ok(Some(litchi_xlsx::LocalStyle::Default)) if self.resolve_defaults => {
                // An explicit reference to XF zero overrides both defaults.
                // Only a missing cell style reaches this branch.
                if let Some(xf) = sheet.rows.get(&at.row().get()).and_then(|info| info.xf) {
                    return xf;
                }
                let col = at.column().get();
                let index = sheet.columns.partition_point(|span| span.last < col);
                sheet
                    .columns
                    .get(index)
                    .filter(|span| span.first <= col)
                    .and_then(|span| span.xf)
                    .unwrap_or(0)
            },
            _ => 0,
        }
    }
}

fn value(
    value: &XValue,
    strings: &mut Vec<RichText>,
    plain_indices: Option<&mut HashMap<litchi_xlsx::cell::Text, u32>>,
    record_date: &mut impl FnMut(u32),
) -> Value {
    match value {
        XValue::Bool(flag) => Value::Bool(*flag),
        XValue::Number(number) => number.as_f64().map_or(Value::Blank, Value::Number),
        XValue::Text(text) => {
            let id = u32::try_from(strings.len()).unwrap_or(0);
            if let Some(indices) = plain_indices {
                if let Some(existing) = indices.get(text) {
                    return Value::Text(*existing);
                }
                indices.insert(text.clone(), id);
            }
            strings.push(RichText::plain(text.as_str()));
            Value::Text(id)
        },
        XValue::Date(date) => {
            let id = u32::try_from(strings.len()).unwrap_or(0);
            strings.push(RichText::plain(date.as_str()));
            record_date(id);
            Value::Text(id)
        },
        XValue::Error(error) => error_value(error).map_or(Value::Blank, Value::Error),
        #[allow(unreachable_patterns, reason = "the value enum may grow")]
        _ => Value::Blank,
    }
}

fn error_value(error: &litchi_xlsx::ErrorValue) -> Option<ErrorValue> {
    use litchi_xlsx::ErrorValue as E;
    Some(match error {
        E::Null => ErrorValue::Null,
        E::DivZero => ErrorValue::Div0,
        E::Value => ErrorValue::Value,
        E::Ref => ErrorValue::Ref,
        E::Name => ErrorValue::Name,
        E::Num => ErrorValue::Num,
        E::NotAvailable => ErrorValue::NA,
        E::GettingData => ErrorValue::GettingData,
        E::Spill => ErrorValue::Spill,
        E::Calc => ErrorValue::Calc,
        _ => ErrorValue::Value,
    })
}

fn read_dimensions(
    worksheet: &litchi_xlsx::Worksheet,
    sheet: &mut Sheet,
    style_handles: &HashMap<litchi_xlsx::Style, u32>,
    resolve_defaults: bool,
) -> std::result::Result<(), ReadError> {
    if let Some(defaults) = worksheet.defaults()? {
        sheet.default_row_height = Some((defaults.height().get() * 20.0).round() as u16);
        sheet.default_column_width = Some(f64::from(defaults.base_width()));
    }
    for row in worksheet.rows()? {
        if !row.stored() {
            continue;
        }
        let style = worksheet
            .row_style(row.index())
            .ok()
            .flatten()
            .and_then(|local| match local {
                litchi_xlsx::LocalStyle::Shared(style) => style_handles.get(&style).copied(),
                _ => None,
            });
        let info = RowInfo {
            height: row
                .custom_height()
                .then(|| {
                    row.height()
                        .map(|height| (height.get() * 20.0).round() as u16)
                })
                .flatten(),
            hidden: row.hidden(),
            outline: row.outline().get(),
            collapsed: row.collapsed(),
            xf: if resolve_defaults {
                row.custom_format().then_some(style.unwrap_or(0))
            } else {
                style
            },
        };
        if info != RowInfo::default() {
            sheet.rows.insert(row.index().get(), info);
        }
    }
    for column in worksheet.columns()? {
        if !column.stored() {
            continue;
        }
        let position = column.index().get();
        let style = worksheet
            .column_style(column.index())
            .ok()
            .flatten()
            .and_then(|local| match local {
                litchi_xlsx::LocalStyle::Shared(style) => style_handles.get(&style).copied(),
                _ => None,
            });
        let info = ColumnInfo {
            first: position,
            last: position,
            width: column.width().map(|width| width.get()),
            hidden: column.hidden(),
            outline: column.outline().get(),
            collapsed: column.collapsed(),
            xf: style,
        };
        match sheet.columns.last_mut() {
            Some(last)
                if last.last + 1 == position
                    && ColumnInfo {
                        first: position,
                        last: position,
                        ..*last
                    } == info =>
            {
                last.last = position;
            },
            _ => sheet.columns.push(info),
        }
    }
    Ok(())
}

/// Only expressions independent of the later name and link checks can
/// release their trees while reading the grid.
pub(in crate::sheet) fn independent_formula(expr: &crate::sheet::formula::Expr) -> bool {
    use crate::sheet::formula::{Expr, Function, SheetScope, functions};
    let mut independent = true;
    expr.walk(&mut |node| {
        independent &= match node {
            Expr::Name(_) | Expr::Call(Function::Custom(_), _) => false,
            Expr::Call(Function::Named(name), _) => functions::biff12_by_name(name).is_some(),
            Expr::Reference(r) => !matches!(r.scope, SheetScope::External { .. }),
            _ => true,
        };
    });
    independent
}

/// A broken shared group can leave a scalar expression on its master
/// and only a cached value on its followers. The normal cell iterator
/// sees the latter as ordinary values, so consult the reader's repairs.
fn report_discarded_formulas(
    worksheet: &litchi_xlsx::Worksheet,
    index: usize,
    sheet: &Sheet,
    recorder: &mut Recorder<'_>,
) -> std::result::Result<(), ReadError> {
    use litchi_xlsx::{CellDefect, Defect, ToleranceLocation};

    let repairs = worksheet.tolerance_report()?;
    let mut remaining = repairs.discarded_shared_formulas();
    if remaining == 0 {
        return Ok(());
    }
    for repair in repairs {
        let (Defect::Cell(CellDefect::BrokenSharedFormulaGroup), ToleranceLocation::Cell(at)) =
            (&repair.defect, &repair.location)
        else {
            continue;
        };
        if matches!(worksheet.cell(*at)?.stored(), Some(XCell::Formula(_))) {
            continue;
        }
        let row = at.row().get();
        let column = at.column().get();
        let cache = sheet
            .cells
            .binary_search_by_key(&(row, column), |cell| (cell.row, cell.column))
            .map_or(&Value::Blank, |i| &sheet.cells[i].value);
        crate::sheet::names::lost_formula(
            recorder,
            Location::Cell {
                sheet: index,
                row,
                column,
            },
            cache,
        )?;
        remaining -= 1;
        if remaining == 0 {
            return Ok(());
        }
    }
    // The defect sample is bounded. Do not let an unrecorded loss pass
    // a strict export, or invent an address for it.
    recorder.dropped(
        Category::Formulas,
        Location::Sheet { sheet: index },
        Reason::UnreadableSource,
    )?;
    Ok(())
}

#[allow(
    clippy::too_many_arguments,
    reason = "the sheet reader threads the workbook-wide tables it fills"
)]
fn read_sheet(
    worksheet: &litchi_xlsx::Worksheet,
    index: usize,
    sheet: &mut Sheet,
    data: &mut crate::sheet::model::SheetStorage,
    objects: &mut litchi_xlsx::authoring::ObjectParts,
    strings: &mut Vec<RichText>,
    mut plain_indices: Option<&mut HashMap<litchi_xlsx::cell::Text, u32>>,
    record_date: &mut impl FnMut(u32),
    xf_index: &HashMap<litchi_xlsx::Style, u32>,
    reader: &mut StyleReader,
    styles: &mut Styles,
    rules: &RuleSources,
    recorder: &mut Recorder<'_>,
) -> std::result::Result<(), ReadError> {
    let style_handles = xf_index;
    read_dimensions(worksheet, sheet, style_handles, reader.resolve_defaults)?;
    if let Some(extent) = worksheet.stored_extent()? {
        let readings = worksheet.readings()?;
        for (at, cell) in worksheet.cells(extent)? {
            let row = at.row().get();
            let column = at.column().get();
            let xf = reader.style_index(worksheet, style_handles, at, sheet);
            let (cell_value, mut formula) = match cell {
                XCell::Empty => (Value::Blank, None),
                XCell::Value(source @ XValue::Text(text)) => {
                    let location = Location::Cell {
                        sheet: index,
                        row,
                        column,
                    };
                    let converted = match readings.get(at) {
                        Ok(Some(reading)) => {
                            if reader.keep_text_metadata {
                                if reading.visible {
                                    objects.show_phonetic(index, row, column);
                                }
                                if reading.font.is_none() {
                                    recorder.degraded(
                                        Category::CharacterFormatting,
                                        location,
                                        Reason::UnreadableSource,
                                    )?;
                                }
                            } else if !reading.guide.text.is_empty() {
                                recorder.dropped(
                                    Category::CharacterFormatting,
                                    location,
                                    Reason::NotYetSupported,
                                )?;
                            }
                            Value::Text(reader.reading(
                                &reading,
                                text.as_str(),
                                strings,
                                styles,
                                objects,
                            ))
                        },
                        Ok(None) if worksheet.has_rich_text(at)? => {
                            let key = readings.shared_key(at);
                            if let Some(id) = key.and_then(|key| reader.formatted.get(&key)) {
                                Value::Text(*id)
                            } else if let Some(rich) = worksheet.display_runs(at)? {
                                let id = u32::try_from(strings.len()).unwrap_or(0);
                                strings.push(rich_text(
                                    &rich,
                                    styles,
                                    reader.keep_text_metadata.then_some(&mut *objects),
                                ));
                                if let Some(key) = key {
                                    reader.formatted.insert(key, id);
                                }
                                Value::Text(id)
                            } else {
                                recorder.degraded(
                                    Category::CharacterFormatting,
                                    location,
                                    Reason::UnreadableSource,
                                )?;
                                value(source, strings, plain_indices.as_deref_mut(), record_date)
                            }
                        },
                        Ok(None) => {
                            value(source, strings, plain_indices.as_deref_mut(), record_date)
                        },
                        Err(_) => {
                            recorder.degraded(
                                Category::CharacterFormatting,
                                location,
                                Reason::UnreadableSource,
                            )?;
                            value(source, strings, plain_indices.as_deref_mut(), record_date)
                        },
                    };
                    (converted, None)
                },
                XCell::Value(source) => (
                    value(source, strings, plain_indices.as_deref_mut(), record_date),
                    None,
                ),
                XCell::Formula(source) => {
                    let cached = source.cached().map_or(Value::Blank, |cache| {
                        value(
                            cache.value(),
                            strings,
                            plain_indices.as_deref_mut(),
                            record_date,
                        )
                    });
                    let kind = match source.kind() {
                        litchi_xlsx::formula::Kind::Array { range } => Some(FormulaKind::Array(
                            range
                                .as_ref()
                                .and_then(|range| Range::parse(range.as_str()))
                                .unwrap_or(Range::cell(row, column)),
                        )),
                        litchi_xlsx::formula::Kind::Scalar => Some(FormulaKind::Normal),
                        _ => None,
                    };
                    let unsupported = kind.is_none();
                    let parsed = kind.and_then(|kind| {
                        let text = source.text();
                        if text.is_empty() {
                            return None;
                        }
                        text::parse(text).ok().map(|expr| Formula { expr, kind })
                    });
                    // The native compiler can encode deeper expressions without
                    // a tree. Only bypass name resolution for a self-contained
                    // scalar that compiles without any workbook context.
                    if parsed.is_none()
                        && rules.to_xlsb
                        && matches!(source.kind(), litchi_xlsx::formula::Kind::Scalar)
                        && litchi_xlsb::package::formula::text::Compiler::compile(source.text())
                            .is_ok()
                    {
                        data.binary_formulas
                            .push((sheet.cells.len(), source.text().to_owned()));
                    } else if parsed.is_none() && (unsupported || !source.text().is_empty()) {
                        crate::sheet::names::lost_formula(
                            recorder,
                            Location::Cell {
                                sheet: index,
                                row,
                                column,
                            },
                            &cached,
                        )?;
                    }
                    (cached, parsed.map(Box::new))
                },
                _ => (Value::Blank, None),
            };
            #[cfg(feature = "ods")]
            if rules.to_ods {
                crate::sheet::ods::prepare_formula(data, row, column, &cell_value, &mut formula);
            }
            if rules.to_xlsb
                && cell_value != Value::Blank
                && let Some(f) = &formula
                && matches!(f.kind, FormulaKind::Normal)
                && independent_formula(&f.expr)
            {
                let text = crate::sheet::xlsb::write::xlsb_text(&f.expr);
                data.binary_formulas.push((sheet.cells.len(), text));
                formula = None;
            }
            sheet.cells.push(Cell {
                row,
                column,
                xf,
                value: cell_value,
                formula,
            });
        }
    }
    sheet.normalize();
    report_discarded_formulas(worksheet, index, sheet, recorder)?;
    for merge in worksheet.merges()? {
        let start = merge.start();
        let (last_row, last_column) = merge.end();
        sheet.merges.push(Range::new(
            start.row().get(),
            start.column().get(),
            last_row.saturating_sub(1),
            last_column.saturating_sub(1),
        ));
    }
    if let Some(views) = worksheet.views()?
        && let Some(entry) = views.entries().first()
    {
        sheet.view = read_view(entry.view());
    }
    let links = worksheet.hyperlinks();
    if rules.to_xlsb && links.is_err() {
        recorder.dropped(
            Category::Hyperlinks,
            Location::Sheet { sheet: index },
            Reason::UnreadableSource,
        )?;
    }
    for link in links.unwrap_or_default() {
        let range = link.reference().range();
        let start = range.start();
        let (last_row, last_column) = range.end();
        sheet.hyperlinks.push(crate::sheet::model::Hyperlink {
            range: Range::new(
                start.row().get(),
                start.column().get(),
                last_row.saturating_sub(1),
                last_column.saturating_sub(1),
            ),
            target: link.external_target().map(str::to_owned),
            location: link.location().map(str::to_owned),
            display: link.display().map(str::to_owned),
            tooltip: link.tooltip().map(str::to_owned),
        });
    }
    if let Ok(Some(comments)) = worksheet.comments() {
        for (cell_ref, comment) in comments.iter() {
            if let Some(range) = Range::parse(cell_ref) {
                sheet.comments.push(crate::sheet::model::Comment {
                    row: range.first_row,
                    column: range.first_column,
                    author: comment.author.clone(),
                    text: comment.text.clone(),
                    visible: false,
                });
            }
        }
        crate::sheet::model::place_notes(sheet, index, worksheet.note_boxes(), objects);
    }
    let location = Location::Sheet { sheet: index };

    let tables = if rules.to_xlsb {
        worksheet.has_tables().unwrap_or(false)
    } else {
        !worksheet.tables().unwrap_or_default().is_empty()
    };
    if tables {
        recorder.dropped(Category::WorksheetTables, location, Reason::NotYetSupported)?;
    }
    read_features(worksheet, index, sheet, objects, rules, data, recorder)?;
    let protection = worksheet.protection()?;
    if let Some(protection) = protection.sheet_protection() {
        sheet.protection.protected = protection.sheet_locked();
        sheet.protection.objects = protection.objects_locked();
        sheet.protection.scenarios = protection.scenarios_locked();
    }
    Ok(())
}

/// A theme can currently resolve to the same typeface as a fixed font.
/// Keep the distinct selections when assigning the authored font index.
fn text_font(
    styles: &mut Styles,
    objects: &mut litchi_xlsx::authoring::ObjectParts,
    font: Font,
    scheme: Option<cf::Scheme>,
) -> u32 {
    let scheme = scheme.unwrap_or(cf::Scheme::None);
    if let Some((index, _)) = styles
        .fonts
        .iter()
        .enumerate()
        .find(|(index, held)| **held == font && objects.font_scheme(*index as u32) == scheme)
    {
        return index as u32;
    }
    let index = styles.fonts.len() as u32;
    styles.fonts.push(font);
    objects.set_font_scheme(index, scheme);
    index
}

fn rich_text(
    rich: &litchi_xlsx::RichText,
    styles: &mut Styles,
    mut objects: Option<&mut litchi_xlsx::authoring::ObjectParts>,
) -> RichText {
    let mut text = String::new();
    let mut runs = Vec::new();
    let mut position = 0u32;
    for run in rich.runs() {
        // Empty XML runs have no character to style. They would create
        // duplicate offsets or an offset beyond the last character.
        if run.text().is_empty() {
            continue;
        }
        if run.is_formatted()
            && let Ok(font) = run.font()
        {
            let scheme = font.scheme;
            let mut font = run_font(&font);
            font.outline = run.outline().unwrap_or(false);
            font.shadow = run.shadow().unwrap_or(false);
            runs.push(Run {
                start: position,
                font: match objects.as_deref_mut() {
                    Some(parts) => text_font(styles, parts, font, scheme),
                    None => intern(&mut styles.fonts, font),
                },
            });
        } else if !runs.is_empty() || position > 0 {
            runs.push(Run {
                start: position,
                font: 0,
            });
        }
        text.push_str(run.text());
        position += u32::try_from(run.text().encode_utf16().count()).unwrap_or(0);
    }
    RichText {
        text,
        runs,
        phonetic: None,
    }
}

fn cell_at(cell: litchi_xlsx::Address) -> (u32, u32) {
    (cell.row().get(), cell.column().get())
}

pub(crate) fn read_view(view: &litchi_sheet::view::View) -> SheetView {
    let (top_row, left_column) = cell_at(view.origin);
    let mut model = SheetView {
        selected: view.tab_selected,
        gridlines: view.display.grid_lines,
        headers: view.display.row_column_headers,
        zeros: view.display.zero_values,
        right_to_left: view.display.right_to_left,
        formulas: view.display.show_formulas,
        page_layout_break: matches!(view.mode, litchi_sheet::view::Mode::PageBreakPreview),
        zoom: Some(view.zoom.current.get()).filter(|zoom| *zoom != 100),
        top_row,
        left_column,
        pane: None,
        active_cell: None,
        selection: Vec::new(),
    };
    if let Some(pane) = &view.pane {
        let (top_row, left_column) = cell_at(pane.top_left);
        let x = pane.horizontal.map_or(0.0, |split| split.get());
        let y = pane.vertical.map_or(0.0, |split| split.get());
        model.pane = Some(match pane.state {
            litchi_sheet::view::State::Frozen => Pane::Frozen {
                rows: y as u32,
                columns: x as u32,
                top_row,
                left_column,
            },
            _ => Pane::Split {
                x,
                y,
                top_row,
                left_column,
            },
        });
    }
    if let Some(selection) = view.selections.last() {
        model.active_cell = Some(cell_at(selection.active_cell()));
        model.selection = selection
            .ranges()
            .iter()
            .map(|range| {
                let start = range.start();
                let (last_row, last_column) = range.end();
                Range::new(
                    start.row().get(),
                    start.column().get(),
                    last_row.saturating_sub(1),
                    last_column.saturating_sub(1),
                )
            })
            .collect();
    }
    model
}

fn read_names(
    source: &litchi_xlsx::Workbook,
    workbook: &mut Workbook,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_sheet::names::NameTable> {
    let mut bindings = litchi_sheet::names::NameTable::default();
    for (index, name) in source.defined_names().iter().enumerate() {
        let binding = name.binding(index);
        bindings.push_binding(binding.clone());
        let formula = text::parse(&name.reference).ok();
        if formula.is_none() {
            recorder.dropped(
                Category::DefinedNames,
                Location::DefinedName { index },
                Reason::UnreadableSource,
            )?;
        }
        workbook.names.push(DefinedName {
            name: binding.spelling,
            builtin: binding.builtin,
            scope: binding.scope,
            hidden: name.hidden,
            function: name.function,
            comment: name.comment.clone(),
            formula,
        });
        recorder.published_name(index, workbook.names.len());
    }
    Ok(bindings)
}

/// The value of attribute `name` in the first element of `xml` that has it.
fn attribute<'a>(xml: &'a str, name: &str) -> Option<&'a str> {
    let needle = format!(" {name}=\"");
    let start = xml.find(&needle)? + needle.len();
    let end = xml[start..].find('"')? + start;
    Some(&xml[start..end])
}

fn flag(xml: &str, tag: &str) -> Option<bool> {
    let open = format!("<{tag}");
    let start = xml.find(&open)?;
    let rest = &xml[start + open.len()..];
    if !(rest.starts_with('/') || rest.starts_with('>') || rest.starts_with(' ')) {
        return None;
    }
    let element = &rest[..rest.find('>').unwrap_or(rest.len())];
    Some(!matches!(
        attribute(element, "val"),
        Some("0" | "false" | "none")
    ))
}

fn xml_color(xml: &str) -> Option<Color> {
    let element = &xml[..xml.find('>').unwrap_or(xml.len())];
    if let Some(rgb) = attribute(element, "rgb") {
        return crate::shared::color::parse_hex(rgb).map(Color::Rgb);
    }
    if let Some(theme) = attribute(element, "theme") {
        let tint = attribute(element, "tint")
            .and_then(|tint| tint.parse::<f64>().ok())
            .map_or(0, |tint| {
                (tint * 1000.0).round().clamp(-1000.0, 1000.0) as i16
            });
        return Some(Color::Theme {
            slot: theme.parse().unwrap_or(0),
            tint,
        });
    }
    attribute(element, "indexed")
        .and_then(|index| index.parse().ok())
        .map(Color::Indexed)
}

/// The font colour, font flags, fill and number format a differential
/// format sets.
fn differential(
    source: &litchi_xlsx::conditional_formatting::Differential,
) -> (crate::sheet::model::Dxf, bool) {
    let mut dxf = crate::sheet::model::Dxf::default();
    if let Some(font) = &source.font {
        let xml = String::from_utf8_lossy(font.raw_xml()).into_owned();
        dxf.bold = flag(&xml, "b");
        dxf.italic = flag(&xml, "i");
        dxf.strike = flag(&xml, "strike");
        dxf.underline = flag(&xml, "u").map(|on| {
            if on {
                Underline::Single
            } else {
                Underline::None
            }
        });
        dxf.font_color = xml
            .find("<color")
            .and_then(|start| xml_color(&xml[start..]));
    }
    if let Some(fill) = &source.fill {
        let xml = String::from_utf8_lossy(fill.raw_xml()).into_owned();
        let color = xml
            .find("<bgColor")
            .or_else(|| xml.find("<fgColor"))
            .and_then(|start| xml_color(&xml[start..]))
            .unwrap_or(Color::Auto);
        dxf.fill = Some(Fill {
            pattern: Pattern::Solid,
            foreground: color,
            background: color,
            gradient: false,
        });
    }
    if let Some(format) = &source.number_format {
        dxf.number_format = Some((u16::try_from(format.id).unwrap_or(0), format.code.clone()));
    }
    // An empty dxf is a legitimate no-op. A border-only style,
    // for example, also projects to an empty Dxf but does lose formatting.
    let omitted = source.border.is_some()
        || source.alignment.is_some()
        || source.protection.is_some()
        || !source.extensions.is_empty()
        || (source.font.is_some() && dxf == crate::sheet::model::Dxf::default())
        || source
            .font
            .as_ref()
            .is_some_and(|font| partial_font(&String::from_utf8_lossy(font.raw_xml())))
        || source.fill.as_ref().is_some_and(|fill| {
            let xml = String::from_utf8_lossy(fill.raw_xml()).into_owned();
            xml.contains("<gradientFill")
                || !matches!(attribute(&xml, "patternType"), None | Some("solid"))
        });
    (dxf, omitted)
}

/// Whether a differential font sets something the model has no place for.
fn partial_font(xml: &str) -> bool {
    xml.split('<').skip(1).any(|tag| {
        let name = tag.split([' ', '/', '>']).next().unwrap_or_default();
        let value = attribute(tag, "val");
        match name {
            // A closing tag, or one of the flags and colors `differential`
            // reads.
            "" | "font" | "b" | "i" | "strike" | "color" => false,
            "u" => !matches!(value, None | Some("single" | "none")),
            "vertAlign" => value != Some("baseline"),
            // Excel writes the flags a style clears too.
            _ => !matches!(value, Some("0" | "false")),
        }
    })
}

fn ranges_of<'a>(texts: impl Iterator<Item = &'a str>) -> Vec<Range> {
    texts.filter_map(Range::parse).collect()
}

/// Validations, conditional formats, filter, page setup, headers,
/// footers and page breaks of one sheet.
fn read_features(
    worksheet: &litchi_xlsx::Worksheet,
    index: usize,
    sheet: &mut Sheet,
    objects: &mut litchi_xlsx::authoring::ObjectParts,
    rules: &RuleSources,
    data: &mut crate::sheet::model::SheetStorage,
    recorder: &mut Recorder<'_>,
) -> std::result::Result<(), ReadError> {
    use crate::sheet::model::{CfRule, CompareOp, ConditionalFormat, DvKind, Validation};
    use litchi_xlsx::conditional_formatting::{DifferentialRef, Kind};
    let location = Location::Sheet { sheet: index };
    let mut dv_index = 0;
    let mut validations = Vec::new();
    let collections = if rules.validations {
        match worksheet.data_validations() {
            Ok(collections) => collections,
            Err(_) => {
                recorder.dropped(Category::DataValidation, location, Reason::UnreadableSource)?;
                Vec::new()
            },
        }
    } else {
        Vec::new()
    };
    for collection in collections {
        for validation in collection.validations() {
            let location = Location::SheetObject {
                sheet: index,
                index: dv_index,
            };
            dv_index += 1;
            let formula1 = match validation.formula1() {
                Some(litchi_xlsx::data_validation::ListSource::Formula(formula)) => {
                    let text = formula.as_str();
                    // A single quoted choice list needs no expression parser.
                    // Doubled quotes or embedded expressions take the full path.
                    if let Some(value) = text.strip_prefix('"').and_then(|s| s.strip_suffix('"'))
                        && !value.contains('"')
                    {
                        Some(crate::sheet::formula::Expr::Text(value.to_owned()))
                    } else {
                        text::parse(text).ok()
                    }
                },
                Some(litchi_xlsx::data_validation::ListSource::QuotedList(list)) => {
                    Some(crate::sheet::formula::Expr::Text(list.clone()))
                },
                None => None,
            };
            let formula2 = validation
                .formula2()
                .and_then(|f| text::parse(f.as_str()).ok());
            if (validation.formula1().is_some() && formula1.is_none())
                || (validation.formula2().is_some() && formula2.is_none())
            {
                recorder.dropped(
                    Category::DataValidation,
                    location,
                    Reason::FormulaNotTranslatable,
                )?;
                continue;
            }
            validations.push(dv_index - 1);
            sheet.validations.push(Validation {
                ranges: ranges_of(
                    validation
                        .sqref()
                        .ranges()
                        .iter()
                        .map(|range| range.as_str()),
                ),
                kind: DvKind::ALL
                    .into_iter()
                    .find(|kind| kind.xml() == validation.validation_type().as_str())
                    .unwrap_or(DvKind::Any),
                operator: CompareOp::from_xml(validation.operator().as_str()).unwrap_or_default(),
                error_style: match validation.error_style().as_str() {
                    "warning" => 1,
                    "information" => 2,
                    _ => 0,
                },
                allow_blank: validation.allow_blank(),
                show_dropdown: !validation.show_drop_down(),
                show_input: validation.show_input_message(),
                show_error: validation.show_error_message(),
                prompt_title: validation.prompt_title().map(str::to_owned),
                prompt: validation.prompt().map(str::to_owned),
                error_title: validation.error_title().map(str::to_owned),
                error: validation.error().map(str::to_owned),
                formula1,
                formula2,
            });
        }
    }
    let formattings = if rules.formats {
        match worksheet.conditional_formattings() {
            Ok(formattings) => formattings,
            Err(_) => {
                recorder.dropped(
                    Category::ConditionalFormatting,
                    location,
                    Reason::UnreadableSource,
                )?;
                Vec::new()
            },
        }
    } else {
        Vec::new()
    };
    enum Projected {
        Classic(ConditionalFormat),
        Visual(litchi_xlsb::conditional_formatting::Formatting),
    }
    let mut cf_index = 0;
    let mut projected = Vec::new();
    for formatting in formattings {
        let ranges = ranges_of(formatting.ranges.iter().map(|range| range.as_str()));
        for rule in &formatting.rules {
            let location = Location::SheetObject {
                sheet: index,
                index: cf_index,
            };
            cf_index += 1;
            if matches!(
                rule.rule_type,
                Some(Kind::ColorScale | Kind::DataBar | Kind::IconSet)
            ) {
                use litchi_xlsx::authoring::VisualRule;
                use litchi_xlsx::conditional_formatting::{Association, Payload};
                let extends =
                    matches!(rule.extension_association, Association::EnhancesCore { .. });
                let visual = match &rule.payload {
                    Some(Payload::IconSet(set)) => Some(VisualRule::IconSet(set.clone())),
                    Some(Payload::ColorScale(scale)) => Some(VisualRule::ColorScale(scale.clone())),
                    Some(Payload::DataBar(bar)) => Some(VisualRule::DataBar(bar.clone())),
                    _ => None,
                };
                if rules.to_xlsb
                    && !extends
                    && let Some(visual) = visual
                    && let Some(group) =
                        crate::sheet::xlsb::visual::to_binary(&visual, &ranges, rule.stop_if_true)
                {
                    if matches!(visual, VisualRule::DataBar(_)) {
                        // BIFF12 keeps the Office 2007 form of a data bar.
                        recorder.degraded(
                            Category::ConditionalFormatting,
                            location,
                            Reason::Approximated,
                        )?;
                    }
                    projected.push((
                        rule.priority.unwrap_or(i32::MAX),
                        cf_index - 1,
                        Projected::Visual(group),
                    ));
                    continue;
                }
                // x14 may supply additional properties of the same lost core rule.
                if !extends {
                    let owner = ranges.first().map_or(location, |r| Location::Range {
                        sheet: index,
                        first_row: r.first_row,
                        last_row: r.last_row,
                        first_column: r.first_column,
                        last_column: r.last_column,
                    });
                    recorder.dropped(
                        Category::ConditionalFormatting,
                        owner,
                        Reason::NotYetSupported,
                    )?;
                }
                continue;
            }
            let formulas: Vec<_> = rule
                .formulas
                .iter()
                .filter_map(|formula| text::parse(formula).ok())
                .collect();
            let complete = formulas.len() == rule.formulas.len();
            let model = match rule.rule_type {
                Some(Kind::CellIs) if complete && !formulas.is_empty() => CfRule::CellIs {
                    operator: rule
                        .operator
                        .and_then(|operator| CompareOp::from_xml(operator.as_str()))
                        .unwrap_or_default(),
                    formulas,
                },
                Some(Kind::Top10) => CfRule::Top {
                    top: !rule.bottom,
                    percent: rule.percent,
                    rank: u16::try_from(rule.rank.unwrap_or(10)).unwrap_or(u16::MAX),
                },
                // Excel stores the test of its named kinds, such as "contains
                // text" or "is blank", as an ordinary formula.
                Some(kind) if complete && formulas.len() == 1 => {
                    if kind != Kind::Expression {
                        recorder.degraded(
                            Category::ConditionalFormatting,
                            location,
                            Reason::Approximated,
                        )?;
                    }
                    CfRule::Expression(
                        formulas
                            .into_iter()
                            .next()
                            .unwrap_or(crate::sheet::formula::Expr::Missing),
                    )
                },
                _ => {
                    recorder.dropped(
                        Category::ConditionalFormatting,
                        location,
                        Reason::NotYetSupported,
                    )?;
                    continue;
                },
            };
            let (style, omitted) = match &rule.differential_format {
                Some(DifferentialRef::StylesIndex(position)) => rules
                    .dxfs
                    .get(*position as usize)
                    .cloned()
                    .unwrap_or_default(),
                Some(DifferentialRef::Inline(inline)) => differential(inline),
                None => Default::default(),
            };
            let to_xls = rules.to_xls && !crate::sheet::xls::write::loses_format(&style);
            if (rules.to_xlsb || to_xls) && omitted {
                let reason = if style == crate::sheet::model::Dxf::default() {
                    Reason::NotRepresentable
                } else {
                    Reason::Approximated
                };
                recorder.degraded(Category::ConditionalFormatting, location, reason)?;
            }
            projected.push((
                rule.priority.unwrap_or(i32::MAX),
                cf_index - 1,
                Projected::Classic(ConditionalFormat {
                    ranges: ranges.clone(),
                    rule: model,
                    style,
                    stop_if_true: rule.stop_if_true,
                }),
            ));
        }
    }
    // Priorities are worksheet-wide, even for rules stored in separate
    // range groups. Preserve document order only to break ties.
    projected.sort_by_key(|(priority, ..)| *priority);
    let mut retained = Vec::with_capacity(projected.len());
    if rules.to_xlsb {
        // Keep the source ordinal so filtering an unresolved formula
        // cannot move another rule across an icon set.
        data.priorities.resize(cf_index, 0);
        data.styles_checked = true;
    }
    for (position, (_, ordinal, rule)) in projected.into_iter().enumerate() {
        let priority = (position + 1) as u32;
        if rules.to_xlsb {
            data.priorities[ordinal] = priority;
        }
        match rule {
            Projected::Classic(test) => {
                retained.push(ordinal);
                sheet.conditional_formats.push(test);
            },
            Projected::Visual(mut group) => {
                group.rules[0].priority = priority;
                data.visuals.push(group);
            },
        }
    }
    recorder.project_rules(index, Category::DataValidation, validations);
    recorder.project_rules(index, Category::ConditionalFormatting, retained);
    if rules.filters
        && let Some(filter) = worksheet.auto_filter()?
    {
        sheet.autofilter = filter
            .reference()
            .and_then(|range| Range::parse(range.as_str()));
        if !filter.columns.is_empty() {
            recorder.degraded(Category::AutoFilters, location, Reason::NotYetSupported)?;
        }
    }
    if rules.to_xlsb {
        // BIFF12 receives one set of print records. Calc and the XML reader
        // can choose different branches even for a known Requires namespace.
        match worksheet.print_alternatives() {
            Ok(alternatives) => {
                if alternatives.headers_footers {
                    recorder.degraded(
                        Category::HeadersFooters,
                        location,
                        Reason::NotYetSupported,
                    )?;
                }
                if alternatives.settings {
                    recorder.degraded(
                        Category::PrintSettings,
                        location,
                        Reason::NotYetSupported,
                    )?;
                }
            },
            Err(_) => {
                recorder.degraded(Category::PrintSettings, location, Reason::UnreadableSource)?
            },
        }
    }
    let setup = &mut sheet.page_setup;
    setup.fit_to_page = worksheet
        .sheet_properties()?
        .and_then(|properties| properties.page_setup_properties().copied())
        .is_some_and(|properties| properties.fit_to_page());
    if let Some(margins) = worksheet.page_margins()? {
        setup.margins = Some([
            margins.left().inches(),
            margins.right().inches(),
            margins.top().inches(),
            margins.bottom().inches(),
            margins.header().inches(),
            margins.footer().inches(),
        ]);
    }
    let (page, page_defects) = worksheet.page_setup_tolerant()?;
    for defect in page_defects {
        let (field, value) = match defect {
            litchi_xlsx::OptionalPageSetupDefect::PaperSizeZero => ("paperSize", 0),
            litchi_xlsx::OptionalPageSetupDefect::CopiesZero => ("copies", 0),
            litchi_xlsx::OptionalPageSetupDefect::FirstPageNumberZero => ("firstPageNumber", 0),
        };
        recorder.degraded(
            Category::PrintSettings,
            location,
            Reason::ProducerOptionalValueIgnored { field, value },
        )?;
    }
    if let Some(page) = page {
        if page.use_first_page == Some(true) {
            objects.set_first_page_number(index, page.first_page.unwrap_or_default().into());
        }
        setup.paper_size = page.paper.and_then(|paper| u16::try_from(paper.get()).ok());
        setup.scale = page
            .scale
            .map(|scale| scale.get())
            .filter(|scale| *scale != 0);
        if setup.fit_to_page {
            setup.fit_width = page.fit_to_width.map(|fit| fit.get());
            setup.fit_height = page.fit_to_height.map(|fit| fit.get());
        }
        setup.landscape = match page.orientation {
            Some(litchi_xlsx::page_setup::Orientation::Landscape) => Some(true),
            Some(litchi_xlsx::page_setup::Orientation::Portrait) => Some(false),
            _ => None,
        };
    }
    if let Some(header_footer) = worksheet.header_footer()? {
        (setup.header, setup.footer) = crate::sheet::model::repeating_sections(
            header_footer.odd_header().map(|text| text.raw()),
            header_footer.odd_footer().map(|text| text.raw()),
            rules.to_xlsb,
            location,
            recorder,
        )?;
        if header_footer.different_first()
            || header_footer.different_odd_even()
            || (rules.to_xlsb
                && (setup.header.is_some() || setup.footer.is_some())
                && (!header_footer.scale_with_document() || !header_footer.align_with_margins()))
        {
            recorder.degraded(Category::HeadersFooters, location, Reason::NotYetSupported)?;
        }
    }
    let breaks = worksheet.page_breaks()?;
    if let Some(rows) = breaks.horizontal() {
        setup.row_breaks = rows.breaks().iter().map(|brk| brk.id()).collect();
    }
    if let Some(columns) = breaks.vertical() {
        setup.column_breaks = columns.breaks().iter().map(|brk| brk.id()).collect();
    }
    Ok(())
}
