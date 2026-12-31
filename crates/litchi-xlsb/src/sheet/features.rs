//! The worksheet features read from a worksheet stream without decoding its
//! cells.

use crate::conditional_formatting::Formatting;
use crate::hyperlinks::Hyperlink;
use crate::package::data_validation::Validation;
use crate::package::error::Result;
use crate::page_breaks::PageBreaks;
use crate::page_setup::PageSetup;
use crate::part_edit::SheetLayout;
use crate::sheet::AutoFilter;

bitflags::bitflags! {
    /// The worksheet features one read decodes. Hyperlinks, the auto-filter
    /// and page breaks are read from the record layout alone; validations
    /// and conditional formats also render their formulas.
    #[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
    pub struct FeatureSet: u16 {
        /// [`Features::hyperlinks`].
        const HYPERLINKS = 1;
        /// [`Features::auto_filter`].
        const AUTO_FILTER = 1 << 1;
        /// [`Features::validations`].
        const VALIDATIONS = 1 << 2;
        /// [`Features::formats`].
        const FORMATS = 1 << 3;
        /// [`Features::page_breaks`].
        const PAGE_BREAKS = 1 << 4;
        /// Page margins, print options, and page setup.
        const PAGE_SETUP = 1 << 5;
        /// The primary worksheet view and its pane.
        const VIEW = 1 << 6;
        /// The colour of the worksheet's tab.
        const TAB_COLOR = 1 << 7;
        /// Sheet protection.
        const PROTECTION = 1 << 8;
        /// Report the presence of page settings, protection and the other
        /// kinds of [`Features::content`] without decoding them.
        const SETUP_PRESENCE = 1 << 9;
    }
}

/// The features stored in one worksheet stream, in stream order: the same
/// values the worksheet edit families list and edit.
///
/// Conditional formats and validations are the classic (`BrtBegin…`)
/// records; Office 2013 formats and `BrtDVal14` validations are not listed.
/// A hyperlink's external target is resolved through the worksheet's
/// relationships. A feature its read did not select is empty.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct Features {
    /// Repairs applied while reading the selected worksheet features.
    pub tolerance: crate::ToleranceReport,
    /// The primary worksheet view.
    pub view: Option<litchi_sheet::view::View>,
    /// Tab colour stored in the worksheet properties.
    pub tab_color: Option<crate::package::chartsheet::Color>,
    /// Legacy sheet protection, including its permission flags.
    pub protection: Option<crate::sheet::SheetProtection>,
    /// ISO verifier metadata when the companion legacy protection flags agree.
    pub strong_protection: Option<crate::sheet::StrongProtection>,
    /// Hyperlinks (`BrtHLink`).
    pub hyperlinks: Vec<Hyperlink>,
    /// The auto-filter range (`BrtBeginAFilter`).
    pub auto_filter: Option<AutoFilter>,
    /// Classic data validations (`BrtDVal`).
    pub validations: Vec<Validation>,
    /// Classic conditional formats (`BrtBeginConditionalFormatting`).
    pub formats: Vec<Formatting>,
    /// Office 2013 data bars linked to the priority of a classic rule.
    pub linked_bars: Vec<(u32, crate::conditional_formatting::Bar14)>,
    /// Page settings or protection, when requested with [`FeatureSet::SETUP_PRESENCE`].
    pub has_setup: bool,
    /// The kinds of content the sheet stores, when requested with
    /// [`FeatureSet::SETUP_PRESENCE`]. Shapes are not told from other
    /// drawings, and the pane and view flags need [`FeatureSet::VIEW`].
    pub content: litchi_sheet::content::Content,
    /// Manual page breaks.
    pub page_breaks: PageBreaks,
    /// Typed page and print settings.
    pub page_setup: Option<PageSetup>,
    /// Signed starting page number when the worksheet overrides automatic numbering.
    pub starting_page_number: Option<i32>,
}

/// The record layout, scanned at its first use.
#[inline(never)]
fn layout_of<'l>(
    held: &'l once_cell::unsync::OnceCell<SheetLayout>,
    bytes: &[u8],
    limits: crate::raw::Limits,
) -> Result<&'l SheetLayout> {
    held.get_or_try_init(|| SheetLayout::scan_with_limits(bytes, limits))
}

/// Record what a unit after the cell table says about the kinds of content.
#[inline(never)]
fn note_content(kind: crate::raw::Kind, content: &mut litchi_sheet::content::Content) {
    use crate::raw::kind;
    let flag = match kind {
        kind::BEGIN_RW_BRK | kind::BEGIN_COL_BRK => &mut content.breaks,
        kind::MARGINS | kind::PAGE_SETUP | kind::PRINT_OPTIONS | kind::BEGIN_HEADER_FOOTER => {
            &mut content.page
        },
        kind::SHEET_PROTECTION | kind::SHEET_PROTECTION_ISO => &mut content.protection,
        kind::H_LINK => &mut content.hyperlinks,
        kind::BEGIN_D_VALS | kind::BEGIN_D_VALS14 => &mut content.validation,
        kind::BEGIN_COND_FORMATTING | kind::BEGIN_COND_FORMATTING14 => {
            &mut content.conditional_formatting
        },
        _ => return,
    };
    *flag = true;
}

/// Read the `select`ed features of a worksheet stream at complete-catalog
/// position `sheet`.
pub(crate) fn read(
    bytes: &[u8],
    relationships: &litchi_opc::Relationships,
    context: &crate::package::formula::Context,
    sheet: usize,
    leniency: crate::leniency::Leniency,
    select: FeatureSet,
    raw_limits: crate::raw::Limits,
) -> Result<Features> {
    let layout = once_cell::unsync::OnceCell::new();
    let layout = || layout_of(&layout, bytes, raw_limits);
    let mut linked_bars = Vec::new();
    let (validations, formats) = if select.intersects(FeatureSet::VALIDATIONS | FeatureSet::FORMATS)
    {
        let mut pass = crate::part_edit::feature_pass(bytes, context, sheet, raw_limits, leniency)?;
        (
            if select.contains(FeatureSet::VALIDATIONS) {
                crate::data_validation::edit::classic(pass.validations)
            } else {
                Vec::new()
            },
            if select.contains(FeatureSet::FORMATS) {
                for rule in pass.formats.iter_mut().flat_map(|group| &mut group.rules) {
                    if let Some(priority) = rule
                        .extension14
                        .and_then(|meta| meta.linked_classic_priority)
                        && let Some(bar) = rule.data_bar14.take()
                    {
                        linked_bars.push((priority, bar));
                    }
                }
                crate::conditional_formatting::edit::classic(pass.formats)
            } else {
                Vec::new()
            },
        )
    } else {
        (Vec::new(), Vec::new())
    };
    let mut tolerance = crate::ToleranceReport::default();
    let mut view = None;
    let mut tab_color = None;
    let mut fit = None;
    let mut protection = None;
    let mut strong_protection = None;
    let presence = select.contains(FeatureSet::SETUP_PRESENCE);
    if presence
        || select.intersects(FeatureSet::VIEW | FeatureSet::TAB_COLOR | FeatureSet::PROTECTION)
    {
        use crate::raw::kind;
        type Reader<'a> = crate::package::cells_reader::CellsReader<'a, std::io::Cursor<&'a [u8]>>;
        let mut primary = false;
        let mut iso = None;
        for record in crate::raw::Records::new(bytes, raw_limits) {
            let record = record?;
            let previous = iso.take();
            match record.kind() {
                kind::BEGIN_SHEET_DATA if !select.contains(FeatureSet::PROTECTION) => break,
                kind::BEGIN_WS_VIEW if select.contains(FeatureSet::VIEW) => {
                    primary = view.is_none();
                    if primary {
                        view = Some(crate::package::sheet_view::parse_view_with_tolerance(
                            record.payload(),
                            raw_limits,
                            &mut crate::leniency::Tolerance::recording(&mut tolerance),
                            0,
                        )?);
                    }
                },
                kind::END_WS_VIEW => primary = false,
                kind::PANE if primary => {
                    if let Some(view) = &mut view {
                        view.pane = Some(crate::package::sheet_view::parse_pane_with_tolerance(
                            record.payload(),
                            raw_limits,
                            &mut crate::leniency::Tolerance::recording(&mut tolerance),
                            0,
                        )?);
                    }
                },
                kind::WS_PROP => {
                    if let Some(flags) = record.payload().get(1) {
                        fit.get_or_insert(flags & 1 != 0);
                    }
                    if select.contains(FeatureSet::TAB_COLOR) {
                        let color = record.payload().get(3..11).ok_or(
                            crate::package::PackageError::InvalidFormat(
                                "missing worksheet tab colour",
                            ),
                        )?;
                        tab_color = Some(crate::package::chartsheet::parse_brt_color(color)?);
                    }
                },
                kind::SHEET_PROTECTION_ISO if select.contains(FeatureSet::PROTECTION) => {
                    iso = Some(record.payload());
                },
                kind::SHEET_PROTECTION if select.contains(FeatureSet::PROTECTION) => {
                    let base = Reader::parse_sheet_protection(record.payload())?;
                    // [MS-XLSB] 2.4.795 requires an adjacent matching pair.
                    // Ignore damaged optional metadata on a sheet listing.
                    strong_protection = previous
                        .filter(|_| base.password_hash.is_none())
                        .and_then(|b| Reader::parse_strong_sheet_protection(b).ok())
                        .filter(|(_, flags)| *flags == Reader::sheet_protection_flags(&base))
                        .map(|(strong, _)| strong);
                    protection = Some(base);
                },
                _ => {},
            }
        }
    }
    let page = if select.contains(FeatureSet::PAGE_SETUP) {
        // A full sheet listing already visited every BrtWsProp, including on
        // sheets with no such record. Avoid another pass over the cell table.
        if select.contains(FeatureSet::TAB_COLOR | FeatureSet::PROTECTION) {
            crate::page_setup::read_with_fit(bytes, layout()?, raw_limits, fit)?
        } else {
            crate::page_setup::read_layout(bytes, layout()?, raw_limits, true)?
        }
    } else {
        None
    };
    let mut content = litchi_sheet::content::Content::default();
    if presence {
        let layout = layout()?;
        content.arrays = layout.arrays;
        content.data_tables = layout.data_tables;
        for unit in &layout.units {
            note_content(unit.kind, &mut content);
            // Office 2010 rules and validations are in an extension block.
            if unit.kind == crate::raw::kind::FRT_BEGIN {
                for record in crate::raw::Records::new(&bytes[unit.span.clone()], raw_limits) {
                    note_content(record?.kind(), &mut content);
                }
            }
        }
        content.page |= fit == Some(true);
        for rel in relationships.iter() {
            use litchi_opc::constants::relationship_type as rt;
            match rel.reltype() {
                rt::COMMENTS | rt::STRICT_COMMENTS => content.notes = true,
                rt::THREADED_COMMENTS => content.threads = true,
                _ => {},
            }
        }
        if let Some(view) = &view {
            content.panes = view.pane.is_some();
            content.view = !view.display.grid_lines
                || !view.display.row_column_headers
                || view.display.right_to_left
                || view.zoom.current != litchi_sheet::view::Scale::DEFAULT;
        }
    }
    let has_setup = content.page || content.breaks || content.protection;
    Ok(Features {
        has_setup,
        content,
        tolerance,
        view,
        tab_color,
        protection,
        strong_protection,
        hyperlinks: if select.contains(FeatureSet::HYPERLINKS) {
            crate::hyperlinks::edit::read_layout(bytes, layout()?, relationships, raw_limits)?
        } else {
            Vec::new()
        },
        auto_filter: if select.contains(FeatureSet::AUTO_FILTER) {
            crate::auto_filter::read_layout(bytes, layout()?, raw_limits)?
        } else {
            None
        },
        validations,
        formats,
        linked_bars,
        page_breaks: if select.contains(FeatureSet::PAGE_BREAKS) {
            crate::page_breaks::read_layout(bytes, layout()?, raw_limits)?
        } else {
            PageBreaks::default()
        },
        starting_page_number: page.as_ref().and_then(|setup| setup.starting_page_number),
        page_setup: page.map(|setup| setup.settings),
    })
}
