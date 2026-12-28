//! Section page setup and its RTF source controls.
mod insert;
use super::{Error, Mark, Package, Range, Source, Splice, Token, control_name};
use crate::{
    PageNumberFormat, PageNumberRestart, PageOrientation, SectionBreakType,
    SectionLineNumberRestart as Restart, SectionProperties, TextDirection, VerticalAlignment,
};

/// One page-setup value of a section ([`crate::edit::Edit::set_section_values`]).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum SectionValue {
    /// The section break kind (`\sbknone`, `\sbkcol`, `\sbkpage`,
    /// `\sbkeven`, `\sbkodd`).
    BreakType(SectionBreakType),
    /// Page width in twips (`\pgwsxnN`).
    PageWidth(i32),
    /// Page height in twips (`\pghsxnN`).
    PageHeight(i32),
    /// Orientation (`\lndscpsxn` present for landscape).
    Orientation(PageOrientation),
    /// Left margin in twips (`\marglsxnN`).
    MarginLeft(i32),
    /// Right margin in twips (`\margrsxnN`).
    MarginRight(i32),
    /// Top margin in twips (`\margtsxnN`).
    MarginTop(i32),
    /// Bottom margin in twips (`\margbsxnN`).
    MarginBottom(i32),
    /// Gutter in twips (`\guttersxnN`).
    MarginGutter(i32),
    /// Header distance from the top edge in twips (`\headeryN`).
    HeaderDistance(i32),
    /// Footer distance from the bottom edge in twips (`\footeryN`).
    FooterDistance(i32),
    /// Number of equal-width columns (`\colsN`).
    Columns(u16),
    /// Space between equal-width columns in twips (`\colsxN`).
    ColumnSpacing(i32),
    /// A distinct first page (`\titlepg`).
    TitlePage(bool),
    /// Vertical alignment (`\vertalt`, `\vertalc`, `\vertalj`, `\vertalb`).
    VerticalAlignment(VerticalAlignment),
    /// First page number, with explicit restart.
    PageStart(i32),
    /// Numbering style for page fields.
    PageFormat(PageNumberFormat),
    /// Text direction for section columns.
    Direction(TextDirection),
    /// Where line numbering starts again.
    LineRestart(Restart),
    /// Show a number at this interval.
    LineCount(u16),
    /// Gap between the text and the line numbers in twips.
    LineDistance(i32),
    /// First page paper tray.
    FirstTray(u16),
    /// Subsequent page paper tray.
    OtherTray(u16),
}

impl SectionValue {
    /// Check whether this setting would also affect the next section.
    ///
    /// # Errors
    /// Returns the reason when the next section would inherit the change.
    pub fn check_inheritance(self, package: &Package, index: usize) -> Result<(), &'static str> {
        use crate::model::provenance::section as field;
        let Some(&mask) = package
            .model()
            .text_provenance()
            .section_inheritance
            .get(index)
        else {
            return Ok(());
        };
        let changed = match self {
            Self::PageStart(n) => {
                let Some(section) = package.sections().get(index) else {
                    return Ok(());
                };
                let old = &section.properties;
                let start = if old.page_number_start == n {
                    0
                } else {
                    field::START
                };
                if old.page_number_restart == Some(PageNumberRestart::Restart) {
                    start
                } else {
                    start | field::RESTART
                }
            },
            Self::PageFormat(_) => field::FORMAT,
            Self::Direction(_) => field::DIRECTION,
            Self::LineRestart(_) => field::LINE_MODE,
            Self::LineCount(_) => field::INTERVAL,
            Self::LineDistance(_) => field::DISTANCE,
            Self::FirstTray(_) => field::FIRST_TRAY,
            Self::OtherTray(_) => field::OTHER_TRAY,
            _ => 0,
        };
        if mask & changed != 0 {
            Err(INHERITED)
        } else {
            Ok(())
        }
    }

    /// Check the range of this page setting.
    ///
    /// # Errors
    /// Returns an error for invalid page geometry or numbering.
    pub fn validate(self) -> Result<(), Error> {
        let twips = |value: i32, nonnegative: bool| {
            if (nonnegative && value < 0) || !(-31_680 * 5..=31_680 * 5).contains(&value) {
                Err(Error::unsupported_source(
                    "an RTF section length is outside the page-size range",
                ))
            } else {
                Ok(())
            }
        };
        match self {
            Self::PageWidth(value) | Self::PageHeight(value) => {
                if value <= 0 || value > 31_680 * 5 {
                    return Err(Error::unsupported_source(
                        "an RTF page extent must be positive and within the page-size range",
                    ));
                }
                Ok(())
            },
            Self::MarginTop(value) | Self::MarginBottom(value) => twips(value, false),
            Self::MarginLeft(value)
            | Self::MarginRight(value)
            | Self::MarginGutter(value)
            | Self::HeaderDistance(value)
            | Self::FooterDistance(value)
            | Self::ColumnSpacing(value) => twips(value, true),
            Self::Columns(count) => {
                if count == 0 || count > crate::MAX_SECTION_COLUMNS {
                    return Err(Error::unsupported_source(
                        "an RTF section has between 1 and 64 columns",
                    ));
                }
                Ok(())
            },
            Self::PageStart(i32::MIN..=-1) | Self::LineCount(0) => {
                Err(Error::unsupported_source("invalid RTF numbering value"))
            },
            Self::LineDistance(n) if !(0..=31_680).contains(&n) => Err(Error::unsupported_source(
                "invalid RTF line number distance",
            )),
            _ => Ok(()),
        }
    }

    /// Apply the value to `properties`, as the reader would read it back.
    pub(super) fn apply(self, properties: &mut SectionProperties) {
        match self {
            Self::BreakType(kind) => properties.break_type = kind,
            Self::PageWidth(value) => properties.page_width = value,
            Self::PageHeight(value) => properties.page_height = value,
            Self::Orientation(orientation) => properties.orientation = orientation,
            Self::MarginLeft(value) => properties.margin_left = value,
            Self::MarginRight(value) => properties.margin_right = value,
            Self::MarginTop(value) => properties.margin_top = value,
            Self::MarginBottom(value) => properties.margin_bottom = value,
            Self::MarginGutter(value) => properties.margin_gutter = value,
            Self::HeaderDistance(value) => properties.header_distance = value,
            Self::FooterDistance(value) => properties.footer_distance = value,
            Self::Columns(count) => properties.columns.count = count,
            Self::ColumnSpacing(value) => properties.columns.default_spacing = value,
            Self::PageStart(n) => {
                properties.page_number_start = n;
                properties.page_number_restart = Some(PageNumberRestart::Restart);
            },
            Self::PageFormat(f) => properties.page_number_format = f,
            Self::Direction(d) => properties.direction = Some(d),
            Self::LineRestart(r) => properties.line_numbering.restart = Some(r),
            Self::LineCount(n) => properties.line_numbering.increment = Some(n),
            Self::FirstTray(n) => properties.paper_source.first = Some(n),
            Self::OtherTray(n) => properties.paper_source.other = Some(n),
            Self::LineDistance(n) => properties.line_numbering.distance = Some(n),
            Self::TitlePage(on) => properties.title_page = on,
            Self::VerticalAlignment(alignment) => properties.vertical_alignment = alignment,
        }
    }
}

/// The controls of the sections that `wanted` accepts.
pub(super) fn controls(
    source: &Source<'_>,
    wanted: impl Fn(&crate::lexer::ControlWord<'_>) -> bool,
) -> Vec<Range<usize>> {
    let bytes = source.bytes();
    let mut destinations = Vec::new();
    let mut out = Vec::new();
    for (token, span) in source.tokens.iter().zip(&source.spans) {
        match token {
            Token::OpenBrace => destinations.push(
                destinations.last().copied().unwrap_or(false)
                    || crate::edit::producer_paragraphs::opens_destination(
                        bytes.get(span.end..).unwrap_or_default(),
                    ),
            ),
            Token::CloseBrace => {
                destinations.pop();
            },
            Token::Control(word)
                if wanted(word) && !destinations.last().copied().unwrap_or(false) =>
            {
                out.push(span.clone())
            },
            _ => {},
        }
    }
    out
}

/// The spelling to insert and the family it replaces. Numeric settings
/// share a single formatter, including the implicit restart of page numbers.
fn section_control(value: SectionValue) -> (String, &'static [&'static [u8]]) {
    use SectionValue as V;
    let (name, n, family): (&str, i32, &'static [&'static [u8]]) = match value {
        V::PageStart(n) => ("pgnstarts", n, &[b"pgnstarts", b"pgnrestart", b"pgncont"]),
        V::PageFormat(f) => return (format!("\\{}", f.control_word()), &[b"pgndec"]),
        V::Direction(d) => {
            return (
                match d {
                    TextDirection::RightToLeft => "\\rtlsect",
                    TextDirection::LeftToRight => "\\ltrsect",
                }
                .to_owned(),
                &[b"rtlsect", b"ltrsect"],
            );
        },
        V::LineRestart(r) => {
            return (
                match r {
                    Restart::Page => "\\lineppage",
                    Restart::Section => "\\linerestart",
                    Restart::Continuous => "\\linecont",
                }
                .to_owned(),
                &[b"lineppage", b"linerestart", b"linecont"],
            );
        },
        V::LineCount(n) => ("linemod", n.into(), &[b"linemod"]),
        V::LineDistance(n) => ("linex", n, &[b"linex"]),
        V::FirstTray(n) => ("binfsxn", n.into(), &[b"binfsxn"]),
        V::OtherTray(n) => ("binsxn", n.into(), &[b"binsxn"]),
        V::BreakType(kind) => {
            return (
                match kind {
                    SectionBreakType::Continuous => "\\sbknone",
                    SectionBreakType::Column => "\\sbkcol",
                    SectionBreakType::Page => "\\sbkpage",
                    SectionBreakType::EvenPage => "\\sbkeven",
                    SectionBreakType::OddPage => "\\sbkodd",
                }
                .to_owned(),
                &[b"sbknone", b"sbkcol", b"sbkpage", b"sbkeven", b"sbkodd"],
            );
        },
        V::PageWidth(n) => ("pgwsxn", n, &[b"pgwsxn"]),
        V::PageHeight(n) => ("pghsxn", n, &[b"pghsxn"]),
        V::Orientation(o) => {
            return (
                if o == PageOrientation::Landscape {
                    "\\lndscpsxn"
                } else {
                    ""
                }
                .to_owned(),
                &[b"lndscpsxn"],
            );
        },
        V::MarginLeft(n) => ("marglsxn", n, &[b"marglsxn"]),
        V::MarginRight(n) => ("margrsxn", n, &[b"margrsxn"]),
        V::MarginTop(n) => ("margtsxn", n, &[b"margtsxn"]),
        V::MarginBottom(n) => ("margbsxn", n, &[b"margbsxn"]),
        V::MarginGutter(n) => ("guttersxn", n, &[b"guttersxn"]),
        V::HeaderDistance(n) => ("headery", n, &[b"headery"]),
        V::FooterDistance(n) => ("footery", n, &[b"footery"]),
        V::Columns(n) => ("cols", n.into(), &[b"cols"]),
        V::ColumnSpacing(n) => ("colsx", n, &[b"colsx"]),
        V::TitlePage(on) => return (if on { "\\titlepg" } else { "" }.to_owned(), &[b"titlepg"]),
        V::VerticalAlignment(a) => {
            return (
                match a {
                    VerticalAlignment::Top => "\\vertalt",
                    VerticalAlignment::Center => "\\vertalc",
                    VerticalAlignment::Justify => "\\vertalj",
                    VerticalAlignment::Bottom => "\\vertalb",
                }
                .to_owned(),
                &[b"vertalt", b"vertalc", b"vertalj", b"vertalb"],
            );
        },
    };
    let mut control = format!("\\{name}{n}");
    if matches!(value, V::PageStart(_)) {
        control.push_str("\\pgnrestart");
    }
    (control, family)
}

const INHERITED: &str = r"the next RTF section inherits this setting. Add \sectd after its \sect, then edit both sections";

/// The splices of a section's page-setup edit, inside the section's source
/// region: an existing control of each value's family is replaced (the
/// others of the family removed); a missing one follows the region's
/// `\sectd`, else opens the region's first paragraph.
pub(super) fn section_splices(
    source: &Source<'_>,
    region: &Region,
    values: &[SectionValue],
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    // A break with no retained definition inherits the preceding controls.
    // It has no independent entry for the readback check to compare.
    if region.inherited_by_next
        && values.iter().any(|v| {
            matches!(
                v,
                SectionValue::PageStart(_)
                    | SectionValue::PageFormat(_)
                    | SectionValue::Direction(_)
                    | SectionValue::LineRestart(_)
                    | SectionValue::LineCount(_)
                    | SectionValue::LineDistance(_)
                    | SectionValue::FirstTray(_)
                    | SectionValue::OtherTray(_)
            )
        })
    {
        return Err(Error::unsupported_source(INHERITED));
    }
    let bytes = source.bytes();
    let mut controls = Vec::new();
    let mut anchor = None;
    let mut first_pard = None;
    for &i in &region.controls {
        let span = source
            .spans
            .get(i)
            .ok_or(Error::Internal("missing RTF section span"))?;
        let raw = bytes
            .get(span.clone())
            .ok_or(Error::Internal("invalid RTF section span"))?;
        // All of the page format controls belong to a single family.
        let name = if matches!(
            source.tokens.get(i),
            Some(Token::Control(crate::lexer::ControlWord::PageNumberFormat(
                _
            )))
        ) {
            b"pgndec".as_slice()
        } else {
            control_name(raw)
        };
        if name == b"sectd" {
            // Word can repeat the section defaults after a field without
            // starting a new section. Each reset needs its own controls.
            if let Some(at) = anchor.replace(span.end) {
                write_controls(bytes, &controls, at, values, out);
            }
            controls.clear();
        } else if name == b"pard" {
            first_pard.get_or_insert(span.start);
        }
        let end = if bytes.get(span.end) == Some(&b' ') && !raw.ends_with(b" ") {
            span.end + 1
        } else {
            span.end
        };
        controls.push((name, span.start..end));
    }
    let anchor = anchor.or(first_pard).ok_or(Error::unsupported_source(
        "the RTF section has no \\sectd or paragraph to place page setup at",
    ))?;
    write_controls(bytes, &controls, anchor, values, out);
    Ok(())
}

fn write_controls(
    bytes: &[u8],
    controls: &[(&[u8], Range<usize>)],
    anchor: usize,
    values: &[SectionValue],
    out: &mut Vec<Splice>,
) {
    let mut inserts = String::new();
    for value in values {
        let (control, family) = section_control(*value);
        let mut placed = false;
        for (name, range) in controls {
            if family.contains(name) {
                let spaced = bytes.get(range.end.wrapping_sub(1)) == Some(&b' ');
                // A page start also removes a following restart or continue
                // control, which may have supplied the only text delimiter.
                let replacement = if placed || control.is_empty() {
                    String::new()
                } else if spaced || matches!(value, SectionValue::PageStart(_)) {
                    format!("{control} ")
                } else {
                    control.clone()
                };
                placed = true;
                out.push(Splice {
                    range: range.clone(),
                    bytes: replacement,
                });
            }
        }
        if !placed {
            inserts.push_str(&control);
        }
    }
    if !inserts.is_empty() {
        let next = bytes.get(anchor).copied();
        let delimiter = match next {
            Some(byte) if byte.is_ascii_alphanumeric() || byte == b' ' => " ",
            _ => "",
        };
        out.push(Splice {
            range: anchor..anchor,
            bytes: format!("{inserts}{delimiter}"),
        });
    }
}

#[derive(Clone, Default)]
pub(super) struct Region {
    controls: Vec<usize>,
    inherited_by_next: bool,
}

/// Visible body section breaks in source order, including formatting groups.
fn section_breaks(source: &Source<'_>) -> Vec<Range<usize>> {
    controls(source, |word| {
        matches!(word, crate::lexer::ControlWord::Section)
    })
}

/// Where the content of each section starts, behind its section break.
pub(super) fn starts(package: &Package, source: &Source<'_>) -> Vec<Option<usize>> {
    let breaks = section_breaks(source);
    let mut result = vec![None; package.sections().len()];
    for (range, boundary) in breaks.iter().zip(package.raw().section_breaks()) {
        if let Some(slot) = boundary.next_section.and_then(|i| result.get_mut(i)) {
            *slot = Some(range.end);
        }
    }
    result
}

/// Group root control tokens by retained section once per transaction.
pub(super) fn regions(package: &Package, source: &Source<'_>) -> Result<Vec<Region>, Error> {
    let breaks = section_breaks(source);
    let boundaries = package.raw().section_breaks().collect::<Vec<_>>();
    if breaks.len() != boundaries.len() {
        return Err(Error::unsupported_source(
            "section source boundaries do not match the main story",
        ));
    }
    let mut result = vec![Region::default(); package.sections().len()];
    let mut section = Some(0usize);
    let mut depth = 0usize;
    let mut next = 0;
    for (i, (token, span)) in source.tokens.iter().zip(&source.spans).enumerate() {
        if breaks.get(next) == Some(span) {
            let following = boundaries.get(next).and_then(|b| b.next_section);
            // Group endings and transport padding after a terminal break
            // have no content to inherit settings.
            if following.is_none()
                && source.bytes().get(span.end..).is_none_or(|tail| {
                    tail.iter()
                        .any(|b| !b.is_ascii_whitespace() && !matches!(b, b'}' | 0))
                })
                && let Some(region) = section.and_then(|i| result.get_mut(i))
            {
                region.inherited_by_next = true;
            }
            section = following;
            next += 1;
            continue;
        }
        match token {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => depth = depth.saturating_sub(1),
            Token::Control(_) if depth == 1 => {
                if let Some(region) = section.and_then(|n| result.get_mut(n)) {
                    region.controls.push(i);
                }
            },
            _ => {},
        }
    }
    Ok(result)
}

/// Check each section once and tell the other mark checks whether the
/// entire batch consists of section updates.
pub(super) fn verify(source: &Package, candidate: &Package, marks: &[Mark]) -> Result<bool, Error> {
    let mut updates = vec![None; source.sections().len()];
    let mut all_sections = true;
    for (ordinal, mark) in marks.iter().enumerate() {
        if let Mark::SectionValues { section, values } = mark {
            *updates
                .get_mut(*section)
                .ok_or(Error::DestinationOutOfRange("section"))? = Some((ordinal, values));
        } else {
            all_sections = false;
        }
    }
    // Sections: the edited page setup, every other section unchanged.
    let sections_before = source.sections();
    let sections_after = candidate.sections();
    if sections_before.len() != sections_after.len() {
        return Err(Error::unsupported_source(
            "the RTF mark edit changed the section count",
        ));
    }
    let mut last_update = None;
    for ((left, right), update) in sections_before.iter().zip(sections_after).zip(updates) {
        let previous = last_update;
        let mut expected = left.properties.clone();
        if let Some((ordinal, values)) = update {
            last_update = Some(ordinal);
            for value in values {
                value.apply(&mut expected);
            }
        }
        if expected != right.properties
            || format!("{:?}", left.headers_footers) != format!("{:?}", right.headers_footers)
        {
            // If this section received all its own assignments, the
            // discrepancy came from a preceding edit that carried over.
            if let Some((_, values)) = update
                && previous.is_some()
            {
                let mut applied = right.properties.clone();
                for value in values {
                    value.apply(&mut applied);
                }
                if applied == right.properties {
                    last_update = previous;
                }
            }
            let error = if previous.is_some() && last_update == previous {
                Error::unsupported_source(INHERITED)
            } else {
                Error::unsupported_source("an RTF section does not read back as staged")
            };
            return Err(match last_update {
                Some(i) => error.at_update(i),
                None => error,
            });
        }
    }
    Ok(all_sections)
}

impl crate::edit::Edit {
    /// Publish one page setup per selected section in a single source pass.
    ///
    /// # Errors
    /// Refuses duplicate sections, invalid properties, mixed edits and limit violations.
    pub fn commit_sections(
        mut self,
        updates: Vec<(usize, Vec<SectionValue>)>,
    ) -> Result<super::Commit, Error> {
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(updates.len())?;
        let mut seen = vec![false; self.source.sections().len()];
        for (ordinal, (section, values)) in updates.into_iter().enumerate() {
            let slot = seen
                .get_mut(section)
                .ok_or(Error::DestinationOutOfRange("section"))?;
            if std::mem::replace(slot, true) {
                return Err(Error::PatchConflict);
            }
            if self.marks.len() >= super::MAX_MARKS {
                return Err(Error::Limit {
                    kind: crate::edit::SemanticLimitKind::Operations,
                    observed: self.marks.len() + 1,
                    maximum: super::MAX_MARKS,
                });
            }
            let mark = Mark::SectionValues { section, values };
            super::admit(&self.source, &[], &mark).map_err(|e| e.at_update(ordinal))?;
            self.charge_replacement(mark.replacement_bytes())
                .map_err(|e| e.at_update(ordinal))?;
            self.marks.push(mark);
        }
        self.commit()
    }
}
