//! Section page setup and its RTF source controls.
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
    pub(super) fn validate(self) -> Result<(), Error> {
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
                if properties.page_number_start != n {
                    properties.page_number_start = n;
                    properties.page_number_restart = Some(PageNumberRestart::Restart);
                }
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

/// Visible body section breaks in source order, including formatting groups.
fn section_breaks(source: &Source<'_>) -> Vec<Range<usize>> {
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
            Token::Control(crate::lexer::ControlWord::Section)
                if !destinations.last().copied().unwrap_or(false) =>
            {
                out.push(span.clone())
            },
            _ => {},
        }
    }
    out
}

/// The control word and parameter that spell one section value, and the
/// control names of its family (replaced by it).
fn section_control(value: SectionValue) -> (String, &'static [&'static [u8]]) {
    match value {
        SectionValue::PageStart(n) => (
            format!("\\pgnstarts{n}\\pgnrestart"),
            &[b"pgnstarts", b"pgnrestart", b"pgncont"],
        ),
        SectionValue::PageFormat(f) => (format!("\\{}", f.control_word()), &[b"pgndec"]),
        SectionValue::Direction(d) => (
            match d {
                TextDirection::RightToLeft => "\\rtlsect",
                TextDirection::LeftToRight => "\\ltrsect",
            }
            .to_owned(),
            &[b"rtlsect", b"ltrsect"],
        ),
        SectionValue::LineRestart(r) => (
            match r {
                Restart::Page => "\\lineppage",
                Restart::Section => "\\linerestart",
                Restart::Continuous => "\\linecont",
            }
            .to_owned(),
            &[b"lineppage", b"linerestart", b"linecont"],
        ),
        SectionValue::LineCount(n) => (format!("\\linemod{n}"), &[b"linemod"]),
        SectionValue::LineDistance(n) => (format!("\\linex{n}"), &[b"linex"]),
        SectionValue::FirstTray(n) => (format!("\\binfsxn{n}"), &[b"binfsxn"]),
        SectionValue::OtherTray(n) => (format!("\\binsxn{n}"), &[b"binsxn"]),
        SectionValue::BreakType(kind) => (
            match kind {
                SectionBreakType::Continuous => "\\sbknone".to_owned(),
                SectionBreakType::Column => "\\sbkcol".to_owned(),
                SectionBreakType::Page => "\\sbkpage".to_owned(),
                SectionBreakType::EvenPage => "\\sbkeven".to_owned(),
                SectionBreakType::OddPage => "\\sbkodd".to_owned(),
            },
            &[b"sbknone", b"sbkcol", b"sbkpage", b"sbkeven", b"sbkodd"],
        ),
        SectionValue::PageWidth(value) => (format!("\\pgwsxn{value}"), &[b"pgwsxn"]),
        SectionValue::PageHeight(value) => (format!("\\pghsxn{value}"), &[b"pghsxn"]),
        SectionValue::Orientation(orientation) => (
            match orientation {
                PageOrientation::Landscape => "\\lndscpsxn".to_owned(),
                _ => String::new(),
            },
            &[b"lndscpsxn"],
        ),
        SectionValue::MarginLeft(value) => (format!("\\marglsxn{value}"), &[b"marglsxn"]),
        SectionValue::MarginRight(value) => (format!("\\margrsxn{value}"), &[b"margrsxn"]),
        SectionValue::MarginTop(value) => (format!("\\margtsxn{value}"), &[b"margtsxn"]),
        SectionValue::MarginBottom(value) => (format!("\\margbsxn{value}"), &[b"margbsxn"]),
        SectionValue::MarginGutter(value) => (format!("\\guttersxn{value}"), &[b"guttersxn"]),
        SectionValue::HeaderDistance(value) => (format!("\\headery{value}"), &[b"headery"]),
        SectionValue::FooterDistance(value) => (format!("\\footery{value}"), &[b"footery"]),
        SectionValue::Columns(count) => (format!("\\cols{count}"), &[b"cols"]),
        SectionValue::ColumnSpacing(value) => (format!("\\colsx{value}"), &[b"colsx"]),
        SectionValue::TitlePage(on) => (
            if on {
                "\\titlepg".to_owned()
            } else {
                String::new()
            },
            &[b"titlepg"],
        ),
        SectionValue::VerticalAlignment(alignment) => (
            match alignment {
                VerticalAlignment::Top => "\\vertalt".to_owned(),
                VerticalAlignment::Center => "\\vertalc".to_owned(),
                VerticalAlignment::Justify => "\\vertalj".to_owned(),
                VerticalAlignment::Bottom => "\\vertalb".to_owned(),
            },
            &[b"vertalt", b"vertalc", b"vertalj", b"vertalb"],
        ),
    }
}

/// The splices of a section's page-setup edit, inside the section's source
/// region: an existing control of each value's family is replaced (the
/// others of the family removed); a missing one follows the region's
/// `\sectd`, else opens the region's first paragraph.
pub(super) fn section_splices(
    source: &Source<'_>,
    region: &[usize],
    values: &[SectionValue],
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let bytes = source.bytes();
    let mut controls = Vec::new();
    let mut anchor = None;
    let mut first_pard = None;
    for &i in region {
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

/// Group root control tokens by retained section once per transaction.
pub(super) fn regions(package: &Package, source: &Source<'_>) -> Result<Vec<Vec<usize>>, Error> {
    let breaks = section_breaks(source);
    let boundaries = package.raw().section_breaks().collect::<Vec<_>>();
    if breaks.len() != boundaries.len() {
        return Err(Error::unsupported_source(
            "section source boundaries do not match the main story",
        ));
    }
    let mut result = vec![Vec::new(); package.sections().len()];
    let mut section = Some(0);
    let mut depth = 0usize;
    let mut next = 0;
    for (i, (token, span)) in source.tokens.iter().zip(&source.spans).enumerate() {
        if breaks.get(next) == Some(span) {
            section = boundaries.get(next).and_then(|b| b.next_section);
            next += 1;
            continue;
        }
        match token {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => depth = depth.saturating_sub(1),
            Token::Control(_) if depth == 1 => {
                if let Some(controls) = section.and_then(|n| result.get_mut(n)) {
                    controls.push(i);
                }
            },
            _ => {},
        }
    }
    Ok(result)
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
        for (section, values) in updates {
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
            super::admit(&self.source, &[], &mark)?;
            self.charge_replacement(mark.replacement_bytes())?;
            self.marks.push(mark);
        }
        self.commit()
    }
}
