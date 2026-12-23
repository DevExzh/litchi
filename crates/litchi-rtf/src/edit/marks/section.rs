//! Section page setup and its RTF source controls.
use super::{Error, Package, Range, Source, Splice, Token, control_name};
use crate::{PageOrientation, SectionBreakType, SectionProperties, VerticalAlignment};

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
    region: &Range<usize>,
    values: &[SectionValue],
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let bytes = source.bytes();
    let mut depth = 0usize;
    let mut controls: Vec<(Vec<u8>, Range<usize>)> = Vec::new();
    let mut anchor: Option<usize> = None;
    let mut first_pard: Option<usize> = None;
    for (token, span) in source.tokens.iter().zip(&source.spans) {
        match token {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => depth = depth.saturating_sub(1),
            Token::Control(_)
                if depth == 1 && span.start >= region.start && span.start < region.end =>
            {
                let raw = bytes.get(span.clone()).unwrap_or_default();
                let name = control_name(raw).to_vec();
                if name == b"sectd" {
                    anchor.get_or_insert(span.end);
                } else if name == b"pard" {
                    first_pard.get_or_insert(span.start);
                }
                let end = if bytes.get(span.end) == Some(&b' ') && !raw.ends_with(b" ") {
                    span.end + 1
                } else {
                    span.end
                };
                controls.push((name, span.start..end));
            },
            _ => {},
        }
    }
    let anchor = anchor.or(first_pard).ok_or(Error::unsupported_source(
        "the RTF section has no \\sectd or paragraph to place page setup at",
    ))?;
    let mut inserts = String::new();
    for value in values {
        let (control, family) = section_control(*value);
        let mut placed = false;
        for (name, range) in &controls {
            if family.contains(&name.as_slice()) {
                let spaced = bytes.get(range.end.wrapping_sub(1)) == Some(&b' ');
                let replacement = if placed || control.is_empty() {
                    String::new()
                } else if spaced {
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
    Ok(())
}

/// Resolve a retained section definition through the parser's actual body
/// boundaries. Inherited sections need not have separate definitions.
pub(super) fn section_region(
    package: &Package,
    source: &Source<'_>,
    section: usize,
) -> Result<Range<usize>, Error> {
    let breaks = section_breaks(source);
    let boundaries = package.raw().section_breaks().collect::<Vec<_>>();
    if breaks.len() != boundaries.len() {
        return Err(Error::unsupported_source(
            "section source boundaries do not match the main story",
        ));
    }
    let previous = if section == 0 {
        None
    } else {
        Some(
            boundaries
                .iter()
                .position(|b| b.next_section == Some(section))
                .ok_or(Error::unsupported_source(
                    "section definition has no matching body boundary",
                ))?,
        )
    };
    let start = match previous {
        Some(index) => {
            breaks
                .get(index)
                .ok_or(Error::unsupported_source(
                    "section source boundary is missing",
                ))?
                .end
        },
        None => 0,
    };
    let next = previous.map_or(0, |i| i + 1);
    let end = breaks
        .get(next)
        .map_or(source.input.len(), |span| span.start);
    Ok(start..end)
}
