//! Local DrawingML table-cell borders.

use litchi_drawingml::line::PresetDash;

use crate::opened::Rgb;

/// One edge of a table cell, in DrawingML schema order.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum CellEdge {
    /// Left edge.
    Left,
    /// Right edge.
    Right,
    /// Top edge.
    Top,
    /// Bottom edge.
    Bottom,
    /// Diagonal from top left to bottom right.
    DownDiagonal,
    /// Diagonal from bottom left to top right.
    UpDiagonal,
}

impl CellEdge {
    /// The four outside edges followed by the two diagonals.
    pub const ALL: [Self; 6] = [
        Self::Left,
        Self::Right,
        Self::Top,
        Self::Bottom,
        Self::DownDiagonal,
        Self::UpDiagonal,
    ];

    pub(crate) const fn local(self) -> &'static str {
        match self {
            Self::Left => "lnL",
            Self::Right => "lnR",
            Self::Top => "lnT",
            Self::Bottom => "lnB",
            Self::DownDiagonal => "lnTlToBr",
            Self::UpDiagonal => "lnBlToTr",
        }
    }

    pub(super) fn from_local(local: &[u8]) -> Option<Self> {
        Self::ALL
            .into_iter()
            .find(|edge| edge.local().as_bytes() == local)
    }
}

/// A directly specified RGB stroke or an explicitly invisible cell border.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum CellBorder {
    /// Suppress the stroke, including one inherited from the table style.
    NoFill,
    /// A stroke with explicit width and RGB color.
    Stroke {
        /// Line width in EMU, from zero through 20,116,800.
        width: u32,
        /// Preset dash pattern.
        dash: PresetDash,
        /// Opaque RGB color.
        color: Rgb,
    },
    /// A stroke whose RGB color has an opacity.
    Translucent {
        /// Line width in EMU, from zero through 20,116,800.
        width: u32,
        /// Preset dash pattern.
        dash: PresetDash,
        /// RGB color.
        color: Rgb,
        /// Opacity byte of the color.
        alpha: u8,
    },
}

impl CellBorder {
    /// Whether the stroke is wider than DrawingML allows.
    pub(crate) fn too_wide(self) -> bool {
        matches!(self, Self::Stroke { width, .. } | Self::Translucent { width, .. } if width > 20_116_800)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum StrokeNode {
    Line,
    Fill,
    Rgb,
    Other,
}

/// The subset of a local line that the cell-border API can read and write.
pub(crate) struct Stroke {
    width: Option<u32>,
    dash: Option<PresetDash>,
    color: Option<Rgb>,
    alpha: u8,
    hidden: bool,
}

impl Stroke {
    pub(crate) fn start(tag: &quick_xml::events::BytesStart<'_>) -> crate::Result<Self> {
        Ok(Self {
            width: super::decoded_attribute(tag, b"w", |s| {
                s.parse::<i64>()
                    .ok()
                    .and_then(|width| u32::try_from(width).ok())
                    .filter(|w| *w <= 20_116_800)
            })?
            .flatten(),
            dash: Some(PresetDash::Solid),
            color: None,
            alpha: u8::MAX,
            hidden: false,
        })
    }

    pub(crate) fn child(
        &mut self,
        parent: StrokeNode,
        tag: &quick_xml::events::BytesStart<'_>,
    ) -> crate::Result<StrokeNode> {
        use StrokeNode::*;
        Ok(match (parent, tag.local_name().as_ref()) {
            (Line, b"noFill") => {
                self.hidden = true;
                Other
            },
            (Line, b"solidFill") => Fill,
            (Line, b"custDash") => {
                self.dash = None;
                Other
            },
            (Line, b"prstDash") => {
                self.dash =
                    super::decoded_attribute(tag, b"val", PresetDash::from_token)?.flatten();
                Other
            },
            (Fill, b"srgbClr") => {
                self.alpha = u8::MAX;
                self.color = super::decoded_attribute(tag, b"val", |s| {
                    super::shape::parse_rgb(s.as_bytes())
                })?
                .transpose()?
                .map(crate::opened::Rgb);
                Rgb
            },
            (Rgb, b"alpha") => {
                match super::decoded_attribute(tag, b"val", |s| {
                    super::shape::opacity_byte(s.as_bytes())
                })?
                .flatten()
                {
                    Some(alpha) => self.alpha = alpha,
                    None => self.color = None,
                }
                Other
            },
            (Rgb, _) => {
                self.color = None;
                Other
            },
            _ => Other,
        })
    }

    pub(crate) fn value(&self) -> Option<CellBorder> {
        if self.hidden {
            Some(CellBorder::NoFill)
        } else {
            let (width, dash, color) = (self.width?, self.dash?, self.color?);
            Some(match self.alpha {
                u8::MAX => CellBorder::Stroke { width, dash, color },
                alpha => CellBorder::Translucent {
                    width,
                    dash,
                    color,
                    alpha,
                },
            })
        }
    }
}

/// Decode a line cut from an existing cell. A prefix bound by the owner is
/// inherited by the fragment, and local bindings still take precedence.
pub(crate) fn read_line(
    xml: &[u8],
    scope: Option<&quick_xml::name::NamespaceResolver>,
) -> crate::Result<Option<CellBorder>> {
    use quick_xml::events::Event;
    use quick_xml::reader::NsReader;
    let mut reader = NsReader::from_reader(xml);
    if let Some(scope) = scope {
        *reader.resolver_mut() = scope.clone();
    }
    let mut stack = Vec::new();
    let mut stroke = None;
    let mut root_prefix = None;
    loop {
        let (ns, event) = reader.read_resolved_event()?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if stack.is_empty() {
                    root_prefix = Some(tag.name().prefix().map(|p| p.into_inner().to_vec()));
                }
                let local = tag.local_name();
                let dml = super::shape::is_drawingml(
                    &ns,
                    tag.name(),
                    local.as_ref(),
                    &root_prefix,
                    scope.is_none(),
                );
                let node = if stack.is_empty() && dml {
                    stroke = Some(Stroke::start(&tag)?);
                    StrokeNode::Line
                } else if let (Some(s), Some(parent), true) = (&mut stroke, stack.last(), dml) {
                    s.child(*parent, &tag)?
                } else {
                    StrokeNode::Other
                };
                if !empty {
                    stack.push(node);
                }
            },
            Event::End(_) => {
                stack.pop();
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(stroke.and_then(|s| s.value()))
}
