//! Paragraph frame dimensions are integral twips in the command vocabulary.
use super::{direct, int, token};
use crate::node::Value;
use crate::value::{ErrorKind, Length, Scalar, Tokens, parse_number};
use crate::{PropValue, Result};

pub(crate) static ANCHOR: Tokens = Tokens::new("frame anchor", &["page", "margin", "text"], &[]);
pub(crate) static WRAP: Tokens = Tokens::new(
    "frame wrapping",
    &["auto", "none", "notBeside", "around", "through", "tight"],
    &[],
);
pub(crate) static DROP_CAP: Tokens = Tokens::new("drop cap", &["none", "drop", "margin"], &[]);

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Field {
    Width,
    Height,
    X,
    Y,
    HSpace,
    VSpace,
    HAnchor,
    VAnchor,
    Wrap,
    DropCap,
    Lines,
}

impl Field {
    /// Convert physical units before the registry checks the twip bounds.
    /// Leave bare values in twips, including the integers emitted by dump.
    pub(in super::super) fn input<'a>(self, raw: &'a PropValue<'_>) -> Result<PropValue<'a>> {
        if raw.as_text() == Some("null") {
            return Ok(PropValue::Null);
        }
        if !matches!(
            self,
            Self::Width | Self::Height | Self::X | Self::Y | Self::HSpace | Self::VSpace
        ) {
            return Ok(raw.reborrow());
        }
        let length = match raw {
            PropValue::Length(length) => *length,
            PropValue::Text(text)
                if text.trim_end().ends_with(|c: char| c.is_ascii_alphabetic()) =>
            {
                let text = text.trim();
                Length::parse(text).map_err(|error| {
                    if let ErrorKind::UnsupportedUnit { unit } = error.kind()
                        && parse_number(&text[..text.len() - unit.len()]).is_ok()
                    {
                        return super::unsupported(
                            "a frame length needs an absolute unit or twips",
                        );
                    }
                    error.into()
                })?
            },
            _ => return Ok(raw.reborrow()),
        };
        Ok(PropValue::Int(super::twips(length)?.0))
    }

    pub(crate) fn read(self, f: &direct::ParagraphFrame) -> Option<Value<'static>> {
        Some(match self {
            Self::Width => Value::Int(f.width?.0),
            Self::Height => Value::Int(f.height?.0),
            Self::X => Value::Int(f.x?.0),
            Self::Y => Value::Int(f.y?.0),
            Self::HSpace => Value::Int(f.horizontal_space?.0),
            Self::VSpace => Value::Int(f.vertical_space?.0),
            Self::HAnchor => Value::Token(f.horizontal_anchor?.as_str()),
            Self::VAnchor => Value::Token(f.vertical_anchor?.as_str()),
            Self::Wrap => Value::Token(f.wrap?.as_str()),
            Self::DropCap => Value::Token(f.drop_cap?.as_str()),
            Self::Lines => Value::Int(f.lines?),
        })
    }

    pub(super) fn apply(self, p: &mut direct::Paragraph, value: Option<Scalar<'_>>) -> Result<()> {
        if p.frame.as_ref().is_some_and(|f| f.repeated) {
            return Err(super::unsupported(
                "the paragraph has multiple frame definitions",
            ));
        }
        if value.is_none() && p.frame.as_deref().and_then(|f| self.read(f)).is_none() {
            return Ok(());
        }
        // A refused clear must leave the staged paragraph unchanged for
        // warning-mode retries of the other assignments.
        let mut f = p.frame.as_deref().cloned().unwrap_or_default();
        let length = || value.map(int).transpose().map(|n| n.map(direct::Twips));
        match self {
            Self::Width => f.width = length()?,
            Self::Height => f.height = length()?,
            Self::X => f.set_x(length()?),
            Self::Y => f.set_y(length()?),
            Self::HSpace => f.horizontal_space = length()?,
            Self::VSpace => f.vertical_space = length()?,
            Self::HAnchor => {
                f.horizontal_anchor = token(value)?.and_then(direct::FrameAnchor::from_xml)
            },
            Self::VAnchor => {
                f.vertical_anchor = token(value)?.and_then(direct::FrameAnchor::from_xml)
            },
            Self::Wrap => {
                if value.is_none()
                    && matches!(
                        f.drop_cap,
                        Some(direct::DropCap::Drop | direct::DropCap::Margin)
                    )
                {
                    return Err(super::unsupported(
                        "clear the drop cap before removing its wrapping",
                    ));
                }
                f.wrap = token(value)?.and_then(direct::FrameWrap::from_xml);
            },
            Self::DropCap => {
                let cap = token(value)?.and_then(direct::DropCap::from_xml);
                // Word discards a bare drop cap when saving the document.
                if f.drop_cap != cap
                    && matches!(cap, Some(direct::DropCap::Drop | direct::DropCap::Margin))
                {
                    f.wrap.get_or_insert(direct::FrameWrap::Around);
                }
                f.drop_cap = cap;
            },
            Self::Lines => f.lines = value.map(int).transpose()?,
        }
        if value.is_none() && f.is_empty() {
            if f.has_unmodeled_attributes() {
                return Err(super::unsupported(
                    "removing the frame would discard unrecognized settings",
                ));
            }
            p.frame = None;
        } else {
            **p.frame.get_or_insert_default() = f;
        }
        Ok(())
    }
}

pub(super) fn check(props: &crate::Props<'_>) -> Result<()> {
    let mut seen = 0u16;
    let mut wrap_clear = None;
    let mut cap = false;
    for (key, value) in props.iter() {
        if key
            .as_str()
            .get(..8)
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("framePr."))
            && let Some((_, entry)) = super::super::spec::PARAGRAPH_REGISTRY.lookup(key.as_str())
            && let crate::registry::Access::SetAndAdd(super::Setter::ParagraphFrame(field)) =
                entry.access
        {
            let bit = 1 << field as u8;
            if seen & bit != 0 {
                return Err(
                    super::invalid("repeated frame property").with_property_wire(key.as_str())
                );
            }
            seen |= bit;
            if field == Field::Wrap && (value.is_null() || value.as_text() == Some("null")) {
                wrap_clear = Some(key);
            }
            if field == Field::DropCap {
                cap = value.as_text().is_some_and(|v| {
                    v.eq_ignore_ascii_case("drop") || v.eq_ignore_ascii_case("margin")
                });
            }
        }
    }
    if cap && let Some(key) = wrap_clear {
        return Err(
            super::unsupported("a drop cap needs wrapping").with_property_wire(key.as_str())
        );
    }
    Ok(())
}

/// Whether the current paragraph has a frame and what a dump can retain.
#[derive(Default)]
pub(crate) struct Dump {
    pub(crate) present: bool,
    pub(crate) omitted: bool,
    pub(crate) default_wrap: bool,
}
