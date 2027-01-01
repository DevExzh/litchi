//! Paragraph overrides shared by shape, paragraph and cell text edits.

use litchi_drawingml::text::{AutoNumber, body::Spacing};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use std::fmt::Write as _;

use super::{
    ChildChange, Result, alignment_token, bool_value, invalid, qualified, rewrite_properties,
};

/// The local bullet or numbering of a paragraph.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum ListStyle {
    /// Explicitly suppress inherited bullets.
    None,
    /// Use a single Unicode character as the bullet.
    Character(char),
    /// Number paragraphs with this DrawingML numbering scheme.
    Numbered(AutoNumber),
}

/// Assignments to local DrawingML paragraph properties. An absent field preserves
/// its source value. A present field containing `None` clears the local override.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct ParagraphFormat {
    /// Outline level, zero through eight.
    pub level: Option<Option<u8>>,
    /// First-line indent in EMU, which can be negative for a hanging indent.
    pub indent: Option<Option<i32>>,
    /// Left margin in EMU.
    pub margin_left: Option<Option<i32>>,
    /// Right margin in EMU.
    pub margin_right: Option<Option<i32>>,
    /// Paragraph reading order, right-to-left when true.
    pub rtl: Option<Option<bool>>,
    /// Line height in hundredths of a point or thousandths of a percent.
    pub line_spacing: Option<Option<Spacing>>,
    /// Space before the paragraph in hundredths of a point.
    pub space_before: Option<Option<u32>>,
    /// Space after the paragraph in hundredths of a point.
    pub space_after: Option<Option<u32>>,
    /// Bullet character, numbering scheme or explicit suppression.
    pub list: Option<Option<ListStyle>>,
    /// Whether a numbering scheme keeps a paragraph's existing scheme of the
    /// same kind, which differs from it only in punctuation, such as
    /// `arabicParenR` for `arabicPeriod`.
    pub keep_numbering_punctuation: bool,
}

/// The kind of a numbering scheme that differs from others of its kind only
/// in punctuation.
fn numbering_kind(token: &str) -> Option<&'static str> {
    Some(match token {
        "arabicPeriod" | "arabicParenR" | "arabicParenBoth" | "arabicPlain" => "arabic",
        "romanLcPeriod" | "romanLcParenR" | "romanLcParenBoth" => "romanLc",
        "romanUcPeriod" | "romanUcParenR" | "romanUcParenBoth" => "romanUc",
        "alphaLcPeriod" | "alphaLcParenR" | "alphaLcParenBoth" => "alphaLc",
        "alphaUcPeriod" | "alphaUcParenR" | "alphaUcParenBoth" => "alphaUc",
        _ => return None,
    })
}

impl ParagraphFormat {
    /// Check the DrawingML bounds of every supplied value.
    ///
    /// # Errors
    ///
    /// Returns an error for an out-of-range level, spacing or margin, or an
    /// invalid bullet character.
    pub fn validate(&self) -> Result<()> {
        if self.level.flatten().is_some_and(|v| v > 8)
            || self
                .indent
                .flatten()
                .is_some_and(|v| !(-51_206_400..=51_206_400).contains(&v))
            || [self.margin_left, self.margin_right]
                .into_iter()
                .flatten()
                .flatten()
                .any(|v| !(0..=51_206_400).contains(&v))
            || [self.space_before, self.space_after]
                .into_iter()
                .flatten()
                .flatten()
                .any(|v| v > 158_400)
            || self.line_spacing.flatten().is_some_and(|v| {
                !matches!(
                    v,
                    Spacing::Percent(0..=13_200_000) | Spacing::Points(0..=158_400)
                )
            })
        {
            return Err(super::invalid_property_value(
                "paragraph level, spacing or margin is outside its DrawingML range",
            ));
        }
        if let Some(ListStyle::Character(ch)) = self.list.flatten() {
            if ch.is_control() {
                return Err(super::invalid_property_value(
                    "a bullet must be a printable character",
                ));
            }
            super::check_characters(ch.encode_utf8(&mut [0; 4]))
                .map_err(|_| super::invalid_property_value("invalid XML bullet character"))?;
        }
        Ok(())
    }
}

impl<'a> super::TextProperties<'a> {
    /// Include the paragraph mark of an empty text box in a shape edit.
    /// Native run-only assignments otherwise leave ordinary empty boxes alone.
    #[doc(hidden)]
    #[must_use]
    pub const fn with_empty_shape_mark(mut self) -> Self {
        self.include_empty_shape_mark = true;
        self
    }

    /// Apply character assignments to the mark of a paragraph without runs.
    #[must_use]
    pub const fn with_empty_paragraph_mark(mut self) -> Self {
        self.include_paragraph_mark = true;
        self
    }

    pub(super) fn mark_properties(&self) -> Option<Self> {
        if self.include_paragraph_mark {
            return Some(*self);
        }
        // Preserve the existing run-only behavior for callers that did not
        // opt in to formatting the mark.
        (self.character != super::CharacterFormat::default()).then(|| Self {
            strict: self.strict,
            character: self.character,
            ..Self::default()
        })
    }

    /// Apply local paragraph formatting to every addressed paragraph.
    #[must_use]
    pub const fn with_paragraph_format(mut self, value: ParagraphFormat) -> Self {
        self.paragraph = value;
        self
    }
    /// Set the paragraph's default language (`a:defRPr@lang`) or remove its override.
    #[must_use]
    pub const fn with_paragraph_language(mut self, value: Option<&'a str>) -> Self {
        self.paragraph_language = Some(value);
        self
    }

    /// Replace custom stops with up to 32 distinct positions in ascending EMU order.
    /// An empty slice removes the local tab list.
    #[must_use]
    pub const fn with_tab_stops(
        mut self,
        stops: &'a [(i32, litchi_drawingml::text::TabAlignment)],
    ) -> Self {
        self.tabs = Some(stops);
        self
    }

    /// Set or remove `a:pPr@algn` on every addressed paragraph.
    #[must_use]
    pub const fn with_align(mut self, value: Option<litchi_drawingml::text::Alignment>) -> Self {
        self.align = Some(value);
        self
    }

    pub(super) fn validate_paragraph(&self) -> Result<()> {
        self.paragraph.validate()?;
        if self
            .tabs
            .is_some_and(|tabs| tabs.len() > 32 || tabs.windows(2).any(|w| w[0].0 >= w[1].0))
        {
            return Err(super::invalid_property_value(
                "expected at most 32 tab stops in strictly increasing order",
            ));
        }
        if self.paragraph_language.is_some() {
            super::CharacterFormat {
                language: self.paragraph_language,
                ..Default::default()
            }
            .validate()?;
        }
        Ok(())
    }
}

fn rank(local: &[u8]) -> u8 {
    match local {
        b"lnSpc" => 0,
        b"spcBef" => 1,
        b"spcAft" => 2,
        b"buClrTx" | b"buClr" => 3,
        b"buSzTx" | b"buSzPct" | b"buSzPts" => 4,
        b"buFontTx" | b"buFont" => 5,
        b"buNone" | b"buChar" | b"buAutoNum" | b"buBlip" => 6,
        b"tabLst" => 7,
        b"defRPr" => 8,
        _ => 9,
    }
}

fn spacing_xml(prefix: &str, name: &str, value: Spacing, strict: bool) -> Result<Vec<u8>> {
    let (unit, n) = match value {
        Spacing::Percent(n) => ("spcPct", super::percent_lexical(i64::from(n), strict)),
        Spacing::Points(n) => ("spcPts", n.to_string()),
        _ => return Err(invalid("unsupported paragraph spacing")),
    };
    Ok(format!(r#"<{prefix}{name}><{prefix}{unit} val="{n}"/></{prefix}{name}>"#).into_bytes())
}

pub(super) fn rewrite(
    element: &[u8],
    prefix: &[u8],
    properties: &super::TextProperties<'_>,
    scope: Option<&quick_xml::name::NamespaceResolver>,
) -> Result<Vec<u8>> {
    let prefix = qualified(prefix, "");
    let prefix = std::str::from_utf8(&prefix).map_err(|_| invalid("invalid paragraph prefix"))?;
    let format = &properties.paragraph;
    let mut numeric = [
        (b"lvl".as_slice(), format.level.map(|v| v.map(i32::from))),
        (b"indent", format.indent),
        (b"marL", format.margin_left),
        (b"marR", format.margin_right),
    ];
    if !properties.broadcast {
        // CT_TextParagraphProperties declares marL, marR, lvl, then indent.
        numeric.rotate_left(2);
    }
    let numbers = numeric.map(|(name, v)| (name, v.map(|v| v.map(|n| n.to_string()))));
    let mut attrs: Vec<_> = numbers
        .iter()
        .filter_map(|(name, v)| v.as_ref().map(|v| (*name, v.as_deref().map(str::as_bytes))))
        .collect();
    if let Some(align) = properties.align {
        attrs.push((b"algn", align.map(alignment_token)));
    }
    if let Some(rtl) = format.rtl {
        attrs.push((b"rtl", rtl.map(bool_value)));
    }
    let mut changes = Vec::new();
    for (name, value) in [
        ("lnSpc", format.line_spacing),
        (
            "spcBef",
            format.space_before.map(|v| v.map(Spacing::Points)),
        ),
        ("spcAft", format.space_after.map(|v| v.map(Spacing::Points))),
    ] {
        if let Some(value) = value {
            changes.push(ChildChange {
                rank: rank(name.as_bytes()),
                bytes: value
                    .map(|v| spacing_xml(prefix, name, v, properties.strict))
                    .transpose()?,
            });
        }
    }
    if let Some(stops) = properties.tabs {
        let bytes = if stops.is_empty() {
            None
        } else {
            let mut xml = format!("<{prefix}tabLst>");
            for (pos, align) in stops {
                write!(
                    xml,
                    r#"<{prefix}tab pos="{pos}" algn="{}"/>"#,
                    align.token()
                )
                .expect("writing to a String");
            }
            write!(xml, "</{prefix}tabLst>").expect("writing to a String");
            Some(xml.into_bytes())
        };
        changes.push(ChildChange {
            rank: rank(b"tabLst"),
            bytes,
        });
    }
    let kids = if properties.paragraph_language.is_some() || format.list.is_some() {
        super::drawing_children(element, &super::root(element)?, scope)?
    } else {
        Vec::new()
    };
    if let Some(language) = properties.paragraph_language {
        let current = super::child(element, &kids, b"defRPr");
        if current.is_some() || language.is_some() {
            let empty = format!("<{prefix}defRPr/>");
            let before = current.map_or(empty.as_bytes(), |n| &element[n.span.clone()]);
            let lang = language.map(super::escape_attribute);
            let after = rewrite_properties(before, &[(b"lang", lang.as_deref())], &[], |_| 0)?;
            let remove = if language.is_none() && after != before {
                let node = super::root(&after)?;
                after[node.content()].trim_ascii().is_empty()
                    && super::guard::tag(&after, &node)?
                        .checked_attributes()
                        .next()
                        .is_none()
            } else {
                false
            };
            changes.push(ChildChange {
                rank: rank(b"defRPr"),
                bytes: (!remove).then_some(after),
            });
        }
    }
    if let Some(list) = format.list {
        let attr = |child: &[u8], key: &[u8]| -> Result<Option<String>> {
            match super::child(element, &kids, child) {
                Some(n) => super::element_attribute(&element[n.span.clone()], key),
                None => Ok(None),
            }
        };
        let same = match list {
            Some(ListStyle::Character(ch)) => {
                attr(b"buChar", b"char")?.as_deref() == Some(ch.encode_utf8(&mut [0; 4]))
            },
            Some(ListStyle::Numbered(scheme)) => {
                let current = attr(b"buAutoNum", b"type")?;
                current.as_deref() == Some(scheme.token())
                    || (format.keep_numbering_punctuation
                        && numbering_kind(scheme.token()).is_some()
                        && current.as_deref().and_then(numbering_kind)
                            == numbering_kind(scheme.token()))
            },
            _ => false,
        };
        if same {
            return super::rewrite_scoped_properties(element, &attrs, &changes, rank, scope);
        }

        // Replace any local or inherited symbol font when switching list styles.
        let typeface = match list {
            Some(ListStyle::Character(_)) => Some("Arial"),
            Some(ListStyle::Numbered(_)) => Some("+mj-lt"),
            Some(ListStyle::None) | None => None,
        };
        let clear_font = matches!(list, None | Some(ListStyle::None))
            && match attr(b"buFont", b"typeface")?.as_deref() {
                Some("+mj-lt") => super::child(element, &kids, b"buAutoNum").is_some(),
                Some("Arial") => super::child(element, &kids, b"buChar").is_some(),
                _ => false,
            };
        if typeface.is_some() || clear_font {
            changes.push(ChildChange {
                rank: 5,
                bytes: typeface
                    .map(|face| format!(r#"<{prefix}buFont typeface="{face}"/>"#).into_bytes()),
            });
        }
        let bullet = match list {
            None => None,
            Some(ListStyle::None) => Some(format!("<{prefix}buNone/>").into_bytes()),
            Some(ListStyle::Character(ch)) => Some(
                format!(
                    r#"<{prefix}buChar char="{}"/>"#,
                    litchi_drawingml::lexical::escape_attribute(&ch.to_string())
                )
                .into_bytes(),
            ),
            Some(ListStyle::Numbered(scheme)) => {
                let empty = format!("<{prefix}buAutoNum/>");
                let current = super::child(element, &kids, b"buAutoNum")
                    .map_or(empty.as_bytes(), |n| &element[n.span.clone()]);
                Some(rewrite_properties(
                    current,
                    &[(b"type", Some(scheme.token().as_bytes()))],
                    &[],
                    |_| 0,
                )?)
            },
        };
        changes.push(ChildChange {
            rank: 6,
            bytes: bullet,
        });
    }
    super::rewrite_scoped_properties(element, &attrs, &changes, rank, scope)
}

#[cfg(test)]
mod tests {
    use super::super::TextProperties;
    use super::*;
    #[test]
    fn reading_and_reapplying_a_symbol_keeps_its_typeface() {
        let source = br#"<x:pPr><x:buFont typeface="Wingdings"/><x:buChar char="&#167;"/></x:pPr>"#;
        let format = ParagraphFormat {
            list: Some(Some(ListStyle::Character('§'))),
            ..Default::default()
        };
        assert_eq!(
            rewrite(
                source,
                b"x",
                &TextProperties::default().with_paragraph_format(format),
                None
            )
            .unwrap(),
            source
        );
        let clear = ParagraphFormat {
            list: Some(None),
            ..Default::default()
        };
        let font = br#"<x:pPr><x:buFont typeface="Wingdings"/></x:pPr>"#;
        assert_eq!(
            rewrite(
                font,
                b"x",
                &TextProperties::default().with_paragraph_format(clear),
                None
            )
            .unwrap(),
            font
        );
    }
    #[test]
    fn character_bullets_and_numbering_replace_a_symbol_font() {
        let ppr = br#"<a:pPr><a:buFont typeface="Wingdings"/><a:buChar char="&#167;"/></a:pPr>"#;
        let format = ParagraphFormat {
            list: Some(Some(ListStyle::Character('\u{2022}'))),
            ..ParagraphFormat::default()
        };
        let rewritten = rewrite(
            ppr,
            b"a",
            &TextProperties::default().with_paragraph_format(format),
            None,
        )
        .unwrap();
        let text = std::str::from_utf8(&rewritten).unwrap();
        assert_eq!(
            text,
            "<a:pPr><a:buFont typeface=\"Arial\"/><a:buChar char=\"\u{2022}\"/></a:pPr>"
        );
        let numbered = ParagraphFormat {
            list: Some(Some(ListStyle::Numbered(AutoNumber::ArabicPeriod))),
            ..ParagraphFormat::default()
        };
        let rewritten = rewrite(
            ppr,
            b"a",
            &TextProperties::default().with_paragraph_format(numbered),
            None,
        )
        .unwrap();
        assert_eq!(
            std::str::from_utf8(&rewritten).unwrap(),
            r#"<a:pPr><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>"#
        );
    }
}
