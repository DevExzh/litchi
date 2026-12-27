//! Scalar attributes of a section, in schema order.
use super::{
    Error, FragmentContext, Result, expand_self_closing_root, patch_known_attributes_at,
    replace_range, root_close_start, section_child_rank, unique_child,
};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{events::BytesStart, name::NamespaceResolver};

macro_rules! fields {
    ($($field:ident => ($parent:literal, $child:literal, $attr:literal)),* $(,)?) => {
        /// A local WordprocessingML section attribute, in document order.
        #[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
        #[non_exhaustive]
        pub enum Field {
            $(#[doc = concat!("`w:", $parent, " ", $child, " @w:", $attr, "`")]
            $field,)*
        }
        static PATHS: &[(Field, &str, &str, &str)] = &[
            $((Field::$field, $parent, $child, $attr),)*
        ];
    };
}

// ECMA-376 Part 1 §17.6.17, CT_SectPr. Within CT_FtnProps and
// CT_EdnProps the numbering start precedes the restart policy.
fields! {
    FootPosition => ("footnotePr", "pos", "val"),
    FootFormat => ("footnotePr", "numFmt", "val"),
    FootStart => ("footnotePr", "numStart", "val"),
    FootRestart => ("footnotePr", "numRestart", "val"),
    EndPosition => ("endnotePr", "pos", "val"),
    EndFormat => ("endnotePr", "numFmt", "val"),
    EndStart => ("endnotePr", "numStart", "val"),
    EndRestart => ("endnotePr", "numRestart", "val"),
    FirstTray => ("paperSrc", "", "first"),
    OtherTray => ("paperSrc", "", "other"),
    BorderOffset => ("pgBorders", "", "offsetFrom"),
    BorderOrder => ("pgBorders", "", "zOrder"),
    BorderDisplay => ("pgBorders", "", "display"),
    TopVal => ("pgBorders", "top", "val"),
    TopSz => ("pgBorders", "top", "sz"),
    TopColor => ("pgBorders", "top", "color"),
    TopSpace => ("pgBorders", "top", "space"),
    LeftVal => ("pgBorders", "left", "val"),
    LeftSz => ("pgBorders", "left", "sz"),
    LeftColor => ("pgBorders", "left", "color"),
    LeftSpace => ("pgBorders", "left", "space"),
    BottomVal => ("pgBorders", "bottom", "val"),
    BottomSz => ("pgBorders", "bottom", "sz"),
    BottomColor => ("pgBorders", "bottom", "color"),
    BottomSpace => ("pgBorders", "bottom", "space"),
    RightVal => ("pgBorders", "right", "val"),
    RightSz => ("pgBorders", "right", "sz"),
    RightColor => ("pgBorders", "right", "color"),
    RightSpace => ("pgBorders", "right", "space"),
    LineRestart => ("lnNumType", "", "restart"),
    LineCount => ("lnNumType", "", "countBy"),
    LineDistance => ("lnNumType", "", "distance"),
    PageFormat => ("pgNumType", "", "fmt"),
    PageStart => ("pgNumType", "", "start"),
    ChapterStyle => ("pgNumType", "", "chapStyle"),
    ChapterSeparator => ("pgNumType", "", "chapSep"),
    FormProtection => ("formProt", "", "val"),
    VerticalAlignment => ("vAlign", "", "val"),
    NoEndnote => ("noEndnote", "", "val"),
    TitlePage => ("titlePg", "", "val"),
    TextDirection => ("textDirection", "", "val"),
    Bidi => ("bidi", "", "val"),
    RtlGutter => ("rtlGutter", "", "val"),
    GridType => ("docGrid", "", "type"),
    LinePitch => ("docGrid", "", "linePitch"),
    CharacterSpace => ("docGrid", "", "charSpace"),
}

#[derive(Default)]
pub(in crate::section) struct Settings {
    parent: &'static str,
    pub(in crate::section) values: Vec<(Field, Box<str>)>,
}

impl Settings {
    pub(in crate::section) fn observe(
        &mut self,
        depth: usize,
        word: bool,
        element: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: quick_xml::encoding::Decoder,
    ) {
        let local = element.local_name();
        if depth == 1 {
            self.parent = if word {
                PATHS
                    .iter()
                    .find(|p| p.1.as_bytes() == local.as_ref())
                    .map_or("", |p| p.1)
            } else {
                ""
            };
        }
        if !word || self.parent.is_empty() || !(1..=2).contains(&depth) {
            return;
        }
        let child = if depth == 1 {
            b"".as_slice()
        } else {
            local.as_ref()
        };
        let ns = resolver.resolve_element(element.name()).0;
        let unprefixed = element.name().prefix().is_none();
        for &(field, parent, nested, attr) in PATHS {
            if parent != self.parent
                || nested.as_bytes() != child
                || self.values.iter().any(|v| v.0 == field)
            {
                continue;
            }
            let toggle = matches!(
                field,
                Field::FormProtection
                    | Field::NoEndnote
                    | Field::TitlePage
                    | Field::Bidi
                    | Field::RtlGutter
            );
            let value = element.checked_attributes().flatten().find(|a| {
                a.key.local_name().as_ref() == attr.as_bytes()
                    && (resolver.resolve_attribute(a.key).0 == ns
                        || unprefixed && a.key.prefix().is_none())
            });
            if let Some(a) = value {
                if let Ok(text) =
                    a.decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, decoder)
                {
                    self.values
                        .push((field, text.into_owned().into_boxed_str()));
                }
            } else if toggle {
                self.values.push((field, "1".into()));
            }
        }
    }
}

type Change = (Field, Option<String>);

fn nested_rank(name: &[u8]) -> Option<u8> {
    match name {
        b"pos" | b"top" => Some(0),
        b"numFmt" | b"left" => Some(1),
        b"numStart" | b"bottom" => Some(2),
        b"numRestart" | b"right" => Some(3),
        _ => None,
    }
}

// Apply nested edits first, so all offsets still refer to the source fragment.
// A generated parent always supplies a Word binding for w, either inherited
// from the source or declared on the parent itself.
fn patch(
    context: &FragmentContext,
    xml: &[u8],
    start: Option<usize>,
    ns: &str,
    changes: &[Change],
    level: usize,
    clear_borders: bool,
) -> Result<Vec<u8>> {
    let mut output;
    let direct = changes.partition_point(|(field, _)| {
        level == 2 || level == 1 && PATHS[*field as usize].2.is_empty()
    });
    if direct < changes.len() || clear_borders {
        output = expand_self_closing_root(xml)?;
        let children = match start {
            Some(base) => context.children(base)?,
            None => Vec::new(),
        };
        let mut edits = Vec::new();
        if clear_borders && let Some(old) = unique_child(&children, xml, b"pgBorders")? {
            edits.push((old.start, old.end, Vec::new()));
        }
        let name = |field: Field| {
            let path = PATHS[field as usize];
            if level == 0 { path.1 } else { path.2 }
        };
        let rank = |local: &[u8]| {
            if level == 0 {
                section_child_rank(local)
            } else {
                nested_rank(local)
            }
        };
        for group in changes[direct..].chunk_by(|a, b| name(a.0) == name(b.0)) {
            let local = name(group[0].0);
            let child = unique_child(&children, xml, local.as_bytes())?;
            let remove =
                group.len() == 1 && group[0].1.is_none() && PATHS[group[0].0 as usize].3 == "val";
            if let Some(child) = child {
                let bytes = if remove {
                    super::ensure_clear_is_lossless(
                        context,
                        start.unwrap_or_default() + child.start,
                        &xml[child.start..child.end],
                        &[b"val"],
                    )?;
                    Vec::new()
                } else {
                    patch(
                        context,
                        &xml[child.start..child.end],
                        start.map(|s| s + child.start),
                        ns,
                        group,
                        level + 1,
                        false,
                    )?
                };
                edits.push((child.start, child.end, bytes));
            } else if group.iter().any(|(_, v)| v.is_some()) {
                let at = children
                    .iter()
                    .find(|c| c.word && rank(c.local(xml)) > rank(local.as_bytes()))
                    .map_or_else(|| root_close_start(&output), |c| Ok(c.start))?;
                let empty = if let Some(base) = start
                    && context
                        .in_scope_word_attribute_prefix(base, Some(b"w"))?
                        .is_none()
                {
                    format!(r#"<w:{local} xmlns:w="{ns}"/>"#)
                } else {
                    format!("<w:{local}/>")
                };
                edits.push((
                    at,
                    at,
                    patch(context, empty.as_bytes(), None, ns, group, level + 1, false)?,
                ));
            }
        }
        if edits.is_empty() && direct == 0 {
            return Ok(xml.to_vec());
        }
        litchi_core::private::sort_by_key(&mut edits, |edit| (edit.0, edit.1));
        for (a, b, bytes) in edits.into_iter().rev() {
            output = replace_range(&output, a, b, &bytes)?;
        }
    } else {
        output = xml.to_vec();
    }
    if direct == 0 {
        return Ok(output);
    }
    let mut candidate = String::from(if start.is_some() { "<x" } else { "" });
    let mut known = Vec::with_capacity(direct);
    for (field, value) in &changes[..direct] {
        let attr = PATHS[*field as usize].3;
        known.push(attr.as_bytes());
        if let Some(value) = value {
            candidate.push_str(&format!(r#" w:{attr}="{value}""#));
        }
    }
    if let Some(start) = start {
        candidate.push_str("/>");
        patch_known_attributes_at(context, start, &output, candidate.as_bytes(), &known)
    } else {
        let end = super::opening_tag_end(&output)?;
        let at = end - if output[end - 2] == b'/' { 2 } else { 1 };
        replace_range(&output, at, at, candidate.as_bytes())
    }
}

impl super::Snapshot {
    /// The source extent of the paragraph section break at a zero-based
    /// logical section index. Final sections and unproven ranges have none.
    #[must_use]
    pub fn section_break_range(&self, index: usize) -> Option<std::ops::Range<usize>> {
        let crate::section::Ownership::Paragraph(_) = self.section(index)?.ownership() else {
            return None;
        };
        let (start, end) = self.inventory.source_span(index)?.range();
        Some(start..end)
    }
}

impl super::raw::Tree {
    /// Copy the projected layout for a paragraph section break in the same body.
    /// The original section keeps its revision identifiers and change history.
    ///
    /// # Errors
    /// Returns an error if the attributes or the source fragment are invalid.
    pub fn section_break_fragment(
        &self,
        changes: &mut [(Field, Option<String>)],
        clear_borders: bool,
    ) -> Result<Vec<u8>> {
        let edit = &self.inner;
        let (start, end) = edit.source_span.range();
        // A new break still needs a copy when every requested value already matches.
        let mut xml = self
            .section_fragment_with(changes, clear_borders)?
            .map_or_else(|| edit.base.xml[start..end].to_vec(), |(_, bytes)| bytes);
        // ECMA-376 Part 1 §17.6.17 and §17.13.5.32. Keep the actual layout
        // and its relationships, excluding the earlier revision of the section.
        let context = FragmentContext::from_fragment(&xml, &edit.source_span, self.limits())?;
        if let Some(change) = unique_child(&context.children(0)?, &xml, b"sectPrChange")? {
            xml.drain(change.start..change.end);
        }
        patch_known_attributes_at(
            &context,
            0,
            &xml,
            b"<x/>",
            &[b"rsidRPr", b"rsidDel", b"rsidR", b"rsidSect"],
        )
    }

    /// Apply raw section attributes to the projected geometry. Values are
    /// OOXML tokens or signed decimal integers. Pass `None` to remove a value.
    ///
    /// # Errors
    /// Returns an error for conflicting edits, unsafe tokens, or a fragment
    /// outside the section's size or namespace limits.
    pub fn section_fragment_with(
        &self,
        changes: &mut [(Field, Option<String>)],
        clear_borders: bool,
    ) -> Result<Option<(std::ops::Range<usize>, Vec<u8>)>> {
        if changes.is_empty() && !clear_borders {
            return self.section_fragment();
        }
        changes.sort_unstable_by_key(|v| v.0);
        if changes.windows(2).any(|w| w[0].0 == w[1].0)
            || changes.iter().any(|(field, v)| {
                (clear_borders && PATHS[*field as usize].1 == "pgBorders")
                    || v.as_ref().is_some_and(|v| {
                        v.is_empty()
                            || v.len() > 64
                            || !v.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'-')
                    })
            })
        {
            return Err(Error::InvalidFormat(
                "invalid or conflicting section attributes".into(),
            ));
        }
        let edit = &self.inner;
        let (start, end) = edit.source_span.range();
        let old = &edit.base.xml[start..end];
        let replacement = edit.replacement()?;
        let xml = replacement.as_deref().unwrap_or(old);
        let updated;
        let context = if replacement.is_some() {
            updated = FragmentContext::from_fragment(xml, &edit.source_span, self.limits())?;
            &updated
        } else {
            &edit.source_context
        };
        let ns = context
            .element(0)?
            .word_namespace
            .as_deref()
            .and_then(|ns| std::str::from_utf8(ns).ok())
            .ok_or_else(|| Error::InvalidFormat("missing section namespace".into()))?;
        let bytes = patch(context, xml, Some(0), ns, changes, 0, clear_borders)?;
        super::enforce_layout_limit(
            crate::section::LimitKind::Bytes,
            bytes.len(),
            self.limits().max_section_bytes,
        )?;
        Ok((bytes != old).then_some((start..end, bytes)))
    }
}
