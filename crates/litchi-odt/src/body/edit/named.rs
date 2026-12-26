//! Lossless edits of the common paragraph and character styles.
use super::super::properties::scripts::{FONTS as FONT_KEYS, LANGUAGE};
use super::{
    AutomaticInsert, Body, BodyEdits, Ns, ParagraphPropertyUpdate, Result, Splice, Style,
    TextPropertyUpdate, direct_children, end_tag, invalid, open_form, push_property, rewrite_tag,
    xml,
};
use litchi_odf_common::value::Length;
use quick_xml::{Reader, events::Event};
use std::borrow::Cow;

/// Changes to one common style. Absent properties keep their source values.
#[derive(Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct NamedStyleUpdate {
    /// Human-readable name, independent of the identifier used by references.
    pub display_name: Option<String>,
    /// Parent identifier in this family.
    pub parent: Option<String>,
    /// Following paragraph style identifier.
    pub next: Option<String>,
    /// Default outline level from one to ten, or zero for body text.
    pub outline: Option<u8>,
    /// Horizontal writing direction.
    pub right_to_left: Option<bool>,
    /// Asian and complex-script font families.
    pub fonts: [Option<String>; 2],
    /// Extra spacing between characters.
    pub letter_spacing: Option<Length>,
    /// Local character properties.
    pub text: TextPropertyUpdate,
    /// Local paragraph properties.
    pub paragraph: ParagraphPropertyUpdate,
}

/// A change to the common style collection.
#[derive(Debug)]
pub enum NamedStyleEdit<'a> {
    /// Create a new identifier.
    Add(&'a NamedStyleUpdate),
    /// Modify an existing style.
    Set(&'a NamedStyleUpdate),
    /// Remove an unused style.
    Remove,
}

impl<'a> Style<'a> {
    #[inline(never)]
    fn property(self, paragraph: bool, ns: Ns, local: &str) -> Option<Cow<'a, str>> {
        let data = self.data();
        let (tag, prefixes) = self.property_tag(if paragraph {
            data.paragraph.as_ref()
        } else {
            data.text.as_ref()
        })?;
        xml::attribute(tag, prefixes, ns, local)
    }

    /// Asian and complex-script fonts, in that order.
    #[must_use]
    pub fn script_fonts(self) -> [Option<Cow<'a, str>>; 2] {
        FONT_KEYS.map(|(name, family)| {
            self.property(false, Ns::Style, name)
                .or_else(|| self.property(false, Ns::Style, family))
        })
    }

    /// The local extra spacing between characters.
    #[must_use]
    pub fn letter_spacing(self) -> Option<Length> {
        self.property(false, Ns::Fo, "letter-spacing")?.parse().ok()
    }

    /// The local horizontal writing direction.
    #[must_use]
    pub fn right_to_left(self) -> Option<bool> {
        match self.property(true, Ns::Style, "writing-mode")?.as_ref() {
            "lr-tb" | "lr" => Some(false),
            "rl-tb" | "rl" => Some(true),
            _ => None,
        }
    }
}

/// Remove declarations that would override an assignment in the copied style.
pub(super) fn property_changes(
    attrs: &[(Ns, &'static str, String)],
) -> Vec<(Ns, &'static str, Option<String>)> {
    let mut changes = Vec::new();
    for &(ns, key, ref value) in attrs {
        // Drop attributes that take precedence over the new value.
        let override_key = match key {
            "font-family" => Some("font-name"),
            "font-family-asian" => Some("font-name-asian"),
            "font-family-complex" => Some("font-name-complex"),
            "line-height" => {
                changes.push((Ns::Style, "line-spacing", None));
                Some("line-height-at-least")
            },
            "display" if ns == Ns::Text => {
                changes.push((Ns::Text, "condition", None));
                None
            },
            "color" => Some("use-window-font-color"),
            "font-size" => Some("font-size-rel"),
            "font-size-asian" => Some("font-size-rel-asian"),
            "font-size-complex" => Some("font-size-rel-complex"),
            "rfc-language-tag" | "rfc-language-tag-asian" | "rfc-language-tag-complex" => {
                if let Some(keys) = LANGUAGE.iter().find(|ks| ks[3].1 == key) {
                    for &(ns, local) in &keys[..3] {
                        if !attrs.iter().any(|(_, k, _)| *k == local) {
                            changes.push((ns, local, None));
                        }
                    }
                }
                None
            },
            "writing-mode" => Some("writing-mode-automatic"),
            _ => None,
        };
        if let Some(key) = override_key {
            changes.push((Ns::Style, key, None));
        }
        changes.push((ns, key, Some(value.clone())));
    }
    changes
}

impl BodyEdits {
    #[cold]
    pub(crate) fn edit_named_style(
        &mut self,
        body: Body<'_>,
        family: &str,
        name: &str,
        change: NamedStyleEdit<'_>,
    ) -> Result<()> {
        let p = &body.tree.style_prefixes;
        if !matches!(family, "paragraph" | "text") {
            return Err(invalid("expected an ODT paragraph or text style"));
        }
        let held = body.common_style_in(family, name);
        let update = match (change, held) {
            (NamedStyleEdit::Add(u), None) => {
                crate::ruby_family::validate_style_name(name, "style identifier")?;
                if body.style_in_family(name, family).is_some() {
                    return Err(invalid("an automatic style has this identifier"));
                }
                u
            },
            (NamedStyleEdit::Set(u), Some(style)) => {
                p.tags
                    .check(style.data().start as usize, style.data().end as usize)?;
                u
            },
            (NamedStyleEdit::Remove, Some(style)) => {
                if referenced(body.content, family, name, None)?
                    || referenced(body.styles, family, name, Some(style.data().start as usize))?
                {
                    return Err(invalid("the ODT style is still referenced"));
                }
                self.named_splices.push(Splice {
                    range: style.data().start as usize..style.data().end as usize,
                    bytes: String::new(),
                    start_tag: false,
                });
                return Ok(());
            },
            _ => {
                return Err(invalid(
                    "the ODT style already exists on add or is missing on set or remove",
                ));
            },
        };
        if family == "text"
            && (update.next.is_some()
                || update.outline.is_some()
                || update.right_to_left.is_some()
                || !update.paragraph.is_empty())
        {
            return Err(invalid("a character style cannot set paragraph properties"));
        }
        if update.outline.is_some_and(|v| v > 10) {
            return Err(invalid("expected an outline level from 0 to 10"));
        }
        update.text.validate()?;
        if update.paragraph.numbering.is_some() {
            return Err(invalid(
                "numbering applies to a paragraph, not a named style",
            ));
        }
        update.paragraph.validate()?;
        let mut root = Vec::new();
        if held.is_none() {
            root.push((Ns::Style, "name", Some(name.to_owned())));
            root.push((Ns::Style, "family", Some(family.to_owned())));
        }
        if let Some(display) = &update.display_name {
            xml::check_text(display, "style display name")?;
            if display.trim().is_empty() {
                return Err(invalid("empty style display name"));
            }
            root.push((Ns::Style, "display-name", Some(display.clone())));
        }
        if let Some(parent) = &update.parent {
            let mut ancestor = Some(Cow::Borrowed(parent.as_str()));
            let mut remaining = body.tree.common_names.len();
            while let Some(id) = ancestor {
                if id == name || remaining == 0 {
                    return Err(invalid("cyclic ODT parent style"));
                }
                let style = body
                    .common_style_in(family, &id)
                    .ok_or_else(|| invalid("missing ODT parent style"))?;
                ancestor = style.parent_name().filter(|v| !v.is_empty());
                remaining -= 1;
            }
            root.push((Ns::Style, "parent-style-name", Some(parent.clone())));
        }
        if let Some(next) = &update.next {
            if next != name && body.common_style_in(family, next).is_none() {
                return Err(invalid("missing following ODT style"));
            }
            root.push((Ns::Style, "next-style-name", Some(next.clone())));
        }
        if let Some(level) = update.outline {
            let value = if level == 0 {
                String::new()
            } else {
                level.to_string()
            };
            root.push((Ns::Style, "default-outline-level", Some(value)));
        }
        let mut text = update.text.attributes();
        let mut paragraph = update.paragraph.attributes();
        if let Some(rtl) = update.right_to_left {
            paragraph.push((
                Ns::Style,
                "writing-mode",
                if rtl { "rl-tb" } else { "lr-tb" }.into(),
            ));
        }
        if let Some(spacing) = update.letter_spacing {
            super::super::properties::check_length(spacing, "character spacing", true)?;
            text.push((Ns::Fo, "letter-spacing", spacing.to_string()));
        }
        for ((_, key), font) in FONT_KEYS.iter().zip(&update.fonts) {
            if let Some(font) = font {
                xml::check_text(font, "font family")?;
                if font.trim().is_empty() {
                    return Err(invalid("empty font family"));
                }
                text.push((Ns::Style, key, font.clone()));
            }
        }
        let mut insert = String::new();
        let mut edits = Vec::new();
        let tabs = update.paragraph.tab_stops_xml(p);
        for (local, range, attrs) in [
            (
                "paragraph-properties",
                held.and_then(|s| s.data().paragraph.as_ref()),
                paragraph,
            ),
            (
                "text-properties",
                held.and_then(|s| s.data().text.as_ref()),
                text,
            ),
        ] {
            let stops = tabs.as_deref().filter(|_| local == "paragraph-properties");
            if attrs.is_empty() && stops.is_none() {
                continue;
            }
            if let Some(range) = range {
                let range = range.start as usize..range.end as usize;
                let changes = property_changes(&attrs);
                let tag = p
                    .tags
                    .get(range.start)
                    .unwrap_or(&body.styles[range.clone()]);
                let mut bytes = if local == "paragraph-properties" {
                    super::edges::rewrite(tag, p, changes)
                } else {
                    rewrite_tag(tag, p, &changes)
                };
                if let (Some(stops), Some(style)) = (stops, held) {
                    super::tabs::replace(style, &mut bytes, stops, &mut edits)?;
                }
                edits.push(Splice {
                    range,
                    start_tag: !tag.ends_with("/>"),
                    bytes,
                });
            } else if stops.is_some() {
                super::push_paragraph_properties(&mut insert, p, &attrs, stops);
            } else {
                push_property(&mut insert, p, local, &attrs);
            }
        }
        if let Some(style) = held {
            let data = style.data();
            let range = data.start as usize..data.open_end as usize;
            let tag = style.start_tag();
            if root.is_empty() && insert.is_empty() && edits.is_empty() {
                return Ok(());
            }
            let mut bytes = rewrite_tag(tag, p, &root);
            super::layout::declare(&mut bytes, p);
            let empty = tag.ends_with("/>");
            if empty && !insert.is_empty() {
                bytes = format!("{}{insert}{}", open_form(&bytes), end_tag(tag));
            } else if !insert.is_empty() {
                let mut at = range.end;
                if data.paragraph.is_some() {
                    let inner = &body.styles[at..data.end as usize];
                    let children = direct_children(inner)?;
                    let (_, paragraph) = children
                        .iter()
                        .find(|(n, _)| p.is(n.as_bytes(), Ns::Style, "paragraph-properties"))
                        .ok_or_else(|| invalid("missing paragraph properties"))?;
                    at += paragraph.end;
                }
                edits.push(Splice {
                    range: at..at,
                    bytes: insert,
                    start_tag: false,
                });
            }
            if (!root.is_empty() || !p.is_bound(Ns::Fo) || !p.is_bound(Ns::Style) || empty)
                && bytes != tag
            {
                edits.push(Splice {
                    range,
                    bytes,
                    start_tag: !empty,
                });
            }
        } else {
            self.insert_common(body, &root, &insert)?;
        }
        self.named_splices.extend(edits);
        Ok(())
    }
    #[inline(never)]
    pub(super) fn add_label_style(
        &mut self,
        body: Body<'_>,
        name: &str,
        parent: Option<&str>,
        attrs: &[(Ns, &'static str, String)],
    ) -> Result<()> {
        let mut text = String::new();
        push_property(
            &mut text,
            &body.tree.style_prefixes,
            "text-properties",
            attrs,
        );
        self.insert_common(
            body,
            &[
                (Ns::Style, "name", Some(name.to_owned())),
                (Ns::Style, "family", Some("text".to_owned())),
                (Ns::Style, "parent-style-name", parent.map(str::to_owned)),
            ],
            &text,
        )
    }

    fn insert_common(
        &mut self,
        body: Body<'_>,
        root: &[(Ns, &str, Option<String>)],
        insert: &str,
    ) -> Result<()> {
        let p = &body.tree.style_prefixes;
        let mut tag = String::from("<");
        p.push_name(&mut tag, Ns::Style, "style");
        tag.push('>');
        super::layout::declare(&mut tag, p);
        if body.tree.common_insert.is_none() {
            return Err(invalid("missing ODT styles part"));
        }
        self.named_inserts.push_str(&rewrite_tag(&tag, p, root));
        self.named_inserts.push_str(insert);
        self.named_inserts.push_str(&end_tag(&tag));
        Ok(())
    }
}

pub(super) fn insert(body: Body<'_>, mut bytes: String) -> Result<Splice> {
    let p = &body.tree.style_prefixes;
    let range = match body
        .tree
        .common_insert
        .ok_or_else(|| invalid("missing ODT styles part"))?
    {
        AutomaticInsert::Before(at) => at as usize..at as usize,
        AutomaticInsert::Expand(a, b) => {
            let range = a as usize..b as usize;
            let tag = &body.styles[range.clone()];
            bytes = format!("{}{bytes}{}", open_form(tag), end_tag(tag));
            range
        },
        AutomaticInsert::Create(at) => {
            let o = p.prefix(Ns::Office);
            bytes = format!("<{o}:styles>{bytes}</{o}:styles>");
            at as usize..at as usize
        },
    };
    Ok(Splice {
        range,
        bytes,
        start_tag: false,
    })
}

// References also occur outside the visible body, including master pages,
// list levels, conditional styles and tracked changes.
#[cold]
fn referenced(source: &str, family: &str, name: &str, declaration: Option<usize>) -> Result<bool> {
    let offsets = crate::core::private::XmlOffsets::new(source);
    let mut reader = Reader::from_str(source);
    loop {
        let start = offsets.position(reader.buffer_position())?;
        match reader
            .read_event()
            .map_err(|_| invalid("invalid ODT style reference"))?
        {
            Event::Start(tag) | Event::Empty(tag) => {
                let kind = tag.local_name();
                let mut owner = None;
                let mut found = false;
                let end = offsets.position(reader.buffer_position())?;
                for (key, raw) in xml::attributes(&source[start..end]) {
                    let key = xml::tag_name_local(key.as_bytes());
                    // ODF 1.3 styleNameRef and styleNameRefs for paragraph and text styles.
                    let matches_family = match key {
                        b"family" => {
                            owner = Some(xml::unescape(raw));
                            continue;
                        },
                        b"parent-style-name" | b"apply-style-name" => true,
                        b"next-style-name" => {
                            declaration != Some(start) && kind.as_ref() == b"style"
                        },
                        b"leader-text-style"
                        | b"text-line-through-text-style"
                        | b"citation-style-name"
                        | b"citation-body-style-name"
                        | b"visited-style-name"
                        | b"main-entry-style-name" => family == "text",
                        b"register-truth-ref-style-name"
                        | b"paragraph-style-name"
                        | b"cond-style-name"
                        | b"default-style-name" => family == "paragraph",
                        b"text-style-name" => true,
                        b"style-name" | b"class-names" => match kind.as_ref() {
                            b"p" | b"h" | b"index-source-style" | b"index-title-template" => {
                                family == "paragraph"
                            },
                            b"span"
                            | b"a"
                            | b"drop-cap"
                            | b"linenumbering-configuration"
                            | b"list-level-style-bullet"
                            | b"list-level-style-number" => family == "text",
                            b"table"
                            | b"table-row"
                            | b"table-column"
                            | b"table-cell"
                            | b"list"
                            | b"numbered-paragraph"
                            | b"section" => false,
                            _ => true,
                        },
                        _ => false,
                    };
                    if matches_family {
                        let v = xml::unescape(raw);
                        found |= v == name
                            || (key == b"class-names"
                                && v.split_whitespace().any(|part| part == name));
                    }
                }
                if found && owner.as_deref().is_none_or(|v| v == family) {
                    return Ok(true);
                }
            },
            Event::Eof => return Ok(false),
            _ => {},
        }
    }
}

#[inline(never)]
pub(super) fn sort_splices(splices: &mut [Splice]) {
    splices.sort_by_key(|splice| (splice.range.start, splice.range.end));
}

pub(super) fn publication(
    document: &super::Document,
    body: Body<'_>,
    mut splices: Vec<Splice>,
) -> Result<super::XmlSplicePublication> {
    sort_splices(&mut splices);
    let package = document.transaction_package();
    let part = super::XmlSourcePart::load(package, crate::constants::ODF_STYLES)?;
    let mut publication = super::XmlSplicePublication::new(part.clone());
    for Splice {
        range,
        bytes,
        start_tag,
    } in splices
    {
        let proof = part.checked_range(range.clone(), &body.styles.as_bytes()[range])?;
        publication.replace(proof, super::classify(bytes, start_tag)?)?;
    }
    Ok(publication)
}
