//! Splice the selected master-page regions and derive their styles locally.
use super::{
    Body, BodyEdits, Error, Kind, Ns, ParagraphPropertyUpdate, Result, Splice, StyleAllocator,
    StyleFamily, TextPropertyUpdate, automatic_splice, direct_children, end_tag, normalize_tag,
    open_form, render_paragraph, rewrite_tag, xml,
};
use crate::body::{
    Parts, TextField,
    parts::{Region, RegionKind},
};
use std::ops::Range;

/// One header or footer assignment, with an optional field on insertion.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct RegionUpdate {
    /// New text, preserving the first paragraph's opening tag on replacement.
    /// In a new region a line feed starts another paragraph and U+000B breaks
    /// the line.
    pub text: Option<String>,
    /// Destination page variant, or the original variant.
    pub kind: Option<RegionKind>,
    /// The local name of the ODF text field to append.
    pub field: Option<&'static str>,
    /// Formatting for each paragraph.
    pub paragraph: ParagraphPropertyUpdate,
    /// Formatting for each paragraph and span.
    pub character: TextPropertyUpdate,
}

/// Field names in the same order as their unified keys.
pub static FIELDS: [&str; 7] = [
    "page-number",
    "page-count",
    "date",
    "author-name",
    "title",
    "time",
    "file-name",
];

impl<'a> Region<'a> {
    /// The single trailing field, when reproducible by a header or footer add.
    #[must_use]
    pub fn trailing_field(self) -> Option<TextField<'a>> {
        let mut nodes = self.formatting_nodes()?;
        let p = nodes.next()?;
        if nodes.next().is_some() {
            return None;
        }
        let range = p.content_range();
        let text = &p.body().content()[range.clone()];
        let last = direct_children(text).ok()?.pop()?.1;
        if last.end != text.len() {
            return None;
        }
        let field = TextField::at(p.body(), range.start + last.start..range.end)?;
        FIELDS.contains(&field.name()).then_some(field)
    }
}

fn unavailable() -> Error {
    Error::Unsupported("cannot represent this header or footer on the selected master page".into())
}

#[inline(never)]
fn splice(out: &mut Vec<Splice>, range: Range<usize>, bytes: String, start_tag: bool) {
    out.push(Splice {
        range,
        bytes,
        start_tag,
    });
}

impl BodyEdits {
    pub(crate) fn edit_region(
        &mut self,
        body: Body<'_>,
        index: Option<usize>,
        update: &RegionUpdate,
    ) -> Result<()> {
        if let Some(text) = &update.text {
            const FIELD: &str = "header or footer";
            if index.is_none() && text.contains('\u{b}') {
                xml::check_text(&xml::spell_breaks(text, '\u{b}', "\n"), FIELD)?;
            } else {
                xml::check_text(text, FIELD)?;
            }
        }
        update.character.validate()?;
        update.paragraph.validate()?;
        if self.parts.is_none() {
            self.parts = Some(Box::new(Parts::master_pages(body)?));
        }
        let parts = self.parts.as_ref().ok_or_else(unavailable)?.view(body);
        let stories = parts.stories().ok_or_else(unavailable)?;
        let prefixes = stories.prefixes();
        let s = prefixes.prefix(Ns::Style);
        let styles = self.region_styles.get_or_insert_with(Box::default);
        let formatted = !update.character.is_empty() || !update.paragraph.is_empty();
        let style = |styles: &mut StyleAllocator, base: Option<&str>, block: bool| {
            styles.derive(
                stories,
                if block {
                    StyleFamily::Paragraph
                } else {
                    StyleFamily::Text
                },
                base,
                Some(&update.character),
                block.then_some(&update.paragraph),
            )
        };
        let splices = &mut self.named_splices;
        let old = index
            .map(|i| parts.regions().nth(i).ok_or_else(unavailable))
            .transpose()?;
        let kind = update
            .kind
            .or_else(|| old.map(Region::kind))
            .ok_or_else(unavailable)?;
        let name = kind.local_name();
        let role = if kind.is_header() { "header" } else { "footer" };
        let mut prefix = String::new();
        if old.is_none_or(|r| r.kind() != kind) {
            let master = old.map_or(0, Region::master_index);
            let mut primary = false;
            let mut empty = String::new();
            prefixes.tag(&mut empty, "<", Ns::Style, role, ">");
            prefixes.tag(&mut empty, "<", Ns::Text, "p", "/>");
            prefixes.tag(&mut empty, "</", Ns::Style, role, ">");
            for other in parts
                .regions()
                .filter(|r| r.master_index() == master && Some(r.index()) != index)
            {
                if other.kind() == kind {
                    if other.xml() != empty
                        || old.is_none()
                            && update.text.is_none()
                            && !formatted
                            && update.field.is_none()
                    {
                        return Err(unavailable());
                    }
                    splice(splices, other.range(), String::new(), false);
                }
                primary |= other.kind().local_name() == role;
            }
            // Writer ignores left and first variants without a preceding
            // primary region containing at least one paragraph.
            if !primary && name != role {
                prefix = empty;
            }
        }
        let Some(region) = old else {
            let mut new = prefix;
            prefixes.tag(&mut new, "<", Ns::Style, name, ">");
            let derived = if formatted {
                Some(style(styles, None, true)?)
            } else {
                None
            };
            for line in update.text.as_deref().unwrap_or_default().split('\n') {
                let line = xml::spell_breaks(line, '\u{b}', "\n");
                render_paragraph(&mut new, prefixes, derived.as_deref(), &line);
            }
            if let Some(field) = update.field {
                if !FIELDS.contains(&field) {
                    return Err(unavailable());
                }
                // Open the last paragraph again: it ends the text so far.
                if new.ends_with("/>") {
                    new.truncate(new.len() - 2);
                    new.push('>');
                } else {
                    let end = "</:p>".len() + prefixes.prefix(Ns::Text).len();
                    new.truncate(new.len() - end);
                }
                prefixes.tag(&mut new, "<", Ns::Text, field, "/>");
                prefixes.tag(&mut new, "</", Ns::Text, "p", ">");
            }
            prefixes.tag(&mut new, "</", Ns::Style, name, ">");
            let (tag, at) = if let Some((tag, at)) = parts.first_master() {
                let at = parts
                    .regions()
                    .find(|r| r.master_index() == 0 && (r.kind() as u8) > kind as u8)
                    .map_or(at, |r| r.range().start);
                (tag, at)
            } else {
                let root = stories.root();
                styles
                    .definitions
                    .push(format!(r#"<{s}:page-layout {s}:name="pm1"/>"#));
                new = format!(
                    r#"<{s}:master-page {s}:name="Standard" {s}:page-layout-name="pm1">{new}</{s}:master-page>"#
                );
                (super::start_tag_range(root), root.content_range().end)
            };
            let raw = &body.styles[tag.clone()];
            if raw.ends_with("/>") {
                splice(
                    splices,
                    tag,
                    format!("{}{new}{}", open_form(&normalize_tag(raw)), end_tag(raw)),
                    false,
                );
            } else {
                splice(splices, at..at, new, false);
            }
            return Ok(());
        };
        if kind.is_header() != region.kind().is_header() || update.field.is_some() {
            return Err(unavailable());
        }
        let span = region.range();
        let content = region.content_range();
        let tag = &body.styles[span.start..content.start];
        let mut open = normalize_tag(tag);
        let renamed = kind != region.kind();
        if renamed {
            open.replace_range(1..1 + xml::tag_name(tag).len(), &format!("{s}:{name}"));
            open.insert_str(0, &prefix);
        }
        let mut nodes = region
            .formatting_nodes()
            .ok_or_else(unavailable)?
            .peekable();
        let replace = update
            .text
            .as_ref()
            .filter(|text| region.text().as_ref().ok() != Some(text));
        if replace.is_some() || (formatted && nodes.peek().is_none()) {
            let text = replace.map_or("", String::as_str);
            if replace.is_none() && !body.styles[content.clone()].trim().is_empty() {
                return Err(unavailable());
            }
            let mut paragraph = if let Some((_, bytes)) = region.text_replacement(text)?
                && !tag.ends_with("/>")
            {
                bytes
            } else {
                let mut bytes = String::new();
                render_paragraph(&mut bytes, prefixes, None, text);
                bytes
            };
            if formatted {
                let base = nodes.next().and_then(|n| n.style_name());
                let end = xml::tag_end(paragraph.as_bytes(), 0).ok_or_else(unavailable)?;
                let rewritten = rewrite_tag(
                    &paragraph[..end],
                    prefixes,
                    &[(
                        Ns::Text,
                        "style-name",
                        Some(style(styles, base.as_deref(), true)?),
                    )],
                );
                paragraph.replace_range(..end, &rewritten);
            }
            if tag.ends_with("/>") {
                let mut whole = open_form(&open);
                whole.push_str(&paragraph);
                prefixes.tag(&mut whole, "</", Ns::Style, name, ">");
                splice(splices, span, whole, false);
                return Ok(());
            }
            splice(splices, content.clone(), paragraph, false);
        } else if formatted {
            for node in nodes {
                let block = matches!(node.kind(), Kind::Paragraph | Kind::Heading);
                if !block && update.character.is_empty() {
                    continue;
                }
                let derived = style(styles, node.style_name().as_deref(), block)?;
                let tag = node.start_tag();
                splice(
                    splices,
                    super::start_tag_range(node),
                    rewrite_tag(tag, prefixes, &[(Ns::Text, "style-name", Some(derived))]),
                    !tag.ends_with("/>"),
                );
            }
        }
        if renamed {
            splice(
                splices,
                span.start..content.start,
                open,
                !tag.ends_with("/>"),
            );
            if !tag.ends_with("/>") {
                let mut end = String::new();
                prefixes.tag(&mut end, "</", Ns::Style, name, ">");
                splice(splices, content.end..span.end, end, false);
            }
        }
        Ok(())
    }

    pub(super) fn publish_regions(&mut self, body: Body<'_>) -> Result<()> {
        let Some(styles) = self
            .region_styles
            .take()
            .filter(|s| !s.definitions.is_empty())
        else {
            return Ok(());
        };
        let master = self
            .parts
            .as_ref()
            .and_then(|p| p.view(body).stories())
            .ok_or_else(unavailable)?;
        let splice = automatic_splice(master, styles.definitions.concat());
        if self.styles.shared {
            let range = match body.tree.automatic_insert {
                super::AutomaticInsert::Expand(a, b) => a as usize..b as usize,
                super::AutomaticInsert::Before(a) => a as usize..a as usize,
                _ => return Err(unavailable()),
            };
            self.document_splices.push(Splice {
                range,
                bytes: splice.bytes.clone(),
                start_tag: false,
            });
        }
        self.named_splices.push(splice);
        Ok(())
    }
}
