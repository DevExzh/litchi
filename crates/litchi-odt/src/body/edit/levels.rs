//! Edits to one common or automatic list level, preserving unrelated source ranges.

use super::{
    AutomaticInsert, Body, BodyEdits, Ns, Prefixes, Result, Splice, TextPropertyUpdate, end_tag,
    invalid, layout, named, open_form, rewrite_tag, xml,
};
use crate::body::{
    NamedStyleEdit, NamedStyleUpdate, StylePart,
    parts::{ListLevel, ListLevelKind},
};

/// Assignments to one ODF level. Distances are in twips.
#[doc(hidden)]
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct ListLevelUpdate {
    /// ODF number token, or `bullet`.
    pub format: Option<&'static str>,
    /// Number prefix, count of consecutive levels shown, and suffix.
    pub label: Option<(String, u16, String)>,
    /// Single bullet character.
    pub bullet: Option<char>,
    /// Initial number.
    pub start: Option<u16>,
    /// ODF alignment token.
    pub align: Option<&'static str>,
    /// ODF separator token.
    pub follow: Option<&'static str>,
    /// Text margin.
    pub indent: Option<i32>,
    /// Distance back to the label.
    pub hanging: Option<i32>,
    /// Label character properties.
    pub character: TextPropertyUpdate,
}

impl ListLevelUpdate {
    /// Check a list label or name before staging any level of the style.
    #[doc(hidden)]
    pub fn valid_text(value: &str) -> bool {
        xml::check_text(value, "list label").is_ok()
    }
}

type Changes = Vec<(Ns, &'static str, Option<String>)>;

fn points(twips: i32) -> String {
    format!("{}pt", f64::from(twips) / 20.0)
}

// Unchanged siblings, including unknown extension elements, stay outside
// every splice. A missing child is returned for insertion in its parent.
fn patch(
    p: &Prefixes,
    source: &str,
    edits: &mut Vec<Splice>,
    old: &str,
    local: &str,
    attrs: &Changes,
    child: String,
) -> String {
    if attrs.is_empty() && child.is_empty() {
        return String::new();
    }
    if old.is_empty() {
        let mut tag = String::new();
        p.tag(&mut tag, "<", Ns::Style, local, "/>");
        let tag = rewrite_tag(&tag, p, attrs);
        return if child.is_empty() {
            tag
        } else {
            format!("{}{child}{}", open_form(&tag), end_tag(&tag))
        };
    }
    let tag = super::apply_attributes(super::compact_tag(old, true), p, attrs);
    super::page::replace(
        source,
        edits,
        old,
        tag,
        (!child.is_empty()).then_some(child),
    );
    String::new()
}

impl BodyEdits {
    pub(crate) fn set_level(
        &mut self,
        body: Body<'_>,
        list: usize,
        at: usize,
        update: &ListLevelUpdate,
    ) -> Result<()> {
        let level = body
            .list_parts()
            .and_then(|parts| parts.definitions().nth(list))
            .and_then(|style| style.levels().nth(at))
            .ok_or_else(|| invalid("missing ODT list level"))?;
        let edits = self.render_level(body, list, at, update, Some(level))?;
        self.list_splices(body, level.tags().2, edits)
    }

    pub(crate) fn add_list(
        &mut self,
        body: Body<'_>,
        index: usize,
        name: Option<&str>,
        levels: &[ListLevelUpdate],
    ) -> Result<()> {
        if levels.is_empty() || levels.len() > 9 {
            return Err(invalid("expected one to nine list levels"));
        }
        let p = body.prefixes();
        let parts = body
            .list_parts()
            .ok_or_else(|| invalid("cannot resolve ODT list styles"))?;
        let mut key = format!("{}{index}", crate::body::numbering::LIST_PREFIX);
        while parts.list_style(&key).is_some() {
            key.push('_');
        }
        let mut style = String::new();
        p.tag(&mut style, "<", Ns::Text, "list-style", "");
        super::push_attribute(&mut style, p, Ns::Style, "name", &key);
        if let Some(name) = name {
            xml::check_text(name, "list name")?;
            super::push_attribute(&mut style, p, Ns::Style, "display-name", name);
        }
        style.push('>');
        layout::bind(&mut style, p, &[Ns::Style, Ns::Fo, Ns::Text]);
        for (i, level) in levels.iter().enumerate() {
            let mut edits = self.render_level(body, index, i, level, None)?;
            let tag = edits
                .pop()
                .ok_or_else(|| invalid("missing new ODT level"))?;
            style.push_str(&tag.bytes);
        }
        p.tag(&mut style, "</", Ns::Text, "list-style", ">");
        self.styles.definitions.push(style);
        Ok(())
    }

    #[inline(never)]
    fn render_level(
        &mut self,
        body: Body<'_>,
        list: usize,
        at: usize,
        update: &ListLevelUpdate,
        level: Option<ListLevel<'_>>,
    ) -> Result<Vec<Splice>> {
        let new;
        let (source, p, _, [root, props, alignment, text, close]) = if let Some(level) = level {
            level.tags()
        } else {
            let t = body.prefixes().prefix(Ns::Text);
            new = format!(r#"<{t}:list-level-style-number {t}:level="{}"/>"#, at + 1);
            (
                new.as_str(),
                body.prefixes(),
                StylePart::Automatic,
                [new.as_str(), "", "", "", ""],
            )
        };
        let kind = level.map_or(ListLevelKind::Number, ListLevel::kind);
        let mut edits = Vec::new();
        if update
            .align
            .is_some_and(|s| !matches!(s, "start" | "end" | "center"))
            || update
                .follow
                .is_some_and(|s| !matches!(s, "listtab" | "space" | "nothing"))
            || update.start.is_some_and(|v| v > 32767)
            || update.hanging.is_some_and(|v| !(0..=31680).contains(&v))
            || update
                .indent
                .is_some_and(|v| !(-31680..=31680).contains(&v))
        {
            return Err(invalid("invalid ODT level properties"));
        }
        let mut attrs = Vec::new();
        let mut layout_attrs = Vec::new();
        let mut position = Vec::new();
        let mut tag = root.to_owned();
        if let Some(fmt) = update.format {
            if !matches!(fmt, "1" | "a" | "A" | "i" | "I" | "" | "bullet")
                || kind == ListLevelKind::Image
            {
                return Err(invalid("unsupported ODT list format"));
            }
            let bullet = fmt == "bullet";
            if bullet != (kind == ListLevelKind::Bullet) {
                let new = if bullet {
                    "list-level-style-bullet"
                } else {
                    "list-level-style-number"
                };
                let name = xml::tag_name(root);
                tag.replace_range(1..1 + name.len(), &format!("{}:{new}", p.prefix(Ns::Text)));
                if !close.is_empty() {
                    let start = close.as_ptr() as usize - source.as_ptr() as usize;
                    edits.push(Splice {
                        range: start..start + close.len(),
                        bytes: end_tag(&tag),
                        start_tag: false,
                    });
                }
            }
            attrs.push((Ns::Style, "num-format", (!bullet).then(|| fmt.to_owned())));
            attrs.push((
                Ns::Style,
                "num-letter-sync",
                matches!(fmt, "a" | "A").then(|| "true".to_owned()),
            ));
            if bullet {
                attrs.push((Ns::Text, "start-value", None));
            } else {
                attrs.push((Ns::Text, "bullet-char", None));
            }
        }
        if let Some(start) = update.start {
            attrs.push((Ns::Text, "start-value", Some(start.to_string())));
        }
        if update.label.is_some() || update.bullet.is_some() {
            for ns in [Ns::Style, Ns::Loext] {
                attrs.push((ns, "num-list-format", None));
            }
            attrs.push((Ns::Style, "num-list-format-name", None));
            let label = update.label.as_ref();
            if let Some((prefix, _, suffix)) = label {
                xml::check_text(prefix, "label prefix")?;
                xml::check_text(suffix, "label suffix")?;
            }
            if let Some(c) = update.bullet {
                xml::check_text(c.encode_utf8(&mut [0; 4]), "bullet")?;
            }
            attrs.push((
                Ns::Style,
                "num-prefix",
                label.filter(|v| !v.0.is_empty()).map(|v| v.0.clone()),
            ));
            attrs.push((
                Ns::Style,
                "num-suffix",
                label.filter(|v| !v.2.is_empty()).map(|v| v.2.clone()),
            ));
            attrs.push((
                Ns::Text,
                "display-levels",
                label.filter(|v| v.1 > 1).map(|v| v.1.to_string()),
            ));
            if let Some(c) = update.bullet {
                attrs.push((Ns::Text, "bullet-char", Some(c.to_string())));
            }
        }
        if let Some(v) = update.align {
            layout_attrs.push((Ns::Fo, "text-align", Some(v.to_owned())));
        }
        if let Some(v) = update.follow {
            position.push((Ns::Text, "label-followed-by", Some(v.to_owned())));
        }
        if let Some(v) = update.indent {
            position.push((Ns::Fo, "margin-left", Some(points(v))));
            position.push((
                Ns::Text,
                "list-tab-stop-position",
                (v >= 0).then(|| points(v)),
            ));
        }
        if let Some(v) = update.hanging {
            position.push((Ns::Fo, "text-indent", Some(points(-v))));
        }
        if !position.is_empty() {
            for name in ["space-before", "min-label-width", "min-label-distance"] {
                layout_attrs.push((Ns::Text, name, None));
            }
            layout_attrs.push((
                Ns::Text,
                "list-level-position-and-space-mode",
                Some("label-alignment".into()),
            ));
        }

        let align = patch(
            p,
            source,
            &mut edits,
            alignment,
            "list-level-label-alignment",
            &position,
            String::new(),
        );
        let mut insert = patch(
            p,
            source,
            &mut edits,
            props,
            "list-level-properties",
            &layout_attrs,
            align,
        );
        if !update.character.is_empty() {
            // Writer resolves a numbered label through a common character style.
            // Derive one here so other levels using the original stay intact.
            if level.is_some_and(|l| !l.can_format_label()) {
                return Err(invalid("cannot derive an ODT label character style"));
            }
            let mut fresh = format!("LitchiLabel{list}_{at}_0");
            while body.style_in_family(&fresh, "text").is_some()
                || !self.label_names.insert(fresh.clone())
            {
                fresh.push('_');
            }
            let mut character = NamedStyleUpdate::default();
            character.parent = level
                .and_then(ListLevel::style_name)
                .filter(|n| body.common_style_in("text", n).is_some())
                .map(|n| n.into_owned());
            character.label = true;
            character.text = update.character.clone();
            self.edit_named_style(body, "text", &fresh, NamedStyleEdit::Add(&character))?;
            attrs.push((Ns::Text, "style-name", Some(fresh)));
            let mut changes = named::property_changes(&update.character.attributes());
            if let Some(font) = &update.character.font {
                self.list_fonts.push(font.clone());
                changes.push((Ns::Style, "font-name", Some(font.clone())));
            }
            let child = patch(
                p,
                source,
                &mut edits,
                text,
                "text-properties",
                &changes,
                String::new(),
            );
            if !child.is_empty() && !props.is_empty() && !close.is_empty() {
                // The text properties follow the label layout.
                let start = close.as_ptr() as usize - source.as_ptr() as usize;
                edits.push(Splice {
                    range: start..start,
                    bytes: child,
                    start_tag: false,
                });
            } else {
                insert.push_str(&child);
            }
        }
        if tag != root
            || !attrs.is_empty()
            || !insert.is_empty()
            || (!edits.is_empty() && !p.is_bound(Ns::Fo))
        {
            let mut tag = super::apply_attributes(super::compact_tag(&tag, true), p, &attrs);
            layout::bind(&mut tag, p, &[Ns::Style, Ns::Fo, Ns::Text]);
            super::page::replace(
                source,
                &mut edits,
                root,
                tag,
                (!insert.is_empty()).then_some(insert),
            );
        }
        Ok(edits)
    }

    fn list_splices(&mut self, body: Body<'_>, part: StylePart, edits: Vec<Splice>) -> Result<()> {
        if part == StylePart::Common {
            self.named_splices.extend(edits);
            return Ok(());
        }
        if self.styles.shared {
            let missing = || invalid("missing matching automatic styles in flat document");
            let AutomaticInsert::Before(end) = body.tree.automatic_insert else {
                return Err(missing());
            };
            let delta = body
                .tree
                .shared_automatic
                .as_ref()
                .ok_or_else(missing)?
                .start as isize
                - end as isize;
            for edit in &edits {
                let start = edit
                    .range
                    .start
                    .checked_add_signed(delta)
                    .ok_or_else(missing)?;
                let range = start..start + edit.range.len();
                if body.styles.get(range.clone()) != Some(&body.content[edit.range.clone()]) {
                    return Err(missing());
                }
                self.named_splices.push(Splice {
                    range,
                    bytes: edit.bytes.clone(),
                    start_tag: edit.start_tag,
                });
            }
        }
        self.flat_page.extend(edits);
        Ok(())
    }
}
