//! Copy-on-write formatting for ODF tables, rows and cells.

use std::borrow::Cow;

use litchi_odf_common::value::{
    BorderSpec, BorderStyle, ColorOrTransparent, Percent, parse_length,
};

use super::{
    Body, BodyEdits, Claim, Kind, Node, NodeId, Ns, Result, Splice, Style, StyleAllocator,
    direct_children, end_tag, invalid, node, open_form, push_attribute, rewrite_tag,
    start_tag_range, xml,
};

/// An OpenDocument property of a table, row or cell.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum TableProperty {
    /// Cell background colour.
    Fill,
    /// Cell vertical alignment.
    VerticalAlign,
    /// Cell padding on all sides.
    Padding,
    /// Top padding.
    PaddingTop,
    /// Bottom padding.
    PaddingBottom,
    /// Left padding.
    PaddingLeft,
    /// Right padding.
    PaddingRight,
    /// Cell border on all sides.
    Border,
    /// Top border.
    BorderTop,
    /// Bottom border.
    BorderBottom,
    /// Left border.
    BorderLeft,
    /// Right border.
    BorderRight,
    /// Diagonal from top left to bottom right.
    DiagonalDown,
    /// Diagonal from bottom left to top right.
    DiagonalUp,
    /// Table width.
    Width,
    /// Percentage of available width.
    RelativeWidth,
    /// Table alignment.
    Align,
    /// Table left margin.
    Indent,
    /// Minimum row height.
    Height,
    /// Fixed row height.
    ExactHeight,
    /// Row pagination, `auto` or `always`.
    KeepTogether,
    /// Membership in the leading repeated header rows (`true` or `false`).
    Header,
    /// Comma-separated absolute widths of the declared columns.
    ColumnWidths,
}

type Change = (Ns, &'static str, Option<String>);

impl TableProperty {
    fn attribute(self) -> (Kind, Ns, &'static str) {
        use TableProperty::*;
        match self {
            ColumnWidths => (Kind::Table, Ns::Style, "column-width"),
            Header => (Kind::Row, Ns::Table, "table-header-rows"),
            Width => (Kind::Table, Ns::Style, "width"),
            RelativeWidth => (Kind::Table, Ns::Style, "rel-width"),
            Align => (Kind::Table, Ns::Table, "align"),
            Indent => (Kind::Table, Ns::Fo, "margin-left"),
            Height => (Kind::Row, Ns::Style, "min-row-height"),
            ExactHeight => (Kind::Row, Ns::Style, "row-height"),
            KeepTogether => (Kind::Row, Ns::Fo, "keep-together"),
            Fill => (Kind::Cell, Ns::Fo, "background-color"),
            VerticalAlign => (Kind::Cell, Ns::Style, "vertical-align"),
            Padding => (Kind::Cell, Ns::Fo, "padding"),
            PaddingTop => (Kind::Cell, Ns::Fo, "padding-top"),
            PaddingBottom => (Kind::Cell, Ns::Fo, "padding-bottom"),
            PaddingLeft => (Kind::Cell, Ns::Fo, "padding-left"),
            PaddingRight => (Kind::Cell, Ns::Fo, "padding-right"),
            Border => (Kind::Cell, Ns::Fo, "border"),
            BorderTop => (Kind::Cell, Ns::Fo, "border-top"),
            BorderBottom => (Kind::Cell, Ns::Fo, "border-bottom"),
            BorderLeft => (Kind::Cell, Ns::Fo, "border-left"),
            BorderRight => (Kind::Cell, Ns::Fo, "border-right"),
            DiagonalDown => (Kind::Cell, Ns::Style, "diagonal-tl-br"),
            DiagonalUp => (Kind::Cell, Ns::Style, "diagonal-bl-tr"),
        }
    }

    fn accepts(self, value: &str) -> bool {
        use TableProperty::*;
        match self {
            Header => matches!(value, "true" | "false"),
            ColumnWidths => {
                value.len() <= crate::body::MAX_TEXT_BYTES
                    && value
                        .split(',')
                        .all(|v| parse_length(v).is_ok_and(|l| l.value() > 0.0))
            },
            _ if value.len() > 256 => false,
            Width | ExactHeight => parse_length(value).is_ok_and(|v| v.value() > 0.0),
            RelativeWidth => value.parse::<Percent>().is_ok_and(|v| v.value() > 0.0),
            Indent => parse_length(value).is_ok(),
            Height | Padding | PaddingTop | PaddingBottom | PaddingLeft | PaddingRight => {
                parse_length(value).is_ok_and(|v| v.value() >= 0.0)
            },
            Align => matches!(value, "left" | "center" | "right" | "margins"),
            VerticalAlign => matches!(value, "top" | "middle" | "bottom" | "automatic"),
            KeepTogether => matches!(value, "auto" | "always"),
            Fill => value.parse::<ColorOrTransparent>().is_ok(),
            _ => {
                value == "none"
                    || value.parse::<BorderSpec>().is_ok_and(|b| {
                        !matches!(b.style, BorderStyle::Unknown(_))
                            && b.width
                                .and_then(|w| w.physical())
                                .is_some_and(|w| w.value() > 0.0)
                            && b.color.is_some()
                            && value.split_ascii_whitespace().count() == 3
                    })
            },
        }
    }
}

fn family(kind: Kind) -> &'static str {
    match kind {
        Kind::Table => "table",
        Kind::Row => "table-row",
        _ => "table-cell",
    }
}

fn attribute<'a>(tag: &'a str, p: &xml::Prefixes, ns: Ns, local: &str) -> Option<Cow<'a, str>> {
    xml::attributes(tag)
        .find_map(|(key, v)| p.is(key.as_bytes(), ns, local).then(|| xml::unescape(v)))
}

fn property_range(rest: &str, p: &xml::Prefixes, local: &str) -> Option<std::ops::Range<usize>> {
    let (_, range) = direct_children(rest)
        .ok()?
        .into_iter()
        .find(|(name, _)| p.is(name.as_bytes(), Ns::Style, local))?;
    Some(range.start..xml::tag_end(rest.as_bytes(), range.start)?)
}

fn properties<'a>(style: Style<'a>, local: &str) -> Option<&'a str> {
    if local == "table-cell-properties" {
        return style
            .property_tag(style.data().cell.as_ref())
            .map(|(tag, _)| tag);
    }
    let (_, p) = style.source();
    let rest = &style.xml()[style.start_tag().len()..];
    Some(&rest[property_range(rest, p, local)?])
}

impl<'a> Node<'a> {
    fn table_base(self) -> Option<Cow<'a, str>> {
        self.style_name().or_else(|| {
            self.parent()?
                .raw_attribute(Ns::Table, "default-cell-style-name")
        })
    }

    /// An ODF table attribute including named parents and four-side shorthands.
    /// Column widths are read from [`crate::body::PartsView::columns`].
    #[must_use]
    pub fn table_property(self, key: TableProperty) -> Option<Cow<'a, str>> {
        let (kind, _, _) = key.attribute();
        let body = self.body();
        if key == TableProperty::Header && self.kind() == Kind::Row {
            return Some(Cow::Borrowed(if body.data(self.id()).header_row {
                "true"
            } else {
                "false"
            }));
        }
        if key == TableProperty::ColumnWidths
            || !(kind == self.kind() || kind == Kind::Cell && self.kind() == Kind::CoveredCell)
        {
            return None;
        }
        self.style_value(key, self.table_base().as_deref())
    }

    fn style_value(self, key: TableProperty, base: Option<&str>) -> Option<Cow<'a, str>> {
        let (kind, ns, name) = key.attribute();
        let body = self.body();
        let base = base?;
        let mut style = body
            .automatic_style(base)
            .or_else(|| body.common_style(base))?;
        let local = format!("{}-properties", family(kind));
        // Stop even for a cycle in the common styles.
        for _ in 0..=body.tree().common_names.len().min(64) {
            if style.family().as_deref() != Some(family(kind)) {
                return None;
            }
            if let Some(tag) = properties(style, &local) {
                let (_, p) = style.source();
                if let Some(value) = attribute(tag, p, ns, name).or_else(|| {
                    let (all, _) = name.split_once('-')?;
                    matches!(all, "border" | "padding")
                        .then(|| attribute(tag, p, ns, all))
                        .flatten()
                }) {
                    return Some(value);
                }
            }
            style = body.common_style(&style.parent_name()?)?;
        }
        None
    }
}

impl BodyEdits {
    pub(crate) fn set_cell_text_format(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        text: &super::TextPropertyUpdate,
        paragraph: &super::ParagraphPropertyUpdate,
    ) -> Result<()> {
        let cell = node(body, id)?;
        if cell.kind() != Kind::Cell {
            return Err(invalid("expected an ODT cell"));
        }
        text.validate()?;
        paragraph.validate()?;
        let replacing = self.nodes.get(&id.0).is_some_and(|e| e.text.is_some());
        let mut found = false;
        if !replacing {
            // Walk only the text containers of this cell, skipping nested tables.
            let mut next = cell.children().next();
            let mut count = 0;
            while let Some(child) = next {
                let kind = child.kind();
                let block = matches!(kind, Kind::Paragraph | Kind::Heading);
                if block {
                    found = true;
                    if !paragraph.is_empty() {
                        self.set_paragraph_properties(body, child.id(), paragraph)?;
                    }
                }
                if (block || kind.is_run()) && !text.is_empty() {
                    count += 1;
                    if count > super::MAX_GENERATED_CELLS {
                        return Err(invalid("too many formatted nodes in an ODT cell"));
                    }
                    self.set_text_properties(body, child.id(), text)?;
                }
                if (block
                    || matches!(
                        kind,
                        Kind::List | Kind::ListItem | Kind::Section | Kind::Hyperlink
                    ))
                    && let Some(first) = child.children().next()
                {
                    next = Some(first);
                    continue;
                }
                let mut current = child;
                next = loop {
                    if let Some(sibling) = current.next_sibling() {
                        break Some(sibling);
                    }
                    let Some(parent) = current.parent() else {
                        break None;
                    };
                    if parent.id() == id {
                        break None;
                    }
                    current = parent;
                };
            }
        }
        if !found {
            let base = cell
                .children()
                .find(|n| matches!(n.kind(), Kind::Paragraph | Kind::Heading))
                .and_then(Node::style_name);
            let name = self.styles.derive(
                body,
                super::StyleFamily::Paragraph,
                base.as_deref(),
                Some(text),
                Some(paragraph),
            )?;
            if replacing {
                self.edit_mut(id).cell_paragraph = Some(name);
            } else {
                let mut out = String::new();
                super::render_paragraph(&mut out, body.prefixes(), Some(&name), "");
                self.place(
                    body,
                    cell,
                    super::Placement::End,
                    super::Fragment::Markup(out),
                )?;
            }
        }
        Ok(())
    }

    pub(crate) fn set_table_properties(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        updates: &[(TableProperty, String)],
    ) -> Result<()> {
        let target = node(body, id)?;
        for (key, v) in updates {
            if target.kind() != key.attribute().0 || !key.accepts(v) {
                return Err(invalid(
                    "invalid ODT property or value for this table element",
                ));
            }
        }
        self.claim(body, id, start_tag_range(target), Claim::StartTag)?;
        let staged = &mut self.edit_mut(id).table;
        for (key, value) in updates {
            staged.retain(|(k, _)| k != key);
            staged.push((*key, value.clone()));
        }
        Ok(())
    }
}

static SIDES: [TableProperty; 4] = [
    TableProperty::BorderTop,
    TableProperty::BorderBottom,
    TableProperty::BorderLeft,
    TableProperty::BorderRight,
];
static PADDING: [TableProperty; 4] = [
    TableProperty::PaddingTop,
    TableProperty::PaddingBottom,
    TableProperty::PaddingLeft,
    TableProperty::PaddingRight,
];

pub(super) fn format(
    target: Node<'_>,
    updates: &[(TableProperty, String)],
    styles: &mut StyleAllocator,
    attributes: &mut Vec<Change>,
    out: &mut Vec<Splice>,
) -> Result<()> {
    use TableProperty::*;
    let mut changes: Vec<Change> = Vec::with_capacity(updates.len());
    for (key, value) in updates {
        if *key == Header {
            continue;
        }
        if *key == ColumnWidths {
            let total = columns(target, value, styles, out)?;
            if !updates
                .iter()
                .any(|(k, _)| matches!(k, Width | RelativeWidth))
            {
                changes.push((Ns::Style, "rel-width", None));
                changes.push((Ns::Style, "width", Some(format!("{total:.4}pt"))));
            }
            continue;
        }
        let (_, ns, name) = key.attribute();
        match key {
            Width => changes.push((Ns::Style, "rel-width", None)),
            Height | ExactHeight => {
                changes.push((
                    Ns::Style,
                    if *key == Height {
                        "row-height"
                    } else {
                        "min-row-height"
                    },
                    None,
                ));
                changes.push((
                    Ns::Style,
                    "use-optimal-row-height",
                    Some((*key == Height).to_string()),
                ));
            },
            _ => {},
        }
        for (all, sides) in [(Padding, &PADDING), (Border, &SIDES)] {
            if *key == all {
                for &side in sides {
                    changes.push((Ns::Fo, side.attribute().2, None));
                }
            } else if sides.contains(key) {
                // A shorthand can override individual sides in Writer.
                let short = all.attribute().2;
                let pending = changes.iter().rev().find(|(_, k, _)| *k == short);
                let from_source = pending.is_none();
                let old = match pending {
                    Some((_, _, v)) => v.clone(),
                    None => target.table_property(all).map(Cow::into_owned),
                };
                if let Some(old) = old {
                    changes.push((Ns::Fo, short, None));
                    for &side in sides {
                        let value = if from_source {
                            target.table_property(side).map(Cow::into_owned)
                        } else {
                            None
                        };
                        changes.push((
                            Ns::Fo,
                            side.attribute().2,
                            Some(value.unwrap_or_else(|| old.clone())),
                        ));
                    }
                }
            }
        }
        changes.push((ns, name, Some(value.clone())));
    }
    if changes.is_empty() {
        return Ok(());
    }
    let base = target.table_base();
    let base = attributes
        .iter()
        .find(|(ns, k, _)| *ns == Ns::Table && *k == "style-name")
        .map_or(base.as_deref(), |(_, _, v)| v.as_deref());
    // Writer stretches an unaligned table to the page margins even with an explicit width.
    if target.kind() == Kind::Table
        && !updates.iter().any(|(k, _)| *k == Align)
        && matches!(
            target.style_value(Align, base).as_deref(),
            None | Some("margins")
        )
    {
        changes.push((Ns::Table, "align", Some("left".to_owned())));
    }
    let name = styles.table_style(target.body(), family(target.kind()), base, &changes)?;
    attributes.retain(|(ns, k, _)| *ns != Ns::Table || *k != "style-name");
    attributes.push((Ns::Table, "style-name", Some(name)));
    Ok(())
}

impl StyleAllocator {
    fn table_style(
        &mut self,
        body: Body<'_>,
        family: &str,
        base: Option<&str>,
        changes: &[Change],
    ) -> Result<String> {
        // XML values cannot contain NUL. Keep the key independent of prefix spellings.
        let mut key = format!("{family}\0{}", base.unwrap_or_default());
        for (ns, local, value) in changes {
            key.push('\0');
            key.push(*ns as u8 as char);
            key.push_str(local);
            if let Some(value) = value {
                key.push('=');
                key.push_str(value);
            }
        }
        // Bound lookups on wide tables with a distinct width for every column.
        if let Some((_, name)) = self.keys.iter().rev().take(128).find(|(k, _)| *k == key) {
            return Ok(name.clone());
        }
        let name = loop {
            self.counter += 1;
            let name = format!("litchi_Tab{}", self.counter);
            if body.automatic_style(&name).is_none() && body.common_style(&name).is_none() {
                break name;
            }
        };
        let p = body.prefixes();
        let local = format!("{family}-properties");
        let mut out = if let Some(style) = base.and_then(|name| body.automatic_style(name)) {
            if style.family().as_deref() != Some(family) {
                return Err(invalid("wrong ODT table style family"));
            }
            super::clone_style(style, p, &name, &[], &[], None)?
        } else {
            let mut tag = String::from("<");
            p.push_name(&mut tag, Ns::Style, "style");
            push_attribute(&mut tag, p, Ns::Style, "name", &name);
            push_attribute(&mut tag, p, Ns::Style, "family", family);
            if let Some(base) = base {
                if body.common_style(base).and_then(Style::family).as_deref() != Some(family) {
                    return Err(invalid("ODT table style not found in the required family"));
                }
                push_attribute(&mut tag, p, Ns::Style, "parent-style-name", base);
            }
            tag.push_str("/>");
            tag
        };
        let open = xml::tag_end(out.as_bytes(), 0).ok_or_else(|| invalid("invalid table style"))?;
        if let Some(range) = property_range(&out[open..], p, &local) {
            let range = range.start + open..range.end + open;
            let tag = rewrite_tag(&out[range.clone()], p, changes);
            out.replace_range(range, &tag);
        } else {
            let empty = format!("<{}:{local}/>", p.prefix(Ns::Style));
            let tag = rewrite_tag(&empty, p, changes);
            if out.ends_with("/>") {
                out = open_form(&out);
                out.push_str(&tag);
                out.push_str(&end_tag(&out));
            } else {
                out.insert_str(open, &tag);
            }
        }
        self.table_bytes = self.table_bytes.saturating_add(out.len());
        if self.table_bytes > super::MAX_PACKAGE_BYTES {
            return Err(invalid("ODT table styles exceed package size"));
        }
        self.definitions.push(out);
        self.keys.push((key, name.clone()));
        Ok(name)
    }
}

// Split a repeated declaration into individual columns. Keep unrelated attributes,
// including default cell styles, and remove obsolete proportional widths.
fn columns(
    table: Node<'_>,
    widths: &str,
    styles: &mut StyleAllocator,
    out: &mut Vec<Splice>,
) -> Result<f64> {
    let body = table.body();
    let mut points = 0.0;
    let p = body.prefixes();
    let mut values = widths.split(',');
    let mismatch = || invalid("provide one width per declared ODT column");
    let start = table.content_range().start;
    let content = &body.content()[table.content_range()];
    let mut count = 0usize;
    let mut total = 0usize;
    for (name, range) in direct_children(content)? {
        if matches!(
            p.resolve(name.as_bytes()),
            Some((
                Ns::Table,
                b"table-columns" | b"table-header-columns" | b"table-column-group"
            ))
        ) {
            return Err(invalid(
                "nested ODT column declarations require editing their group",
            ));
        }
        if !p.is(name.as_bytes(), Ns::Table, "table-column") {
            continue;
        }
        let tag = &content[range.clone()];
        if !tag.ends_with("/>") {
            return Err(invalid("ODT column declarations must be empty"));
        }
        let base = attribute(tag, p, Ns::Table, "style-name");
        let repeat = attribute(tag, p, Ns::Table, "number-columns-repeated")
            .map_or(Ok(1), |v| v.parse::<usize>())
            .map_err(|_| mismatch())?;
        count = count.saturating_add(repeat);
        total = total.saturating_add(tag.len().saturating_mul(repeat));
        if repeat == 0 || count > super::MAX_GENERATED_CELLS || total > super::MAX_PACKAGE_BYTES {
            return Err(mismatch());
        }
        let mut bytes = String::new();
        for _ in 0..repeat {
            let width = values.next().ok_or_else(mismatch)?;
            let length = parse_length(width).map_err(|_| mismatch())?;
            points += length.to_inches()?.value() * 72.0;
            let style = styles.table_style(
                body,
                "table-column",
                base.as_deref(),
                &[
                    (Ns::Style, "column-width", Some(width.to_owned())),
                    (Ns::Style, "rel-column-width", None),
                    (Ns::Style, "use-optimal-column-width", None),
                ],
            )?;
            bytes.push_str(&rewrite_tag(
                tag,
                p,
                &[
                    (Ns::Table, "style-name", Some(style)),
                    (Ns::Table, "number-columns-repeated", None),
                ],
            ));
        }
        out.push(Splice {
            range: start + range.start..start + range.end,
            bytes,
            start_tag: false,
        });
    }
    if values.next().is_some() || !points.is_finite() {
        return Err(mismatch());
    }
    Ok(points)
}

// Move only the wrapper tags, leaving row contents and concurrent cell edits alone.
pub(super) fn headers(
    body: Body<'_>,
    nodes: &super::BTreeMap<u32, super::NodeEdit>,
    out: &mut Vec<Splice>,
) -> Result<()> {
    let mut tables = Vec::new();
    for (&id, edit) in nodes {
        if edit.table.iter().any(|(k, _)| *k == TableProperty::Header) {
            let parent = node(body, NodeId(id))?
                .parent()
                .ok_or_else(|| invalid("missing ODT table"))?;
            tables.push(parent.id().0);
        }
    }
    let p = body.prefixes();
    tables.sort_unstable();
    tables.dedup();
    for id in tables {
        let table = node(body, NodeId(id))?;
        let content = &body.content()[table.content_range()];
        let start = table.content_range().start;
        let mut last = None;
        let mut ended = false;
        for row in table.children().filter(|c| c.kind() == Kind::Row) {
            let header = nodes
                .get(&row.id().0)
                .and_then(|e| e.table.iter().find(|(k, _)| *k == TableProperty::Header))
                .map_or(body.data(row.id()).header_row, |(_, v)| v == "true");
            if header {
                if ended {
                    return Err(invalid("ODT header rows must form a leading group"));
                }
                last = Some(row.range().end);
            } else {
                ended = true;
            }
        }
        let mut wrapper = None;
        let mut first = None;
        for (name, range) in direct_children(content)? {
            if p.is(name.as_bytes(), Ns::Table, "table-header-rows") {
                if wrapper.is_some() || first.is_some() {
                    return Err(invalid("expected one leading ODT header group"));
                }
                wrapper = Some(range);
            } else if p.is(name.as_bytes(), Ns::Table, "table-row") {
                first.get_or_insert(start + range.start);
            } else if p.is(name.as_bytes(), Ns::Table, "table-row-group")
                || p.is(name.as_bytes(), Ns::Table, "table-rows")
            {
                return Err(invalid("grouped ODT rows cannot change header membership"));
            }
        }
        let tag = format!("<{}:table-header-rows>", p.prefix(Ns::Table));
        if let Some(range) = wrapper {
            let raw = &content[range.clone()];
            let open =
                xml::tag_end(raw.as_bytes(), 0).ok_or_else(|| invalid("invalid ODT header"))?;
            let close = raw
                .rfind("</")
                .ok_or_else(|| invalid("invalid ODT header"))?;
            if last.is_none() {
                out.push(Splice {
                    range: start + range.start..start + range.start + open,
                    bytes: String::new(),
                    start_tag: false,
                });
            }
            out.push(Splice {
                range: start + range.start + close..start + range.end,
                bytes: String::new(),
                start_tag: false,
            });
        } else if last.is_some() {
            let at = first.ok_or_else(|| invalid("expected an ODT row"))?;
            out.push(Splice {
                range: at..at,
                bytes: tag.clone(),
                start_tag: true,
            });
        }
        if let Some(at) = last {
            out.push(Splice {
                range: at..at,
                bytes: end_tag(&tag),
                start_tag: false,
            });
        }
    }
    Ok(())
}
