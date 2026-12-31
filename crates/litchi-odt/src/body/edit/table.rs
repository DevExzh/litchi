//! Copy-on-write formatting for ODF tables, rows and cells.

pub(super) mod copies;
pub(in crate::body) mod grid;
pub(super) mod rows;

use std::borrow::Cow;

use litchi_odf_common::value::{
    BorderSpec, BorderStyle, ColorOrTransparent, Percent, parse_length,
};

use super::xml::attribute;
use super::{
    Body, BodyEdits, Claim, Kind, Node, NodeId, Ns, Result, Splice, Style, StyleAllocator,
    direct_children, end_tag, node, open_form, push_attribute, rewrite_tag, start_tag_range, xml,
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

pub(super) const STYLE_PREFIX: &str = "Tab";

#[cold]
#[inline(never)]
pub(super) fn invalid(reason: &'static str) -> litchi_core::Error {
    use litchi_core::edit::{Refusal, RefusalKind};
    litchi_core::Error::Refused(Refusal::new(RefusalKind::InvalidValue, "odt.table", reason))
}
pub(super) fn unsupported(reason: &'static str) -> litchi_core::Error {
    use litchi_core::edit::{Refusal, RefusalKind};
    litchi_core::Error::Refused(Refusal::new(
        RefusalKind::UnsupportedOperation,
        "odt.table",
        reason,
    ))
}

type Change = (Ns, &'static str, Option<String>);

impl TableProperty {
    pub(in crate::body) fn attribute(self) -> (Kind, Ns, &'static str) {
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

    fn sides(self) -> Option<&'static [Self; 4]> {
        match self {
            Self::Border => Some(&SIDES),
            Self::Padding => Some(&PADDING),
            _ => None,
        }
    }

    fn same(self, old: &str, new: &str) -> bool {
        use TableProperty::*;
        if old.eq_ignore_ascii_case(new) {
            return true;
        }
        match self {
            Width | Indent | Height | ExactHeight | ColumnWidths | Padding | PaddingTop
            | PaddingBottom | PaddingLeft | PaddingRight => {
                let twips = |s: &str| {
                    parse_length(s)
                        .ok()?
                        .to_inches()
                        .ok()
                        .map(|l| (l.value() * 1440.0).round_ties_even())
                };
                twips(old).is_some_and(|v| Some(v) == twips(new))
            },
            _ => false,
        }
    }

    pub(super) fn accepts(self, value: &str) -> bool {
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

fn property_range(rest: &str, p: &xml::Prefixes, local: &str) -> Option<std::ops::Range<usize>> {
    let (_, range) = direct_children(rest)
        .ok()?
        .into_iter()
        .find(|(name, _)| p.is(name.as_bytes(), Ns::Style, local))?;
    Some(range.start..xml::tag_end(rest.as_bytes(), range.start)?)
}

pub(super) fn properties<'a>(style: Style<'a>, local: &str) -> Option<&'a str> {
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
    pub(super) fn table_base(self) -> Option<Cow<'a, str>> {
        if let Some(name) = self.style_name() {
            return Some(name);
        }
        if self.kind() != Kind::Cell {
            return None;
        }
        if let Some(row) = self
            .parent()?
            .raw_attribute(Ns::Table, "default-cell-style-name")
        {
            return Some(row);
        }
        let body = self.body();
        let defaults = body
            .tree()
            .column_defaults
            .get_or_init(|| super::super::parts::column_defaults(body));
        let i = defaults
            .binary_search_by_key(&self.id().0, |(id, _)| *id)
            .ok()?;
        attribute(
            &body.content()[defaults[i].1.clone()],
            body.prefixes(),
            Ns::Table,
            "default-cell-style-name",
        )
    }

    /// Whether the table contains column, row or cell layout outside its own style.
    #[must_use]
    pub fn has_table_layout(self) -> bool {
        self.kind() == Kind::Table
            && (self.children().any(|row| {
                row.kind() == Kind::Row
                    && (row.style_name().is_some()
                        || self.body.data(row.id()).header_row
                        || row.children().any(|cell| cell.table_base().is_some()))
            }) || direct_children(&self.body.content()[self.content_range()]).is_ok_and(
                |children| {
                    children.iter().any(|(name, range)| {
                        let p = self.body.prefixes();
                        p.is(name.as_bytes(), Ns::Table, "table-column")
                            && attribute(
                                &self.body.content()[self.content_range()][range.clone()],
                                p,
                                Ns::Table,
                                "style-name",
                            )
                            .is_some()
                    })
                },
            ))
    }

    pub(super) fn check_table_target(self, kind: Kind) -> Result<()> {
        if self.kind() != kind {
            return Err(unsupported("format an uncovered ODT cell, row or table"));
        }
        let repeated = |node: Node<'_>, key| {
            node.raw_attribute(Ns::Table, key)
                .is_some_and(|n| n.parse::<u32>() != Ok(1))
        };
        if (kind == Kind::Cell && repeated(self, "number-columns-repeated"))
            || (if kind == Kind::Cell {
                self.parent()
            } else {
                Some(self)
            })
            .is_some_and(|n| n.kind() == Kind::Row && repeated(n, "number-rows-repeated"))
        {
            return Err(unsupported(
                "split the repeated ODT row or cell before formatting it",
            ));
        }
        Ok(())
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
        let base = self.table_base();
        let base = base.as_deref();
        if let Some(sides) = key.sides() {
            let value = self.style_value(sides[0], base)?;
            for &side in &sides[1..] {
                if !side.same(&value, &self.style_value(side, base)?) {
                    return None;
                }
            }
            return Some(value);
        }
        self.style_value(key, base)
    }

    fn style_value(self, key: TableProperty, base: Option<&str>) -> Option<Cow<'a, str>> {
        let (kind, ns, name) = key.attribute();
        self.body.table_attribute(base?, family(kind), ns, name)
    }
}

impl<'a> Body<'a> {
    pub(in crate::body) fn table_attribute(
        self,
        base: &str,
        family: &str,
        ns: Ns,
        name: &str,
    ) -> Option<Cow<'a, str>> {
        let mut style = self.style_in_family(base, family)?;
        let local = match family {
            "graphic" => "graphic-properties",
            "table" => "table-properties",
            "table-row" => "table-row-properties",
            "table-column" => "table-column-properties",
            _ => "table-cell-properties",
        };
        // Stop even for a cycle in the common styles.
        for _ in 0..=self.tree().common_names.len().min(64) {
            if let Some(tag) = properties(style, local) {
                let (_, p) = style.source();
                if let Some(value) = attribute(tag, p, ns, name).or_else(|| {
                    let (all, _) = name.split_once('-')?;
                    matches!(all, "border" | "padding")
                        .then(|| attribute(tag, p, ns, all))
                        .flatten()
                }) {
                    return Some(value);
                }
                // An explicit height mode supersedes the other mode on a parent.
                if (name == "row-height" && attribute(tag, p, ns, "min-row-height").is_some())
                    || (name == "min-row-height" && attribute(tag, p, ns, "row-height").is_some())
                    || (name == "rel-width" && attribute(tag, p, ns, "width").is_some())
                {
                    return None;
                }
            }
            style = self.family_style(&self.tree().common_names, &style.parent_name()?, family)?;
        }
        None
    }
}

impl BodyEdits {
    pub(crate) fn set_table_properties(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        updates: &[(TableProperty, String)],
    ) -> Result<()> {
        let target = node(body, id)?;
        let Some((first, _)) = updates.first() else {
            return Ok(());
        };
        target.check_table_target(first.attribute().0)?;
        for (key, v) in updates {
            if key.attribute().0 != target.kind() || !key.accepts(v) {
                return Err(invalid(
                    "invalid ODT property or value for this table element",
                ));
            }
        }
        self.claim(body, id, start_tag_range(target), Claim::StartTag)?;
        if updates.iter().any(|(k, _)| *k == TableProperty::Header) {
            let parent = target
                .parent()
                .filter(|n| n.kind() == Kind::Table)
                .ok_or_else(|| invalid("missing ODT table"))?;
            self.edit_mut(parent.id()).update_headers = true;
        }
        let staged = &mut self.edit_mut(id).table;
        for (key, value) in updates {
            staged.retain(|(k, _)| {
                k != key
                    && !key.sides().is_some_and(|s| s.contains(k))
                    && !matches!(
                        (k, key),
                        (TableProperty::Height, TableProperty::ExactHeight)
                            | (TableProperty::ExactHeight, TableProperty::Height)
                    )
            });
            staged.push((*key, value.clone()));
        }
        Ok(())
    }
}

fn row_property(changes: &mut Vec<Change>, key: TableProperty, value: &str) {
    use TableProperty::*;
    if matches!(key, Height | ExactHeight) {
        let other = if key == Height { ExactHeight } else { Height };
        changes.push((Ns::Style, other.attribute().2, None));
        changes.push((
            Ns::Style,
            "use-optimal-row-height",
            Some((key == Height).to_string()),
        ));
    }
    let (_, ns, name) = key.attribute();
    changes.push((ns, name, Some(value.to_owned())));
}

pub(super) fn row_style(
    body: Body<'_>,
    updates: &[(TableProperty, String)],
    styles: &mut StyleAllocator,
) -> Result<String> {
    let mut changes = Vec::new();
    for (key, value) in updates {
        if key.attribute().0 != Kind::Row || *key == TableProperty::Header || !key.accepts(value) {
            return Err(invalid("expected an ODT row height or pagination property"));
        }
        row_property(&mut changes, *key, value);
    }
    styles.table_style(body, "table-row", None, &changes)
}

pub(super) static LINE_WIDTHS: [&str; 4] = [
    "border-line-width-top",
    "border-line-width-bottom",
    "border-line-width-left",
    "border-line-width-right",
];
pub(in crate::body) static SIDES: [TableProperty; 4] = [
    TableProperty::BorderTop,
    TableProperty::BorderBottom,
    TableProperty::BorderLeft,
    TableProperty::BorderRight,
];
pub(in crate::body) static PADDING: [TableProperty; 4] = [
    TableProperty::PaddingTop,
    TableProperty::PaddingBottom,
    TableProperty::PaddingLeft,
    TableProperty::PaddingRight,
];

#[inline(never)]
pub(super) fn format(
    target: Node<'_>,
    edit: &super::NodeEdit,
    styles: &mut StyleAllocator,
    attributes: &mut Vec<Change>,
    out: &mut Vec<Splice>,
) -> Result<()> {
    use TableProperty::*;
    let base = target.table_base();
    let updates = &edit.table;
    let base = attributes
        .iter()
        .find(|(ns, k, _)| *ns == Ns::Table && *k == "style-name")
        .map_or(base.as_deref(), |(_, _, v)| v.as_deref());
    let mut changes: Vec<Change> = Vec::with_capacity(updates.len());
    let align = || target.style_value(Align, base);
    if updates.iter().any(|(k, _)| *k == Indent) {
        let explicit = updates
            .iter()
            .find(|(k, _)| *k == Align)
            .map(|(_, v)| v.as_str());
        if matches!(explicit.or(align().as_deref()), Some("center" | "right"))
            || explicit == Some("margins")
        {
            return Err(invalid(
                "set the ODT table alignment to left before changing its indent",
            ));
        }
    }
    for (key, value) in updates {
        if *key == Header {
            continue;
        }
        if *key == ColumnWidths {
            let Some(total) = columns(target, value, styles, out)? else {
                continue;
            };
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
        let pending_side = changes.iter().any(|(n, k, _)| *n == ns && *k == name);
        if !pending_side
            && !matches!(key, Width if target.style_value(RelativeWidth, base).is_some())
            && !matches!(key, Height if target.style_value(ExactHeight, base).is_some())
            && (if target.kind() == Kind::Table {
                target.style_value(*key, base)
            } else {
                target.table_property(*key)
            })
            .is_some_and(|v| key.same(&v, value))
        {
            continue;
        }
        match key {
            Border => {
                changes.push((Ns::Style, "border-line-width", None));
                for width in LINE_WIDTHS {
                    changes.push((Ns::Style, width, None));
                }
            },
            DiagonalDown => changes.push((Ns::Style, "diagonal-tl-br-widths", None)),
            DiagonalUp => changes.push((Ns::Style, "diagonal-bl-tr-widths", None)),
            _ if SIDES.contains(key) => {
                let shorthand = "border-line-width";
                if !changes.iter().any(|(_, k, _)| *k == shorthand)
                    && let Some(style) = base.and_then(|n| {
                        target.body().family_style(
                            &target.body().tree().automatic_names,
                            n,
                            "table-cell",
                        )
                    })
                    && let Some(tag) = properties(style, "table-cell-properties")
                    && let Some(width) =
                        attribute(tag, target.body().prefixes(), Ns::Style, shorthand)
                {
                    changes.push((Ns::Style, shorthand, None));
                    for name in LINE_WIDTHS {
                        if attribute(tag, target.body().prefixes(), Ns::Style, name).is_none() {
                            changes.push((Ns::Style, name, Some(width.to_string())));
                        }
                    }
                }
                for (side, width) in SIDES.iter().zip(LINE_WIDTHS) {
                    if key == side {
                        changes.push((Ns::Style, width, None));
                    }
                }
            },
            Width => changes.push((Ns::Style, "rel-width", None)),
            Height | ExactHeight | KeepTogether => {
                row_property(&mut changes, *key, value);
                continue;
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
                    None => target.style_value(all, base).map(Cow::into_owned),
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
    if let Some(value) = &edit.cell_value
        && !value.keep_style
    {
        changes.push((
            Ns::Style,
            "data-style-name",
            Some(value.data_style(target.body(), styles)),
        ));
    }
    if changes.is_empty() {
        return Ok(());
    }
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
    #[inline(never)]
    pub(super) fn table_style(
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
            key.push(char::from(*ns as u8));
            key.push_str(local);
            if let Some(value) = value {
                key.push('=');
                key.push_str(value);
            }
        }
        if let Some(name) = self.keys.get(&key) {
            return Ok(name.clone());
        }
        let p = body.prefixes();
        let local = format!("{family}-properties");
        let mut out = if let Some(style) =
            base.and_then(|name| body.family_style(&body.tree().automatic_names, name, family))
        {
            super::clone_style(style, p, &[], &[], None)?
        } else {
            let mut tag = String::from("<");
            p.push_name(&mut tag, Ns::Style, "style");
            push_attribute(&mut tag, p, Ns::Style, "name", "");
            push_attribute(&mut tag, p, Ns::Style, "family", family);
            if let Some(base) = base {
                if !(family == "graphic" && matches!(base, "Graphics" | "Frame"))
                    && body
                        .family_style(&body.tree().common_names, base, family)
                        .is_none()
                {
                    return Err(invalid("ODT table style not found in the required family"));
                }
                push_attribute(&mut tag, p, Ns::Style, "parent-style-name", base);
            }
            tag.push_str("/>");
            tag
        };
        let mut open =
            xml::tag_end(out.as_bytes(), 0).ok_or_else(|| invalid("invalid table style"))?;
        // The number format belongs to style:style, outside the property child.
        let changes = if let Some((data @ (_, "data-style-name", _), rest)) = changes.split_last() {
            let tag = rewrite_tag(&out[..open], p, std::slice::from_ref(data));
            out.replace_range(..open, &tag);
            open = tag.len();
            rest
        } else {
            changes
        };
        if let Some(range) = property_range(&out[open..], p, &local) {
            let range = range.start + open..range.end + open;
            let tag = rewrite_tag(&out[range.clone()], p, changes);
            out.replace_range(range, &tag);
        } else if !changes.is_empty() {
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
        if family == "graphic" {
            super::layout::declare(&mut out, p);
        }
        self.register(
            body,
            key,
            if family == "graphic" {
                "Frame"
            } else {
                STYLE_PREFIX
            },
            out,
        )
    }
}

/// The column declarations of a table with their places in the document and
/// the number of columns that each stands for. Word wraps all of them once.
fn declarations(table: Node<'_>, limit: usize) -> Result<Vec<(std::ops::Range<usize>, usize)>> {
    let body = table.body();
    let p = body.prefixes();
    let grouped = || {
        unsupported("ungroup the column declarations in Writer before changing the table columns")
    };
    let mut part = table.content_range();
    let mut wrapped = false;
    loop {
        let mut out = Vec::new();
        let mut left = limit;
        let mut inner = None;
        for (name, range) in direct_children(&body.content()[part.clone()])? {
            let Some((Ns::Table, name)) = p.resolve(name.as_bytes()) else {
                continue;
            };
            let range = part.start + range.start..part.start + range.end;
            let tag = &body.content()[range.clone()];
            match name {
                b"table-column" => {
                    let repeats = attribute(tag, p, Ns::Table, "number-columns-repeated")
                        .map_or(Some(1), |v| v.parse::<usize>().ok())
                        .filter(|n| *n != 0 && *n <= left)
                        .ok_or_else(|| invalid("declare one ODT column per grid position"))?;
                    left -= repeats;
                    out.push((range, repeats));
                },
                b"table-columns" if !wrapped && inner.is_none() => {
                    let start = xml::tag_end(tag.as_bytes(), 0).unwrap_or(tag.len());
                    let end = tag.rfind("</").unwrap_or(start);
                    inner = Some(range.start + start..range.start + end);
                },
                b"table-columns" | b"table-header-columns" | b"table-column-group" => {
                    return Err(grouped());
                },
                _ => {},
            }
        }
        match inner {
            None => return Ok(out),
            Some(_) if !out.is_empty() => return Err(grouped()),
            Some(range) => part = range,
        }
        wrapped = true;
    }
}

// Split a repeated declaration into individual columns. Keep unrelated attributes,
// including default cell styles, and remove obsolete proportional widths.
#[cold]
fn columns(
    table: Node<'_>,
    widths: &str,
    styles: &mut StyleAllocator,
    out: &mut Vec<Splice>,
) -> Result<Option<f64>> {
    let body = table.body();
    let mut points = 0.0;
    let p = body.prefixes();
    let mut values = widths.split(',');
    let mut changed = false;
    let mismatch = || invalid("provide one width per declared ODT column");
    let mut total = 0usize;
    for (range, repeat) in declarations(table, super::MAX_GENERATED_CELLS)? {
        let tag = &body.content()[range.clone()];
        if !tag.ends_with("/>") {
            return Err(unsupported("ODT column declarations must be empty"));
        }
        let base = attribute(tag, p, Ns::Table, "style-name");
        total = total.saturating_add(tag.len().saturating_mul(repeat));
        if total > super::MAX_PACKAGE_BYTES {
            return Err(mismatch());
        }
        let old = base
            .as_deref()
            .and_then(|name| body.table_attribute(name, "table-column", Ns::Style, "column-width"));
        let mut check = values.clone();
        let same = old.is_some_and(|old| {
            (0..repeat).all(|_| {
                check
                    .next()
                    .is_some_and(|w| TableProperty::ColumnWidths.same(&old, w))
            })
        });
        let mut bytes = String::new();
        for _ in 0..repeat {
            let width = values.next().ok_or_else(mismatch)?;
            let length = parse_length(width).map_err(|_| mismatch())?;
            points += length.to_inches()?.value() * 72.0;
            if same {
                continue;
            }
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
        if same {
            continue;
        }
        changed = true;
        out.push(Splice {
            range,
            bytes,
            start_tag: false,
        });
    }
    if values.next().is_some() || !points.is_finite() {
        return Err(mismatch());
    }
    Ok(changed.then_some(points))
}

// Move only the wrapper tags, leaving row contents and concurrent cell edits alone.
#[cold]
pub(super) fn headers(
    table: Node<'_>,
    nodes: &super::BTreeMap<u32, super::NodeEdit>,
    out: &mut Vec<Splice>,
) -> Result<()> {
    let body = table.body();
    let p = body.prefixes();
    let content = &body.content()[table.content_range()];
    let start = table.content_range().start;
    let mut last = None;
    let mut ended = false;
    let mut changed = false;
    let mut removed_header = false;
    for row in table.children().filter(|c| c.kind() == Kind::Row) {
        let edit = nodes.get(&row.id().0);
        if matches!(
            edit.and_then(|e| e.replacement.as_ref()),
            Some(super::Replacement::Remove)
        ) {
            removed_header |= body.data(row.id()).header_row;
            continue;
        }
        let header = edit
            .and_then(|e| e.table.iter().find(|(k, _)| *k == TableProperty::Header))
            .map_or(body.data(row.id()).header_row, |(_, v)| v == "true");
        changed |= header != body.data(row.id()).header_row;
        if header {
            if ended {
                return Err(invalid("ODT header rows must form a leading group"));
            }
            last = Some(row.range().end);
        } else {
            ended = true;
        }
    }
    if !changed && (!removed_header || last.is_some()) {
        return Ok(());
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
        } else if changed
            && (p.is(name.as_bytes(), Ns::Table, "table-row-group")
                || p.is(name.as_bytes(), Ns::Table, "table-rows"))
        {
            return Err(unsupported(
                "grouped ODT rows cannot change header membership",
            ));
        }
    }
    let tag = format!("<{}:table-header-rows>", p.prefix(Ns::Table));
    if let Some(range) = wrapper {
        let raw = &content[range.clone()];
        let open = xml::tag_end(raw.as_bytes(), 0).ok_or_else(|| invalid("invalid ODT header"))?;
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
    Ok(())
}
