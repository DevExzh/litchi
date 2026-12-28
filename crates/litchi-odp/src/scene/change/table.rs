//! Framed table edits reuse the scene's checked tags and automatic style copies.
use super::{
    Attribute, Change, Fragment, ObjectRef, Planner, Range, Result, escape_attribute,
    fresh_style_name, invalid, missing, unsupported,
};
use crate::scene::{
    AutomaticStyles, Cell, CommonStyles, Object, Row, TableAttribute as Attr, parts,
};

impl<'a> Planner<'a> {
    pub(super) fn table_cell(
        &self,
        object: &ObjectRef,
        row: usize,
        col: usize,
    ) -> Result<(&'a Row, &'a Cell)> {
        let row = self
            .object(object)?
            .table()
            .and_then(|t| t.rows().get(row))
            .ok_or_else(|| missing("row"))?;
        let cell = row.cells().get(col).ok_or_else(|| missing("cell"))?;
        if cell.is_covered() || cell.is_repeated() {
            return Err(unsupported(
                "a covered or repeated ODP cell cannot be styled separately",
            ));
        }
        Ok((row, cell))
    }

    // ODF places the title after replacement images and before the description.
    pub(super) fn frame_title(&mut self, frame: &Object, value: &str, desc: bool) -> Result<()> {
        let (local, old) = if desc {
            ("desc", frame.description())
        } else {
            ("title", frame.title())
        };
        if old == Some(value) {
            return Ok(());
        }
        let (svg, binding) = match &self.scene.prefixes.svg {
            Some(prefix) => (prefix.as_str(), ""),
            None => (
                "svg",
                r#" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#,
            ),
        };
        let children = parts::direct_children(self.xml, frame);
        let mut range = frame.start_tag.end..frame.start_tag.end;
        for (name, child) in children {
            if name == local && old.is_some() {
                let tag = parts::start_tag(self.xml, child.clone())
                    .ok_or_else(|| missing("frame description"))?;
                return self.replace_element(
                    child,
                    tag,
                    &super::Encoded {
                        markup: escape_attribute(value),
                        plain: true,
                    },
                );
            }
            if matches!(name.as_str(), "desc" | "contour-path" | "contour-polygon") {
                break;
            }
            range = child.end..child.end;
        }
        self.push(
            range,
            Fragment::Markup(format!(
                "<{svg}:{local}{binding}>{}</{svg}:{local}>",
                escape_attribute(value)
            )),
        );

        Ok(())
    }

    // Impress also writes direct cell overrides on these two children.
    // They follow table-cell-properties and win when Impress loads the file.
    fn impress_overrides(
        &self,
        derived: &mut String,
        changes: &[(String, Option<String>)],
    ) -> Result<()> {
        let mut graphic = Vec::new();
        let mut borders = Vec::new();
        for (name, value) in changes {
            let local = name.rsplit(':').next().unwrap_or_default();
            match local {
                "background-color" | "vertical-align" if self.scene.prefixes.loext.is_some() => {
                    let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
                    let key = if local == "background-color" {
                        graphic.push((format!("{draw}:fill"), Some("solid".into())));
                        "fill-color"
                    } else {
                        "textarea-vertical-align"
                    };
                    graphic.push((format!("{draw}:{key}"), value.clone()));
                },
                _ if local.starts_with("padding") => graphic.push((name.clone(), value.clone())),
                _ if local.starts_with("border") => borders.push((name.clone(), value.clone())),
                _ => {},
            }
        }
        self.update_properties(derived, "loext:graphic-properties", &graphic, None)?;
        self.update_properties(derived, "paragraph-properties", &borders, None)
    }

    pub(super) fn table_properties(
        &mut self,
        styles: &AutomaticStyles,
        definitions: &mut String,
        taken: &mut Vec<String>,
        requests: &[Change],
    ) -> Result<()> {
        let prefixes = &self.scene.prefixes;
        let t = self.prefix(prefixes.table.as_ref(), "table")?;
        let xml = self.xml;
        let attr = |tag: &Range<usize>, key: &str| {
            parts::property_value(&xml[tag.clone()], t, key).map(std::borrow::Cow::into_owned)
        };
        let start = |r| parts::start_tag(xml, r).ok_or_else(|| missing("table start tag"));
        let mut columns = Vec::new();
        let mut column_owner = None;
        // A selector may visit many owners of the same style. Only the
        // family, parent and overrides determine the copy.
        let first = taken.len();
        let mut copies = Vec::new();
        let local = CommonStyles::default();
        for change in std::mem::take(&mut self.tables) {
            let Change::SetTableProperties { target, properties } = change else {
                unreachable!("only table properties are deferred here")
            };
            let frame = self.object(&target.object)?;
            let table = frame.table().ok_or_else(|| missing("table"))?;
            let mut derive = |planner: &mut Self,
                              tag: Range<usize>,
                              family: &'static str,
                              parent: Option<String>,
                              overrides: Vec<(String, Option<String>)>|
             -> Result<()> {
                let signature = (family, parent, overrides);
                let index = if let Some(index) =
                    copies.iter().position(|existing| existing == &signature)
                {
                    index
                } else {
                    let parent = signature.1.as_deref();
                    let base = parent.and_then(|n| styles.get(family, n));
                    let name = fresh_style_name(styles, family, taken);
                    let style = planner.prefix(prefixes.style.as_ref(), "style")?;
                    let mut derived =
                        planner.derive_style(base, family, parent, &name, &signature.2, style)?;
                    if family == "table-cell" && base.is_some() {
                        planner.impress_overrides(&mut derived, &signature.2)?;
                    }
                    definitions.push_str(&derived);
                    copies.push(signature);
                    taken.push(name);
                    copies.len() - 1
                };
                planner.tag(
                    &tag,
                    format!("{t}:style-name"),
                    Some(taken[first + index].clone()),
                );
                Ok(())
            };
            if let Some((row, col)) = target.cell {
                let (row, cell) = self.table_cell(&target.object, row, col)?;
                let tag = start(cell.range())?;
                let current = self
                    .scene
                    .cell_properties_with_common(xml, styles, &local, cell);
                if current.as_ref().is_some_and(|c| {
                    properties
                        .iter()
                        .all(|(k, v)| c.get(*k).as_ref() == Some(v))
                }) {
                    continue;
                }
                let mut changes = Vec::new();
                for (key, value) in properties {
                    let prefix = key
                        .cell_prefix(prefixes)
                        .ok_or_else(|| unsupported("missing ODP cell property namespace"))?;
                    changes.push((format!("{prefix}:{}", key.as_str()), Some(value.clone())));
                }
                // A shorthand could otherwise mask a new side in a consumer
                // that processes the attributes in a different order.
                if let Some(current) = current {
                    for key in [Attr::Padding, Attr::Border] {
                        let sides = key.sides().expect("four-sided shorthand");
                        if !properties.iter().any(|(k, _)| sides.contains(k))
                            || current.get(key).is_none()
                        {
                            continue;
                        }
                        let fo = self.prefix(prefixes.fo.as_ref(), "XSL-FO")?;
                        changes.push((format!("{fo}:{}", key.as_str()), None));
                        for side in sides {
                            if !properties.iter().any(|(k, _)| *k == side) {
                                changes
                                    .push((format!("{fo}:{}", side.as_str()), current.get(side)));
                            }
                        }
                    }
                }
                let mut parent = attr(&tag, "style-name")
                    .or(attr(&start(row.range())?, "default-cell-style-name"));
                if parent.is_none() {
                    if column_owner != Some(table.range.start) {
                        columns = parts::table_columns(xml, table);
                        column_owner = Some(table.range.start);
                    }
                    let mut index = row.cells()[..col].iter().fold(0usize, |index, cell| {
                        index.saturating_add(cell.column_repeat as usize)
                    });
                    for column in &columns {
                        if index < column.repeat() as usize {
                            parent = attr(&column.range(), "default-cell-style-name");
                            break;
                        }
                        index -= column.repeat() as usize;
                    }
                }
                derive(self, tag, "table-cell", parent, changes)?;
                continue;
            }
            for (key, value) in properties {
                match key {
                    Attr::Title => self.frame_title(frame, value, false)?,
                    Attr::ColumnWidth | Attr::RowHeight => {
                        let column = *key == Attr::ColumnWidth;
                        let style = self.prefix(prefixes.style.as_ref(), "style")?;
                        let (family, optimal, conflicting, axis, old) = if column {
                            (
                                "table-column",
                                "use-optimal-column-width",
                                "rel-column-width",
                                Attribute::Width,
                                frame.width(),
                            )
                        } else {
                            (
                                "table-row",
                                "use-optimal-row-height",
                                "min-row-height",
                                Attribute::Height,
                                frame.height(),
                            )
                        };
                        let mut total = 0u32;
                        let mut positions = 0u32;
                        let mut resized = false;
                        let mut resize = |tag: Range<usize>,
                                          size: &str,
                                          repeat: u32|
                         -> Result<()> {
                            let emu = parts::table_length(size)
                                .ok_or_else(|| invalid("invalid ODP table dimension"))?;
                            total = emu
                                .checked_mul(repeat)
                                .and_then(|n| total.checked_add(n))
                                .filter(|&n| n <= i32::MAX as u32)
                                .ok_or_else(|| {
                                    invalid("ODP table dimensions exceed the frame range")
                                })?;
                            // Every position contributes at least one EMU to the checked total.
                            positions += repeat;
                            let parent = attr(&tag, "style-name");
                            if let Some(current) = parent
                                .as_deref()
                                .and_then(|name| parts::dimension(xml, styles, name, *key))
                                && parts::table_length(&current) == Some(emu)
                            {
                                return Ok(());
                            }
                            resized = true;
                            derive(
                                self,
                                tag,
                                family,
                                parent,
                                vec![
                                    (format!("{style}:{}", key.as_str()), Some(size.to_owned())),
                                    (format!("{style}:{optimal}"), Some("false".to_string())),
                                    (format!("{style}:{conflicting}"), None),
                                ],
                            )
                        };
                        if column {
                            let mut sizes = value.split(',');
                            let mismatch = || invalid("supply one width per ODP table column");
                            for col in parts::table_columns(xml, table) {
                                let size = sizes.next().ok_or_else(mismatch)?;
                                for _ in 1..col.repeat() {
                                    if sizes.next() != Some(size) {
                                        return Err(unsupported(
                                            "repeated ODP columns cannot be sized separately",
                                        ));
                                    }
                                }
                                resize(col.range(), size, col.repeat())?;
                            }
                            if sizes.next().is_some() {
                                return Err(mismatch());
                            }
                        } else {
                            if table.rows().is_empty() {
                                return Err(unsupported("this ODP table has no rows to resize"));
                            }
                            for row in table.rows() {
                                if row.repeat() == 0 {
                                    return Err(invalid(
                                        "ODP table:number-rows-repeated must be a positive 32-bit integer",
                                    ));
                                }
                                resize(start(row.range())?, value, row.repeat())?;
                            }
                        }
                        // Impress rounds each size independently to 0.001 cm
                        // (360 EMU). Allow one more EMU for frame conversion.
                        let tolerance = 360 * u64::from(positions) + 1;
                        let mut explicit = false;
                        for request in requests {
                            if let Change::SetAttribute {
                                object,
                                attribute,
                                value,
                            } = request
                                && *attribute == axis
                                && object == &target.object
                            {
                                let requested = value.as_deref().and_then(parts::table_length);
                                if requested
                                    .is_none_or(|n| u64::from(n.abs_diff(total)) > tolerance)
                                {
                                    return Err(invalid(
                                        "ODP frame extent conflicts with the requested table dimensions",
                                    ));
                                }
                                explicit = true;
                            }
                        }
                        // An explicit extent was already staged by SetAttribute.
                        if !explicit
                            && (resized || old.is_none())
                            && old.and_then(parts::table_length) != Some(total)
                        {
                            let mut length = format!("{:.6}", f64::from(total) / 360_000.);
                            length
                                .truncate(length.trim_end_matches('0').trim_end_matches('.').len());
                            length.push_str("cm");
                            self.set_attribute(&target.object, axis, Some(&length))?;
                        }
                    },
                    _ if key.as_str().starts_with("use-") => {
                        let tag = start(table.range())?;
                        let old = attr(&tag, key.as_str());
                        let current = match old.as_deref().map(str::trim) {
                            Some("true" | "1") => Some("true"),
                            Some("false" | "0") => Some("false"),
                            _ => None,
                        };
                        if current != Some(value) {
                            self.tag(&tag, format!("{t}:{}", key.as_str()), Some(value.clone()));
                        }
                    },
                    _ => return Err(unsupported("this ODP property requires a cell")),
                }
            }
        }
        Ok(())
    }
}
