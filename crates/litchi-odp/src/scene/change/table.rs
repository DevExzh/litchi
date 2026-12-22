//! Framed table edits reuse the scene's checked tags and automatic style copies.
use super::{
    Change, Fragment, ObjectRef, Planner, Range, Result, escape_attribute, fresh_style_name,
    invalid, missing, unsupported,
};
use crate::scene::{AutomaticStyles, Cell, Object, Row, TableAttribute as Attr, parts};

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
    fn table_title(&mut self, frame: &Object, value: &str) -> Result<()> {
        if frame.title() == Some(value) {
            return Ok(());
        }
        let svg = self.prefix(self.scene.prefixes.svg.as_ref(), "svg")?;
        let children = parts::direct_children(self.xml, frame);
        let mut range = frame.start_tag.end..frame.start_tag.end;
        for (name, child) in children {
            if name == "title" && frame.title().is_some() {
                range = child;
                break;
            }
            if matches!(name.as_str(), "desc" | "contour-path" | "contour-polygon") {
                break;
            }
            range = child.end..child.end;
        }
        self.push(
            range,
            Fragment::Markup(format!(
                "<{svg}:title>{}</{svg}:title>",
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
        for change in std::mem::take(&mut self.tables) {
            let Change::SetTableProperties { target, properties } = change else {
                unreachable!("only table properties are deferred here")
            };
            let frame = self.object(&target.object)?;
            let table = frame.table().ok_or_else(|| missing("table"))?;
            let mut derive = |planner: &mut Self,
                              tag: Range<usize>,
                              family: &str,
                              default: Option<String>,
                              changes: &[(String, Option<String>)]|
             -> Result<String> {
                let parent = attr(&tag, "style-name").or(default);
                let base = parent.as_deref().and_then(|n| styles.get(family, n));
                let name = fresh_style_name(styles, family, taken);
                let style = planner.prefix(prefixes.style.as_ref(), "style")?;
                let mut derived =
                    planner.derive_style(base, family, parent.as_deref(), &name, changes, style)?;
                if family == "table-cell" && base.is_some() {
                    planner.impress_overrides(&mut derived, changes)?;
                }
                definitions.push_str(&derived);
                planner.tag(&tag, format!("{t}:style-name"), Some(name.clone()));
                taken.push(name.clone());
                Ok(name)
            };
            if let Some((row, col)) = target.cell {
                let (row, cell) = self.table_cell(&target.object, row, col)?;
                let tag = start(cell.range())?;
                let current = self.scene.cell_properties(xml, styles, cell);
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
                let mut default = attr(&start(row.range())?, "default-cell-style-name");
                if default.is_none() && attr(&tag, "style-name").is_none() {
                    if column_owner != Some(table.range.start) {
                        columns = parts::table_columns(xml, table);
                        column_owner = Some(table.range.start);
                    }
                    let mut index = col;
                    for column in &columns {
                        if index < column.repeat() as usize {
                            default = attr(&column.range(), "default-cell-style-name");
                            break;
                        }
                        index -= column.repeat() as usize;
                    }
                }
                derive(self, tag, "table-cell", default, &changes)?;
                continue;
            }
            for (key, value) in properties {
                match key {
                    Attr::Title => self.table_title(frame, value)?,
                    Attr::ColumnWidth | Attr::RowHeight => {
                        let column = *key == Attr::ColumnWidth;
                        let style = self.prefix(prefixes.style.as_ref(), "style")?;
                        let mut sizes = value.split(',');
                        // Consecutive declarations with the same base and size
                        // can keep sharing one copy of their original style.
                        let mut previous: Option<(Option<String>, String, String)> = None;
                        let mut resize = |tag: Range<usize>, size: &str| -> Result<()> {
                            let parent = attr(&tag, "style-name");
                            if let Some((base, dimension, name)) = &previous
                                && *base == parent
                                && dimension == size
                            {
                                self.tag(&tag, format!("{t}:style-name"), Some(name.clone()));
                                return Ok(());
                            }
                            let (family, optimal, conflicting) = if column {
                                (
                                    "table-column",
                                    "use-optimal-column-width",
                                    "rel-column-width",
                                )
                            } else {
                                ("table-row", "use-optimal-row-height", "min-row-height")
                            };
                            let changes = [
                                (format!("{style}:{}", key.as_str()), Some(size.to_owned())),
                                (format!("{style}:{optimal}"), Some("false".to_string())),
                                (format!("{style}:{conflicting}"), None),
                            ];
                            let name = derive(self, tag, family, None, &changes)?;
                            previous = Some((parent, size.to_owned(), name));
                            Ok(())
                        };
                        if column {
                            let columns = parts::table_columns(xml, table);
                            if columns.len() != sizes.clone().count() {
                                return Err(invalid("supply one width per ODP table column"));
                            }
                            for (col, size) in columns.iter().zip(&mut sizes) {
                                if attr(&col.range(), "number-columns-repeated")
                                    .is_some_and(|n| n.trim() != "1")
                                {
                                    return Err(unsupported(
                                        "repeated ODP columns cannot be sized separately",
                                    ));
                                }
                                resize(col.range(), size)?;
                            }
                        } else {
                            if table.rows().is_empty() {
                                return Err(unsupported("this ODP table has no rows to resize"));
                            }
                            for row in table.rows() {
                                resize(start(row.range())?, value)?;
                            }
                        }
                    },
                    _ if key.as_str().starts_with("use-") => self.tag(
                        &start(table.range())?,
                        format!("{t}:{}", key.as_str()),
                        Some(value.clone()),
                    ),
                    _ => return Err(unsupported("this ODP property requires a cell")),
                }
            }
        }
        Ok(())
    }
}
