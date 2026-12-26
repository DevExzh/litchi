//! One staged DOC layout and one OLE summary for consecutive settings.
use super::{
    Change, Doc, DocumentSettings, Result, Root, SemanticLimits, SummaryProperties, V, WriteCommit,
    combine, layout_error, refused, state_error,
};
use crate::format::doc::marks_write::section_values;
use crate::{Props, format::ole_metadata};
use litchi_core::{FileFormat, Position};
use litchi_doc::{
    package::edit::SectionLayouts,
    parts::pap::{Border, BorderStyle},
    section::borders::Borders,
};

type Edges = [Option<Border>; 4];

/// The section codec reads all earlier operands from the staged SEPX.
/// Only the compound border keys need previously resolved wire values.
pub(crate) struct Settings<'a> {
    doc: &'a Doc,
    limits: SemanticLimits,
    layout: Option<SectionLayouts>,
    summary: Option<Box<SummaryProperties>>,
    borders: Vec<Option<(Borders, Edges)>>,
    // The root orientation shortcut uses the last staged size and orientation.
    paper: (u16, u16, bool),
    operations: usize,
    pub(crate) reopen: bool,
}

impl<'a> Settings<'a> {
    pub(crate) fn new(doc: &'a Doc, limits: SemanticLimits) -> Self {
        Self {
            doc,
            limits,
            layout: None,
            summary: None,
            borders: Vec::new(),
            paper: doc.parsed().sections().last().map_or((0, 0, false), |s| {
                (
                    s.page.width_twips,
                    s.page.height_twips,
                    s.page.orientation == litchi_doc::section::PageOrientation::Landscape,
                )
            }),
            operations: 0,
            reopen: false,
        }
    }

    #[inline(never)]
    fn layout(&mut self) -> Result<&mut SectionLayouts> {
        if let Some(ref mut layout) = self.layout {
            return Ok(layout);
        }
        Ok(self
            .layout
            .insert(SectionLayouts::new(self.doc.native_edit(&self.limits)?)))
    }

    pub(super) fn stage_document(&mut self, root: &Root<'_>, props: &Props<'_>) -> Result<bool> {
        let mut changed = false;
        if let Some(key) = root.layout_key {
            let mut values = root.grid.clone();
            let section = if let Some(name) = root.grid_key {
                let index = self
                    .doc
                    .parsed()
                    .sections()
                    .len()
                    .checked_sub(1)
                    .ok_or_else(|| refused(name, "the DOC has no final section"))?;
                if let Some(landscape) = values.iter().find_map(|v| match *v {
                    V::Landscape(v) => Some(v),
                    _ => None,
                }) && (landscape != self.paper.2
                    || values
                        .iter()
                        .any(|v| matches!(v, V::PageWidth(_) | V::PageHeight(_))))
                {
                    let (mut w, mut h, _) = self.paper;
                    if (w > h) != landscape {
                        std::mem::swap(&mut w, &mut h);
                    }
                    if !values.iter().any(|v| matches!(v, V::PageWidth(_))) {
                        values.push(V::PageWidth(w));
                    }
                    if !values.iter().any(|v| matches!(v, V::PageHeight(_))) {
                        values.push(V::PageHeight(h));
                    }
                    let (w, h, _) = paper((w, h, landscape), &values);
                    if w != h && (w > h) != landscape {
                        let key =
                            super::super::marks_write::section::spelling(props, "orientation");
                        return Err(super::super::marks_write::invalid(
                            "page dimensions conflict with orientation",
                            key,
                        ));
                    }
                }
                Some((Position::new(index), values.as_slice()))
            } else {
                None
            };
            if let Some(key) = root
                .defaults
                .iter()
                .next()
                .map(|(k, _)| k.as_str())
                .or(root.recalc)
            {
                let mut edit = self
                    .doc
                    .native_edit(&self.limits)
                    .map_err(|e| state_error(e, key))?;
                if let Some(name) = root.recalc {
                    changed = super::super::refresh::recalculate(
                        self.doc,
                        &mut edit,
                        name,
                        &self.limits,
                    )?;
                }
                if !root.defaults.is_empty() {
                    let mut styles = edit.styles().map_err(|e| state_error(e.into(), key))?;
                    changed |= super::defaults::stage(&mut styles, &root.defaults)?;
                    styles.finish().map_err(|e| state_error(e.into(), key))?;
                }
                self.layout = Some(SectionLayouts::new(edit));
            }
            changed |= self
                .layout()
                .map_err(|e| state_error(e, key))?
                .set(root.settings, section)
                .map_err(|e| layout_error(e, props, root.grid_key.unwrap_or(key)))?;
            self.paper = paper(self.paper, &values);
        }
        self.operations += props.len();
        Ok(changed)
    }

    pub(crate) fn stage(&mut self, index: Option<usize>, props: &Props<'_>) -> Result<bool> {
        if let Some(index) = index {
            let reader = self.doc.parsed();
            let section = &reader.sections()[index];
            let (mut borders, mut lines) = self
                .borders
                .get(index)
                .copied()
                .flatten()
                .unwrap_or_else(|| {
                    (
                        section.page_borders,
                        reader.page_border_lines(index).copied().unwrap_or_default(),
                    )
                });
            let values = section_values(props, borders, Some(&lines))?;
            let key = props.iter().next().map_or("", |(key, _)| key.as_str());
            let changed = self
                .layout()
                .map_err(|e| state_error(e, key))?
                .set(
                    DocumentSettings::default(),
                    Some((Position::new(index), &values)),
                )
                .map_err(|e| layout_error(e, props, key))?;
            if changed {
                if index + 1 == reader.sections().len() {
                    self.paper = paper(self.paper, &values);
                }
                for value in values {
                    // The ordinary setter accepts some geometry outside the
                    // reader's bounds. Resolve subsequent targets afresh in
                    // that case, exactly as for independent commands.
                    self.reopen |= match value {
                        V::Columns(n) => {
                            usize::from(n) > litchi_doc::section::columns::Layout::MAX_COLUMNS
                        },
                        V::MarginTop(n) | V::MarginBottom(n) => n.unsigned_abs() > 31665,
                        _ => false,
                    };
                    match value {
                        V::BorderPlacement(apply, depth, offset) => {
                            borders.apply_to = apply;
                            borders.depth = depth;
                            borders.offset_from = offset;
                        },
                        V::PageBorder(side, line) => {
                            lines[usize::from(side)] =
                                (line.style != BorderStyle::None).then_some(line);
                        },
                        _ => continue,
                    }
                    if self.borders.is_empty() {
                        self.borders.resize(reader.sections().len(), None);
                    }
                    self.borders[index] = Some((borders, lines));
                }
            }
            self.operations += props.len();
            return Ok(changed);
        }
        let root = Root::parse(props)?;
        let mut changed = false;
        let mut next = None;
        if !root.mapped.is_empty() {
            // Apply to a private candidate. Neither a later invalid key nor a
            // failed layout assignment can alter a successful prefix.
            let mut initial;
            let before = match &self.summary {
                Some(properties) => properties.as_ref(),
                None => {
                    initial = self.doc.metadata_edit(&self.limits)?;
                    initial.check_change_access()?;
                    initial.properties()?
                },
            };
            let mut updated = Box::new(before.clone());
            ole_metadata::apply(&mut updated, &root.mapped, FileFormat::Doc)?;
            changed = before != updated.as_ref();
            next = Some(updated);
        }
        changed |= self.stage_document(&root, props)?;
        if next.is_some() {
            self.summary = next;
        }
        Ok(changed)
    }

    pub(crate) fn commit(self) -> Result<WriteCommit> {
        let Self {
            doc,
            limits,
            layout,
            summary,
            operations,
            ..
        } = self;
        let layout = match layout {
            Some(layout) => Some(doc.publish(layout.finish()?, operations, &limits)?),
            None => None,
        };
        if let Some(summary) = summary {
            let target = layout.as_ref().map_or(doc, |c| &c.after);
            let mut commit = target.edit_metadata(Change::Staged(summary), &limits)?;
            commit.operations = operations;
            if let Some(layout) = layout {
                combine(layout, commit)
            } else {
                Ok(commit)
            }
        } else {
            layout.ok_or_else(|| {
                crate::Error::new(crate::Code::InvalidArgument, "empty DOC settings")
            })
        }
    }
}

fn paper(mut paper: (u16, u16, bool), values: &[V]) -> (u16, u16, bool) {
    for v in values {
        match *v {
            V::PageWidth(w) => paper.0 = w,
            V::PageHeight(h) => paper.1 = h,
            V::Landscape(flag) => paper.2 = flag,
            _ => {},
        }
    }
    paper
}
