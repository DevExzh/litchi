//! Restore the sort on a blank range before populating it. Reapplying a
//! stored sort to the final cells could reorder later edits or uncached formulas.

use super::{BatchItem, Code, Command, ElementKind, Error, Node, Out, Props, Result};
use crate::{Key, transaction::SemanticLimits};

#[derive(Default)]
pub(super) struct Sorts(Vec<(usize, BatchItem<'static>)>);

fn skipped(index: usize) -> Error {
    Error::new(
        Code::UnsupportedProperty,
        format!("dump skipped sort on /sheet[{index}]"),
    )
    .with_property_wire("sort")
}

impl Sorts {
    pub(super) fn collect(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        index: usize,
        exclude: &[&str],
    ) -> Result<Props<'static>> {
        let mut format = node.view().format()?;
        let sort = format.take_xlsx_sort();
        let props = out.props_from(
            node,
            ElementKind::Sheet,
            Command::Add,
            exclude,
            Some(format),
        )?;
        if let Some(sort) = sort {
            if let Ok((area, value)) = sort
                && (area.columns() > 1 || area.rows() > 1)
                && props.get(Key::wire("protect")).is_none()
            {
                let mut item = BatchItem::new("set");
                item.path = Some(format!("/sheet[{index}]/{}", area.a1()).into());
                item.props = Some(Props::new().with(Key::wire("sort"), value));
                self.0.push((index, item));
            } else {
                out.warnings.push(skipped(index));
            }
        }
        Ok(props)
    }

    pub(super) fn emit(self, out: &mut Out) {
        if self.0.is_empty() {
            return;
        }
        let mut pending = self.0.into_iter().peekable();
        let limit = SemanticLimits::default().max_operations();
        if out.items.len() + pending.len() < limit {
            let mut sheet = 0;
            for item in std::mem::take(&mut out.items) {
                let created = item.path.as_deref() == Some("/sheet[1]") && sheet == 0
                    || item.parent.as_deref() == Some("/");
                out.items.push(item);
                if created {
                    sheet += 1;
                    if let Some((_, sort)) = pending.next_if(|(index, _)| *index == sheet) {
                        out.items.push(sort);
                    }
                }
            }
        }
        out.warnings
            .extend(pending.map(|(index, _)| skipped(index)));
    }
}
