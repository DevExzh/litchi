//! Consecutive new charts share one drawing transaction. One commit then
//! checks the workbook and writes its history image once for all of them.

use std::collections::HashMap;

use super::{Book, CHART_TABLE, chart_step, edit_drawings, sheet_step, workbook};
use crate::NewNode;
use crate::format::chart::{self as shared, defaults::Notices};
use crate::format::xlsb::feature_write::{authored, native};
use crate::format::xlsb::nav::Nav;
use crate::format::xlsb::node::SheetHandle;
use crate::format::xlsb::write::Commit;
use crate::format::xlsb::{Xlsb, xlsb};
use crate::path::{Path, PathArg};
use crate::{Result, transaction::SemanticLimits};

/// What a chart adds to the history beside its markup: the frame in the
/// drawing, the relationships, the content types and the part names.
const CHART_OVERHEAD: usize = 8 * 1024;

pub(crate) struct Run {
    base: Xlsb,
    edit: xlsb::drawing::edit::Edit,
    has_theme: bool,
    counts: HashMap<usize, usize>,
    /// The item of the first chart.
    pub(crate) first: usize,
    charts: usize,
    charge: usize,
    limits: SemanticLimits,
}

impl Run {
    pub(crate) fn new(base: &Xlsb, limits: SemanticLimits, first: usize) -> Result<Self> {
        base.admit_edit()?;
        let (edit, has_theme) = {
            let editor = base.editor_for_write()?;
            (
                edit_drawings(&editor, &limits)?,
                shared::has_theme(editor.opc_package()),
            )
        };
        Ok(Self {
            base: base.clone(),
            edit,
            has_theme,
            counts: HashMap::new(),
            first,
            charts: 0,
            charge: 0,
            limits,
        })
    }

    /// Whether `node` is a chart that a run can take.
    pub(crate) fn admits(node: &NewNode<'_>) -> bool {
        node.kind_name().eq_ignore_ascii_case("chart")
            && matches!(
                node.placement(),
                None | Some(crate::placement::Placement::End)
            )
    }

    /// Stage a chart and return its path. `None` leaves a chart to a commit
    /// of its own, which reports what is wrong with it, warns about settings
    /// it does not use, or meets a limit at the right item.
    pub(crate) fn add(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
    ) -> Result<Option<Path<'static>>> {
        let Ok(parent) = crate::path::resolve::get(&Nav::new(&self.base), parent) else {
            return Ok(None);
        };
        let sheet = parent.sheet_position();
        if parent.element() != super::Kind::Sheet
            || !SheetHandle::at(&self.base, sheet)?.is_some_and(|handle| handle.is_grid())
        {
            return Ok(None);
        }
        let count = match self.counts.get(&sheet) {
            Some(count) => *count,
            None => match self.edit.chart_count(sheet) {
                Ok(count) => count,
                Err(_) => return Ok(None),
            },
        };
        let host = Book::staged(&self.base, sheet, (self.has_theme, count));
        let notices = Notices::begin();
        let Ok(chart) = workbook::new_chart(&host, &CHART_TABLE, node.props(), &self.limits) else {
            return Ok(None);
        };
        let reported = !notices.collect(Some(node.props()), 0).is_empty();
        drop(notices);
        let charge = self
            .charge
            .saturating_add(chart.xml.len())
            .saturating_add(CHART_OVERHEAD);
        if reported || charge > self.limits.max_snapshot_bytes() / 2 {
            return Ok(None);
        }
        let index = self
            .edit
            .add_chart(sheet, &chart.anchor, &chart.name, &chart.xml)
            .map_err(authored)?;
        self.charge = charge;
        self.charts += 1;
        self.counts.insert(sheet, count + 1);
        Ok(Some(Path::from_steps([
            sheet_step(sheet),
            chart_step(index),
        ])))
    }

    pub(crate) fn commit(self) -> Result<Option<(Xlsb, Commit)>> {
        if self.charts == 0 {
            return Ok(None);
        }
        let commit = self.base.publish(
            self.edit.commit().map_err(native)?,
            self.charts,
            self.limits.max_snapshot_bytes(),
        )?;
        Ok(Some((self.base, commit)))
    }
}
