//! Apply the same layout assignments to each sheet's own stored settings.

use super::{Arg, Commit, Operation, Props, Result, Xlsb, admit, authored, invalid, xlsb};
use crate::format::xlsb::{projection, setup::TABLE, write::SheetTarget};
use xlsb::{Margins, sheet::FeatureSet};

#[derive(Default)]
struct Layout {
    gridlines: Option<bool>,
    headings: Option<bool>,
    margins: [Option<f64>; 6],
    paper: Option<u32>,
    fit: Option<(u32, u32)>,
}

impl Layout {
    fn parse(props: &Props<'_>) -> Result<Self> {
        let mut layout = Self::default();
        for (index, name, value) in admit(&TABLE, Operation::Set, props)? {
            let bad = || invalid(name, "expected fit dimensions such as 1x0");
            match (index, value) {
                (0, Arg::Bool(b)) => layout.gridlines = Some(b),
                (1, Arg::Bool(b)) => layout.headings = Some(b),
                (2..=7, Arg::Number(n)) => layout.margins[index - 2] = Some(n),
                (8, Arg::Int(n)) => layout.paper = Some(n as u32),
                (9, Arg::Text(text)) => {
                    let (w, h) = text.split_once('x').ok_or_else(bad)?;
                    layout.fit =
                        Some((w.parse().map_err(|_| bad())?, h.parse().map_err(|_| bad())?));
                },
                _ => return Err(invalid(name, "invalid worksheet layout value")),
            }
        }
        Ok(layout)
    }

    fn apply(&self, page: &mut xlsb::PageSetup) {
        if let Some(paper) = self.paper {
            page.paper_size = Some(paper);
        }
        if let Some((width, height)) = self.fit {
            page.fit_to_page = true;
            page.fit_width = Some(width);
            page.fit_height = Some(height);
        }
        if self.margins.iter().any(Option::is_some) {
            let m = page.margins.get_or_insert(Margins {
                left: 0.7,
                right: 0.7,
                top: 0.75,
                bottom: 0.75,
                header: 0.3,
                footer: 0.3,
            });
            for (slot, value) in [
                &mut m.left,
                &mut m.right,
                &mut m.top,
                &mut m.bottom,
                &mut m.header,
                &mut m.footer,
            ]
            .into_iter()
            .zip(self.margins)
            {
                if let Some(v) = value {
                    *slot = v;
                }
            }
        }
    }
}

impl Xlsb {
    pub(in crate::format::xlsb) fn set_layout(
        &self,
        positions: &[SheetTarget],
        props: &Props<'_>,
        maximum: usize,
    ) -> Result<Commit> {
        let layout = Layout::parse(props)?;
        let base = self.editor_for_write()?;
        let mut edit =
            base.edit_worksheet_settings_with_options(feature_edit_options!(settings, maximum))?;
        for pos in positions {
            if layout.paper.is_some()
                || layout.fit.is_some()
                || layout.margins.iter().any(Option::is_some)
            {
                let mut page = projection(&base)?
                    .sheet_features(pos.tab, FeatureSet::PAGE_SETUP)?
                    .page_setup
                    .unwrap_or_default();
                layout.apply(&mut page);
                edit.set_page_setup(pos.tab, &page).map_err(authored)?;
            }
            if layout.gridlines.is_some() || layout.headings.is_some() {
                edit.set_display(pos.tab, layout.gridlines, layout.headings)
                    .map_err(authored)?;
            }
        }
        self.publish(edit.commit()?, 1, maximum)
    }
}
