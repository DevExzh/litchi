//! Apply the same layout assignments to each sheet's own stored settings.

use super::{
    Arg, Code, Commit, Operation, Props, Result, Xlsb, admit, authored, error, invalid, xlsb,
};
use crate::format::xlsb::{
    projection,
    setup::{TABLE, fit_dimensions},
    write::SheetTarget,
};
use xlsb::{Margins, sheet::FeatureSet};

#[derive(Default)]
struct Layout {
    gridlines: Option<bool>,
    headings: Option<bool>,
    margins: [Option<f64>; 6],
    paper: Option<u32>,
    fit: Option<Option<(u32, u32)>>,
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
                (9, Arg::Text(text)) if matches!(text.as_str(), "none" | "false" | "0") => {
                    layout.fit = Some(None);
                },
                (9, Arg::Text(text)) => {
                    let (w, h) = text.split_once('x').ok_or_else(bad)?;
                    let count = |n: &str| {
                        n.parse::<u32>()
                            .ok()
                            .filter(|&n| n <= 32767)
                            .ok_or_else(bad)
                    };
                    layout.fit = Some(Some((count(w)?, count(h)?)));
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
        if let Some(fit) = self.fit {
            // Repeating the implicit one-page fit must not create BrtPageSetup.
            if let Some((width, height)) = fit
                && fit_dimensions(page) != fit
            {
                page.fit_width = Some(width);
                page.fit_height = Some(height);
            }
            page.fit_to_page = fit.is_some();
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
        use crate::format::xlsb::spec::{DIRECTION, SHEET_WRITE_TABLE, TITLES};
        // A warning-mode retry must keep a tab edit that already worked on
        // its own, regardless of which property came first.
        if props.iter().any(|(k, _)| {
            let key = k.as_str();
            SHEET_WRITE_TABLE.lookup(key).is_some()
                || key.eq_ignore_ascii_case(DIRECTION.spec.name)
                || TITLES.lookup(key).is_some()
        }) && let Some((_, entry)) = props.iter().find_map(|(k, _)| TABLE.lookup(k.as_str()))
        {
            return Err(error(
                Code::UnsupportedProperty,
                "set page layout separately from tab properties and print titles",
            )
            .with_property_wire(entry.spec.name));
        }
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
