//! Resolve DrawingML table styles into the direct cell fills, borders and text
//! formatting that a binary PowerPoint table can carry.

use super::{
    Cell, Effect, Element, Fill, Line, Location, PackURI, Reader, RunProps, Subject, Table,
};
use std::collections::HashMap;
use std::rc::Rc;

#[derive(Default)]
pub(super) struct Styles {
    owner: Option<PackURI>,
    definitions: HashMap<String, Rc<Element>>,
}

#[derive(Default)]
struct Region {
    fill: Option<Fill>,
    borders: [Option<Line>; 6],
    text: RunProps,
}

impl Reader<'_> {
    fn style_definition(&mut self, id: &str) -> Option<(PackURI, Rc<Element>)> {
        if self.table_styles.is_none() {
            let styles = self
                .opc
                .main_document_part()
                .ok()
                .and_then(|main| {
                    self.related(main.partname(), "/tableStyles")
                        .into_iter()
                        .next()
                })
                .and_then(|uri| self.load(&uri));
            self.table_styles = Some(styles.map_or_else(Styles::default, |part| {
                Styles {
                    owner: Some(part.name),
                    definitions: part
                        .root
                        .children
                        .into_iter()
                        .filter(|e| e.name == "tblStyle")
                        .filter_map(|e| Some((e.attr("styleId")?.to_ascii_uppercase(), Rc::new(e))))
                        .collect(),
                }
            }));
        }
        let styles = self.table_styles.as_ref()?;
        Some((
            styles.owner.clone()?,
            Rc::clone(styles.definitions.get(&id.to_ascii_uppercase())?),
        ))
    }

    pub(super) fn apply_table_style(
        &mut self,
        props: &Element,
        owner: &PackURI,
        table: &mut Table,
        location: Location,
    ) {
        let loaded;
        let (owner, style) = if let Some(style) = props.child("tableStyle") {
            (owner, style)
        } else if let Some(id) = props.child("tableStyleId") {
            let Some(found) = self.style_definition(id.text.trim()) else {
                self.issue(Subject::Tables, Effect::Approximated, location);
                return;
            };
            loaded = found;
            (&loaded.0, loaded.1.as_ref())
        } else {
            return;
        };
        let mut regions = HashMap::new();
        let mut partial = false;
        for element in &style.children {
            let mut region = Region::default();
            if let Some(tc) = element.child("tcStyle") {
                if let Some(fill) = tc.child("fill") {
                    region.fill = self.fill_of(fill, owner);
                    partial |= region.fill.is_none();
                }
                partial |= tc.child("fillRef").is_some() || tc.child("cell3D").is_some();
                if let Some(borders) = tc.child("tcBdr") {
                    for (index, side) in ["left", "top", "right", "bottom", "insideH", "insideV"]
                        .iter()
                        .enumerate()
                    {
                        if let Some(border) = borders.child(side) {
                            region.borders[index] = border.child("ln").map(|ln| self.line_of(ln));
                            partial |= region.borders[index].is_none();
                        }
                    }
                    partial |= borders.child("tl2br").is_some() || borders.child("tr2bl").is_some();
                }
            }
            if let Some(text) = element.child("tcTxStyle") {
                region.text.bold = text.attr_bool("b");
                region.text.italic = text.attr_bool("i");
                region.text.color = self.color_of(text);
                region.text.latin = text
                    .child("font")
                    .and_then(|f| f.child("latin"))
                    .and_then(|e| e.attr("typeface"))
                    .map(str::to_owned)
                    .or_else(|| match text.child("fontRef")?.attr("idx")? {
                        "major" => self.theme.major_latin.clone(),
                        "minor" => self.theme.minor_latin.clone(),
                        _ => None,
                    });
            }
            regions.insert(element.name.as_str(), region);
        }
        let rows = table.rows.len();
        let cols = table.columns.len();
        let flag = |name| props.attr_bool(name) == Some(true);
        let switches = crate::table::Properties {
            first_row: flag("firstRow"),
            last_row: flag("lastRow"),
            first_col: flag("firstCol"),
            last_col: flag("lastCol"),
            band_row: flag("bandRow"),
            band_col: flag("bandCol"),
            style_id: None,
        };
        for (r, (_, cells)) in table.rows.iter_mut().enumerate() {
            for (c, cell) in cells.iter_mut().enumerate() {
                for (name, active) in switches.regions(r, c, rows, cols) {
                    if active && let Some(region) = regions.get(name) {
                        region.apply(
                            cell,
                            [c > 0, r > 0, c + 1 < cols, r + 1 < rows],
                            name == "wholeTbl",
                        );
                    }
                }
            }
        }
        if partial {
            self.issue(Subject::Tables, Effect::Approximated, location);
        }
    }
}

impl Region {
    fn apply(&self, cell: &mut Cell, internal: [bool; 4], whole: bool) {
        if cell.fill.is_none() {
            cell.fill.clone_from(&self.fill);
        }
        for (side, line) in cell.borders.iter_mut().enumerate() {
            if line.is_none() {
                let index = if whole && internal[side] {
                    if side % 2 == 0 { 5 } else { 4 }
                } else {
                    side
                };
                line.clone_from(&self.borders[index]);
            }
        }
        for run in cell.text.paragraphs.iter_mut().flat_map(|p| &mut p.runs) {
            run.props.bold = run.props.bold.or(self.text.bold);
            run.props.italic = run.props.italic.or(self.text.italic);
            run.props.color = run.props.color.or(self.text.color);
            if run.props.latin.is_none() {
                run.props.latin.clone_from(&self.text.latin);
            }
        }
    }
}

impl crate::table::Properties {
    /// Applicable cell regions, most specific first.
    pub(crate) fn regions(
        &self,
        r: usize,
        c: usize,
        rows: usize,
        cols: usize,
    ) -> [(&'static str, bool); 11] {
        let top = r == 0 && self.first_row;
        let bottom = r + 1 == rows && self.last_row;
        let left = c == 0 && self.first_col;
        let right = c + 1 == cols && self.last_col;
        let h = if (r.saturating_sub(usize::from(self.first_row))) % 2 == 0 {
            "band1H"
        } else {
            "band2H"
        };
        let v = if (c.saturating_sub(usize::from(self.first_col))) % 2 == 0 {
            "band1V"
        } else {
            "band2V"
        };
        [
            ("nwCell", top && left),
            ("neCell", top && right),
            ("swCell", bottom && left),
            ("seCell", bottom && right),
            ("firstRow", top),
            ("lastRow", bottom),
            ("firstCol", left),
            ("lastCol", right),
            (h, self.band_row),
            (v, self.band_col),
            ("wholeTbl", true),
        ]
    }
}
