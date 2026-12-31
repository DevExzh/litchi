//! Office replaces a complete point shape or marker. Apply the usual leaf
//! edit to a copy of the series subtree when the point has none of its own.
use super::{Chart, Drawing, FILLS, Range, Result, SeriesFormat as F, Update, element, invalid};

pub(super) type Edit = (Range<usize>, String);

#[derive(Default)]
pub(super) struct Point {
    pub(super) inversion: Option<Edit>,
    /// The inversion only accompanies a changed color.
    pub(super) with_change: bool,
    pub(super) new: Option<NewPoint>,
}

pub(super) struct NewPoint {
    pub(super) index: u32,
    pub(super) before: Option<usize>,
    pub(super) invert: Option<bool>,
    pub(super) alternate: Option<String>,
    pub(super) template: Option<usize>,
    pub(super) target: Option<usize>,
}

impl Update<'_> {
    pub(super) fn switch(&self, parent: usize, name: &str) -> Result<bool> {
        let Some(i) = self.find(parent, name, Chart) else {
            return Ok(false);
        };
        match self.doc.attribute_from(self.xml, i, b"val")? {
            Some(v) => crate::text::parse_bool(std::str::from_utf8(&v).map_err(|_| invalid())?)
                .map_err(|_| invalid()),
            None => Ok(true),
        }
    }

    // Office accepts the alternate negative color only on the series.
    // A point with its own outline needs the effective fill and inversion off.
    pub(super) fn negative_fill(&self, ser: usize) -> Result<Option<String>> {
        use super::super::paint::C14;
        let Some(list) = self.find(ser, "extLst", Chart) else {
            return Ok(None);
        };
        for ext in self.children(list) {
            let n = self.doc.node(ext);
            if n.local != b"ext" || !self.doc.matches_namespace(n, Chart) {
                continue;
            }
            for fmt in self.children(ext) {
                if self.doc.node(fmt).local != b"invertSolidFillFmt"
                    || !self.doc.in_scope(self.xml, fmt, C14)?
                {
                    continue;
                }
                let shape = self
                    .children(fmt)
                    .find(|&i| self.doc.node(i).local == b"spPr")
                    .ok_or_else(invalid)?;
                if !self.doc.in_scope(self.xml, shape, C14)? {
                    return Err(invalid());
                }
                let fill = self
                    .doc
                    .child(shape, b"solidFill", Drawing)?
                    .ok_or_else(invalid)?;
                let n = self.doc.node(fill);
                return Ok(Some(
                    std::str::from_utf8(&self.xml[n.start..n.end])
                        .map_err(|_| invalid())?
                        .to_owned(),
                ));
            }
        }
        Ok(None)
    }

    pub(super) fn new_point(
        &self,
        ser: usize,
        chart: &[u8],
        change: F,
        new: NewPoint,
        edit: Edit,
    ) -> Result<Edit> {
        let mut body = String::new();
        if new.target.is_none() {
            body.push_str(&element(
                chart,
                "idx",
                &format!(r#" val="{}""#, new.index),
                "",
            ));
            if let Some(invert) = new.invert {
                body.push_str(&element(
                    chart,
                    "invertIfNegative",
                    if invert { r#" val="1""# } else { r#" val="0""# },
                    "",
                ));
            }
        }
        let explosion = matches!(change, F::PointExplosion(..));
        if explosion || new.template.is_none() {
            body.push_str(&edit.1);
        }
        if let Some(root) = new.template {
            let group = self.doc.node(ser).parent.ok_or_else(invalid)?;
            let vary = self.doc.node(root).local == b"spPr"
                && !matches!(change, F::PointColor(..))
                && self.switch(group, "varyColors")?;
            self.copy_style(
                root,
                (!explosion).then_some(edit),
                vary,
                new.alternate,
                &mut body,
            )?;
        }
        if let Some(target) = new.target {
            let name = if self.doc.node(new.template.ok_or_else(invalid)?).local == b"marker" {
                "marker"
            } else {
                "spPr"
            };
            return self.insert_ordered(target, name, Chart, body);
        }
        let fragment = element(chart, "dPt", "", &body);
        if let Some(at) = new.before {
            return Ok((at..at, fragment));
        }
        self.insert_ordered(ser, "dPt", Chart, fragment)
    }

    // Omit producer identities in extension lists. Keep the original
    // attribute spellings, including local prefixes.
    pub(super) fn copy_style(
        &self,
        root: usize,
        edit: Option<Edit>,
        vary: bool,
        alternate: Option<String>,
        body: &mut String,
    ) -> Result<()> {
        let base = self.doc.node(root);
        let mut cursor = base.start;
        let fill = alternate
            .map(|body| self.insert_ordered(root, "solidFill", Drawing, body))
            .transpose()?;
        let replace = vary || fill.is_some();
        let mut edits = fill
            .into_iter()
            .chain(edit.filter(|(r, _)| r.end != 0))
            .peekable();
        let text = |range: Range<usize>| {
            std::str::from_utf8(self.xml.get(range).ok_or_else(invalid)?).map_err(|_| invalid())
        };
        // The author stores self-contained shape fragments. These two
        // declarations are redundant in the chart and absent on inline edits.
        const BOUND: &str = r#"<c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#;
        if &self.xml[base.start..base.open_end] == BOUND.as_bytes() {
            body.push_str("<c:spPr>");
            cursor += BOUND.len();
        }
        let mut copy = |from: usize, to: usize| -> Result<()> {
            let mut at = from;
            while edits.peek().is_some_and(|(range, _)| range.start <= to) {
                let (range, replacement) = edits.next().ok_or_else(invalid)?;
                body.push_str(text(at..range.start)?);
                body.push_str(&replacement);
                at = range.end;
            }
            body.push_str(text(at..to)?);
            Ok(())
        };
        for n in &self.doc.nodes[root + 1..] {
            if n.start >= base.end {
                break;
            }
            if n.start < cursor {
                continue;
            }
            if n.local == b"extLst"
                || (replace
                    && n.parent == Some(root)
                    && self.doc.matches_namespace(n, Drawing)
                    && FILLS.contains(&n.local.as_slice()))
            {
                copy(cursor, n.start)?;
                cursor = n.end;
            }
        }
        copy(cursor, base.end)?;
        Ok(())
    }
}
