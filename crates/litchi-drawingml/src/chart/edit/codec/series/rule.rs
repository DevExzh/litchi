//! Paint all column and bar caches in one pass. Office displays the ordinary
//! point fills. A chart extension remembers the two colors for later edits.
use super::{
    Chart, Drawing, SeriesFormat, Update, element, invalid, parse_u32, point::Edit, validation,
};
use crate::{Result, color::Argb};

const URI: &str = "urn:litchi:chart:colorRule";

impl SeriesFormat {
    /// The saved column and bar rule, if present.
    #[doc(hidden)]
    pub fn color_rule(chart: &crate::chart::Chart) -> Option<Self> {
        use quick_xml::events::Event;
        let mut reader =
            quick_xml::reader::NsReader::from_reader(chart.extension_list.as_ref()?.as_xml());
        let mut rule = None;
        loop {
            match reader.read_resolved_event().ok()? {
                (
                    quick_xml::name::ResolveResult::Bound(ns),
                    Event::Empty(tag) | Event::Start(tag),
                ) if ns.as_ref() == URI.as_bytes() && tag.local_name().as_ref() == b"colorRule" => {
                    let value = tag.try_get_attribute("val").ok()??;
                    let mut fields = std::str::from_utf8(&value.value).ok()?.split(':');
                    let threshold = fields.next()?.parse::<f64>().ok()?;
                    let below = Argb::parse(fields.next()?).ok()?;
                    let above = Argb::parse(fields.next()?).ok()?;
                    if rule.is_some() || !threshold.is_finite() || fields.next().is_some() {
                        return None;
                    }
                    rule = Some(Self::ColorRule(threshold, below, above));
                },
                (_, Event::Eof) => return rule,
                _ => {},
            }
        }
    }
}

impl Update<'_> {
    pub(super) fn remember(&self, chart: &[u8], value: Option<&str>) -> Result<Edit> {
        let root = self.doc.root;
        let body = |value: &str| {
            element(
                chart,
                "ext",
                &format!(r#" uri="{URI}""#),
                &format!(r#"<lc:colorRule xmlns:lc="{URI}" val="{value}"/>"#),
            )
        };
        let Some(list) = self.doc.child(root, b"extLst", Chart)? else {
            return self.insert_ordered(
                root,
                "extLst",
                Chart,
                element(chart, "extLst", "", &body(value.ok_or_else(invalid)?)),
            );
        };
        let mut found = None;
        for ext in self.children(list) {
            if self.doc.attribute_from(self.xml, ext, b"uri")?.as_deref() == Some(URI.as_bytes()) {
                let mut children = self.children(ext);
                let id = children.next().ok_or_else(invalid)?;
                if found.replace(id).is_some()
                    || children.next().is_some()
                    || self.doc.node(ext).local != b"ext"
                    || !self.doc.matches_namespace(self.doc.node(ext), Chart)
                {
                    return Err(invalid());
                }
                if self.doc.node(id).local != b"colorRule"
                    || !self.doc.in_scope(self.xml, id, URI.as_bytes())?
                {
                    return Err(invalid());
                }
            }
        }
        match (found, value) {
            (Some(id), Some(text)) => self.attribute(id, "val", text, false),
            (None, Some(text)) => self.insert_ordered(list, "ext", Chart, body(text)),
            (Some(id), None) => {
                let ext = self.doc.node(self.doc.node(id).parent.ok_or_else(invalid)?);
                let parent = self.doc.node(list);
                let remove = if parent.open_end == ext.start && parent.close_start == Some(ext.end)
                {
                    parent
                } else {
                    ext
                };
                Ok((remove.start..remove.end, String::new()))
            },
            (None, None) => Err(invalid()),
        }
    }

    pub(super) fn rule_points(
        &self,
        ser: usize,
        chart: &[u8],
        drawing: &[u8],
        change: SeriesFormat,
    ) -> Result<Option<Edit>> {
        let (threshold, colors, clear) = match change {
            SeriesFormat::ColorRule(t, a, b) => (t, [a, b], false),
            SeriesFormat::ClearColorRule(t, a, b) => (t, [a, b], true),
            _ => return Err(invalid()),
        };
        if !threshold.is_finite() {
            return Err(invalid());
        }
        let data = self.point_cache(ser)?;
        let mut assigned = Vec::new();
        let value = |i, k| self.doc.attribute_from(self.xml, i, k)?.ok_or_else(invalid);
        for i in self.children(data) {
            let n = self.doc.node(i);
            if n.local != b"pt" || !self.doc.matches_namespace(n, Chart) {
                continue;
            }
            let index = parse_u32(&value(i, b"idx")?)? as usize;
            if index >= crate::chart::Limits::DEFAULT.max_points {
                return Err(invalid());
            }
            let x = self.point_number(i)?;
            if index >= assigned.len() {
                assigned.resize(index + 1, None);
            }
            if assigned[index]
                .replace(usize::from(x >= threshold))
                .is_some()
            {
                return Err(invalid());
            }
        }
        if assigned.is_empty() {
            return Ok(None);
        }
        let fills = colors.map(|c| self.solid_fill(drawing, c));
        let flag = element(chart, "invertIfNegative", r#" val="0""#, "");
        // Build at most two templates, even for a series with many overrides.
        let mut shapes = [String::new(), String::new()];
        for (shape, fill) in shapes.iter_mut().zip(&fills) {
            if let Some(sp) = self.find(ser, "spPr", Chart) {
                self.copy_style(sp, Some(self.rule_fill(sp, fill)?), false, None, shape)?;
            } else {
                *shape = element(chart, "spPr", "", fill);
            }
        }
        let (end, _) = self.insert_ordered(ser, "dPt", Chart, String::new())?;
        let start = self
            .find(ser, "dPt", Chart)
            .map_or(end.start, |id| self.doc.node(id).start);
        let mut cursor = start;
        let mut body = String::new();
        let mut splice = |range: std::ops::Range<usize>, text: &str| -> Result<()> {
            let prefix = self.xml.get(cursor..range.start).ok_or_else(invalid)?;
            body.push_str(std::str::from_utf8(prefix).map_err(|_| invalid())?);
            body.push_str(text);
            cursor = range.end;
            Ok(())
        };
        let mut seen = vec![false; assigned.len()];
        for p in self.children(ser) {
            let n = self.doc.node(p);
            if n.local != b"dPt" || !self.doc.matches_namespace(n, Chart) {
                continue;
            }
            let mut ids = self.children(p).filter(|&id| {
                self.doc.node(id).local == b"idx"
                    && self.doc.matches_namespace(self.doc.node(id), Chart)
            });
            let id = ids.next().ok_or_else(invalid)?;
            if ids.next().is_some() {
                return Err(invalid());
            }
            let i = parse_u32(&value(id, b"val")?)? as usize;
            let Some(slot) = assigned.get_mut(i) else {
                continue;
            };
            if std::mem::replace(&mut seen[i], true) {
                return Err(invalid());
            }
            let Some(which) = slot.take() else {
                continue;
            };
            if clear {
                let Some(sp) = self.find(p, "spPr", Chart) else {
                    continue;
                };
                let Some(fill) = self.find(sp, "solidFill", Drawing) else {
                    continue;
                };
                let fill = self.doc.node(fill);
                if self.xml[fill.start..fill.end] != *fills[which].as_bytes() {
                    continue;
                }
                // Remove a point we authored as a unit. Office can attach
                // identifiers or a user can add an outline or another fill.
                let idx = element(chart, "idx", &format!(r#" val="{i}""#), "");
                let point = element(chart, "dPt", "", &(idx + &flag + &shapes[which]));
                let remove = if self.xml[n.start..n.end] == *point.as_bytes() {
                    n
                } else if self.xml[self.doc.node(sp).start..self.doc.node(sp).end]
                    == *shapes[which].as_bytes()
                {
                    self.doc.node(sp)
                } else {
                    fill
                };
                splice(remove.start..remove.end, "")?;
                continue;
            }
            if let Some(inv) = self.find(p, "invertIfNegative", Chart) {
                if self.switch(p, "invertIfNegative")? {
                    let (range, tag) = self.attribute(inv, "val", "0", false)?;
                    splice(range, &tag)?;
                }
            } else {
                let (range, tag) =
                    self.insert_ordered(p, "invertIfNegative", Chart, flag.clone())?;
                splice(range, &tag)?;
            }
            let fill = &fills[which];
            if let Some(sp) = self.find(p, "spPr", Chart) {
                let (range, tag) = self.rule_fill(sp, fill)?;
                splice(range, &tag)?;
            } else {
                let (range, tag) =
                    self.insert_ordered(p, "spPr", Chart, element(chart, "spPr", "", fill))?;
                splice(range, &tag)?;
            }
        }
        splice(end.clone(), "")?;
        if clear {
            return Ok(Some((start..end.end, body)));
        }
        for (i, which) in assigned.into_iter().enumerate() {
            let Some(which) = which else {
                continue;
            };
            let shape = &shapes[which];
            let idx = element(chart, "idx", &format!(r#" val="{i}""#), "");
            if body.len() + shape.len() + idx.len() + flag.len() + 40 > validation::MAX_XML_BYTES {
                return Err(invalid());
            }
            body.push_str(&element(chart, "dPt", "", &(idx + &flag + shape)));
        }
        Ok(Some((start..end.end, body)))
    }

    fn rule_fill(&self, shape: usize, fill: &str) -> Result<Edit> {
        let mut existing = None;
        for i in self.children(shape) {
            let n = self.doc.node(i);
            if self.doc.matches_namespace(n, Drawing)
                && super::FILLS.contains(&n.local.as_slice())
                && existing.replace(n.start..n.end).is_some()
            {
                return Err(invalid());
            }
        }
        if let Some(range) = existing {
            Ok((range, fill.to_owned()))
        } else {
            self.insert_ordered(shape, "solidFill", Drawing, fill.to_owned())
        }
    }
}
