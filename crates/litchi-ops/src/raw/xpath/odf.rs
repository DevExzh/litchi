//! Source ranges and style references used by ODF chart edits.

use super::Document;

impl<'x> Document<'x> {
    pub(crate) fn children(&self, parent: usize, name: &str) -> impl Iterator<Item = usize> {
        self.elements.iter().enumerate().filter_map(move |(i, e)| {
            (e.parent == Some(parent) && e.qname == name.as_bytes()).then_some(i)
        })
    }

    pub(crate) fn fragment(&self, index: usize) -> &'x [u8] {
        let e = &self.elements[index];
        &self.xml[e.start..e.end]
    }

    /// Replace just the text, keeping the producer's paragraph and first
    /// span tags. A replacement collapses subsequent runs into that span.
    pub(crate) fn title_text(&self, axis: Option<usize>, text: &str) -> Option<Vec<u8>> {
        let mut parent = 0;
        for name in ["office:body", "office:chart", "chart:chart"] {
            parent = self.children(parent, name).next()?;
        }
        if let Some(index) = axis {
            let plot = self.children(parent, "chart:plot-area").next()?;
            parent = self.children(plot, "chart:axis").nth(index)?;
        }
        let title = self.children(parent, "chart:title").next()?;
        let paragraph = self.children(title, "text:p").next()?;
        let p = &self.elements[paragraph];
        let mut out = Vec::with_capacity(self.xml.len() + text.len());
        let run = self
            .children(paragraph, "text:span")
            .next()
            .map(|i| &self.elements[i])
            .filter(|r| {
                self.xml[p.content_start..r.start]
                    .iter()
                    .all(u8::is_ascii_whitespace)
            })
            .unwrap_or(p);
        if run.empty {
            out.extend_from_slice(&self.xml[..run.end - 2]);
            out.push(b'>');
            out.extend_from_slice(text.as_bytes());
            out.extend_from_slice(b"</");
            out.extend_from_slice(&run.qname);
            out.push(b'>');
        } else {
            out.extend_from_slice(&self.xml[..run.content_start]);
            out.extend_from_slice(text.as_bytes());
            out.extend_from_slice(&self.xml[run.content_end..run.end]);
        }
        out.extend_from_slice(
            &self.xml[if run.start == p.start {
                p.end
            } else {
                p.content_end
            }..],
        );
        Some(out)
    }

    pub(crate) fn shared_style(&self, attr: &str, name: &str, mut targets: usize) -> bool {
        for index in 0..self.elements.len() {
            if self.attribute(index, "style:parent-style-name").as_deref() == Some(name) {
                return true;
            }
            if self.attribute(index, attr).as_deref() == Some(name) {
                if targets == 0 {
                    return true;
                }
                targets -= 1;
            }
        }
        false
    }

    pub(crate) fn canonical_prefixes(&self, bindings: &[(&str, &str)]) -> bool {
        self.elements.iter().enumerate().all(|(i, e)| {
            e.declarations.iter().all(|(prefix, uri)| {
                bindings
                    .iter()
                    .all(|&(p, u)| (p != prefix && u != uri) || (i == 0 && p == prefix && u == uri))
            })
        })
    }
}
