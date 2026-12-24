//! Source ranges and style references used by ODF chart edits.

use super::Document;

impl<'x> Document<'x> {
    pub(crate) fn children(&self, parent: usize, name: &str) -> impl Iterator<Item = usize> {
        self.elements.iter().enumerate().filter_map(move |(i, e)| {
            (e.parent == Some(parent) && e.qname == name.as_bytes()).then_some(i)
        })
    }

    // Share the same document walk across title and property lookups.
    #[inline(never)]
    pub(crate) fn child(&self, parent: usize, name: &str) -> Option<usize> {
        self.children(parent, name).next()
    }

    pub(crate) fn fragment(&self, index: usize) -> &'x [u8] {
        let e = &self.elements[index];
        &self.xml[e.start..e.end]
    }

    #[inline(never)]
    fn title_run(&self, axis: Option<usize>) -> Option<(&super::Element, &super::Element)> {
        let mut parent = 0;
        for name in ["office:body", "office:chart", "chart:chart"] {
            parent = self.child(parent, name)?;
        }
        if let Some(index) = axis {
            let plot = self.child(parent, "chart:plot-area")?;
            parent = self.children(plot, "chart:axis").nth(index)?;
        }
        let title = self.child(parent, "chart:title")?;
        let paragraph = self.child(title, "text:p")?;
        let p = &self.elements[paragraph];
        let run = self
            .child(paragraph, "text:span")
            .map(|i| &self.elements[i])
            .filter(|r| {
                self.xml[p.content_start..r.start]
                    .iter()
                    .all(u8::is_ascii_whitespace)
            })
            .unwrap_or(p);
        Some((p, run))
    }

    pub(crate) fn starts_with_span(&self) -> bool {
        self.title_run(None)
            .is_some_and(|(p, run)| p.start != run.start)
    }

    /// Replace just the text, keeping the producer's paragraph and first
    /// span tags. A replacement collapses subsequent runs into that span.
    pub(crate) fn title_text(&self, axis: Option<usize>, text: &str) -> Option<Vec<u8>> {
        let (p, run) = self.title_run(axis)?;
        let mut out = Vec::with_capacity(self.xml.len() + text.len());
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
        let tail = if run.start == p.start {
            p.end
        } else {
            p.content_end
        };
        out.extend_from_slice(&self.xml[tail..]);
        Some(out)
    }

    #[inline(never)]
    pub(crate) fn shared_style(&self, attr: &str, name: &str, mut targets: usize) -> bool {
        for index in 0..self.elements.len() {
            if ["style:parent-style-name", "style:apply-style-name"]
                .iter()
                .any(|key| self.attribute(index, key).as_deref() == Some(name))
            {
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

    /// The document with the missing prefixes declared on its root.
    pub(crate) fn declare(&self, bindings: &[(&str, &str)]) -> Vec<u8> {
        let mut out = self.xml.to_vec();
        let Some(root) = self.elements.first() else {
            return out;
        };
        let missing: String = bindings
            .iter()
            .filter(|(prefix, _)| !root.declarations.iter().any(|(p, _)| p == prefix))
            .map(|(prefix, uri)| format!(r#" xmlns:{prefix}="{uri}""#))
            .collect();
        let at = root.start + 1 + root.qname.len();
        out.splice(at..at, missing.into_bytes());
        out
    }
}
