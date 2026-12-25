//! Footnote and endnote elements with their identities.
use super::super::{Body, Kind};
use super::{BodyEdits, Ns, Result, push_attribute, render_paragraph, xml};
use std::collections::HashSet;

impl BodyEdits {
    pub(super) fn render_note(
        &mut self,
        out: &mut String,
        body: Body<'_>,
        endnote: bool,
        text: &str,
    ) -> Result<()> {
        let prefixes = body.prefixes();
        let t = prefixes.prefix(Ns::Text);
        xml::check_text(text, "note text")?;
        let (class, prefix) = if endnote {
            ("endnote", "edn")
        } else {
            ("footnote", "ftn")
        };
        let citation = self.note_citation(body, endnote);
        let id = self.note_id(body, prefix);
        out.push('<');
        out.push_str(t);
        out.push_str(":note");
        push_attribute(out, prefixes, Ns::Text, "id", &id);
        push_attribute(out, prefixes, Ns::Text, "note-class", class);
        out.push_str("><");
        out.push_str(t);
        out.push_str(":note-citation>");
        out.push_str(&citation.to_string());
        out.push_str("</");
        out.push_str(t);
        out.push_str(":note-citation><");
        out.push_str(t);
        out.push_str(":note-body>");
        render_paragraph(out, prefixes, None, text);
        out.push_str("</");
        out.push_str(t);
        out.push_str(":note-body></");
        out.push_str(t);
        out.push_str(":note>");
        Ok(())
    }

    fn note_citation(&mut self, body: Body<'_>, endnote: bool) -> usize {
        let kind = if endnote {
            Kind::Endnote
        } else {
            Kind::Footnote
        };
        let existing = body.nodes().filter(|node| node.kind() == kind).count();
        let staged = if endnote {
            self.generated.endnotes += 1;
            self.generated.endnotes
        } else {
            self.generated.footnotes += 1;
            self.generated.footnotes
        };
        existing + staged
    }

    fn note_id(&mut self, body: Body<'_>, prefix: &str) -> String {
        let existing: HashSet<String> = body
            .nodes()
            .filter(|node| matches!(node.kind(), Kind::Footnote | Kind::Endnote))
            .filter_map(|node| node.raw_attribute(Ns::Text, "id").map(|id| id.into_owned()))
            .collect();
        loop {
            self.generated.notes += 1;
            let id = format!("{prefix}{}", existing.len() + self.generated.notes);
            if !existing.contains(&id) {
                return id;
            }
        }
    }
}
