//! Strict DOCX and DOC rendering contracts. Each rule describes an entire
//! source context exercised in tools/gate/check_word_rendering.py by
//! rendering_contracts. Decoding a control or mapping a style alone cannot
//! establish its interaction with neighboring content.
use super::model::{Block, Document};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use litchi_core::FileFormat;
use std::collections::BTreeSet;

#[derive(Default)]
pub(in crate::word) struct Rendering {
    enabled: bool,
    pub(in crate::word) explicit_kerning: bool,
    // At most one finding per feature, regardless of source repetitions.
    uncertain: BTreeSet<Category>,
}

// The plain and full-width samples in rendering_contracts use a single
// line of Latin letters and digits. At 12 pt even 32 capital Ws fit both
// default printable areas. No leading, trailing or preserved whitespace.
fn single_line(text: &str) -> bool {
    (1..=32).contains(&text.len())
        && text
            .split(' ')
            .all(|word| !word.is_empty() && word.bytes().all(|c| c.is_ascii_alphanumeric()))
}

// The flat and ZIP body cases in rendering_contracts cover a single
// unstyled paragraph directly inside office:body/office:text.
#[cfg(feature = "odt")]
fn plain_body(n: roxmltree::Node<'_, '_>) -> bool {
    use litchi_odf_common::namespace::{OFFICENS, TEXTNS};
    let Some(parent) = n.parent_element() else {
        return false;
    };
    if n.has_tag_name((TEXTNS, "p")) {
        return parent.has_tag_name((OFFICENS, "text"))
            && n.children().count() == 1
            && n.text().is_some_and(single_line);
    }
    if n.has_tag_name((OFFICENS, "text")) {
        return parent.has_tag_name((OFFICENS, "body"));
    }
    if !n.has_tag_name((OFFICENS, "body")) || parent != n.document().root_element() {
        return false;
    }
    if parent.has_tag_name((OFFICENS, "document-content")) {
        return true;
    }
    // Without the declaration and office prefix some readers autodetect
    // flat XML as literal text.
    let xml = n.document().input_text();
    parent.has_tag_name((OFFICENS, "document"))
        && xml.starts_with("<?xml ")
        && xml
            .get(parent.range())
            .is_some_and(|s| s.starts_with("<office:document "))
        && parent.attribute((OFFICENS, "mimetype"))
            == Some("application/vnd.oasis.opendocument.text")
}

impl Rendering {
    pub(in crate::word) fn new(target: FileFormat) -> Self {
        Self {
            enabled: matches!(target, FileFormat::Doc | FileFormat::Docx),
            ..Self::default()
        }
    }

    #[cfg(feature = "rtf")]
    pub(in crate::word) fn outside_rtf_core(&mut self, bytes: &[u8]) -> bool {
        if !self.enabled {
            return false;
        }
        // Match the complete envelope, including delimiters. In particular,
        // neither a fallback token nor a scoped toggle can authorize a run.
        let body = bytes
            .strip_prefix(br"{\rtf1\ansi")
            .and_then(|v| v.strip_suffix(b"}"))
            .filter(|v| v.len() <= 64)
            .and_then(|v| std::str::from_utf8(v).ok());
        if let Some(body) = body {
            // Standalone PAGE and NUMPAGES samples have no switches,
            // formatting, metadata, surrounding text or stale results.
            if matches!(
                body,
                r" {\field{\*\fldinst PAGE}{\fldrslt 1}}"
                    | r" {\field{\*\fldinst NUMPAGES}{\fldrslt 1}}"
            ) {
                return false;
            }
            // Each body sample has at most one argument-free initial
            // control, applied to the whole single visible paragraph.
            // The delimiter after \ansi is required before plain text
            // and optional before a backslash. Never trim body text.
            let delimited = body.strip_prefix(' ');
            if delimited.is_some_and(single_line)
                || [r"\pard ", r"\b ", r"\i ", r"\qr ", r"\qc "]
                    .iter()
                    .any(|prefix| {
                        delimited
                            .unwrap_or(body)
                            .strip_prefix(prefix)
                            .is_some_and(single_line)
                    })
            {
                return false;
            }
        }
        // Unverified lexical context alone suffices, even if no control
        // remains after decoding (empty marks, skipped fallbacks, etc.).
        self.uncertain.insert(Category::ParagraphFormatting);
        true
    }

    #[cfg(feature = "rtf")]
    pub(in crate::word) fn rtf_feature(&mut self, category: Category) {
        self.uncertain.insert(category);
    }

    #[cfg(feature = "odt")]
    pub(in crate::word) fn odt(
        &mut self,
        n: roxmltree::Node<'_, '_>,
        attr: Option<roxmltree::Attribute<'_, '_>>,
    ) {
        use litchi_odf_common::namespace::*;
        if !self.enabled {
            return;
        }
        let ns = n.tag_name().namespace().unwrap_or_default();
        let local = n.tag_name().name();
        if attr.is_some_and(|a| a.namespace() == Some(STYLENS) && a.name() == "letter-kerning") {
            self.explicit_kerning = true;
        }
        if attr.is_none() && plain_body(n) {
            return;
        }
        let category = match ns {
            TABLENS => Category::Tables,
            MATHNS => Category::Equations,
            DRAWNS | SVGNS => Category::Images,
            TEXTNS if local.starts_with("note") => Category::FootnotesEndnotes,
            TEXTNS if local.starts_with("list") => Category::Numbering,
            TEXTNS if local.starts_with("change") => Category::TrackedChanges,
            TEXTNS
                if matches!(
                    local,
                    "bookmark-ref"
                        | "reference-ref"
                        | "page-number"
                        | "page-count"
                        | "author-name"
                        | "creator"
                        | "initial-creator"
                        | "title"
                ) =>
            {
                Category::Fields
            },
            TEXTNS if local == "a" => Category::Hyperlinks,
            STYLENS if matches!(local, "master-page" | "header" | "footer") => {
                Category::HeadersFooters
            },
            STYLENS if local == "text-properties" => Category::CharacterFormatting,
            TEXTNS if local == "span" => Category::CharacterFormatting,
            TEXTNS | STYLENS => Category::ParagraphFormatting,
            CONFIGNS => Category::Settings,
            OFFICENS if matches!(local, "annotation" | "annotation-end") => Category::Comments,
            DCNS | METANS => Category::Metadata,
            _ => Category::Other,
        };
        self.uncertain.insert(category);
    }

    pub(in crate::word) fn finish(
        mut self,
        doc: &mut Document,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        if !self.enabled {
            return Ok(());
        }
        // Both source formats render pair kerning by default. Word
        // otherwise changes the width of pairs such as Wo, Tw and AV.
        if !self.explicit_kerning {
            doc.defaults.run.kerning.get_or_insert(1);
        }
        if !matches!(doc.body.as_slice(), [Block::Paragraph(_)]) || doc.sections.len() != 1 {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
        for category in self.uncertain {
            rec.degraded(category, Location::Document, Reason::UnverifiedRendering)?;
        }
        Ok(())
    }
}
