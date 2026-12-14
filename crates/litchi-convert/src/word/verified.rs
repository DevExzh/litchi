//! Strict DOCX and DOC rendering contracts. Each rule describes an entire
//! source context exercised in tools/gate/check_word_rendering.py by
//! rendering_contracts and word_contexts.py. Each reader checks the source
//! scope before this shared pass checks the effective Word layout.
pub(super) mod effective;
#[cfg(feature = "rtf")]
mod rtf;
use super::model::{Block, BreakKind, Document, Inline, Paragraph};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use litchi_core::FileFormat;
#[cfg(feature = "rtf")]
pub(in crate::word) use rtf::Mark;
use std::collections::BTreeSet;

#[derive(Default)]
pub(in crate::word) struct Rendering {
    pub(super) defaults: super::equivalence::SourceDefaults,
    enabled: bool,
    #[cfg(feature = "rtf")]
    pub(super) capture_source: bool,
    binary: bool,
    #[cfg(feature = "rtf")]
    rtf: rtf::Rtf,
    explicit_kerning: bool,
    // At most one finding per feature, regardless of source repetitions.
    uncertain: BTreeSet<Category>,
}

#[cfg(feature = "odt")]
mod odt;

impl Rendering {
    pub(in crate::word) fn new(target: FileFormat) -> Self {
        Self {
            binary: target == FileFormat::Doc,
            enabled: matches!(target, FileFormat::Doc | FileFormat::Docx),
            ..Self::default()
        }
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
        if odt::allowed(n, attr, self.binary) {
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
        &mut self,
        doc: &mut Document,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        if !self.enabled {
            return Ok(());
        }
        // Only a uniform paragraph declaration can establish an ODT
        // default. Spans cannot override kerning in the admitted profile.
        #[cfg(feature = "odt")]
        if !self.is_rtf() && self.explicit_kerning {
            self.defaults.kerning = doc
                .body
                .iter()
                .all(|b| matches!(b, Block::Paragraph(p) if p.mark.kerning == Some(1)));
            if self.defaults.kerning {
                doc.defaults.run.kerning = Some(1);
            }
        }
        // Preserve the permissive layout fallback. It is not evidence of
        // the source value in the strict readback comparison.
        if !self.explicit_kerning {
            doc.defaults.run.kerning.get_or_insert(1);
        }
        self.layout(doc);
        for category in std::mem::take(&mut self.uncertain) {
            rec.degraded(category, Location::Document, Reason::UnverifiedRendering)?;
        }
        Ok(())
    }
}

// The paired script and font cases exercise Western, Greek and Cyrillic
// runs. Complex shaping and substitution need separate rendering contracts.
fn supported_text(text: &str) -> bool {
    text.chars().all(|c| {
        matches!(
            c,
            ' '..='~'
                | '\u{a0}'..='\u{024f}'
                | '\u{0370}'..='\u{052f}'
                | '\u{2000}'..='\u{200a}'
                | '\u{2010}'..='\u{2022}'
                | '\u{20ac}'
        )
    })
}

fn face(name: &str) -> bool {
    matches!(
        name,
        "Arial" | "Calibri" | "Times New Roman" | "Courier New" | "Liberation Mono"
    )
}

fn hyperlink(code: &str, bookmark: Option<&str>) -> bool {
    let Some(rest) = code.strip_prefix("HYPERLINK ") else {
        return false;
    };
    let rest = rest.trim();
    if let Some(local) = rest.strip_prefix(r"\l ") {
        return local
            .strip_prefix('"')
            .and_then(|v| v.strip_suffix('"'))
            .is_some_and(|v| {
                Some(v) == bookmark
                    && !v.is_empty()
                    && v.bytes().all(|x| x.is_ascii_alphanumeric() || x == b'_')
            });
    }
    let Some((url, tail)) = rest.strip_prefix('"').and_then(|v| v.split_once('"')) else {
        return false;
    };
    (url.starts_with("https://") || url.starts_with("http://"))
        && url.len() <= 2048
        && !url.contains(['\\', ' ', '\t', '\n'])
        && matches!(tail.trim(), "" | r#"\t "_blank""#)
}

impl Rendering {
    fn is_rtf(&self) -> bool {
        #[cfg(feature = "rtf")]
        {
            self.rtf.active
        }
        #[cfg(not(feature = "rtf"))]
        {
            false
        }
    }

    fn layout(&mut self, doc: &Document) {
        if doc.sections.len() != 1 || doc.body.is_empty() || doc.body.len() > 1024 {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
        if !doc.numbering.instances.is_empty()
            || doc
                .body
                .iter()
                .any(|b| matches!(b,Block::Paragraph(p) if p.props.numbering.is_some()))
        {
            if !self.list(doc) {
                self.uncertain.insert(Category::Numbering);
            }
            return;
        }
        #[cfg(feature = "rtf")]
        if self.rtf.assigned_list {
            self.uncertain.insert(Category::Numbering);
        }
        let mut bookmark = None;
        for b in &doc.body {
            if let Block::Paragraph(p) = b {
                for item in &p.inlines {
                    if let Inline::BookmarkStart { name, .. } = item
                        && bookmark.replace(name.as_str()).is_some()
                    {
                        self.uncertain.insert(Category::Bookmarks);
                    }
                }
            }
        }
        let mut previous_space = 0;
        for block in &doc.body {
            match block {
                Block::Paragraph(p) => {
                    if previous_space > 0 && p.props.space_before.unwrap_or(0) > 0 {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    previous_space = p.props.space_after.unwrap_or(0);
                    self.paragraph(p, doc, bookmark);
                },
                Block::Table(t) => {
                    if doc.body.len() != 1 || !self.grid(t, doc) {
                        self.uncertain.insert(Category::Tables);
                    }
                },
            }
        }
    }

    fn paragraph(&mut self, p: &Paragraph, doc: &Document, bookmark: Option<&str>) {
        use effective::{Geometry as G, Ink};
        let geometry = self.geometry(doc, &p.props);
        // The RTF parser has no mark run for an ordinary paragraph.
        // Its actual mark was checked at the terminator in the source
        // group. An empty paragraph still needs a plain inherited mark.
        let mark = if self.is_rtf() && !p.inlines.is_empty() && p.mark == Default::default() {
            Some(Ink::Plain)
        } else {
            self.ink(doc, &p.mark)
        };
        if geometry.is_none() || mark != Some(Ink::Plain) {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
        // Empty paragraphs are drawn entirely from their mark. RTF
        // also checks this at the terminator while the source frame lives.
        if p.inlines.is_empty() {
            if geometry != Some(G::Plain) {
                self.uncertain.insert(Category::ParagraphFormatting);
            }
            return;
        }
        let mut bytes = 0usize;
        let mut trailing = false;
        let mut run_family = None;
        let mut events = 0;
        let mut field = false;
        for (index, item) in p.inlines.iter().enumerate() {
            match item {
                Inline::Text { text, props } => {
                    let ink = self.ink(doc, props);
                    let text_ok = if ink == Some(Ink::Japanese) {
                        text.chars().all(|c| matches!(c, '\u{4e00}'..='\u{9fff}'))
                    } else {
                        supported_text(text)
                    };
                    if !text_ok {
                        self.uncertain.insert(Category::Fonts);
                    }
                    if ink.is_none() {
                        self.uncertain.insert(Category::CharacterFormatting);
                    }
                    if let Some(kind) = ink
                        && kind != Ink::Plain
                        && let Some(prior) = run_family.replace(kind)
                        && prior != kind
                    {
                        self.uncertain.insert(Category::CharacterFormatting);
                    }
                    if field && ink != Some(Ink::Plain) {
                        self.uncertain.insert(Category::Fields);
                    }
                    if index == 0 && text.starts_with(' ') || text.contains("  ") {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    if let Some(pos) = text.find(|c| matches!(c, '\u{2000}'..='\u{200a}'))
                        && (index + 1 != p.inlines.len()
                            || text.get(pos..).is_none_or(|tail| tail.chars().count() != 1)
                            || !matches!(geometry, Some(G::Plain | G::WordProcessor)))
                    {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    trailing = text.ends_with(' ');
                    bytes = bytes.saturating_add(text.len());
                },
                Inline::Tab(props)
                | Inline::Break {
                    kind: BreakKind::Line,
                    props,
                } => {
                    // The paired tab and line tests cover a single separator,
                    // default origin, with plain text on both sides.
                    let explicit = matches!(item, Inline::Tab(_)) && geometry == Some(G::TabStop);
                    let plain = (explicit || geometry == Some(G::Plain))
                        && self.ink(doc, props) == Some(Ink::Plain);
                    let calibrated = geometry == Some(G::WordProcessor)
                        && self.ink(doc, props) == Some(Ink::Calibri11);
                    if (!plain && !calibrated)
                        || trailing
                        || index == 0
                        || index + 1 == p.inlines.len()
                    {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    events += 1;
                    trailing = false;
                },
                Inline::Break { kind, props } => {
                    let location = match kind {
                        BreakKind::Page => index == 1 && p.inlines.len() == 3,
                        BreakKind::Column => index == 0 && p.inlines.len() == 2,
                        _ => false,
                    };
                    if self.binary
                        || !location
                        || geometry != Some(G::Plain)
                        || self.ink(doc, props) != Some(Ink::Plain)
                    {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    events += 1;
                },
                Inline::Picture(pic) => {
                    // A half-inch PNG on its own line at the default type
                    // size. Neighboring lines have different baseline rules.
                    if doc.body.len() != 1
                        || p.inlines.len() != 1
                        || geometry != Some(G::Plain)
                        || mark != Some(Ink::Plain)
                        || self.ink(doc, &pic.props) != Some(Ink::Plain)
                        || pic.floating.is_some()
                        || pic.width != 457_200
                        || pic.height != 457_200
                        || !doc
                            .images
                            .get(pic.image)
                            .is_some_and(|v| v.kind == super::model::ImageKind::Png)
                    {
                        self.uncertain.insert(Category::Images);
                    }
                },
                Inline::FieldBegin(props)
                | Inline::FieldSeparator(props)
                | Inline::FieldEnd(props) => {
                    if self.ink(doc, props) != Some(Ink::Plain) || geometry != Some(G::Plain) {
                        self.uncertain.insert(Category::Fields);
                    }
                    field = !matches!(item, Inline::FieldEnd(_));
                },
                Inline::FieldCode { code, props } => {
                    #[cfg(feature = "rtf")]
                    let counter = self.rtf.counter;
                    #[cfg(not(feature = "rtf"))]
                    let counter = false;
                    let empty = matches!(
                        p.inlines.get(index + 1..),
                        Some([Inline::FieldSeparator(_), Inline::FieldEnd(_), ..])
                    );
                    if !field
                        || self.ink(doc, props) != Some(Ink::Plain)
                        || (!counter
                            && ((self.binary && !empty) || !hyperlink(code.trim(), bookmark)))
                    {
                        self.uncertain.insert(Category::Fields);
                    }
                    events += 1;
                },
                Inline::BookmarkStart { .. } | Inline::BookmarkEnd { .. } => {},
                _ => {
                    self.uncertain.insert(Category::ParagraphFormatting);
                },
            }
        }

        // No Cartesian product of independently verified features.
        // Ordinary geometry admits one text family. Other line, spacing
        // and alignment cases require the plain default run.
        let verified = matches!(
            (geometry, run_family, events),
            (Some(G::Plain), None, 0 | 1)
                | (
                    Some(G::Plain),
                    Some(
                        Ink::Emphasis
                            | Ink::Size
                            | Ink::Face
                            | Ink::Calibri11
                            | Ink::Japanese
                            | Ink::Revision
                    ),
                    0
                )
                | (
                    Some(G::Aligned | G::Spaced | G::Leading | G::Indented | G::Page),
                    None,
                    0
                )
                | (Some(G::WordProcessor), Some(Ink::Calibri11), 0 | 1)
                | (Some(G::TabStop), None, 1)
        );
        if !verified || bytes > 4096 || trailing || field {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
    }
}
