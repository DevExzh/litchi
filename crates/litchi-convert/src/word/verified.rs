//! Strict DOCX and DOC rendering contracts. Each rule describes an entire
//! source context exercised in tools/gate/check_word_rendering.py by
//! rendering_contracts and word_contexts.py. Each reader checks the source
//! scope before this shared pass checks the effective Word layout.
#[cfg(feature = "rtf")]
mod rtf;
use super::model::{Block, BreakKind, Document, Inline, Paragraph};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use litchi_core::FileFormat;
use std::collections::BTreeSet;

#[derive(Default)]
pub(in crate::word) struct Rendering {
    enabled: bool,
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
        self.layout(doc);
        for category in self.uncertain {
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

fn face(name: &str, binary: bool) -> bool {
    matches!(
        name,
        "Arial" | "Calibri" | "Times New Roman" | "Courier New" | "Liberation Mono"
    ) || (!binary && name == "Tahoma")
}

fn hyperlink(code: &str, local_only: bool, bookmark: Option<&str>) -> bool {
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
    if local_only {
        return false;
    }
    let Some((url, tail)) = rest.strip_prefix('"').and_then(|v| v.split_once('"')) else {
        return false;
    };
    (url.starts_with("https://") || url.starts_with("http://"))
        && url.len() <= 2048
        && !url.contains(['\\', ' ', '\t', '\n'])
        && matches!(tail.trim(), "" | r#"\t "_blank""#)
}

#[cfg(feature = "rtf")]
fn simple_list(doc: &Document, binary: bool) -> bool {
    use super::model::{LevelSuffix, LevelText, NumberFormat};
    let [definition] = doc.numbering.definitions.as_slice() else {
        return false;
    };
    let [level] = definition.levels.as_slice() else {
        return false;
    };
    let label = match (level.format, level.text.as_slice()) {
        (NumberFormat::DECIMAL, [LevelText::Level(0), LevelText::Literal(end)]) => end == ".",
        (NumberFormat(23), [LevelText::Literal(bullet)]) => !binary && bullet == "•",
        _ => false,
    };
    let indent = level.paragraph.indent_left;
    label
        && doc.numbering.instances.len() == 1
        && level.start == 1
        && level.suffix == LevelSuffix::Tab
        && matches!(indent, Some(360 | 720))
        && level.paragraph.indent_first_line == indent.map(|x| -x)
        && doc.body.iter().all(|block| {
            let Block::Paragraph(p) = block else {
                return false;
            };
            p.props
                .numbering
                .is_some_and(|r| r.instance == Some(0) && r.level == 0)
                && p.props.indent_left == indent
                && p.props.indent_first_line == level.paragraph.indent_first_line
        })
}

// The table cases are flat grids with short labels. Sum all runs in
// each cell so splitting a long label across spans cannot evade the bound.
fn simple_cell(cell: &super::model::Cell) -> bool {
    let [Block::Paragraph(p)] = cell.blocks.as_slice() else {
        return false;
    };
    let mut bytes = 0usize;
    cell.props.grid_span <= 1
        && cell.props.vertical_merge.is_none()
        && p.inlines.iter().all(|item| {
            let Inline::Text { text, .. } = item else {
                return false;
            };
            bytes = bytes.saturating_add(text.len());
            bytes <= 12 && supported_text(text)
        })
}

impl Rendering {
    fn layout(&mut self, doc: &Document) {
        if doc.sections.len() != 1 || doc.body.is_empty() || doc.body.len() > 1024 {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
        #[cfg(feature = "rtf")]
        if self.rtf.assigned_list && !simple_list(doc, self.binary) {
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
        let mut tables = 0;
        let mut other_content = false;
        for b in &doc.body {
            match b {
                Block::Paragraph(p) => {
                    // Word collapses adjacent paragraph margins. The RTF
                    // source viewer adds them for ordinary body paragraphs.
                    if previous_space > 0 && p.props.space_before.unwrap_or(0) > 0 {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    other_content |= !p.inlines.is_empty();
                    previous_space = p.props.space_after.unwrap_or(0);
                    self.paragraph(p, doc, bookmark);
                },
                Block::Table(t) => {
                    tables += 1;
                    previous_space = 0;
                    let columns = t.grid.len();
                    let automatic_pair = !self.binary && t.grid == [0, 0];
                    if tables > 1
                        || !(1..=4).contains(&columns)
                        || t.rows.is_empty()
                        || t.rows.len() > 12
                        || (!automatic_pair && t.grid.iter().any(|&w| w < 1440))
                        || t.grid.iter().map(|&w| i64::from(w)).sum::<i64>() > 9360
                    {
                        self.uncertain.insert(Category::Tables);
                    }
                    for row in &t.rows {
                        if row.cells.len() != columns || !row.cells.iter().all(simple_cell) {
                            self.uncertain.insert(Category::Tables);
                        }
                    }
                },
            }
        }
        if self.binary && tables > 0 && other_content {
            self.uncertain.insert(Category::Tables);
        }
    }

    fn paragraph(&mut self, p: &Paragraph, doc: &Document, bookmark: Option<&str>) {
        let mut size = 0usize;
        let mut fields = 0usize;
        let mut pages = 0;
        let mut images = 0;
        let mut first = true;
        let mut trailing = false;
        for (index, i) in p.inlines.iter().enumerate() {
            match i {
                Inline::Text { text, props } => {
                    let font = props.fonts.ascii.as_deref().or(doc
                        .defaults
                        .run
                        .fonts
                        .ascii
                        .as_deref());
                    #[cfg(feature = "rtf")]
                    let japanese = self.rtf.japanese
                        && font == Some("Arial Unicode MS")
                        && text.chars().all(|ch| matches!(ch, '\u{4e00}'..='\u{9fff}'));
                    #[cfg(not(feature = "rtf"))]
                    let japanese = false;
                    if !japanese
                        && (!supported_text(text) || font.is_some_and(|f| !face(f, self.binary)))
                    {
                        self.uncertain.insert(Category::Fonts);
                    }
                    if props.hidden == Some(true)
                        || props.size.is_some_and(|s| !(16..=48).contains(&s))
                    {
                        self.uncertain.insert(Category::CharacterFormatting);
                    }
                    // The RTF reader preserves typographic spaces that
                    // some consumers skip. Only terminal padding on a
                    // left-aligned line is visually inert.
                    if let Some(pos) = text.find(|v| matches!(v, '\u{2000}'..='\u{200a}'))
                        && (index + 1 != p.inlines.len()
                            || text.get(pos..).is_none_or(|tail| tail.chars().count() != 1)
                            || p.props
                                .alignment
                                .is_some_and(|a| a != super::model::Alignment::Left))
                    {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    if first && text.starts_with(' ') || text.contains("  ") {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    first = false;
                    trailing = text.ends_with(' ');
                    size = size.saturating_add(text.len());
                },
                Inline::Tab(props) => {
                    if self.binary
                        && (p
                            .props
                            .alignment
                            .is_some_and(|a| a != super::model::Alignment::Left)
                            || p.props.indent_left.unwrap_or(0) != 0
                            || p.props.indent_first_line.unwrap_or(0) != 0
                            || props.size.unwrap_or(24) > 24)
                    {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    first = false;
                    trailing = false;
                },
                Inline::Break {
                    kind: BreakKind::Line,
                    ..
                } => {
                    if trailing || p.props.alignment == Some(super::model::Alignment::Justify) {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    first = false;
                    trailing = false;
                },
                Inline::Break {
                    kind: BreakKind::Page,
                    ..
                } => {
                    pages += 1;
                    first = false;
                    trailing = false;
                },
                Inline::Break {
                    kind: BreakKind::Column,
                    ..
                } if !self.binary => {},
                Inline::Picture(pic) => {
                    images += 1;
                    first = false;
                    if pic.floating.is_some()
                        || !(91_440..=1_828_800).contains(&pic.width)
                        || !(91_440..=1_828_800).contains(&pic.height)
                        || !doc
                            .images
                            .get(pic.image)
                            .is_some_and(|img| img.kind == super::model::ImageKind::Png)
                    {
                        self.uncertain.insert(Category::Images);
                    }
                },
                Inline::FieldBegin(_) => {
                    fields += 1;
                    first = false;
                },
                Inline::FieldCode { code, .. } => {
                    #[cfg(feature = "rtf")]
                    let counter = self.rtf.counter;
                    #[cfg(not(feature = "rtf"))]
                    let counter = false;
                    // DOC refreshes external links differently when the
                    // field has a display run. Local links require an
                    // actual bookmark in this document.
                    let empty = matches!(
                        p.inlines.get(index + 1..),
                        Some([Inline::FieldSeparator(_), Inline::FieldEnd(_), ..])
                    );
                    if !counter && !hyperlink(code.trim(), self.binary && !empty, bookmark) {
                        self.uncertain.insert(Category::Fields);
                    }
                },
                Inline::FieldSeparator(_) | Inline::FieldEnd(_) => {},
                Inline::BookmarkStart { .. } | Inline::BookmarkEnd { .. } => {},
                _ => {
                    self.uncertain.insert(Category::ParagraphFormatting);
                },
            }
        }
        if images > 1 || (images > 0 && size > 0) {
            self.uncertain.insert(Category::Images);
        }
        if fields > 1 || (fields > 0 && images > 0) {
            self.uncertain.insert(Category::Fields);
        }
        if trailing
            || size > 4096
            || pages > 1
            || (pages != 0
                && (self.binary || !matches!(p.inlines.first(), Some(Inline::Text { .. }))))
        {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
    }
}
