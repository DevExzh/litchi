//! Rendering contracts for ODT and RTF sources published as DOCX or DOC.
//!
//! Successful decoding alone says nothing about page layout. The source
//! trackers first validate ownership and values. This closed vocabulary then
//! checks the mapped items and their combinations before either Word writer.
//! Extend it only with paired source/target renders in the Word oracle.
use super::model::{Block, Document, Inline, Paragraph};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use litchi_core::FileFormat;
use std::collections::BTreeSet;

#[derive(Default)]
pub(in crate::word) struct Rendering {
    target: Option<FileFormat>,
    // Group uncertainties by feature. Repeated cells and repeated controls
    // must not grow the inventory in proportion to the source.
    uncertain: BTreeSet<Category>,
    line_width: usize,
    type_size: u16,
}

impl Rendering {
    pub(in crate::word) fn new(target: FileFormat) -> Self {
        Self {
            target: matches!(target, FileFormat::Doc | FileFormat::Docx).then_some(target),
            ..Self::default()
        }
    }

    #[cfg(feature = "rtf")]
    pub(in crate::word) fn rtf(&mut self, token: litchi_rtf::read::SourceToken<'_>) {
        use litchi_rtf::read::SourceToken as Token;
        let Some(target) = self.target else { return };
        let name = match token {
            Token::GroupStart | Token::GroupEnd | Token::Text => return,
            Token::Symbol(
                b'*' | b'\\' | b'{' | b'}' | b'\'' | b'~' | b'-' | b'_' | b'\n' | b'\r',
            ) => return,
            Token::Word {
                name: "fs",
                argument,
            } if !argument
                .and_then(|s| s.parse::<u16>().ok())
                .is_some_and(|n| (16..=48).contains(&n)) =>
            {
                self.uncertain.insert(Category::CharacterFormatting);
                return;
            },
            Token::Word { name, .. } => name,
            _ => {
                self.uncertain.insert(Category::Other);
                return;
            },
        };
        let category = match name {
            // Transport and text, including escaped punctuation.
            "rtf" | "ansi" | "ansicpg" | "uc" | "u" | "deff" | "deflang" | "emdash" | "endash"
            | "lquote" | "rquote" | "ldblquote" | "rdblquote" | "bullet" => return,
            // Explicit character and paragraph formatting.
            "plain" | "f" | "fs" | "b" | "i" | "strike" | "super" | "sub" | "nosupersub" | "ul"
            | "ulnone" | "ulwave" | "ulth" | "ulc" | "v" | "cf" | "lang" | "expndtw" => return,
            "par" | "line" | "pard" | "ql" | "qr" | "qc" | "qj" | "sbauto" | "contextualspace"
            | "lin" | "rin" | "pagebb" | "page" => return,
            "fonttbl" | "colortbl" | "red" | "green" | "blue" | "fnil" | "froman" | "fswiss"
            | "fcharset" | "fprq" | "cpg" => return,
            "latentstyles" | "lsdstimax" | "lsdlockeddef" | "lsdsemihiddendef"
            | "lsdunhideuseddef" | "lsdqformatdef" | "lsdprioritydef" | "lsdlockedexcept"
            | "lsdqformat" | "lsdpriority"
                if target == FileFormat::Docx =>
            {
                return;
            },
            // Story boundaries and positioned items. Field instructions and
            // the paragraph carrying each event are checked below.
            "sect" | "sectd" | "sbkpage" | "facingp" | "titlepg" | "header" | "headerl"
            | "headerr" | "headerf" | "footer" | "footerl" | "footerr" | "footerf" => return,
            "field" | "fldinst" | "fldrslt" | "bkmkstart" | "bkmkend" => return,
            "revtbl" | "revised" | "deleted" | "revauth" | "revauthdel" | "revdttm"
            | "revdttmdel" | "annotation" | "atnauthor" | "chatn"
                if target == FileFormat::Docx =>
            {
                return;
            },
            "pict" | "pngblip" | "picw" | "pich" | "picwgoal" | "pichgoal"
                if target == FileFormat::Docx =>
            {
                return;
            },
            "info" | "author" | "version" | "vern" | "title" => return,
            "footnote" | "endnote" | "chftn" | "ftnalt" => Category::FootnotesEndnotes,
            "trowd" | "intbl" | "row" | "cell" | "cellx" => Category::Tables,
            "list" | "listtable" | "listlevel" | "listoverridetable" => Category::Numbering,
            "column" | "cols" | "colsx" | "linebetcol" | "paperw" | "paperh" | "margl"
            | "margr" | "margt" | "margb" => Category::Sections,
            "stylesheet" | "s" | "cs" => Category::Styles,
            "rtlpar" | "rtlch" | "li" | "ri" | "tx" | "tab" | "tqr" | "tldot" => {
                Category::ParagraphFormatting
            },
            _ => Category::Other,
        };
        self.uncertain.insert(category);
    }

    #[cfg(feature = "odt")]
    pub(in crate::word) fn odt(
        &mut self,
        n: roxmltree::Node<'_, '_>,
        attr: Option<roxmltree::Attribute<'_, '_>>,
    ) {
        use litchi_odf_common::namespace::*;
        let Some(target) = self.target else { return };
        let ns = n.tag_name().namespace().unwrap_or_default();
        let local = n.tag_name().name();
        let category = match ns {
            TABLENS => Category::Tables,
            MATHNS => Category::Equations,
            DRAWNS | SVGNS => Category::Images,
            TEXTNS if local.starts_with("note") => Category::FootnotesEndnotes,
            TEXTNS if local.starts_with("list") => Category::Numbering,
            STYLENS if local == "text-properties" => Category::CharacterFormatting,
            TEXTNS | STYLENS => Category::ParagraphFormatting,
            CONFIGNS => Category::Settings,
            DCNS | METANS => Category::Metadata,
            _ => Category::Other,
        };
        let supported = if let Some(a) = attr {
            match (ns, local, a.namespace().unwrap_or_default(), a.name()) {
                (
                    TEXTNS,
                    "bookmark-ref" | "reference-ref",
                    TEXTNS,
                    "ref-name" | "reference-format",
                ) => target == FileFormat::Docx,
                (STYLENS, "text-properties", FONS, "text-transform") => {
                    matches!(a.value(), "uppercase" | "none")
                },
                (TEXTNS, "p" | "span" | "a", TEXTNS, "style-name")
                | (TEXTNS, "bookmark" | "bookmark-start" | "bookmark-end", TEXTNS, "name")
                | (TEXTNS, "s", TEXTNS, "c")
                | (TEXTNS, "a", XLINKNS, "href")
                | (TEXTNS, "page-number", STYLENS, "num-format") => true,
                (TEXTNS, "change-start" | "change-end" | "change", TEXTNS, "change-id")
                | (TEXTNS, "changed-region", XMLNS | TEXTNS, "id")
                | (TEXTNS, "tracked-changes", TEXTNS, "track-changes")
                | (OFFICENS, "annotation" | "annotation-end", OFFICENS, "name") => {
                    target == FileFormat::Docx
                },
                (
                    STYLENS,
                    "style" | "default-style" | "master-page" | "page-layout" | "font-face",
                    STYLENS,
                    "name" | "display-name" | "parent-style-name" | "page-layout-name",
                ) => true,
                (STYLENS, "style" | "default-style", STYLENS, "family") => {
                    matches!(a.value(), "paragraph" | "text")
                },
                (STYLENS, "paragraph-properties", FONS, "text-align") => matches!(
                    a.value(),
                    "left" | "right" | "start" | "end" | "center" | "justify"
                ),
                (STYLENS, "paragraph-properties", STYLENS, "writing-mode") => a.value() == "lr-tb",
                (STYLENS, "paragraph-properties", STYLENS, "tab-stop-distance") => true,
                (
                    STYLENS,
                    "text-properties",
                    FONS,
                    "font-size" | "font-style" | "font-weight" | "color" | "language" | "country",
                )
                | (
                    STYLENS,
                    "text-properties",
                    STYLENS,
                    "language-asian"
                    | "country-asian"
                    | "language-complex"
                    | "country-complex"
                    | "text-underline-style"
                    | "text-underline-type"
                    | "font-name",
                )
                | (STYLENS, "font-face", SVGNS, "font-family") => true,
                (DRAWNS, "frame", SVGNS, "width" | "height") => target == FileFormat::Docx,
                (DRAWNS, "frame", TEXTNS, "anchor-type") => {
                    target == FileFormat::Docx && a.value() == "as-char"
                },
                (DRAWNS, "image", XLINKNS, "href") => target == FileFormat::Docx,
                // The auxiliary reader validates the view group, key, type
                // and scalar before claiming these attributes.
                (CONFIGNS, _, CONFIGNS, "name" | "type") => true,
                _ => false,
            }
        } else {
            match (ns, local) {
                (TEXTNS, "bookmark-ref" | "reference-ref") => target == FileFormat::Docx,
                (
                    OFFICENS,
                    "body" | "text" | "styles" | "automatic-styles" | "master-styles"
                    | "font-face-decls" | "settings" | "meta",
                )
                | (
                    STYLENS,
                    "style"
                    | "default-style"
                    | "master-page"
                    | "page-layout"
                    | "paragraph-properties"
                    | "text-properties"
                    | "font-face"
                    | "header"
                    | "footer",
                )
                | (
                    TEXTNS,
                    "p" | "span" | "s" | "line-break" | "a" | "bookmark" | "bookmark-start"
                    | "bookmark-end" | "page-number" | "page-count" | "author-name" | "creator"
                    | "initial-creator" | "title",
                )
                | (DCNS, "date" | "creator" | "title")
                | (
                    CONFIGNS,
                    "config-item-set"
                    | "config-item-map-indexed"
                    | "config-item-map-entry"
                    | "config-item",
                ) => true,
                (
                    TEXTNS,
                    "tracked-changes" | "changed-region" | "insertion" | "deletion" | "change"
                    | "change-start" | "change-end",
                )
                | (OFFICENS, "change-info" | "annotation" | "annotation-end" | "binary-data")
                | (DRAWNS, "frame" | "image")
                | (SVGNS, "title" | "desc") => target == FileFormat::Docx,
                _ => false,
            }
        };
        if !supported {
            self.uncertain.insert(category);
        }
    }

    pub(in crate::word) fn finish(mut self, doc: &Document, rec: &mut Recorder<'_>) -> Result<()> {
        if self.target.is_none() {
            return Ok(());
        }
        self.type_size = doc.defaults.run.size.unwrap_or(24);
        self.line_width = doc
            .sections
            .iter()
            .map(|s| {
                let p = &s.props;
                p.page_width
                    .saturating_sub(p.margin_left.saturating_add(p.margin_right))
                    as usize
            })
            .min()
            .unwrap_or_default();
        for block in &doc.body {
            self.block(block);
        }
        for section in &doc.sections {
            for set in [&section.headers, &section.footers] {
                for story in [&set.default, &set.even, &set.first].into_iter().flatten() {
                    if story.len() > 1 {
                        self.uncertain.insert(Category::HeadersFooters);
                    }
                    for block in story {
                        self.block(block);
                    }
                }
            }
        }
        for note in doc.footnotes.iter().chain(&doc.endnotes) {
            for block in &note.blocks {
                self.block(block);
            }
        }
        for comment in &doc.comments {
            for block in &comment.blocks {
                self.block(block);
            }
        }
        for category in self.uncertain {
            rec.degraded(category, Location::Document, Reason::Approximated)?;
        }
        Ok(())
    }

    fn block(&mut self, b: &Block) {
        match b {
            Block::Paragraph(p) => self.paragraph(p),
            Block::Table(_) => {
                self.uncertain.insert(Category::Tables);
            },
        }
    }

    fn paragraph(&mut self, p: &Paragraph) {
        let mut width = 0usize;
        let indents =
            p.props
                .indent_left
                .unwrap_or(0)
                .max(0)
                .saturating_add(p.props.indent_right.unwrap_or(0).max(0)) as usize;
        let mut depth = 0usize;
        for i in &p.inlines {
            match i {
                Inline::Text { text, props } => {
                    // Reserve one em per glyph when we cannot establish
                    // renderer-specific line wrapping from the source.
                    let em = usize::from(props.size.unwrap_or(self.type_size)) * 10;
                    width = width.saturating_add(em.saturating_mul(text.chars().count()));
                    if text
                        .chars()
                        .any(|v| !(v <= '\u{024f}' || matches!(v, '\u{2000}'..='\u{206f}')))
                    {
                        self.uncertain.insert(Category::Fonts);
                    }
                },
                Inline::FieldBegin(_) => {
                    depth += 1;
                    if depth > 1 {
                        self.uncertain.insert(Category::Fields);
                    }
                },
                Inline::FieldCode { code, .. } => {
                    if !matches!(
                        code.split_whitespace().next(),
                        Some(
                            "REF"
                                | "PAGEREF"
                                | "PAGE"
                                | "NUMPAGES"
                                | "AUTHOR"
                                | "USERNAME"
                                | "TITLE"
                                | "HYPERLINK"
                        )
                    ) {
                        self.uncertain.insert(Category::Fields);
                    }
                },
                Inline::FieldSeparator(_)
                | Inline::BookmarkStart { .. }
                | Inline::BookmarkEnd { .. }
                | Inline::CommentStart { .. }
                | Inline::CommentEnd { .. }
                | Inline::CommentReference { .. }
                | Inline::Picture(_)
                | Inline::Break {
                    kind: super::model::BreakKind::Line | super::model::BreakKind::Page,
                    ..
                } => {},
                Inline::FieldEnd(_) => depth = depth.saturating_sub(1),
                Inline::Equation { .. } => {
                    self.uncertain.insert(Category::Equations);
                },
                Inline::NoteReference { .. } | Inline::NoteMark { .. } => {
                    self.uncertain.insert(Category::FootnotesEndnotes);
                },
                _ => {
                    self.uncertain.insert(Category::ParagraphFormatting);
                },
            }
        }
        if width.saturating_add(indents) > self.line_width || depth != 0 {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
    }
}
