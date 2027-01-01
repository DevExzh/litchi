//! Final check on the serialized Word document. The source reader's
//! vocabulary restricts the input. This pass independently resolves the
//! formatting that survived the write, including the target's own defaults.
use super::cascade::{overlay_paragraph, overlay_run};
use super::model::*;
use super::verified::effective::{paragraph_layer, run_layer};
use crate::report::{Category, Location, Reason, Recorder};
use crate::{Error, FileFormat, Result};

/// Evidence from the source, before any writer-compatible fallback is
/// applied. A round trip of an assumed value cannot establish equivalence.
#[derive(Default)]
pub(super) struct SourceDefaults {
    #[cfg(feature = "odt")]
    pub(super) packaged: bool,
    #[cfg(feature = "odt")]
    pub(super) page_size: bool,
    #[cfg(feature = "odt")]
    pub(super) margins: bool,
    #[cfg(feature = "odt")]
    pub(super) trailing_space: bool,
    #[cfg(feature = "odt")]
    pub(super) direction: bool,
    #[cfg(feature = "odt")]
    pub(super) kerning: bool,
    #[cfg(feature = "rtf")]
    pub(super) implicit_asian_size: bool,
    #[cfg(feature = "rtf")]
    pub(super) unterminated_color: bool,
}

impl SourceDefaults {
    // Application-dependent properties in the admitted source profiles.
    // The RTF profile uses its format defaults for paper, direction and
    // Western text. A font-table entry cannot establish an Asian type size.
    // ODF needs the selected page's dimensions, margins and direction,
    // plus kerning, Western font family, size and language on each paragraph.
    // Check the original marks, before merging Word's document defaults.
    fn verify(&self, source: FileFormat, doc: &Document, rec: &mut Recorder<'_>) -> Result<()> {
        let issue = match source {
            #[cfg(feature = "rtf")]
            FileFormat::Rtf if self.unterminated_color => Some((
                Category::CharacterFormatting,
                Reason::UnterminatedColorEntry,
            )),
            #[cfg(feature = "rtf")]
            FileFormat::Rtf if self.implicit_asian_size => {
                Some((Category::CharacterFormatting, Reason::ImplicitEastAsianSize))
            },
            #[cfg(feature = "odt")]
            FileFormat::Odt => self.odt_issue(doc),
            _ => None,
        };
        if let Some((category, reason)) = issue {
            rec.degraded(category, Location::Document, reason)?;
        } else if doc.sections.iter().any(|s| !sufficient_text_area(&s.props)) {
            rec.degraded(
                Category::Sections,
                Location::Document,
                Reason::InsufficientTextArea,
            )?;
        } else if doc.body.iter().any(implicit_script) {
            rec.degraded(
                Category::CharacterFormatting,
                Location::Document,
                Reason::ImplicitLanguage,
            )?;
        }
        Ok(())
    }

    #[cfg(feature = "odt")]
    fn odt_issue(&self, doc: &Document) -> Option<(Category, Reason)> {
        use Category::{CharacterFormatting, Fonts, ParagraphFormatting, Sections};
        // A package without a kerning declaration can use the legacy
        // unkerned layout even when the same flat XML would kern pairs.
        if self.packaged && !self.kerning {
            return Some((CharacterFormatting, Reason::ImplicitKerning));
        }
        if !self.page_size {
            return Some((Sections, Reason::ImplicitPageSize));
        }
        if self.trailing_space {
            return Some((ParagraphFormatting, Reason::OutputNotEquivalent));
        }
        if !self.margins {
            return Some((Sections, Reason::ImplicitPageMargins));
        }
        if !self.direction {
            return Some((Sections, Reason::ImplicitWritingDirection));
        }
        if !self.kerning {
            return Some((CharacterFormatting, Reason::ImplicitKerning));
        }
        for block in &doc.body {
            let Block::Paragraph(p) = block else {
                return Some((Category::Tables, Reason::OutputNotEquivalent));
            };
            if p.mark.fonts.ascii.is_none() {
                return Some((Fonts, Reason::ImplicitFontFamily));
            }
            if p.mark.size.is_none() {
                return Some((CharacterFormatting, Reason::ImplicitFontSize));
            }
            if p.mark.language.latin.is_none() {
                return Some((CharacterFormatting, Reason::ImplicitLanguage));
            }
            // A right-to-left application can still select a different
            // alignment when the source states only the page direction.
            if p.props.bidi.is_none() {
                return Some((ParagraphFormatting, Reason::ImplicitWritingDirection));
            }
            if p.props.alignment.is_none() {
                return Some((ParagraphFormatting, Reason::ImplicitParagraphAlignment));
            }
        }
        None
    }
}

type Check<T> = std::result::Result<T, Category>;

// Even when each measurement round-trips exactly, consumers can clamp
// nearly empty pages differently. Require an inch in both dimensions in
// the resolved single-section layout. Subtract each margin separately so
// oversized or overlapping margins cannot wrap into a usable extent.
fn sufficient_text_area(props: &SectionProps) -> bool {
    const ONE_INCH: u32 = 1440;
    let width = props
        .page_width
        .saturating_sub(props.margin_left)
        .saturating_sub(props.margin_right)
        .saturating_sub(props.gutter);
    let height = props
        .page_height
        .saturating_sub(props.margin_top.unsigned_abs())
        .saturating_sub(props.margin_bottom.unsigned_abs());
    width >= ONE_INCH && height >= ONE_INCH
}

// A paragraph without a strong letter can select the UI locale's Asian
// or complex-script formatting. Neither source profile currently admits a
// complete set of explicit font, size and language for both scripts.
fn implicit_script(block: &Block) -> bool {
    match block {
        Block::Paragraph(p) => !p.inlines.iter().any(|item| {
            // Field instructions, deleted text and other invisible content
            // cannot determine the script of the rendered paragraph.
            matches!(item, Inline::Text { text, props }
                if props.hidden != Some(true)
                && !props.revision.as_ref().is_some_and(|r| r.kind == RevisionKind::Deleted)
                && text.chars().any(strong_letter))
        }),
        Block::Table(table) => table.rows.iter().any(|row| {
            row.cells
                .iter()
                .any(|cell| cell.blocks.iter().any(implicit_script))
        }),
    }
}

// Latin, Greek and Cyrillic letters within verified::supported_text.
// The Greek block also contains Coptic letters and a common numeral
// sign. Combining marks, numbers and symbols do not establish a script.
fn strong_letter(c: char) -> bool {
    c.is_ascii_alphabetic()
        || (matches!(c, '\u{aa}' | '\u{ba}' | '\u{c0}'..='\u{24f}'
            | '\u{370}'..='\u{373}' | '\u{376}'..='\u{3e1}'
            | '\u{3f0}'..='\u{481}' | '\u{48a}'..='\u{52f}')
            && c.is_alphabetic())
}

pub(super) fn verify(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    output: &[u8],
    rec: &mut Recorder<'_>,
) -> Result<()> {
    // Keep separate counts for verification. The source and writer have
    // already been charged to the conversion report. Rebuilding the small,
    // admitted source avoids retaining a second copy through serialization.
    let mut check = Recorder::new(rec.options());
    let original = match source {
        #[cfg(feature = "rtf")]
        FileFormat::Rtf => super::rtf::read::read_model(input, target, &mut check, true),
        #[cfg(feature = "odt")]
        FileFormat::Odt => super::odt::read::read_model(input, target, &mut check),
        _ => return Err(Error::not_implemented(source, target)),
    };
    let (expected, defaults) = match original {
        Ok(value) => value,
        Err(Error::LossRefused { finding }) => return mismatch(rec, finding.category),
        Err(e) => return Err(e),
    };
    let actual = match reopen(output, source, target, &mut check) {
        Ok(value) => value,
        Err(Error::LossRefused { finding }) => return mismatch(rec, finding.category),
        Err(e) => return Err(e),
    };
    defaults.verify(source, &expected.0, rec)?;
    if let Err(category) = compare(expected, source, actual, target) {
        mismatch(rec, category)?;
    }
    Ok(())
}

fn mismatch(rec: &mut Recorder<'_>, category: Category) -> Result<()> {
    rec.degraded(category, Location::Document, Reason::OutputNotEquivalent)
}

fn reopen(
    output: &[u8],
    source: FileFormat,
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<Composition> {
    match target {
        FileFormat::Docx => {
            let package = litchi_docx::Package::from_bytes_with_options(
                output,
                super::docx_open_options(rec.options())?,
            )
            .map_err(|e| Error::read(target, e))?;
            let (doc, mut resources) = super::read_docx(&package, rec)?;
            resources.font_faces = package
                .fonts()
                .map_err(|e| Error::read(target, e))?
                .unwrap_or_default();
            Ok((doc, resources))
        },
        FileFormat::Doc => {
            let package = litchi_doc::Package::from_bytes_with_options(
                output,
                super::doc_open_options(rec.options())?,
            )
            .map_err(|e| Error::read(target, e))?;
            let (mut doc, resources) = super::read_doc(&package, rec)?;
            if !doc.body.iter().any(|b| matches!(b, Block::Table(_)))
                && explicit_widows(output, &package.document(), &mut doc.body).is_none()
            {
                mismatch(rec, Category::ParagraphFormatting)?;
            }
            Ok((doc, resources))
        },
        _ => Err(Error::not_implemented(source, target)),
    }
}

// The normal binary reader factors PAP properties against the base style,
// which can hide an explicit false. Inspect the written paragraph runs to
// distinguish sprmPFWidowControl from absence (enabled by MS-DOC 2.6.2).
// Our admitted documents have only the main story and plain built-in styles.
fn explicit_widows(bytes: &[u8], doc: &litchi_doc::Document, body: &mut [Block]) -> Option<()> {
    const PLCF_BTE_PAPX: usize = 13;
    const WIDOW_CONTROL: u16 = 0x2431;
    let fib = doc.fib();
    let table_name = if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let table = litchi_doc::raw::Reader::from_bytes(bytes)
        .ok()?
        .into_ole_file()
        .open_stream(&[table_name])
        .ok()?;
    let (offset, len) = fib.get_table_pointer(PLCF_BTE_PAPX)?;
    let plc = table.get(offset as usize..offset.checked_add(len)? as usize)?;
    let records = plc.len().checked_sub(4)?;
    if !records.is_multiple_of(8) {
        return None;
    }
    let mut blocks = body.iter_mut();
    for chunk in plc.get(records / 2 + 4..)?.chunks_exact(4) {
        let page = u32::from_le_bytes(chunk.try_into().ok()?) as usize;
        let offset = page.checked_mul(512)?;
        let data = doc.word_document().get(offset..offset.checked_add(512)?)?;
        let fkp =
            litchi_doc::parts::fkp::PapxFkp::parse(data, doc.data_stream().unwrap_or_default())?;
        for i in 0..fkp.count() {
            let run = fkp.entry(i)?;
            let Block::Paragraph(p) = blocks.next()? else {
                return None;
            };
            let mut enabled = true;
            for sprm in litchi_doc::sprm::parse_sprms(run.grpprl.get(2..)?).ok()? {
                if sprm.opcode == WIDOW_CONTROL {
                    enabled = match sprm.operand.as_slice() {
                        [0] => false,
                        [1] => true,
                        _ => return None,
                    };
                }
            }
            p.props.widow_control = Some(enabled);
        }
    }
    blocks.next().is_none().then_some(())
}

fn compare(
    mut a: Composition,
    source: FileFormat,
    mut b: Composition,
    target: FileFormat,
) -> Check<()> {
    let left = resolve(&mut a.0, source)?;
    let right = resolve(&mut b.0, target)?;
    if left != right {
        return Err(Category::ParagraphFormatting);
    }
    let ((a, source_resources), (b, target_resources)) = (a, b);
    if a.metadata != b.metadata {
        return Err(Category::Metadata);
    }
    if a.settings != b.settings {
        return Err(Category::Settings);
    }
    if a.sections != b.sections {
        return Err(Category::Sections);
    }
    if a.numbering != b.numbering {
        return Err(Category::Numbering);
    }
    if a.images != b.images
        || source_resources.picture_crops != target_resources.picture_crops
            && (target != FileFormat::Doc
                || (0..a.images.len()).any(|index| {
                    let (left, x) = source_resources.picture_crops.resolve(index);
                    let (right, y) = target_resources.picture_crops.resolve(index);
                    left != right || super::bridge::doc_crop(x) != super::bridge::doc_crop(y)
                }))
        || source_resources.picture_titles != target_resources.picture_titles
    {
        return Err(Category::Images);
    }
    if source_resources.latent_styles.is_some() || target_resources.latent_styles.is_some() {
        return Err(Category::Styles);
    }
    if source_resources.font_faces != target_resources.font_faces {
        return Err(Category::Fonts);
    }
    if a.body.len() != b.body.len() {
        return Err(Category::ParagraphFormatting);
    }
    for (left, right) in a.body.iter().zip(&b.body) {
        match (left, right) {
            (Block::Paragraph(x), Block::Paragraph(y)) => {
                if x.props != y.props || x.mark != y.mark {
                    return Err(Category::ParagraphFormatting);
                }
                if x.inlines != y.inlines {
                    return Err(Category::CharacterFormatting);
                }
            },
            (Block::Table(x), Block::Table(y)) if x == y => {},
            _ => return Err(Category::Tables),
        }
    }
    Ok(())
}

fn check_styles(d: &Document) -> Check<()> {
    // Binary Word creates Normal and Default Paragraph Font even for
    // unstyled text. Only empty roots can be elided. The source readers
    // already expand direct automatic styles and reject named hierarchies.
    for style in &d.styles {
        if !style.is_default
            || !matches!(
                (style.kind, style.builtin),
                (StyleKind::Paragraph, Some(BuiltinStyle::Normal))
                    | (
                        StyleKind::Character,
                        Some(BuiltinStyle::DefaultParagraphFont)
                    )
            )
            || style.based_on.is_some()
            || style.next.is_some()
            || style.linked.is_some()
            || style.table.is_some()
            || style.run != RunProps::default()
            || style.paragraph != ParaProps::default()
            || style.hidden
            || style.locked
            || style.quick_format
            || style.semi_hidden
            || style.unhide_when_used
            || style.priority.is_some()
        {
            return Err(Category::Styles);
        }
    }
    Ok(())
}

struct Cascade<'a> {
    format: FileFormat,
    defaults: &'a Defaults,
    styles: &'a [Style],
    numbering: &'a Numbering,
}

impl Cascade<'_> {
    fn run(&self, direct: &mut RunProps) -> Check<()> {
        let mut effective = self.defaults.run.clone();
        if let Some(i) = direct.style
            && !self
                .styles
                .get(i)
                .is_some_and(|s| s.kind == StyleKind::Character)
        {
            return Err(Category::Styles);
        }
        direct.style = None;
        if !run_layer(direct) {
            return Err(Category::CharacterFormatting);
        }
        overlay_run(&mut effective, direct);
        let neutral = RunProps {
            bold: Some(false),
            italic: Some(false),
            underline: Some(Underline::None),
            strike: Some(false),
            double_strike: Some(false),
            caps: Some(false),
            small_caps: Some(false),
            hidden: Some(false),
            outline: Some(false),
            color: Some(None),
            size: Some(24),
            fonts: Fonts {
                ascii: Some("Times New Roman".into()),
                high_ansi: Some("Times New Roman".into()),
                ..Default::default()
            },
            ..Default::default()
        };
        *direct = effective.minus(&neutral);
        Ok(())
    }

    fn paragraph(&self, p: &mut Paragraph, cell: bool) -> Check<bool> {
        let direct = &mut p.props;
        if let Some(i) = direct.style
            && !self
                .styles
                .get(i)
                .is_some_and(|s| s.kind == StyleKind::Paragraph)
        {
            return Err(Category::Styles);
        }
        direct.style = None;
        if !paragraph_layer(direct) {
            return Err(Category::ParagraphFormatting);
        }
        let mut props = self.defaults.paragraph.clone();
        if let Some(reference) = direct.numbering {
            let instance = reference
                .instance
                .and_then(|i| self.numbering.instances.get(i))
                .ok_or(Category::Numbering)?;
            let level = self
                .numbering
                .definitions
                .get(instance.definition)
                .and_then(|d| d.levels.get(usize::from(reference.level)))
                .ok_or(Category::Numbering)?;
            if cell || !paragraph_layer(&level.paragraph) || !run_layer(&level.run) {
                return Err(Category::Numbering);
            }
            overlay_paragraph(&mut props, &level.paragraph);
            // The DOC list writer requires the hanging indent on the
            // paragraph as well. A level definition alone does not place
            // continuation lines.
            if self.format == FileFormat::Doc
                && (direct.indent_left != level.paragraph.indent_left
                    || direct.indent_first_line != level.paragraph.indent_first_line)
            {
                return Err(Category::Numbering);
            }
        }
        overlay_paragraph(&mut props, direct);
        let implicit_widows = matches!(self.format, FileFormat::Doc | FileFormat::Docx);
        props.widow_control.get_or_insert(implicit_widows);
        let neutral = ParaProps {
            alignment: Some(Alignment::Left),
            indent_left: Some(0),
            indent_right: Some(0),
            indent_first_line: Some(0),
            space_before: Some(0),
            space_after: Some(0),
            keep_lines: Some(false),
            keep_next: Some(false),
            page_break_before: Some(false),
            bidi: Some(false),
            ..Default::default()
        };
        *direct = props.minus(&neutral);
        self.run(&mut p.mark)?;
        let mut tabs = false;
        let mut boundary = true;
        for item in &mut p.inlines {
            match item {
                Inline::Text { text, props } => {
                    if !text.is_empty() {
                        if text.contains("  ") || (boundary && text.starts_with(' ')) {
                            return Err(Category::Text);
                        }
                        boundary = text.ends_with(' ');
                    }
                    self.run(props)?;
                },
                Inline::Tab(props) => {
                    tabs = true;
                    boundary = false;
                    self.run(props)?;
                },
                Inline::Break { props, .. } => {
                    boundary = false;
                    self.run(props)?;
                },
                Inline::Picture(pic) => {
                    self.run(&mut pic.props)?;
                },
                Inline::FieldBegin(r) | Inline::FieldEnd(r) | Inline::FieldSeparator(r) => {
                    self.run(r)?
                },
                Inline::FieldCode { code, props } => {
                    *code = code.trim().to_owned();
                    self.run(props)?;
                },
                Inline::BookmarkStart { .. } | Inline::BookmarkEnd { .. } => {},
                _ => return Err(Category::Other),
            }
        }
        if boundary && matches!(p.inlines.last(), Some(Inline::Text { .. })) {
            return Err(Category::Text);
        }
        Ok(tabs)
    }
}

fn resolve(doc: &mut Document, format: FileFormat) -> Check<Option<u16>> {
    if doc.vba_project.is_some()
        || doc.custom_props.is_some()
        || !doc.comments.is_empty()
        || !doc.footnotes.is_empty()
        || !doc.endnotes.is_empty()
    {
        return Err(Category::Other);
    }
    if doc.sections.len() != 1
        || doc.sections.iter().any(|s| {
            s.headers != HeaderFooterSet::default() || s.footers != HeaderFooterSet::default()
        })
    {
        return Err(Category::Sections);
    }
    check_styles(doc)?;
    if format == FileFormat::Doc {
        // Transport properties generated by our binary writer.
        if doc.metadata.application.as_deref() == Some("litchi") {
            doc.metadata.application = None;
        }
        if doc.metadata.codepage == Some(1252) {
            doc.metadata.codepage = None;
        }
        if doc.defaults.run.fonts.east_asia.as_deref() == Some("Times New Roman") {
            doc.defaults.run.fonts.east_asia = None;
        }
    }
    if !run_layer(&doc.defaults.run) || !paragraph_layer(&doc.defaults.paragraph) {
        return Err(Category::Styles);
    }
    let cascade = Cascade {
        format,
        defaults: &doc.defaults,
        styles: &doc.styles,
        numbering: &doc.numbering,
    };
    let mut tabs = false;
    for block in &mut doc.body {
        match block {
            Block::Paragraph(p) => tabs |= cascade.paragraph(p, false)?,
            Block::Table(t) => {
                for row in &mut t.rows {
                    for c in &mut row.cells {
                        for child in &mut c.blocks {
                            let Block::Paragraph(p) = child else {
                                return Err(Category::Tables);
                            };
                            tabs |= cascade.paragraph(p, true)?;
                        }
                    }
                }
            },
        }
    }
    // A list label inherits the same document character defaults. The
    // entire level, text, suffix and instance are also compared.
    let no_lists = Numbering::default();
    let labels = Cascade {
        format,
        defaults: &doc.defaults,
        styles: &doc.styles,
        numbering: &no_lists,
    };
    for definition in &mut doc.numbering.definitions {
        for level in &mut definition.levels {
            if !paragraph_layer(&level.paragraph) {
                return Err(Category::Numbering);
            }
            labels.run(&mut level.run)?;
        }
    }
    let stop = doc.settings.default_tab_stop.take().filter(|n| *n > 0);
    if tabs {
        match (stop, format) {
            (Some(value), _) => Ok(Some(value)),
            (None, FileFormat::Doc) => Err(Category::ParagraphFormatting),
            (None, FileFormat::Odt) => Ok(Some(709)),
            (None, _) => Ok(Some(720)),
        }
    } else {
        // Without a tab the default distance of a new document and no
        // distance at all look the same.
        Ok(stop.filter(|n| *n != 720))
    }
}

#[cfg(all(test, feature = "rtf"))]
mod tests {
    use super::*;
    use crate::{OnLoss, Options, convert};

    #[test]
    fn only_letters_in_the_verified_scripts_establish_the_paragraph_script() {
        assert!("AÉŁΩЖԯ".chars().all(strong_letter));
        // Common signs, Coptic in the Greek block and combining Cyrillic
        // marks are not strong letters in one of the supported scripts.
        assert!(!"€–—“”•†123µʹϢ\u{0483}".chars().any(strong_letter));
    }

    #[test]
    fn altered_target_bytes_are_rejected_even_if_the_visible_text_is_equal() {
        let options = Options::new().verify_output(false).on_loss(OnLoss::Fail);
        for target in [FileFormat::Docx, FileFormat::Doc] {
            let source = br"{\rtf1\ansi Amount}";
            let output = convert(source, target, &options).unwrap();
            verify(
                FileFormat::Rtf,
                target,
                source,
                &output.output,
                &mut Recorder::new(&options),
            )
            .unwrap();
            for other in [
                br"{\rtf1\ansi\qr Amount}".as_slice(),
                br"{\rtf1\ansi\margl2160 Amount}",
                br"{\rtf1\ansi {\b Amount}}",
                br"{\rtf1\ansi {\colortbl;\red255\green255\blue255;}{\cf1 Amount}}",
            ] {
                let different = convert(other, target, &Options::new()).unwrap();
                assert!(
                    matches!(
                        verify(
                            FileFormat::Rtf,
                            target,
                            source,
                            &different.output,
                            &mut Recorder::new(&options)
                        ),
                        Err(Error::LossRefused { .. })
                    ),
                    "{target:?} {other:?}"
                );
            }
        }
    }

    #[test]
    fn a_new_unrecognized_property_cannot_pass_on_structural_equality() {
        let mut d = Document::default();
        d.sections.push(Section {
            end: 1,
            props: Default::default(),
            headers: Default::default(),
            footers: Default::default(),
        });
        let mut p = Paragraph::default();
        p.props.contextual_spacing = Some(true);
        d.body.push(Block::Paragraph(p));
        let m = (d, CompositionResources::default());
        assert_eq!(
            compare(m.clone(), FileFormat::Rtf, m, FileFormat::Docx),
            Err(Category::ParagraphFormatting)
        );
    }
}
