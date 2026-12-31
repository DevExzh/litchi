//! Emit the RTF resource tables before the stories that reference them.

use crate::convert::{LimitedOutput, write_limited};
use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::word::cascade::Cascade;
use crate::word::direction::is_complex;
use crate::word::highlight;
use crate::word::loss::Ledger;
use crate::word::{inline_props, model::*};
use litchi_core::{FileFormat, RGBColor};
use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::io::Write;
use std::ops::RangeInclusive;

macro_rules! put {
    ($w:expr,$($arg:tt)*)=>{$w.print(format_args!($($arg)*))?}
}
mod formatting;
mod math;
mod note_symbols;
mod styles;
mod tables;

fn io_error(e: std::io::Error) -> Error {
    Error::write(FileFormat::Rtf, litchi_core::Error::Io(e))
}

pub(in crate::word) fn write(
    doc: &Document,
    extra: &CompositionResources,
    rec: &mut Recorder<'_>,
) -> Result<Vec<u8>> {
    let bytes = write_limited(
        rec.options(),
        |out| Writer::new(doc, extra, rec, out).document(),
        |e| e,
    )?;
    let reopened = super::open(&bytes, rec.options()).map_err(|e| match e {
        Error::Read { source, .. } => Error::Write {
            format: FileFormat::Rtf,
            source,
        },
        e => e,
    })?;
    if rec.options().verify_output {
        let options = rec.options().clone().on_loss(crate::OnLoss::Degrade);
        let other = super::read::lower(&reopened, &mut Recorder::new(&options), FileFormat::Rtf)?;
        for (story, expected, read) in [
            (Story::Footnote, &doc.footnotes, &other.0.footnotes),
            (Story::Endnote, &doc.endnotes, &other.0.endnotes),
        ] {
            for (index, (source, target)) in expected.iter().zip(read).enumerate() {
                if !note_symbols::retained(source, target) {
                    rec.degraded(
                        Category::CharacterFormatting,
                        Location::Note { story, index },
                        Reason::OutputNotEquivalent,
                    )?;
                }
            }
        }
        for s in [
            Story::Main,
            Story::Footnote,
            Story::Endnote,
            Story::Comment,
            Story::Header,
            Story::Footer,
        ] {
            let story = |d: &Document| {
                if matches!(s, Story::Header | Story::Footer) {
                    crate::word::compose_header_footer_content_as(d, s, crate::word::Form::Written)
                } else if matches!(s, Story::Footnote | Story::Endnote) {
                    // RTF emits both literal CR and LF as a line break. The
                    // reopened story uses one CR per break, even in a pair.
                    let text = crate::word::compose_story_content(d, s);
                    if text.contains('\n') {
                        text.replace('\n', "\r")
                    } else {
                        text
                    }
                } else {
                    crate::word::compose_story_content_as(d, s, crate::word::Form::Written)
                }
            };
            crate::word::record_written_loss(s, &story(doc), &story(&other.0), rec)?;
        }
    }
    Ok(bytes)
}

// Solid shading uses the pattern colour. A clear pattern shows the fill.
fn background(shading: Shading) -> Option<RGBColor> {
    match shading.pattern {
        ShadingPattern::NIL => None,
        ShadingPattern(1) => shading.color,
        _ => shading.fill,
    }
}

const fn edges(borders: &TableBorders) -> [Option<Border>; 6] {
    [
        borders.top,
        borders.left,
        borders.bottom,
        borders.right,
        borders.inside_horizontal,
        borders.inside_vertical,
    ]
}

#[derive(Default)]
struct Resources {
    fonts: BTreeMap<String, usize>,
    colors: BTreeMap<[u8; 3], usize>,
    authors: BTreeMap<String, usize>,
    author_bytes: usize,
    bookmarks: HashMap<u32, String>,
    ranged: HashSet<usize>,
    referenced: HashSet<usize>,
}
impl Resources {
    fn run(&mut self, p: &RunProps) {
        for font in [
            &p.fonts.ascii,
            &p.fonts.high_ansi,
            &p.fonts.east_asia,
            &p.fonts.complex_script,
        ]
        .into_iter()
        .flatten()
        {
            let i = self.fonts.len();
            self.fonts.entry(font.clone()).or_insert(i);
        }
        for color in [
            p.color.flatten(),
            p.underline_color,
            p.border.and_then(|border| border.color),
            p.highlight.and_then(highlight::color),
        ]
        .into_iter()
        .flatten()
        {
            self.color(color);
        }
        self.shading(p.shading);
        if let Some(r) = &p.revision {
            self.register_author(&r.author);
        }
    }
    fn color(&mut self, c: RGBColor) {
        let i = self.colors.len() + 1;
        self.colors.entry([c.r, c.g, c.b]).or_insert(i);
    }
    fn paragraph(&mut self, p: &ParaProps) {
        self.shading(p.shading);
        let lines = &p.borders;
        self.borders([
            lines.top,
            lines.left,
            lines.bottom,
            lines.right,
            lines.between,
            lines.bar,
        ]);
    }
    fn shading(&mut self, shading: Option<Shading>) {
        let Some(shading) = shading else { return };
        for color in [shading.color, shading.fill].into_iter().flatten() {
            self.color(color);
        }
    }
    fn borders(&mut self, borders: [Option<Border>; 6]) {
        for border in borders {
            if let Some(color) = border.and_then(|border| border.color) {
                self.color(color);
            }
        }
    }
    fn table(&mut self, props: &TableProps) {
        self.borders(edges(&props.borders));
        self.shading(props.shading);
    }
    fn blocks(&mut self, blocks: &[Block], note: bool, limits: &litchi_equation::Limits) {
        for b in blocks {
            match b {
                Block::Paragraph(p) => {
                    self.paragraph(&p.props);
                    self.run(&p.mark);
                    for i in &p.inlines {
                        if let Some(p) = inline_props(i) {
                            self.run(p);
                        }
                        match i {
                            // The palette must precede all stories. Only a
                            // coloured equation needs a palette pass.
                            Inline::Equation { latex, .. } if latex.contains("color") => {
                                let _ =
                                    crate::rtf_equation::encode(latex, false, limits, &mut |c| {
                                        self.color(c);
                                        self.color_id(c).try_into().ok()
                                    });
                            },
                            Inline::Symbol { font, .. } if note => {
                                let index = self.fonts.len();
                                self.fonts.entry(font.clone()).or_insert(index);
                            },
                            Inline::BookmarkStart { id, name } => {
                                self.bookmarks.insert(*id, name.clone());
                            },
                            Inline::CommentReference { index, .. }
                                if !crate::word::revision::deleted(i) =>
                            {
                                self.referenced.insert(*index);
                            },
                            Inline::CommentStart { index } => {
                                self.ranged.insert(*index);
                            },
                            _ => {},
                        }
                    }
                },
                Block::Table(t) => {
                    self.table(&t.props);
                    for row in &t.rows {
                        for c in &row.cells {
                            self.borders(edges(&c.props.borders));
                            self.shading(c.props.shading);
                            self.blocks(&c.blocks, note, limits);
                        }
                    }
                },
            }
        }
    }
    fn collect(
        d: &Document,
        extra: &CompositionResources,
        limits: &litchi_equation::Limits,
    ) -> Self {
        let mut r = Self::default();
        // Text without a font takes font 0: Word's default for a document
        // that names none.
        if d.defaults.run.fonts.ascii.is_none() {
            r.fonts.insert("Times New Roman".to_owned(), 0);
        }
        r.run(&d.defaults.run);
        r.paragraph(&d.defaults.paragraph);
        for font in extra.font_faces.iter() {
            let index = r.fonts.len();
            r.fonts.entry(font.name().to_owned()).or_insert(index);
        }
        for s in &d.styles {
            r.run(&s.run);
            r.paragraph(&s.paragraph);
            if let Some(table) = &s.table {
                r.table(table);
            }
        }
        for l in &d.numbering.definitions {
            for level in &l.levels {
                r.run(&level.run);
                r.paragraph(&level.paragraph);
            }
        }
        r.blocks(&d.body, false, limits);
        for n in d.footnotes.iter().chain(&d.endnotes) {
            r.blocks(&n.blocks, true, limits);
        }
        for c in &d.comments {
            r.blocks(&c.blocks, false, limits);
        }
        for s in &d.sections {
            for set in [&s.headers, &s.footers] {
                for b in [&set.default, &set.even, &set.first].into_iter().flatten() {
                    r.blocks(b, false, limits);
                }
            }
        }
        // A range can precede its reference by several paragraphs. Only
        // publish the endpoints if the annotation will also be written.
        r.ranged.retain(|index| r.referenced.contains(index));
        r
    }
    fn color_id(&self, c: RGBColor) -> usize {
        self.colors.get(&[c.r, c.g, c.b]).copied().unwrap_or(0)
    }
}

struct Writer<'a, 'r, 'o> {
    doc: &'a Document,
    extra: &'a CompositionResources,
    rec: &'r mut Recorder<'o>,
    out: &'r mut LimitedOutput,
    /// The formatting controls to write next.
    controls: String,
    res: Resources,
    cascade: Cascade<'a>,
    lost: Ledger,
    fields: Vec<bool>,
    comments: HashSet<usize>,
    notes: BTreeSet<(bool, usize)>,
    story: Story,
    /// The style of the current paragraph, and whether its text is complex.
    paragraph: (Option<usize>, bool),
}
impl<'a, 'r, 'o> Writer<'a, 'r, 'o> {
    fn new(
        doc: &'a Document,
        extra: &'a CompositionResources,
        rec: &'r mut Recorder<'o>,
        out: &'r mut LimitedOutput,
    ) -> Self {
        let res = Resources::collect(doc, extra, &rec.options().equation_limits);
        Self {
            doc,
            extra,
            rec,
            out,
            controls: String::new(),
            res,
            cascade: Cascade::new(doc),
            lost: Ledger::default(),
            fields: Vec::new(),
            comments: HashSet::new(),
            notes: BTreeSet::new(),
            story: Story::Main,
            paragraph: (None, false),
        }
    }
    fn loss(&mut self, c: Category) -> Result<()> {
        self.rec
            .degraded(c, Location::Document, Reason::NotYetSupported)
    }
    // These are out of line because they have many callers.
    #[inline(never)]
    fn raw(&mut self, s: &str) -> Result<()> {
        self.out.write_all(s.as_bytes()).map_err(io_error)
    }
    #[inline(never)]
    fn print(&mut self, text: std::fmt::Arguments<'_>) -> Result<()> {
        self.out.write_fmt(text).map_err(io_error)
    }
    /// Adds to the formatting controls.
    #[inline(never)]
    fn put(&mut self, s: &str) {
        self.controls.push_str(s);
    }
    /// Adds a control and its number to the formatting controls.
    fn number(&mut self, name: &str, value: impl TryInto<i64>) {
        self.put_number(name, value.try_into().unwrap_or(0));
    }
    #[inline(never)]
    fn put_number(&mut self, name: &str, value: i64) {
        // Writing to a string does not fail.
        let _ = std::fmt::Write::write_fmt(&mut self.controls, format_args!("{name}{value}"));
    }
    /// Adds the controls that have a number within the limits of RTF, and
    /// notes the others by their name.
    #[inline(never)]
    fn put_numbers(
        &mut self,
        category: Category,
        limits: RangeInclusive<i32>,
        controls: &[(&str, Option<i32>, &'static str)],
    ) {
        for &(control, value, name) in controls {
            if let Some(value) = value
                && self.lost.holds(category, name, value, limits.clone())
            {
                self.put_number(control, value.into());
            }
        }
    }
    /// Writes the formatting controls.
    #[inline(never)]
    fn flush(&mut self) -> Result<()> {
        let written = self
            .out
            .write_all(self.controls.as_bytes())
            .map_err(io_error);
        self.controls.clear();
        written
    }
    fn text(&mut self, s: &str) -> Result<()> {
        let mut at = 0;
        for (i, c) in s.char_indices() {
            if (' '..='~').contains(&c) && !matches!(c, '{' | '}' | '\\') {
                continue;
            }
            self.raw(&s[at..i])?;
            match c {
                '{' | '}' | '\\' => put!(self, "\\{c}"),
                '\t' => self.raw("\\tab ")?,
                '\n' | '\r' => self.raw("\\line ")?,
                _ => {
                    for u in c.encode_utf16(&mut [0; 2]) {
                        put!(self, "\\u{}?", *u as i16);
                    }
                },
            }
            at = i + c.len_utf8();
        }
        self.raw(&s[at..])
    }

    fn document(&mut self) -> Result<()> {
        self.raw("{\\rtf1\\ansi\\ansicpg1252\\uc1")?;
        if !self.res.fonts.is_empty() {
            self.raw("\\deff0{\\fonttbl")?;
            for (n, i) in self.res.fonts.clone() {
                use litchi_docx::font::{Family, Pitch};
                let face = self.extra.font_faces.iter().find(|face| face.name() == n);
                let family = match face.and_then(|face| face.family()) {
                    Some(Family::Roman) => "froman",
                    Some(Family::Swiss) => "fswiss",
                    Some(Family::Modern) => "fmodern",
                    Some(Family::Script) => "fscript",
                    Some(Family::Decorative) => "fdecor",
                    _ => "fnil",
                };
                put!(self, "{{\\f{i}\\{family}");
                match face.and_then(|f| f.pitch()) {
                    Some(Pitch::Fixed) => self.raw("\\fprq1")?,
                    Some(Pitch::Variable) => self.raw("\\fprq2")?,
                    _ => {},
                }
                self.raw(" ")?;
                self.name(&n)?;
                self.raw(";}")?;
            }
            self.raw("}")?;
        }
        if !self.res.colors.is_empty() {
            self.raw("{\\colortbl;")?;
            let mut colors: Vec<_> = self.res.colors.iter().map(|(&c, &i)| (i, c)).collect();
            colors.sort_unstable();
            for (_, [r, g, b]) in colors {
                put!(self, "\\red{r}\\green{g}\\blue{b};");
            }
            self.raw("}")?;
        }
        if !self.res.authors.is_empty() {
            self.raw("{\\*\\revtbl")?;
            let mut authors: Vec<_> = self.res.authors.clone().into_iter().collect();
            authors.sort_by_key(|a| a.1);
            for (author, _) in authors {
                self.raw("{")?;
                self.name(&author)?;
                self.raw(";}")?;
            }
            self.raw("}")?;
        }
        self.styles()?;
        self.lists()?;
        let doc = self.doc;
        let m = &doc.metadata;
        self.raw("{\\info")?;
        for (key, value) in [
            ("title", &m.title),
            ("author", &m.author),
            ("subject", &m.subject),
            ("comment", &m.description),
            ("operator", &m.last_modified_by),
            ("category", &m.category),
            ("company", &m.company),
            ("manager", &m.manager),
            ("hlinkbase", &m.hyperlink_base),
        ] {
            if let Some(v) = value {
                put!(self, "{{\\{key} ");
                self.text(v)?;
                self.raw("}")?;
            }
        }
        for (key, value) in [
            ("version", &m.revision),
            ("vern", &m.version),
            ("id", &m.identifier),
        ] {
            if let Some(value) = value {
                if let Ok(number) = value.parse::<i32>()
                    && number >= 0
                    && number.to_string() == *value
                {
                    put!(self, "{{\\{key}{number}}}");
                } else {
                    self.loss(Category::Metadata)?;
                }
            }
        }
        use litchi_core::metadata::Field;
        for field in [
            Field::Language,
            Field::Template,
            Field::Application,
            Field::ContentStatus,
            Field::ContentType,
            Field::Security,
            Field::Codepage,
        ] {
            if m.is_set(field) {
                self.loss(Category::Metadata)?;
            }
        }
        for (key, v) in [
            ("creatim", m.created),
            ("revtim", m.modified),
            ("printim", m.last_printed),
            ("buptim", m.last_backup),
        ] {
            if let Some(t) = v {
                let clock = t.clock();
                if t.is_utc() || clock.nanosecond != 0 || clock.second == 60 {
                    self.rec.degraded(
                        Category::Metadata,
                        Location::Document,
                        Reason::Approximated,
                    )?;
                }
                let year = clock.year;
                let year = if (0..=9999).contains(&year) {
                    format!("{year:04}")
                } else {
                    format!("{year:+05}")
                };
                put!(
                    self,
                    "{{\\{key}\\yr{year}\\mo{:02}\\dy{:02}\\hr{:02}\\min{:02}\\sec{:02}",
                    clock.month,
                    clock.day,
                    clock.hour,
                    clock.minute,
                    clock.second
                );
                self.raw("}")?;
            }
        }
        for (key, value) in [
            ("edmins", m.editing_time_minutes),
            ("nofpages", m.page_count),
            ("nofwords", m.word_count),
            ("nofchars", m.character_count),
            ("nofcharsws", m.character_count_with_spaces),
        ] {
            if let Some(v) = value {
                if i32::try_from(v).is_ok() {
                    put!(self, "{{\\{key}{v}}}");
                } else {
                    self.loss(Category::Metadata)?;
                }
            }
        }
        if !m.keywords.is_empty() {
            self.raw("{\\keywords ")?;
            let joined = match litchi_core::metadata::keywords::join(&m.keywords) {
                Ok(text) => text,
                Err(_) => {
                    self.loss(Category::Metadata)?;
                    m.keywords.join(", ")
                },
            };
            self.text(&joined)?;
            self.raw("}")?;
        }
        self.raw("}")?;
        // Without an explicit placement Word treats footnotes as endnotes
        // and reverses the meaning of the alternate note flag.
        if !doc.footnotes.is_empty() || !doc.endnotes.is_empty() {
            // Word resets direct footnote mark formatting to its built-in
            // style unless the document declares which note kinds it uses.
            self.raw(if doc.footnotes.is_empty() {
                r"\ftnbj\fet1"
            } else if doc.endnotes.is_empty() {
                r"\ftnbj\fet0"
            } else {
                r"\ftnbj\fet2"
            })?;
        }
        if doc.settings.even_and_odd_headers {
            self.raw("\\facingp")?;
        }
        if doc.settings.track_revisions {
            self.raw("\\revisions")?;
        }
        if let Some(tab) = doc.settings.default_tab_stop {
            put!(self, "\\deftab{tab}");
        }
        if let Some(v) = doc.settings.protection {
            self.raw(match v {
                Protection::Forms => "\\formprot",
                Protection::Comments => "\\annotprot",
                Protection::ReadOnly => "\\readprot",
                Protection::TrackedChanges => "\\revprot",
            })?;
        }
        if doc.custom_props.is_some() {
            self.loss(Category::Metadata)?;
        }
        if doc.vba_project.is_some() {
            self.loss(Category::Macros)?;
        }
        let mut start = 0;
        for (i, s) in doc.sections.iter().enumerate() {
            if i > 0 {
                self.raw("\\sect ")?;
            }
            self.section(s)?;
            let end = s.end.clamp(start, doc.body.len());
            self.blocks(&doc.body[start..end], false)?;
            start = end;
        }
        self.blocks(&doc.body[start..], false)?;
        self.end_fields()?;
        if self.notes.len() != doc.footnotes.len() + doc.endnotes.len() {
            self.loss(Category::FootnotesEndnotes)?;
        }
        if self.comments.len() != doc.comments.len() {
            self.loss(Category::Comments)?;
        }
        self.lost.report(self.rec)?;
        self.raw("}")
    }

    fn name(&mut self, s: &str) -> Result<()> {
        // Semicolon terminates an RTF table name even inside an escaped run.
        let sanitized;
        let name = if s.contains(';') {
            self.loss(Category::Styles)?;
            sanitized = s.replace(';', ",");
            &sanitized
        } else {
            s
        };
        litchi_rtf::write::Writer::new(&mut *self.out)
            .write_table_name(name)
            .map_err(io_error)
    }

    fn lists(&mut self) -> Result<()> {
        if self.doc.numbering.definitions.is_empty() {
            return Ok(());
        }
        self.raw("{\\*\\listtable")?;
        for (i, l) in self.doc.numbering.definitions.iter().enumerate() {
            put!(
                self,
                "{{\\list\\listtemplateid{}",
                l.template.unwrap_or(l.id) as i32
            );
            match l.kind {
                ListKind::Single if l.levels.len() <= 1 => self.raw("\\listsimple1")?,
                ListKind::Single => self.loss(Category::Numbering)?,

                ListKind::HybridMulti => self.raw("\\listhybrid")?,
                ListKind::Multi => {},
            }
            if l.levels.is_empty() {
                self.loss(Category::Numbering)?;
                self.raw(
                    "{\\listlevel\\levelnfc255\\levelstartat1{\\leveltext\\'00;}{\\levelnumbers;}}",
                )?;
            }
            if l.levels.len() > 9 {
                self.loss(Category::Numbering)?;
            }
            for lvl in l.levels.iter().take(9) {
                let align = match lvl.alignment {
                    LevelAlignment::Left => 0,
                    LevelAlignment::Center => 1,
                    LevelAlignment::Right => 2,
                };
                let follow = match lvl.suffix {
                    LevelSuffix::Tab => 0,
                    LevelSuffix::Space => 1,
                    LevelSuffix::Nothing => 2,
                };
                put!(
                    self,
                    "{{\\listlevel\\levelnfc{}\\leveljc{align}\\levelfollow{follow}\\levelstartat{}",
                    lvl.format.0,
                    lvl.start
                );
                if lvl.legal {
                    self.raw("\\levellegal1")?;
                }
                match lvl.restart_after {
                    None => {},
                    Some(0) => self.raw("\\levelnorestart1")?,
                    Some(_) => self.lost.note(Category::Numbering, "list level restart"),
                }
                let mut number = String::new();
                let mut len = 0usize;
                for part in &lvl.text {
                    match part {
                        LevelText::Literal(s) => {
                            number.push_str(s);
                            len += s.encode_utf16().count();
                        },
                        LevelText::Level(v) => {
                            number.push(char::from(*v));
                            len += 1;
                        },
                    }
                }
                if len > 255 {
                    self.loss(Category::Numbering)?;
                    number = "%".into();
                }
                litchi_rtf::write::Writer::new(&mut *self.out)
                    .write_list_level_text(&number, "")
                    .map_err(io_error)?;
                self.para_props(&lvl.paragraph)?;
                self.run_props(&lvl.run)?;
                self.raw("}")?;
            }
            put!(self, "\\listid{}}}", i + 1);
        }
        self.raw("}{\\*\\listoverridetable")?;
        for (i, instance) in self.doc.numbering.instances.iter().enumerate() {
            // An override names no level: it belongs to the level at its
            // place, and there are none, one or nine.
            let mut starts = [None; 9];
            for (level, start) in &instance.start_overrides {
                match starts.get_mut(usize::from(*level)) {
                    Some(slot) => *slot = Some(start),
                    None => self.loss(Category::Numbering)?,
                }
            }
            let count = match starts.iter().rposition(Option::is_some) {
                None => 0,
                Some(0) => 1,
                Some(_) => 9,
            };
            put!(
                self,
                "{{\\listoverride\\listid{}\\listoverridecount{count}",
                instance.definition + 1,
            );
            for start in &starts[..count] {
                self.raw("{\\lfolevel")?;
                if let Some(start) = start {
                    put!(self, "\\listoverridestartat\\levelstartat{start}");
                }
                self.raw("}")?;
            }
            put!(self, "\\ls{}}}", i + 1);
        }
        self.raw("}")
    }
}

impl Writer<'_, '_, '_> {
    fn section(&mut self, s: &Section) -> Result<()> {
        let p = &s.props;
        put!(
            self,
            "\\sectd\\pgwsxn{}\\pghsxn{}\\marglsxn{}\\margrsxn{}\\margtsxn{}\\margbsxn{}\\guttersxn{}\\headery{}\\footery{}",
            p.page_width,
            p.page_height,
            p.margin_left,
            p.margin_right,
            p.margin_top,
            p.margin_bottom,
            p.gutter,
            p.header_distance,
            p.footer_distance
        );
        if p.landscape {
            self.raw("\\lndscpsxn")?;
        }
        if p.title_page {
            self.raw("\\titlepg")?;
        }
        self.raw(match p.start {
            SectionStart::Continuous => "\\sbknone",
            SectionStart::NewColumn => "\\sbkcol",
            SectionStart::NewPage => "\\sbkpage",
            SectionStart::EvenPage => "\\sbkeven",
            SectionStart::OddPage => "\\sbkodd",
        })?;
        put!(self, "\\cols{}\\colsx{}", p.columns.count, p.columns.space);
        if p.columns.separator {
            self.raw("\\linebetcol")?;
        }
        for (i, (w, space)) in p.columns.explicit.iter().enumerate() {
            put!(self, "\\colno{}\\colw{w}\\colsr{space}", i + 1);
        }
        if let Some(v) = p.page_number_start {
            put!(self, "\\pgnstarts{v}\\pgnrestart");
        }
        if p.right_to_left {
            self.raw("\\rtlsect")?;
        }
        self.section_props(p)?;
        for (name, story, blocks) in [
            ("header", Story::Header, &s.headers.default),
            ("headerl", Story::Header, &s.headers.even),
            ("headerf", Story::Header, &s.headers.first),
            ("footer", Story::Footer, &s.footers.default),
            ("footerl", Story::Footer, &s.footers.even),
            ("footerf", Story::Footer, &s.footers.first),
        ] {
            if let Some(blocks) = blocks {
                put!(self, "{{\\{name} ");
                self.substory(story, blocks)?;
                self.raw("}")?;
            }
        }
        Ok(())
    }

    /// The formatting that a run states beside its paragraph. Complex text
    /// takes its controls from elsewhere than the paragraph, so it states all.
    fn run<'p>(&mut self, props: &'p RunProps) -> Cow<'p, RunProps> {
        let run = self.cascade.character(props);
        if self.paragraph.1 || is_complex(&run) {
            return Cow::Owned(self.sized(self.paragraph.0, props));
        }
        run
    }

    /// The formatting in effect. Text without a size has 10 points, but 12
    /// in RTF.
    fn sized(&mut self, paragraph: Option<usize>, props: &RunProps) -> RunProps {
        let mut run = self.cascade.run(paragraph, props);
        run.size.get_or_insert(20);
        run
    }

    fn blocks(&mut self, blocks: &[Block], cell: bool) -> Result<()> {
        let outer = self.paragraph;
        for (i, b) in blocks.iter().enumerate() {
            match b {
                Block::Paragraph(p) => {
                    // A style names formatting but does not apply it: the
                    // paragraph repeats what its style and list level set.
                    self.raw("\\pard\\plain")?;
                    if cell {
                        self.raw("\\intbl")?;
                    }
                    let props = self.cascade.paragraph(&p.props);
                    self.para_props(&props)?;
                    let run = self.sized(p.props.style, &RunProps::default());
                    self.paragraph = (p.props.style, is_complex(&run));
                    self.run_props(&run)?;
                    self.raw(" ")?;
                    for item in &p.inlines {
                        self.inline(item, p.inlines.len() == 1)?;
                    }
                    if i + 1 < blocks.len() {
                        self.paragraph_break(&p.mark)?;
                    }
                },
                Block::Table(t) => {
                    if cell || self.story != Story::Main {
                        self.rec.degraded(
                            Category::Tables,
                            Location::Document,
                            Reason::FlattenedToText,
                        )?;
                        let mut cells = t.rows.iter().flat_map(|row| &row.cells).peekable();
                        while let Some(c) = cells.next() {
                            self.blocks(&c.blocks, cell)?;
                            if !matches!(self.story, Story::Footnote | Story::Endnote) {
                                self.raw("\\tab ")?;
                            } else if cells.peek().is_some() || i + 1 < blocks.len() {
                                self.raw("\\par ")?;
                            }
                        }
                    } else {
                        self.table(t)?;
                    }
                },
            }
        }
        self.paragraph = outer;
        Ok(())
    }

    fn end_fields(&mut self) -> Result<()> {
        while self.fields.pop().is_some() {
            self.loss(Category::Fields)?;
            self.raw("}}")?;
        }
        Ok(())
    }

    fn substory(&mut self, story: Story, blocks: &[Block]) -> Result<()> {
        let before = std::mem::take(&mut self.fields);
        let old = self.story;
        self.story = story;
        self.blocks(blocks, false)?;
        self.end_fields()?;
        self.story = old;
        self.fields = before;
        Ok(())
    }

    fn inline(&mut self, i: &Inline, alone: bool) -> Result<()> {
        if crate::word::revision::omit_from_rtf(i, &mut self.lost) {
            return Ok(());
        }
        match i {
            Inline::FieldBegin(_) => {
                self.fields.push(false);
                return self.raw("{\\field{\\*\\fldinst ");
            },
            Inline::FieldCode { code, .. } => {
                if self.fields.last() == Some(&false) {
                    return self.text(code);
                }
                return self.loss(Category::Fields);
            },
            Inline::FieldSeparator(_) => {
                if let Some(state) = self.fields.last_mut()
                    && !*state
                {
                    *state = true;
                    return self.raw("}{\\fldrslt ");
                }
                return self.loss(Category::Fields);
            },
            Inline::FieldEnd(_) => {
                if self.fields.pop().is_some() {
                    return self.raw("}}");
                }
                return self.loss(Category::Fields);
            },
            Inline::BookmarkStart { id: _, name } => {
                self.raw("{\\*\\bkmkstart ")?;
                self.text(name)?;
                return self.raw("}");
            },
            Inline::BookmarkEnd { id } => {
                if let Some(name) = self.res.bookmarks.get(id).cloned() {
                    self.raw("{\\*\\bkmkend ")?;
                    self.text(&name)?;
                    return self.raw("}");
                }
                return self.loss(Category::Bookmarks);
            },
            // A DOC reference can precede the end of its own range.
            // RTF consumes the range when it reads the annotation. The first
            // of the two markers clears the flag, the second writes the comment.
            Inline::CommentReference { index, .. }
                if self.res.ranged.contains(index) && self.res.referenced.remove(index) =>
            {
                return Ok(());
            },
            Inline::CommentStart { index } => {
                if self.res.ranged.contains(index) {
                    put!(self, "{{\\*\\atrfstart {index}}}");
                }
                return Ok(());
            },
            Inline::CommentEnd { index } => {
                if self.res.ranged.contains(index) {
                    put!(self, "{{\\*\\atrfend {index}}}");
                    if !self.res.referenced.remove(index) {
                        return self.inline(
                            &Inline::CommentReference {
                                index: *index,
                                props: RunProps::default(),
                            },
                            alone,
                        );
                    }
                }
                return Ok(());
            },
            _ => {},
        }
        self.raw("{\\uc1")?;
        if let Some(p) = inline_props(i) {
            if p.revision.is_some()
                && matches!(
                    i,
                    Inline::NoteReference { .. }
                        | Inline::Symbol { .. }
                        | Inline::Picture(_)
                        | Inline::CommentReference { .. }
                        | Inline::TextBox { .. }
                )
            {
                self.loss(Category::TrackedChanges)?;
                let mut props = self.run(p).into_owned();
                props.revision = None;
                self.run_props(&props)?;
            } else {
                let styled = self.run(p);
                self.run_props(&styled)?;
            }
        }
        self.raw(" ")?;
        match i {
            Inline::Text { text, .. } => self.text(text)?,
            Inline::Tab(_) => self.raw("\\tab ")?,
            Inline::Break { kind, .. } => self.raw(match kind {
                BreakKind::Line => "\\line ",
                BreakKind::Column => "\\column ",
                BreakKind::Page => "\\page ",
            })?,
            Inline::NoBreakHyphen(_) => self.raw("\\_")?,
            Inline::SoftHyphen(_) => self.raw("\\-")?,
            Inline::Symbol {
                character, font, ..
            } if matches!(self.story, Story::Footnote | Story::Endnote) => {
                // RTF note text has no field result stream. Store the glyph
                // itself in its symbol font so it survives a plain-text read.
                let index = self.res.fonts[font];
                put!(self, "\\f{index} ");
                self.text(&crate::word::symbol_character(*character).to_string())?;
            },
            Inline::Symbol {
                character, font, ..
            } => {
                let code = if *character & 0xff00 == 0xf000 {
                    *character & 255
                } else {
                    *character
                };
                put!(self, "{{\\field{{\\*\\fldinst SYMBOL {code} ");
                self.text(&format!("\\f \"{}\"", font.replace('"', "\\\"")))?;
                self.raw("}{\\fldrslt }}")?;
            },
            Inline::Picture(pic) => self.picture(pic)?,
            Inline::Equation { latex, .. } => self.math(latex, alone)?,
            Inline::TextBox { text, .. } => {
                self.rec.degraded(
                    Category::Shapes,
                    Location::Document,
                    Reason::FlattenedToText,
                )?;
                self.text(text)?;
            },
            Inline::NoteMark { .. } => self.raw("\\chftn")?,
            Inline::NoteReference { kind, index, .. } => {
                let foot = *kind == NoteKind::Footnote;
                let (notes, story) = if foot {
                    (&self.doc.footnotes, Story::Footnote)
                } else {
                    (&self.doc.endnotes, Story::Endnote)
                };
                if self.story == Story::Main
                    && self.notes.insert((foot, *index))
                    && let Some(n) = notes.get(*index)
                {
                    self.raw("\\chftn{\\footnote")?;
                    if !foot {
                        self.raw("\\ftnalt")?;
                    }
                    self.raw(" ")?;
                    self.substory(story, &n.blocks)?;
                    self.raw("}")?;
                } else {
                    self.loss(Category::FootnotesEndnotes)?;
                }
            },
            Inline::CommentReference { index, .. } => {
                if self.story != Story::Comment
                    && self.comments.insert(*index)
                    && let Some(c) = self.doc.comments.get(*index)
                {
                    self.raw("{\\*\\atnid ")?;
                    self.text(&c.initials)?;
                    self.raw("}{\\*\\atnauthor ")?;
                    self.text(&c.author)?;
                    self.raw("}\\chatn{\\*\\annotation ")?;
                    if self.res.ranged.contains(index) {
                        put!(self, "{{\\*\\atnref {index}}}");
                    }
                    if let Some(d) = c.date {
                        put!(self, "{{\\*\\atndate {}}}", packed_date(d));
                    }
                    if c.blocks.iter().any(|b| match b {
                        Block::Table(_) => true,
                        Block::Paragraph(p) => {
                            p.props != ParaProps::default()
                                || p.inlines.iter().any(|v| match v {
                                    Inline::Text { props, .. }
                                    | Inline::Tab(props)
                                    | Inline::Break { props, .. } => *props != RunProps::default(),
                                    _ => true,
                                })
                        },
                    }) {
                        self.rec.degraded(
                            Category::Comments,
                            Location::Document,
                            Reason::FlattenedToText,
                        )?;
                    }
                    let text = crate::word::compose_blocks_content(
                        &c.blocks,
                        false,
                        crate::word::Form::Comment,
                    );
                    for (i, p) in text
                        .strip_suffix('\r')
                        .unwrap_or(&text)
                        .split('\r')
                        .enumerate()
                    {
                        if i > 0 {
                            self.raw("\\par ")?;
                        }
                        self.text(p)?;
                    }
                    self.raw("}")?;
                } else {
                    self.loss(Category::Comments)?;
                }
            },
            _ => {},
        }
        self.raw("}")
    }

    fn picture(&mut self, p: &Picture) -> Result<()> {
        let (index, crop) = self.extra.picture_crops.resolve(p.image);
        let Some(img) = self.doc.images.get(index) else {
            return self.loss(Category::Images);
        };
        let loc = Location::Image { index };
        let Some(image) = crate::shared::image::prepare(
            &img.bytes,
            crate::word::bridge::report_kind(img.kind),
            FileFormat::Rtf,
            loc,
            self.rec,
        )?
        else {
            return Ok(());
        };
        let mut data = image.bytes.as_ref();
        let ty = match crate::word::bridge::model_kind(image.kind) {
            ImageKind::Png => "pngblip",
            ImageKind::Jpeg => "jpegblip",
            ImageKind::Wmf => "wmetafile8",
            ImageKind::Emf => "emfblip",
            ImageKind::Pict => "macpict",
            ImageKind::Bmp if data.starts_with(b"BM") && data.len() >= 14 => {
                data = &data[14..];
                "dibitmap0"
            },
            _ => {
                return self.rec.dropped(
                    Category::Images,
                    loc,
                    Reason::ImageConversionFailed { from: image.kind },
                );
            },
        };
        if p.floating.is_some()
            || p.description.is_some()
            || self.extra.picture_titles.contains_key(&index)
        {
            self.loss(Category::Images)?;
        }
        // In a secondary story the pictures are carried in an ignorable
        // compatibility destination. The RTF leaf keeps that destination opaque.
        let compatibility = self.story != Story::Main;
        if compatibility {
            self.rec
                .degraded(Category::Images, loc, Reason::NotYetSupported)?;
            self.raw("{\\*\\shppict ")?;
        }
        let axis = |size, a, b| {
            litchi_rtf::raw::PictureCrop::scaled_axis(
                i32::try_from(crate::shared::units::emu_to_twips(size).value).ok()?,
                a,
                b,
            )
        };
        let [l, t, r, b] = crop;
        if crop != [0; 4]
            && let (Some([w, x, left, right]), Some([h, y, top, bottom])) =
                (axis(p.width, l, r), axis(p.height, t, b))
        {
            put!(
                self,
                "{{\\pict\\{ty}\\picwgoal{w}\\pichgoal{h}\\picscalex{x}\\picscaley{y}\\piccropl{left}\\piccropt{top}\\piccropr{right}\\piccropb{bottom} "
            );
        } else {
            if crop != [0; 4] {
                self.rec.degraded(Category::Images, loc, Reason::StoryPicture {
                message: "The crop does not fit RTF picture dimensions. The picture was left uncropped."
            })?;
            }
            put!(
                self,
                "{{\\pict\\{ty}\\picwgoal{}\\pichgoal{} ",
                p.width / 635,
                p.height / 635
            );
        }
        put!(self, "\\bin{} ", data.len());
        self.out.write_all(data).map_err(io_error)?;
        if compatibility {
            self.raw("}")?;
        }
        self.raw("}")
    }
}

fn packed_date(d: CommentDate) -> i32 {
    ((u32::from(d.year.saturating_sub(1900)) & 511) << 20
        | u32::from(d.month) << 16
        | u32::from(d.day) << 11
        | u32::from(d.hour) << 6
        | u32::from(d.minute)) as i32
}
