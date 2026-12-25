//! Emit the RTF resource tables before the stories that reference them.

use super::format::highlight_color;
use crate::convert::{LimitedOutput, write_limited};
use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::word::cascade::Cascade;
use crate::word::{inline_props, model::*};
use litchi_core::{FileFormat, RGBColor};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::io::Write;

macro_rules! put {
    ($w:expr,$($arg:tt)*)=>{write!($w.out,$($arg)*).map_err(io_error)?}
}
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

#[derive(Default)]
struct Resources {
    fonts: BTreeMap<String, usize>,
    colors: BTreeMap<[u8; 3], usize>,
    authors: BTreeMap<String, usize>,
    bookmarks: HashMap<u32, String>,
    ranged: HashSet<usize>,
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
            p.shading.and_then(background),
            p.highlight.and_then(highlight_color),
        ]
        .into_iter()
        .flatten()
        {
            self.color(color);
        }
        if let Some(r) = &p.revision {
            let i = self.authors.len();
            self.authors.entry(r.author.clone()).or_insert(i);
        }
    }
    fn color(&mut self, c: RGBColor) {
        let i = self.colors.len() + 1;
        self.colors.entry([c.r, c.g, c.b]).or_insert(i);
    }
    fn paragraph(&mut self, p: &ParaProps) {
        if let Some(color) = p.shading.and_then(background) {
            self.color(color);
        }
    }
    fn blocks(&mut self, blocks: &[Block]) {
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
                            Inline::BookmarkStart { id, name } => {
                                self.bookmarks.insert(*id, name.clone());
                            },
                            Inline::CommentStart { index } => {
                                self.ranged.insert(*index);
                            },
                            _ => {},
                        }
                    }
                },
                Block::Table(t) => {
                    for row in &t.rows {
                        for c in &row.cells {
                            for b in [
                                c.props.borders.top,
                                c.props.borders.left,
                                c.props.borders.bottom,
                                c.props.borders.right,
                            ]
                            .into_iter()
                            .flatten()
                            {
                                if let Some(color) = b.color {
                                    self.color(color);
                                }
                            }
                            if let Some(col) = c.props.shading.and_then(background) {
                                self.color(col);
                            }
                            self.blocks(&c.blocks);
                        }
                    }
                },
            }
        }
    }
    fn collect(d: &Document, extra: &CompositionResources) -> Self {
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
        }
        for l in &d.numbering.definitions {
            for level in &l.levels {
                r.run(&level.run);
                r.paragraph(&level.paragraph);
            }
        }
        r.blocks(&d.body);
        for n in d.footnotes.iter().chain(&d.endnotes) {
            r.blocks(&n.blocks);
        }
        for c in &d.comments {
            r.blocks(&c.blocks);
        }
        for s in &d.sections {
            for set in [&s.headers, &s.footers] {
                for b in [&set.default, &set.even, &set.first].into_iter().flatten() {
                    r.blocks(b);
                }
            }
        }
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
    res: Resources,
    cascade: Cascade<'a>,
    fields: Vec<bool>,
    comments: HashSet<usize>,
    notes: BTreeSet<(bool, usize)>,
    story: Story,
}
impl<'a, 'r, 'o> Writer<'a, 'r, 'o> {
    fn new(
        doc: &'a Document,
        extra: &'a CompositionResources,
        rec: &'r mut Recorder<'o>,
        out: &'r mut LimitedOutput,
    ) -> Self {
        Self {
            doc,
            extra,
            rec,
            out,
            res: Resources::collect(doc, extra),
            cascade: Cascade::new(doc),
            fields: Vec::new(),
            comments: HashSet::new(),
            notes: BTreeSet::new(),
            story: Story::Main,
        }
    }
    fn loss(&mut self, c: Category) -> Result<()> {
        self.rec
            .degraded(c, Location::Document, Reason::NotYetSupported)
    }
    fn raw(&mut self, s: &str) -> Result<()> {
        self.out.write_all(s.as_bytes()).map_err(io_error)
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
        self.raw("}")
    }

    fn name(&mut self, s: &str) -> Result<()> {
        // Semicolon terminates an RTF table name even inside an escaped run.
        if s.contains(';') {
            self.loss(Category::Styles)?;
            self.text(&s.replace(';', ","))
        } else {
            self.text(s)
        }
    }

    fn styles(&mut self) -> Result<()> {
        if self.doc.styles.is_empty() {
            return Ok(());
        }
        self.raw("{\\stylesheet")?;
        for (i, s) in self.doc.styles.iter().enumerate() {
            let control = match s.kind {
                StyleKind::Paragraph => "s",
                StyleKind::Character => "*\\cs",
                StyleKind::Table => "*\\ts",
                StyleKind::Numbering => {
                    self.loss(Category::Styles)?;
                    continue;
                },
            };
            put!(self, "{{\\{control}{}", i + 1);
            if let Some(base) = s.based_on {
                put!(self, "\\sbasedon{}", base + 1);
            }
            if let Some(next) = s.next {
                put!(self, "\\snext{}", next + 1);
            }
            if let Some(link) = s.linked {
                put!(self, "\\slink{}", link + 1);
            }
            if s.hidden {
                self.raw("\\shidden")?;
            }
            if s.locked {
                self.raw("\\slocked")?;
            }
            if s.semi_hidden {
                self.raw("\\ssemihidden")?;
            }
            if s.unhide_when_used {
                self.raw("\\sunhideused")?;
            }
            if s.quick_format {
                self.raw("\\sqformat")?;
            }
            if let Some(priority) = s.priority {
                put!(self, "\\spriority{priority}");
            }
            if s.table
                .as_ref()
                .is_some_and(|t| *t != TableProps::default())
            {
                self.loss(Category::Tables)?;
            }
            self.para_props(&s.paragraph)?;
            self.run_props(&s.run)?;
            self.raw(" ")?;
            self.name(&s.name)?;
            self.raw(";}")?;
        }
        self.raw("}")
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
                let mut number = String::new();
                let mut offsets = Vec::new();
                let mut len = 0usize;
                for part in &lvl.text {
                    match part {
                        LevelText::Literal(s) => {
                            number.push_str(s);
                            len += s.encode_utf16().count();
                        },
                        LevelText::Level(v) => {
                            offsets.push(len + 1);
                            number.push(char::from(*v));
                            len += 1;
                        },
                    }
                }
                if len > 255 {
                    self.loss(Category::Numbering)?;
                    number = "%".into();
                    len = 1;
                    offsets.clear();
                }
                put!(self, "{{\\leveltext\\'{len:02x}");
                for c in number.chars() {
                    if (c as u32) < 9 {
                        put!(self, "\\'{:02x}", c as u32);
                    } else {
                        self.text(c.encode_utf8(&mut [0; 4]))?;
                    }
                }
                self.raw(";}{\\levelnumbers")?;
                for off in offsets {
                    put!(self, "\\'{off:02x}");
                }
                self.raw(";}")?;
                self.para_props(&lvl.paragraph)?;
                self.run_props(&lvl.run)?;
                self.raw("}")?;
            }
            put!(self, "\\listid{}}}", i + 1);
        }
        self.raw("}{\\*\\listoverridetable")?;
        for (i, instance) in self.doc.numbering.instances.iter().enumerate() {
            put!(
                self,
                "{{\\listoverride\\listid{}\\listoverridecount{}",
                instance.definition + 1,
                instance.start_overrides.len()
            );
            for (level, start) in &instance.start_overrides {
                put!(
                    self,
                    "{{\\lfolevel\\listoverrideformat{}\\listoverridestartat\\levelstartat{start}}}",
                    level
                );
            }
            put!(self, "\\ls{}}}", i + 1);
        }
        self.raw("}")
    }
}

macro_rules! clear {
    ($p:expr,$($key:ident),+)=>{$($p.$key=Default::default();)+}
}

impl Writer<'_, '_, '_> {
    fn run_props(&mut self, p: &RunProps) -> Result<()> {
        for (key, v) in [
            ("b", p.bold),
            ("i", p.italic),
            ("strike", p.strike),
            ("striked", p.double_strike),
            ("caps", p.caps),
            ("scaps", p.small_caps),
            ("v", p.hidden),
            ("outl", p.outline),
            ("shad", p.shadow),
            ("embo", p.emboss),
            ("impr", p.imprint),
            ("noproof", p.no_proof),
        ] {
            if let Some(v) = v {
                put!(self, "\\{key}{}", u8::from(v));
            }
        }
        if let Some(style) = p.style {
            put!(self, "\\cs{}", style + 1);
        }
        if let Some(font) = p
            .fonts
            .ascii
            .as_ref()
            .or(p.fonts.high_ansi.as_ref())
            .and_then(|n| self.res.fonts.get(n))
        {
            put!(self, "\\f{font}");
        }
        if let Some(size) = p.size {
            if size == 0 {
                self.rec.degraded(
                    Category::CharacterFormatting,
                    Location::Document,
                    Reason::Approximated,
                )?;
            }
            put!(self, "\\fs{}", size.max(1));
        }
        if let Some(v) = p.color {
            put!(self, "\\cf{}", v.map_or(0, |c| self.res.color_id(c)));
        }
        if let Some(c) = p.underline_color {
            put!(self, "\\ulc{}", self.res.color_id(c));
        }
        if let Some(s) = p.shading {
            put!(
                self,
                "\\chcbpat{}",
                background(s).map_or(0, |c| self.res.color_id(c))
            );
        }
        if let Some(c) = p.highlight {
            put!(
                self,
                "\\highlight{}",
                highlight_color(c).map_or(0, |c| self.res.color_id(c))
            );
        }
        if let Some(v) = p.underline {
            self.raw(match v {
                Underline::None => "\\ulnone",
                Underline::Single => "\\ul",
                Underline::Words => "\\ulw",
                Underline::Double => "\\uldb",
                Underline::Dotted => "\\uld",
                Underline::Thick => "\\ulth",
                Underline::Dash => "\\uldash",
                Underline::DotDash => "\\uldashd",
                Underline::DotDotDash => "\\uldashdd",
                Underline::Wave => "\\ulwave",
                Underline::DottedHeavy => "\\ulthd",
                Underline::DashedHeavy => "\\ulthdash",
                Underline::DashDotHeavy => "\\ulthdashd",
                Underline::DashDotDotHeavy => "\\ulthdashdd",
                Underline::WavyHeavy => "\\ulhwave",
                Underline::DashLong => "\\ulldash",
                Underline::WavyDouble => "\\ululdbwave",
                Underline::DashLongHeavy => "\\ulthldash",
            })?;
        }
        if let Some(v) = p.vertical {
            self.raw(match v {
                VerticalAlign::Baseline => "\\nosupersub",
                VerticalAlign::Superscript => "\\super",
                VerticalAlign::Subscript => "\\sub",
            })?;
        }
        if let Some(v) = p.position {
            if v < 0 {
                put!(self, "\\dn{}", v.unsigned_abs());
            } else {
                put!(self, "\\up{v}");
            }
        }
        if let Some(v) = p.spacing {
            put!(self, "\\expndtw{v}");
        }
        if let Some(v) = p.kerning {
            put!(self, "\\kerning{v}");
        }
        if let Some(v) = p.scale {
            put!(self, "\\charscalex{v}");
        }
        if let Some(v) = p.language.latin {
            put!(self, "\\lang{v}");
        }
        if let Some(v) = p.language.east_asia {
            put!(self, "\\langfe{v}");
        }
        if let Some(v) = p.right_to_left {
            self.raw(if v { "\\rtlch" } else { "\\ltrch" })?;
        }
        if let Some(r) = &p.revision {
            self.raw(match r.kind {
                RevisionKind::Inserted => "\\revised",
                RevisionKind::Deleted => "\\deleted",
            })?;
            let author = self.res.authors.get(&r.author).copied().unwrap_or(0);
            let (author_key, date_key) = match r.kind {
                RevisionKind::Inserted => ("revauth", "revdttm"),
                RevisionKind::Deleted => ("revauthdel", "revdttmdel"),
            };
            put!(self, "\\{author_key}{author}");
            if let Some(d) = r.date {
                put!(self, "\\{date_key}{}", packed_date(d));
            }
        }
        let mut rest = p.clone();
        clear!(
            rest,
            style,
            bold,
            italic,
            strike,
            double_strike,
            caps,
            small_caps,
            hidden,
            outline,
            shadow,
            emboss,
            imprint,
            no_proof,
            size,
            color,
            underline_color,
            highlight,
            underline,
            vertical,
            position,
            spacing,
            kerning,
            scale,
            right_to_left,
            revision
        );
        if p.fonts.ascii.is_none()
            || p.fonts.high_ansi.is_none()
            || p.fonts.ascii == p.fonts.high_ansi
        {
            rest.fonts.high_ansi = None;
        }
        rest.fonts.ascii = None;
        rest.language.latin = None;
        rest.language.east_asia = None;
        if p.shading
            .is_some_and(|s| s.pattern == ShadingPattern(0) && s.color.is_none())
        {
            rest.shading = None;
        }
        if rest != RunProps::default() {
            self.loss(Category::CharacterFormatting)?;
        }
        Ok(())
    }

    fn para_props(&mut self, p: &ParaProps) -> Result<()> {
        if let Some(v) = p.style {
            put!(self, "\\s{}", v + 1);
        }
        if let Some(v) = p.alignment {
            let align = match v {
                Alignment::Left => "\\ql",
                Alignment::Right => "\\qr",
                Alignment::Center => "\\qc",
                Alignment::Justify => "\\qj",
                _ => {
                    self.loss(Category::ParagraphFormatting)?;
                    "\\qj"
                },
            };
            self.raw(align)?;
        }
        for (key, v) in [
            ("li", p.indent_left),
            ("ri", p.indent_right),
            ("fi", p.indent_first_line),
            ("sb", p.space_before.map(i32::from)),
            ("sa", p.space_after.map(i32::from)),
        ] {
            if let Some(v) = v {
                put!(self, "\\{key}{v}");
            }
        }
        for (key, v) in [
            ("keep", p.keep_lines),
            ("keepn", p.keep_next),
            ("pagebb", p.page_break_before),
            ("noline", p.suppress_line_numbers),
        ] {
            if let Some(true) = v {
                put!(self, "\\{key}");
            }
        }
        if let Some(v) = p.widow_control {
            self.raw(if v { "\\widctlpar" } else { "\\nowidctlpar" })?;
        }
        if let Some(v) = p.outline_level {
            put!(self, "\\outlinelevel{v}");
        }
        if let Some(v) = p.bidi {
            self.raw(if v { "\\rtlpar" } else { "\\ltrpar" })?;
        }
        if let Some(n) = p.numbering {
            put!(
                self,
                "\\ls{}\\ilvl{}",
                n.instance.map_or(0, |v| v + 1),
                n.level
            );
        }
        if let Some(v) = p.line_spacing {
            let (n, m) = match v {
                LineSpacing::Auto(v) => (i32::from(v), 1),
                LineSpacing::AtLeast(v) => (i32::from(v), 0),
                LineSpacing::Exact(v) => (-i32::from(v), 0),
            };
            put!(self, "\\sl{n}\\slmult{m}");
        }
        for t in &p.tabs {
            self.raw(match t.alignment {
                TabAlignment::Right => "\\tqr",
                TabAlignment::Center => "\\tqc",
                TabAlignment::Decimal => "\\tqdec",
                TabAlignment::Bar => "\\tb",
                TabAlignment::Left => "",
                TabAlignment::Clear => {
                    self.loss(Category::ParagraphFormatting)?;
                    continue;
                },
            })?;
            self.raw(match t.leader {
                TabLeader::None => "",
                TabLeader::Dot => "\\tldot",
                TabLeader::MiddleDot => "\\tlmdot",
                TabLeader::Hyphen => "\\tlhyph",
                TabLeader::Underscore => "\\tlul",
                TabLeader::Heavy => "\\tlth",
            })?;
            put!(self, "\\tx{}", t.position);
        }
        let mut rest = p.clone();
        clear!(
            rest,
            style,
            alignment,
            indent_left,
            indent_right,
            indent_first_line,
            space_before,
            space_after,
            keep_lines,
            keep_next,
            page_break_before,
            suppress_line_numbers,
            widow_control,
            outline_level,
            bidi,
            numbering,
            line_spacing,
            tabs
        );
        if let Some(shading) = p.shading {
            put!(
                self,
                "\\cbpat{}",
                background(shading).map_or(0, |color| self.res.color_id(color))
            );
            if shading.pattern == ShadingPattern(0) && shading.color.is_none() {
                rest.shading = None;
            }
        }
        if rest != ParaProps::default() {
            self.loss(Category::ParagraphFormatting)?;
        }
        Ok(())
    }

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
        if p.line_numbering.is_some()
            || p.document_grid != DocumentGrid::None
            || p.page_number_format.is_some()
            || p.vertical_align != SectionVerticalAlign::Top
        {
            self.loss(Category::Sections)?;
        }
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

    fn blocks(&mut self, blocks: &[Block], cell: bool) -> Result<()> {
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
                    let run = self.cascade.run(p.props.style, &RunProps::default());
                    self.run_props(&run)?;
                    self.raw(" ")?;
                    for item in &p.inlines {
                        self.inline(item)?;
                    }
                    if i + 1 < blocks.len() {
                        self.raw("\\par ")?;
                    }
                },
                Block::Table(t) => {
                    if cell || self.story != Story::Main {
                        self.rec.degraded(
                            Category::Tables,
                            Location::Document,
                            Reason::FlattenedToText,
                        )?;
                        for row in &t.rows {
                            for c in &row.cells {
                                self.blocks(&c.blocks, cell)?;
                                self.raw("\\tab ")?;
                            }
                        }
                    } else {
                        self.table(t)?;
                    }
                },
            }
        }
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

    fn inline(&mut self, i: &Inline) -> Result<()> {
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
            Inline::CommentStart { index } => {
                put!(self, "{{\\*\\atrfstart {index}}}");
                return Ok(());
            },
            Inline::CommentEnd { index } => {
                put!(self, "{{\\*\\atrfend {index}}}");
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
                let mut props = self.cascade.character(p).into_owned();
                props.revision = None;
                self.run_props(&props)?;
            } else {
                let styled = self.cascade.character(p);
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
            Inline::Equation { latex, .. } => {
                self.rec.degraded(
                    Category::Equations,
                    Location::Document,
                    Reason::FlattenedToText,
                )?;
                self.text(latex)?;
            },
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
                        crate::word::Form::Written,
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
        let Some(img) = self.doc.images.get(p.image) else {
            return self.loss(Category::Images);
        };
        let loc = Location::Image { index: p.image };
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
            || self.extra.picture_titles.contains_key(&p.image)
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
        put!(
            self,
            "{{\\pict\\{ty}\\picwgoal{}\\pichgoal{} ",
            p.width / 635,
            p.height / 635
        );
        put!(self, "\\bin{} ", data.len());
        self.out.write_all(data).map_err(io_error)?;
        if compatibility {
            self.raw("}")?;
        }
        self.raw("}")
    }

    fn table(&mut self, t: &Table) -> Result<()> {
        let mut vertical = BTreeSet::new();
        for row in &t.rows {
            let mut next_vertical = BTreeSet::new();
            self.raw("\\trowd")?;
            if let Some(i) = t.props.style {
                put!(self, "\\ts{}", i + 1);
            }
            if let Some(left) = t.props.indent {
                put!(self, "\\trleft{left}");
            }
            if let Some(v) = t.props.alignment {
                self.raw(match v {
                    TableAlignment::Left => "\\trql",
                    TableAlignment::Right => "\\trqr",
                    TableAlignment::Center => "\\trqc",
                })?;
            }
            if let Some(v) = t.props.width {
                let (unit, w) = match v {
                    Width::Auto => (1, 0),
                    Width::Twips(v) => (3, v),
                    Width::Percent(v) => (2, v),
                };
                put!(self, "\\trftsWidth{unit}\\trwWidth{w}");
            }
            if t.props.bidi_visual {
                self.raw("\\taprtl")?;
            }
            if !t.props.borders.is_empty()
                || !t.props.cell_margins.is_empty()
                || t.props.shading.is_some()
                || t.props.cell_spacing.is_some()
            {
                self.loss(Category::Tables)?;
            }
            if row.props.header {
                self.raw("\\trhdr")?;
            }
            if row.props.cant_split {
                self.raw("\\trkeep")?;
            }
            if let Some(h) = row.props.height {
                let h = match h {
                    RowHeight::AtLeast(v) => i32::from(v),
                    RowHeight::Exact(v) => -i32::from(v),
                };
                put!(self, "\\trrh{h}");
            }
            let mut right = t.props.indent.unwrap_or(0);
            let mut col = 0usize;
            for c in &row.cells {
                if c.props.fit_text {
                    self.raw("\\clFitText")?;
                }
                if c.props.no_wrap {
                    self.raw("\\clNoWrap")?;
                }
                if !c.props.margins.is_empty()
                    || c.props.text_direction.is_some()
                    || c.props
                        .shading
                        .is_some_and(|s| s.pattern != ShadingPattern(0) || s.color.is_some())
                {
                    self.loss(Category::Tables)?;
                }
                let span = usize::from(c.props.grid_span.max(1));
                for i in 0..span {
                    if span > 1 {
                        self.raw(if i == 0 { "\\clmgf" } else { "\\clmrg" })?;
                    }
                    if let Some(v) = c.props.vertical_align {
                        self.raw(match v {
                            CellVerticalAlign::Top => "\\clvertalt",
                            CellVerticalAlign::Center => "\\clvertalc",
                            CellVerticalAlign::Bottom => "\\clvertalb",
                        })?;
                    }
                    for (key, b) in [
                        ("t", c.props.borders.top),
                        ("l", c.props.borders.left),
                        ("b", c.props.borders.bottom),
                        ("r", c.props.borders.right),
                    ] {
                        if let Some(b) = b {
                            let style = match b.style {
                                BorderStyle::Single => "brdrs",
                                BorderStyle::Double => "brdrdb",
                                BorderStyle::Dashed => "brdrdash",
                                BorderStyle::Dotted => "brdrdot",
                                BorderStyle::None => "brdrnil",
                                _ => {
                                    self.loss(Category::Tables)?;
                                    "brdrs"
                                },
                            };
                            let width = i32::from(b.width) * 20 / 8;
                            if width > 75 {
                                self.loss(Category::Tables)?;
                            }
                            put!(self, "\\clbrdr{key}\\{style}\\brdrw{}", width.min(75));
                            if let Some(color) = b.color {
                                put!(self, "\\brdrcf{}", self.res.color_id(color));
                            }
                        }
                    }
                    if let Some(color) = c.props.shading.and_then(background) {
                        put!(self, "\\clcbpat{}", self.res.color_id(color));
                    }
                    let width = t
                        .grid
                        .get(col)
                        .copied()
                        .filter(|v| *v > 0)
                        .unwrap_or(c.props.width.unwrap_or(1440) / span as i32);
                    let left = if col == 0 { 0 } else { right };
                    right = right.saturating_add(width.max(1));
                    if let Some(m) = c.props.vertical_merge {
                        let span = (left, right);
                        if m == VerticalMerge::Restart || vertical.contains(&span) {
                            self.raw(if m == VerticalMerge::Restart {
                                "\\clvmgf"
                            } else {
                                "\\clvmrg"
                            })?;
                            next_vertical.insert(span);
                        } else {
                            self.rec.degraded(
                                Category::Merges,
                                Location::Document,
                                Reason::NotRepresentable,
                            )?;
                        }
                    }
                    col += 1;
                    put!(self, "\\cellx{right}");
                }
            }
            self.raw(" ")?;
            for c in &row.cells {
                self.blocks(&c.blocks, true)?;
                self.raw("\\cell ")?;
                for _ in 1..c.props.grid_span {
                    self.raw("\\pard\\intbl\\cell ")?;
                }
            }
            self.raw("\\row ")?;
            vertical = next_vertical;
        }
        // Leave the last cell before a section break or an ordinary paragraph.
        self.raw("\\pard ")
    }
}

fn packed_date(d: CommentDate) -> i32 {
    ((u32::from(d.year.saturating_sub(1900)) & 511) << 20
        | u32::from(d.month) << 16
        | u32::from(d.day) << 11
        | u32::from(d.hour) << 6
        | u32::from(d.minute)) as i32
}
