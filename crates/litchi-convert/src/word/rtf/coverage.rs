//! Source controls are claimed by the projection for their destination and
//! owning story. A recognized native keyword in another destination is still
//! unclaimed. The ordinary native open path does not collect this inventory.
use super::*;
use crate::report::{Category, Location, Reason, Recorder, Story as SourceStory};
use litchi_rtf::raw::Tree;
use litchi_rtf::read::SourceToken;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub(in crate::word) enum Story {
    #[default]
    Body,
    Header,
    Footer,
    Note,
    Comment,
}
#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub(in crate::word) enum Destination {
    #[default]
    Text,
    Fonts,
    Generator,
    FontDetail,
    LatentStyles,
    LatentException,
    Colors,
    Styles,
    Info,
    MetadataText,
    Date,
    Field,
    Instruction,
    Result,
    Picture,
    Drawing,
    ShapeText,
    NestedTableProperties,
    Bookmark,
    Authors,
    Lists,
    List,
    Level,
    LevelText,
    Overrides,
    Override,
    Unknown,
}
#[derive(Clone, Copy, Default)]
pub(in crate::word) struct Frame {
    pub(in crate::word) explicit_size: bool,
    pub(in crate::word) no_fallback: bool,
    pub(in crate::word) mark: crate::word::verified::Mark,
    pub(in crate::word) content: bool,
    pub(in crate::word) list: bool,
    pub(in crate::word) paragraph_controls: bool,
    pub(in crate::word) story: Story,
    pub(in crate::word) dest: Destination,
    pub(in crate::word) cell: bool,
    nested: bool,
    pub(in crate::word) deleted: bool,
    pub(in crate::word) inserted: bool,
    changed_text: bool,
    hidden: bool,
    first: bool,
    starred: bool,
}

#[derive(Default)]
struct ParagraphPosition {
    index: usize,
    pending: bool,
}

impl ParagraphPosition {
    fn observe(&mut self, item: SourceToken<'_>, closing: bool) {
        if !self.pending {
            self.pending = produces_content(item);
        }
        if matches!(item, SourceToken::Word { name: "par", .. }) || (closing && self.pending) {
            self.index += 1;
            self.pending = false;
        }
    }
}

#[derive(Default)]
struct Tracker {
    stack: Vec<Frame>,
    state: Frame,
    pending_body: bool,
    paragraph: [ParagraphPosition; 5],
    text_box: ParagraphPosition,
    // Row boundaries survive paragraph resets and formatting groups.
    row_open: bool,
    table: usize,
    row: usize,
    column: usize,
    comments_seen: usize,
    notes_seen: [usize; 2],
    current_note: Option<Location>,
}

pub(super) fn open(
    bytes: &[u8],
    rendering: &mut crate::word::verified::Rendering,
    rec: &mut Recorder<'_>,
) -> Result<litchi_rtf::Package> {
    let options = open_options(rec.options())?;
    let mut tracker = Tracker::default();
    rendering.start_rtf(bytes);
    let mut status = Ok(());
    let pkg =
        litchi_rtf::Package::from_bytes_with_context_visitor(bytes, options, |item, model| {
            if status.is_ok() {
                if matches!(item, SourceToken::GroupEnd)
                    && tracker.stack.len() == 1
                    && tracker.state.content
                {
                    rendering.rtf_mark(&tracker.state);
                }
                status = tracker.visit(item, model, rec);
                rendering.rtf_token(item, &mut tracker.state, tracker.stack.len());
            }
        })
        .map_err(|e| Error::read(FileFormat::Rtf, e))?;
    status?;
    if pkg.has_unicode_fallback_control() {
        rec.degraded(
            Category::CharacterFormatting,
            Location::Document,
            Reason::AmbiguousUnicodeFallback,
        )?;
    }
    rendering.resources(&pkg);
    Ok(pkg)
}

// Classify output at the point where it enters the enclosing story,
// before a field, picture or note switches to its own destination.
fn character_control(name: &str) -> bool {
    matches!(
        name,
        "emdash"
            | "endash"
            | "emspace"
            | "enspace"
            | "qmspace"
            | "bullet"
            | "lquote"
            | "rquote"
            | "ldblquote"
            | "rdblquote"
            | "ltrmark"
            | "rtlmark"
            | "zwj"
            | "zwnj"
            | "zwbo"
            | "zwnbo"
    )
}

pub(in crate::word) fn produces_content(item: SourceToken<'_>) -> bool {
    match item {
        SourceToken::Text => true,
        SourceToken::Symbol(c) => c != b'*',
        SourceToken::Word { name, .. } => {
            character_control(name)
                || matches!(
                    name,
                    "u" | "tab"
                        | "line"
                        | "page"
                        | "column"
                        | "field"
                        | "footnote"
                        | "endnote"
                        | "pict"
                        | "chftn"
                        | "chatn"
                        | "chpgn"
                        | "chdate"
                        | "chtime"
                        | "chdpl"
                        | "chdpa"
                        | "chftnsep"
                        | "chftnsepc"
                        | "chftncn"
                )
        },
        SourceToken::GroupStart | SourceToken::GroupEnd => false,
    }
}

impl Tracker {
    fn source_location(&self, model: &Tree<'_>, name: &str) -> Location {
        if matches!(self.state.dest, Destination::Styles | Destination::Level) {
            return Location::Document;
        }
        if self.state.dest == Destination::ShapeText {
            return Location::Paragraph {
                story: SourceStory::TextBox,
                index: self.text_box.index,
            };
        }
        let story = match self.state.story {
            Story::Note => return self.current_note.unwrap_or(Location::Document),
            Story::Comment => {
                return Location::Note {
                    story: SourceStory::Comment,
                    index: self.comments_seen,
                };
            },
            Story::Body if self.row_open => {
                let Some(table) = model.tables().get(self.table) else {
                    return Location::Document;
                };
                // Only outer cell text has a known column. A selector can
                // also precede \intbl in a new paragraph of the open row.
                if !self.state.cell
                    || self.state.nested
                    || self.state.dest == Destination::NestedTableProperties
                    || matches!(
                        name,
                        "clcbpat" | "clcfpat" | "trcbpat" | "trcfpat" | "brdrcf"
                    )
                    || table
                        .rows()
                        .get(self.row)
                        .is_none_or(|row| self.column >= row.cells().len())
                {
                    return Location::Table { index: self.table };
                }
                return Location::TableCell {
                    table: self.table,
                    row: self.row,
                    column: self.column,
                };
            },
            Story::Body => SourceStory::Main,
            Story::Header => SourceStory::Header,
            Story::Footer => SourceStory::Footer,
        };
        Location::Paragraph {
            story,
            index: self.paragraph[self.state.story as usize].index,
        }
    }

    // Paragraphs in successive headers, footers and text boxes share a
    // source-order index. A closing group can end the last one without \par.
    fn position(&mut self, item: SourceToken<'_>, model: &Tree<'_>) {
        let story = self.state.story;
        let end = matches!(item, SourceToken::GroupEnd);
        let parent = self.stack.last();
        if self.state.dest == Destination::ShapeText {
            let closing = end && parent.is_none_or(|p| p.dest != Destination::ShapeText);
            self.text_box.observe(item, closing);
        } else if self.state.dest == Destination::Text {
            let closing = end && parent.is_none_or(|p| p.story != story);
            if story == Story::Comment {
                self.comments_seen += usize::from(closing);
            } else if story == Story::Body {
                // Only outer cell and row terminators advance this cursor.
                // The parsed row counts distinguish successive tables.
                match item {
                    SourceToken::Word { name: "cell", .. } => {
                        self.row_open = true;
                        self.column += 1;
                    },
                    SourceToken::Word { name: "row", .. } => {
                        self.row_open = false;
                        self.column = 0;
                        self.row += 1;
                        if model
                            .tables()
                            .get(self.table)
                            .is_some_and(|t| self.row >= t.rows().len())
                        {
                            self.table += 1;
                            self.row = 0;
                        }
                    },
                    _ if self.row_open => {},
                    _ => self.paragraph[story as usize].observe(item, closing),
                }
            } else {
                self.paragraph[story as usize].observe(item, closing);
            }
        }
    }

    fn visit(
        &mut self,
        item: SourceToken<'_>,
        model: &Tree<'_>,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        self.position(item, model);
        if self.state.dest == Destination::Text && produces_content(item) {
            self.state.content = true;
            if self.state.story == Story::Body && !self.state.cell {
                self.pending_body = true;
            }
            self.state.changed_text |= self.state.inserted && matches!(item, SourceToken::Text);
        }
        match item {
            SourceToken::GroupStart => {
                self.stack.push(self.state);
                self.state.first = true;
                self.state.starred = false;
            },
            SourceToken::GroupEnd => {
                let inner = self.state;
                self.state = self.stack.pop().unwrap_or_default();
                // Group-local formatting is restored. Visible content
                // written in the same paragraph stays written.
                if inner.story == self.state.story
                    && inner.cell == self.state.cell
                    && self.state.dest == Destination::Text
                    && matches!(
                        inner.dest,
                        Destination::Text | Destination::Field | Destination::Picture
                    )
                {
                    self.state.content |= inner.content;
                }
            },
            SourceToken::Symbol(b'*') if self.state.first => self.state.starred = true,
            SourceToken::Text => self.state.first = false,
            SourceToken::Symbol(c) => {
                self.state.first = false;
                if !matches!(
                    c,
                    b'\\' | b'{' | b'}' | b'\'' | b'~' | b'-' | b'_' | b'\n' | b'\r'
                ) {
                    self.unmapped(&format!("symbol {c}"), rec)?;
                }
            },
            SourceToken::Word { name, argument } => {
                // Each source selector is its own event. A later change of a
                // different colour or font must not report this selector again.
                if let Some(index) = argument
                    && matches!(
                        self.state.dest,
                        Destination::Text
                            | Destination::Styles
                            | Destination::Result
                            | Destination::Level
                            | Destination::ShapeText
                            | Destination::NestedTableProperties
                    )
                    && let Some(category) = color_selector(name)
                    && index
                        .parse::<i32>()
                        .ok()
                        .and_then(|v| u16::try_from(v).ok())
                        .is_none_or(|id| {
                            id != 0 && usize::from(id) >= model.color_table().colors().len()
                        })
                {
                    self.state.first = false;
                    return rec.dropped(
                        category,
                        self.source_location(model, name),
                        Reason::UnreadableColorSelector {
                            control: name.to_owned(),
                            index: index.to_owned(),
                        },
                    );
                }
                // Text and positioned events can share a table's insertion
                // offset. With no paragraph terminator, readers disagree on
                // whether that prefix belongs to the first cell or the body.
                if self.state.story == Story::Body && self.state.dest == Destination::Text {
                    match name {
                        "trowd" | "intbl" if !self.state.cell && argument != Some("0") => {
                            if self.pending_body {
                                rec.degraded(
                                    Category::Tables,
                                    Location::Document,
                                    Reason::Approximated,
                                )?;
                            }
                            self.pending_body = false;
                        },
                        "par" | "sect" | "row" | "nestrow" => self.pending_body = false,
                        _ => {},
                    }
                }
                if self.state.dest == Destination::Styles
                    && matches!(
                        name,
                        "tldot" | "tlmdot" | "tlhyph" | "tlul" | "tlth" | "tleq"
                    )
                {
                    rec.degraded(
                        Category::ParagraphFormatting,
                        Location::Document,
                        Reason::Approximated,
                    )?;
                }
                let first = std::mem::take(&mut self.state.first);
                if first
                    && self.row_open
                    && self.state.story == Story::Body
                    && self.state.dest == Destination::Text
                    && matches!(name, "footnote" | "endnote")
                {
                    // The note survives, but its reference moves out of the cell.
                    rec.unmapped(
                        Category::Tables,
                        self.source_location(model, name),
                        &format!(r"Body/cell/Text/\{name}"),
                    )?;
                }
                if first && self.enter(name, argument, model) {
                    // Fields and note references are separate inlines with no
                    // guaranteed adjacent run from which to recover visibility.
                    if self.state.hidden && matches!(name, "field" | "footnote" | "endnote") {
                        self.unmapped("v", rec)?;
                    }
                    return Ok(());
                }
                if first {
                    match name {
                        "shp" | "shpgrp" | "shpinst" | "shprslt" | "do" => {
                            self.state.dest = Destination::Drawing
                        },
                        "shptxt" | "dptxbxtext" => self.state.dest = Destination::ShapeText,
                        "nesttableprops" if self.state.dest == Destination::Text => {
                            self.state.dest = Destination::NestedTableProperties
                        },
                        _ if self.state.starred => self.state.dest = Destination::Unknown,
                        _ => {},
                    }
                }
                if !self.consume(name, argument) {
                    self.unmapped(name, rec)?;
                }
            },
        }
        Ok(())
    }

    fn enter(&mut self, name: &str, arg: Option<&str>, model: &Tree<'_>) -> bool {
        use Destination as D;
        let f = &mut self.state;
        let body = f.story == Story::Body && f.dest == D::Text && !f.cell && !f.deleted;
        let next = match (f.dest, name) {
            (D::Text, "rtf") if self.stack.len() == 1 && arg == Some("1") => D::Text,
            (D::Text, "generator") if body && self.stack.len() == 2 && f.starred => D::Generator,
            (D::Text, "fonttbl") if body => D::Fonts,
            (D::Fonts, "falt" | "panose") => D::FontDetail,
            (D::Text, "latentstyles") if body => D::LatentStyles,
            (D::LatentStyles, "lsdlockedexcept") => D::LatentException,
            (D::Text, "colortbl") if body => D::Colors,
            (D::Text, "stylesheet") if body => D::Styles,
            (D::Text, "revtbl") if body => D::Authors,
            (D::Text, "listtable") if body => D::Lists,
            (D::Text, "listoverridetable") if body => D::Overrides,
            (D::Lists, "list") => D::List,
            (D::List, "listlevel") => D::Level,
            (D::Level, "leveltext" | "levelnumbers") | (D::List, "listname") => D::LevelText,
            (D::Overrides, "listoverride") => D::Override,
            (D::Override, "lfolevel") => D::Override,
            (D::Text, "info") if body => D::Info,
            (
                D::Info,
                "title" | "subject" | "author" | "keywords" | "operator" | "company" | "manager"
                | "category" | "comment" | "doccomm" | "hlinkbase",
            ) => D::MetadataText,
            (D::Info, "creatim" | "revtim" | "printim" | "buptim") => D::Date,
            (D::Text, "header" | "headerl" | "headerr" | "headerf") if body => {
                f.story = Story::Header;
                D::Text
            },
            (D::Text, "footer" | "footerl" | "footerr" | "footerf") if body => {
                f.story = Story::Footer;
                D::Text
            },
            (D::Text, "footnote" | "endnote") if f.story == Story::Body => {
                // The native parser has already resolved \ftnalt, even when
                // the selector occurs earlier in the same note destination.
                let ordinal = self.notes_seen.iter().sum::<usize>();
                let footnote = model
                    .notes()
                    .get(ordinal)
                    .map_or(name == "footnote", |n| n.is_footnote);
                let next = &mut self.notes_seen[usize::from(!footnote)];
                self.current_note = Some(Location::Note {
                    story: if footnote {
                        SourceStory::Footnote
                    } else {
                        SourceStory::Endnote
                    },
                    index: *next,
                });
                *next += 1;
                f.story = Story::Note;
                f.cell = false;
                D::Text
            },
            (D::Text, "annotation") if f.story == Story::Body => {
                f.story = Story::Comment;
                f.cell = false;
                D::Text
            },
            (D::Text, "atnauthor" | "atnid" | "atrfstart" | "atrfend") if body => D::MetadataText,
            (D::Text, "atnref" | "atndate") if f.story == Story::Comment => D::MetadataText,
            (D::Text, "bkmkstart" | "bkmkend") if body => D::Bookmark,
            (D::Text | D::Result, "field")
                if matches!(f.story, Story::Body | Story::Header | Story::Footer) && !f.deleted =>
            {
                D::Field
            },
            (D::Field, "fldinst") => D::Instruction,
            (D::Field, "fldrslt") => D::Result,
            (D::Text, "pict") if body => D::Picture,
            _ => return false,
        };
        f.dest = next;
        true
    }

    fn consume(&mut self, name: &str, arg: Option<&str>) -> bool {
        use Destination as D;
        let f = &mut self.state;
        // Encoding controls affect decoding; they are not document styling.
        if matches!(name, "uc" | "u") && f.dest != D::Unknown {
            return true;
        }
        if matches!(
            f.dest,
            D::Text | D::Instruction | D::Result | D::MetadataText
        ) && character_control(name)
        {
            return true;
        }
        match f.dest {
            D::Text
                if f.story == Story::Body
                    && matches!(
                        name,
                        "ansi"
                            | "mac"
                            | "pc"
                            | "pca"
                            | "ansicpg"
                            | "deff"
                            | "deftab"
                            | "deflang"
                            | "adeflang"
                            | "deflangfe"
                    ) =>
            {
                true
            },
            D::Text
                if self.stack.len() == 1
                    && matches!(
                        (name, arg),
                        ("viewkind", Some("4")) | ("nouicompat", None) | ("cbpat", Some("0"))
                    ) =>
            {
                true
            },
            D::Text if name == "pard" => {
                f.cell = false;
                f.nested = false;
                true
            },
            D::Text if name == "plain" => {
                f.hidden = false;
                true
            },
            D::Text if name == "v" => {
                f.hidden = arg != Some("0");
                !f.cell && f.story != Story::Comment
            },
            D::Text if matches!(name, "deleted" | "revised") && f.story == Story::Body => {
                f.deleted = name == "deleted" && arg != Some("0");
                f.inserted = name == "revised" && arg != Some("0");
                f.changed_text = false;
                true
            },
            D::Text
                if matches!(name, "revauth" | "revauthdel" | "revdttm" | "revdttmdel")
                    && f.story == Story::Body =>
            {
                true
            },
            D::Text if matches!(name, "trowd" | "intbl" | "itap") && f.story == Story::Body => {
                f.cell = !(matches!(name, "intbl" | "itap") && arg == Some("0"));
                self.row_open |= f.cell;
                if name == "itap" {
                    f.nested = arg
                        .and_then(|n| n.parse::<u8>().ok())
                        .is_some_and(|n| n > 1);
                }
                true
            },
            D::Text
                if matches!(name, "cell" | "nestcell" | "row" | "nestrow")
                    && f.story == Story::Body =>
            {
                if matches!(name, "row" | "nestrow") {
                    f.cell = false;
                }
                true
            },
            D::Text if f.story == Story::Body && f.cell && table_control(name) => true,
            D::Text
                if matches!(
                    f.story,
                    Story::Header | Story::Footer | Story::Body | Story::Note
                ) && !f.cell
                    && run_control(name) =>
            {
                true
            },
            D::Text
                if matches!(f.story, Story::Body | Story::Header | Story::Footer)
                    && !f.cell
                    && !f.deleted
                    && paragraph_control(name) =>
            {
                true
            },
            D::Text if f.cell && matches!(name, "ql" | "qr" | "qc" | "qj") => true,
            // A break-only change has no text range in the native RTF
            // revision table. Do not claim an unowned break as preserved.
            D::Text
                if f.inserted && !f.changed_text && matches!(name, "page" | "column" | "par") =>
            {
                false
            },
            // Revision text cannot encode these positioned story boundaries.
            D::Text if f.deleted && matches!(name, "page" | "column" | "par") => false,
            D::Text if matches!(name, "tab" | "par") => true,
            D::Text if name == "line" => f.story == Story::Body && !f.deleted,
            D::Text if name == "page" => {
                matches!(f.story, Story::Body | Story::Header | Story::Footer)
            },
            D::Text if name == "column" => f.story == Story::Body,
            D::Text if name == "chftn" => matches!(f.story, Story::Body | Story::Note),
            D::Text if name == "ftnalt" => f.story == Story::Note,
            D::Text if name == "chatn" => f.story == Story::Body,
            D::Text if f.story == Story::Body && !f.cell && !f.deleted && section_control(name) => {
                true
            },
            D::Fonts => matches!(
                name,
                "f" | "fcharset"
                    | "cpg"
                    | "fnil"
                    | "froman"
                    | "fswiss"
                    | "fmodern"
                    | "fdecor"
                    | "fscript"
                    | "fprq"
            ),
            D::LatentStyles => matches!(
                name,
                "lsdstimax"
                    | "lsdlockeddef"
                    | "lsdsemihiddendef"
                    | "lsdunhideuseddef"
                    | "lsdqformatdef"
                    | "lsdprioritydef"
            ),
            D::LatentException => matches!(
                name,
                "lsdlocked" | "lsdsemihidden" | "lsdunhideused" | "lsdqformat" | "lsdpriority"
            ),
            D::Colors => matches!(name, "red" | "green" | "blue"),
            D::Styles => {
                run_control(name)
                    || paragraph_control(name)
                    || matches!(
                        name,
                        "s" | "cs"
                            | "sbasedon"
                            | "snext"
                            | "slink"
                            | "shidden"
                            | "ssemihidden"
                            | "sunhideused"
                            | "sqformat"
                            | "slocked"
                            | "spriority"
                    )
            },
            D::Info => matches!(
                name,
                "version"
                    | "vern"
                    | "id"
                    | "nofpages"
                    | "nofwords"
                    | "nofchars"
                    | "nofcharsws"
                    | "edmins"
            ),
            D::Date => matches!(name, "yr" | "mo" | "dy" | "hr" | "min" | "sec"),
            D::Result => matches!(name, "page" | "tab" | "line"),
            D::Picture => {
                matches!(
                    name,
                    "bin"
                        | "pngblip"
                        | "jpegblip"
                        | "wmetafile"
                        | "emfblip"
                        | "dibitmap"
                        | "picw"
                        | "pich"
                        | "picwgoal"
                        | "pichgoal"
                        | "picscalex"
                        | "picscaley"
                ) || matches!(name, "piccropl" | "piccropr" | "piccropt" | "piccropb")
                    && arg == Some("0")
            },
            D::List => matches!(
                name,
                "listid" | "listtemplateid" | "listsimple" | "listhybrid"
            ),
            D::Level => matches!(
                name,
                "levelnfc"
                    | "levelnfcn"
                    | "leveljc"
                    | "leveljcn"
                    | "levelfollow"
                    | "levelstartat"
                    | "levellegal"
                    | "levelnorestart"
                    | "li"
                    | "fi"
            ),
            D::Override => matches!(
                name,
                "listid" | "ls" | "listoverridecount" | "listoverridestartat" | "levelstartat"
            ),
            _ => false,
        }
    }

    fn category(&self) -> Category {
        let f = self.state;
        match f.dest {
            Destination::Fonts | Destination::FontDetail => Category::Fonts,
            Destination::LatentStyles | Destination::LatentException => Category::Styles,
            Destination::Colors | Destination::Styles => Category::Styles,
            Destination::Lists
            | Destination::List
            | Destination::Level
            | Destination::LevelText
            | Destination::Overrides
            | Destination::Override => Category::Numbering,
            Destination::Field | Destination::Result | Destination::Instruction => Category::Fields,
            Destination::Picture => Category::Images,
            Destination::Drawing | Destination::ShapeText => Category::Shapes,
            Destination::NestedTableProperties => Category::Tables,
            Destination::Info | Destination::MetadataText | Destination::Date => Category::Metadata,
            _ if f.cell => Category::Tables,
            _ if f.deleted || f.inserted => Category::TrackedChanges,
            _ => match f.story {
                Story::Header | Story::Footer => Category::HeadersFooters,
                Story::Note => Category::FootnotesEndnotes,
                Story::Comment => Category::Comments,
                Story::Body => Category::Other,
            },
        }
    }

    fn unmapped(&self, name: &str, rec: &mut Recorder<'_>) -> Result<()> {
        let f = self.state;
        let category = self.category();
        let context = if f.cell {
            "cell"
        } else if f.inserted {
            "insertion"
        } else if f.deleted {
            "deletion"
        } else {
            "story"
        };
        let word: String = name.chars().take(96).collect();
        rec.dropped(
            category,
            Location::Document,
            Reason::UnmappedSourceItem {
                name: format!("{:?}/{context}/{:?}/\\{word}", f.story, f.dest),
            },
        )
    }
}

fn color_selector(name: &str) -> Option<Category> {
    match name {
        "cf" | "cb" | "highlight" | "ulc" | "chcbpat" | "chcfpat" | "acf" => {
            Some(Category::CharacterFormatting)
        },
        "cbpat" | "cfpat" | "brdrcf" => Some(Category::ParagraphFormatting),
        "clcbpat" | "clcfpat" | "trcbpat" | "trcfpat" => Some(Category::Tables),
        "pncf" => Some(Category::Numbering),
        _ => None,
    }
}

fn run_control(name: &str) -> bool {
    matches!(
        name,
        "ab" | "ai"
            | "af"
            | "afs"
            | "alang"
            | "b"
            | "i"
            | "f"
            | "fs"
            | "cf"
            | "chcbpat"
            | "cb"
            | "highlight"
            | "ul"
            | "ulnone"
            | "uld"
            | "uldash"
            | "uldashd"
            | "uldashdd"
            | "uldb"
            | "ulth"
            | "ulw"
            | "ulwave"
            | "ulc"
            | "strike"
            | "striked"
            | "caps"
            | "scaps"
            | "v"
            | "outl"
            | "shad"
            | "embo"
            | "impr"
            | "noproof"
            | "super"
            | "sub"
            | "nosupersub"
            | "up"
            | "dn"
            | "expnd"
            | "expndtw"
            | "charscalex"
            | "kerning"
            | "lang"
            | "langfe"
            | "ltrch"
            | "rtlch"
            | "cs"
            | "fcs"
    )
}
pub(in crate::word) fn paragraph_control(name: &str) -> bool {
    matches!(
        name,
        "s" | "cbpat"
            | "ql"
            | "qr"
            | "qc"
            | "qj"
            | "li"
            | "lin"
            | "rin"
            | "cufi"
            | "culi"
            | "curi"
            | "indmirror"
            | "sbauto"
            | "saauto"
            | "contextualspace"
            | "aspalpha"
            | "aspnum"
            | "hyphpar"
            | "wrapdefault"
            | "faauto"
            | "ri"
            | "fi"
            | "sb"
            | "sa"
            | "sl"
            | "slmult"
            | "keep"
            | "keepn"
            | "pagebb"
            | "widctlpar"
            | "nowidctlpar"
            | "noline"
            | "outlinelevel"
            | "ltrpar"
            | "rtlpar"
            | "ls"
            | "ilvl"
            | "tx"
            | "tqr"
            | "tqc"
            | "tqdec"
            | "tb"
            | "tldot"
            | "tlhyph"
            | "tlul"
            | "tlmdot"
    )
}
fn section_control(name: &str) -> bool {
    matches!(
        name,
        "sect"
            | "sectd"
            | "sbknone"
            | "sbkcol"
            | "sbkpage"
            | "sbkeven"
            | "sbkodd"
            | "facingp"
            | "paperw"
            | "paperh"
            | "pgwsxn"
            | "pghsxn"
            | "landscape"
            | "lndscpsxn"
            | "margl"
            | "margr"
            | "margt"
            | "margb"
            | "marglsxn"
            | "margrsxn"
            | "margtsxn"
            | "margbsxn"
            | "gutter"
            | "guttersxn"
            | "headery"
            | "footery"
            | "titlepg"
            | "rtlsect"
            | "ltrsect"
            | "cols"
            | "colsx"
            | "linebetcol"
            | "colno"
            | "colw"
            | "colsr"
            | "pgnstarts"
            | "vertalt"
            | "vertalc"
            | "vertalj"
            | "vertalb"
    )
}
fn table_control(name: &str) -> bool {
    matches!(
        name,
        "cellx"
            | "trrh"
            | "trhdr"
            | "trkeep"
            | "clmgf"
            | "clmrg"
            | "clvmgf"
            | "clvmrg"
            | "clvertalt"
            | "clvertalc"
            | "clvertalb"
            | "clfittext"
            | "clnowrap"
            | "clcbpat"
            | "clbrdrt"
            | "clbrdrl"
            | "clbrdrb"
            | "clbrdrr"
            | "brdrw"
            | "brdrcf"
            | "brsp"
            | "brdrs"
            | "brdrdb"
            | "brdrdot"
            | "brdrdash"
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn the_same_control_has_different_owners_in_body_and_field_results() {
        let options = Options::new();
        let mut rec = Recorder::new(&options);
        open(
            br"{\rtf1\ansi {\b Body}{\field{\*\fldinst AUTHOR}{\fldrslt {\b Result}}}}",
            &mut Default::default(),
            &mut rec,
        )
        .unwrap();
        let report = rec.finish(()).report;
        assert_eq!(report.findings().len(), 1);
        assert!(
            matches!(&report.findings()[0].reason,Reason::UnmappedSourceItem{name} if name.ends_with("/Result/\\b"))
        );
    }
}
