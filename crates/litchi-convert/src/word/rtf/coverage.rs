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
    // The parser's paragraph table state: \intbl, \itap and \pard.
    in_table: bool,
    nesting: u8,
    // Nested-table definitions and their fallback text add no paragraphs.
    aside: bool,
    // The parser skips fallback text for readers without nested tables.
    fallback: bool,
    pub(in crate::word) deleted: bool,
    pub(in crate::word) inserted: bool,
    changed_text: bool,
    hidden: bool,
    first: bool,
    starred: bool,
    picture_context: picture::Context,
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

/// What owns a main-story finding once its text is placed.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Owner {
    /// A main-story paragraph outside every table.
    Body,
    /// The open top-level cell.
    Cell,
    /// Only the enclosing top-level table: nested cells and row definitions.
    Table,
}

struct Pending {
    order: usize,
    category: Category,
    reason: Reason,
    owner: Option<Owner>,
}

/// Main-story findings wait until the parser's own structure decides where
/// their text went. A finding belongs to the next text after it, or else to
/// the terminator of its paragraph. Cells resolve to the cell the parser
/// recorded for the terminating `\cell` or `\row`. Body paragraphs are
/// numbered as the parser emits them, and only kept if the total agrees.
/// A finding is reported once its location is known. Main-story paragraph
/// findings wait for the end of the parse, when the count is checked.
#[derive(Default)]
struct MainStory {
    order: usize,
    paragraph: Vec<Pending>,
    bound: usize,
    body: Vec<Pending>,
    cell: Vec<Pending>,
    table: Vec<Pending>,
    placed: Vec<(usize, Category, Location, Reason)>,
    located: Vec<(usize, Category, usize, Reason)>,
    paragraphs: usize,
    trailing: bool,
    // The open top-level table already has a finished row, so body text or
    // a body paragraph mark ends it.
    finished_rows: bool,
    row_cells: bool,
    row_table: Option<usize>,
    cell_cursor: usize,
    table_border: bool,
    // A row definition is open until a main-story paragraph ends.
    row_definition: bool,
}

#[derive(Default)]
struct Tracker {
    stack: Vec<Frame>,
    state: Frame,
    pending_body: bool,
    paragraph: [ParagraphPosition; 5],
    text_box: ParagraphPosition,
    main: MainStory,
    missing_pictures: picture::Omissions,
    comments_seen: usize,
    notes_seen: [usize; 2],
    current_note: Option<Location>,
}

pub(super) fn open(
    bytes: &[u8],
    rendering: &mut crate::word::verified::Rendering,
    rec: &mut Recorder<'_>,
) -> Result<litchi_rtf::Package> {
    let options = open_options(rec.options())?.with_story_pictures();
    let mut tracker = Tracker::default();
    rendering.start_rtf(bytes);
    let mut status = Ok(());
    let mut math = 0..0;
    let mut equation = 0;
    let pkg =
        litchi_rtf::Package::from_bytes_with_context_visitor(bytes, options, |item, at, model| {
            // Claim exactly the destinations handled by the equation
            // reader, including their fallback pictures. Offsets are in
            // the same decoded transport as the native parser.
            if at >= math.end {
                math = model
                    .equation_source(equation)
                    .unwrap_or(usize::MAX..usize::MAX);
                equation += 1;
            }
            if math.contains(&at) {
                // A bookmark in a math run does not have a body text
                // position. Report it without moving it to the paragraph.
                if status.is_ok()
                    && matches!(
                        item,
                        SourceToken::Word {
                            name: "bkmkstart",
                            ..
                        }
                    )
                {
                    status = rec.dropped(
                        Category::Bookmarks,
                        Location::Document,
                        Reason::NotRepresentable,
                    );
                }
                return;
            }
            if status.is_ok() {
                if matches!(item, SourceToken::GroupEnd)
                    && tracker.stack.len() == 1
                    && tracker.state.content
                {
                    rendering.rtf_mark(&tracker.state);
                }
                status = tracker.visit(item, at, model, rec);
                if status.is_ok() && !tracker.main.placed.is_empty() {
                    status = tracker.main.flush(rec);
                }
                rendering.rtf_token(item, &mut tracker.state, tracker.stack.len());
            }
        })
        .map_err(|e| Error::read(FileFormat::Rtf, e))?;
    status?;
    tracker.main.finish(pkg.paragraph_count(), rec)?;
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

impl MainStory {
    fn add(&mut self, category: Category, reason: Reason, owner: Option<Owner>) {
        self.order += 1;
        self.paragraph.push(Pending {
            order: self.order,
            category,
            reason,
            owner,
        });
    }

    fn place(&mut self, category: Category, location: Location, reason: Reason) {
        self.order += 1;
        self.placed.push((self.order, category, location, reason));
    }

    // Visible text decides the owner of every finding written before it.
    // Field results do not close a table.
    fn content(&mut self, item: SourceToken<'_>, owner: Owner, story_text: bool) {
        for pending in self.paragraph.get_mut(self.bound..).unwrap_or_default() {
            pending.owner.get_or_insert(owner);
        }
        self.bound = self.paragraph.len();
        if owner != Owner::Body {
            self.row_cells = true;
        } else if self.finished_rows && story_text && ends_table(item) {
            // The parser closes the table here. A line break that does so
            // adds no text of its own.
            self.finished_rows = false;
            self.row_cells = false;
            self.trailing |= !matches!(item, SourceToken::Word { name: "line", .. });
        } else {
            self.trailing = true;
        }
    }

    // `end` owns findings that no text has claimed. A nested end also moves
    // cell text to the enclosing table.
    fn end_paragraph(&mut self, end: Owner, nested: bool) {
        self.bound = 0;
        for mut pending in self.paragraph.drain(..) {
            let owner = match pending.owner.unwrap_or(end) {
                Owner::Cell if nested => Owner::Table,
                owner => owner,
            };
            pending.owner = Some(owner);
            match owner {
                Owner::Body => self.body.push(pending),
                Owner::Cell => self.cell.push(pending),
                Owner::Table => self.table.push(pending),
            }
        }
    }

    // `at` is the source position of a `\cell` or `\row` control. The flag
    // says an earlier cell closed without a terminator of its own.
    fn match_cell(&mut self, at: usize, model: &Tree<'_>) -> Option<((usize, usize, usize), bool)> {
        let start = self.cell_cursor;
        let mut index = start;
        loop {
            let cell = model.outer_cell_end(index)?;
            match cell.terminator {
                Some(end) if end == at => {
                    self.cell_cursor = index + 1;
                    return Some(((cell.table, cell.row, cell.cell), index > start));
                },
                Some(end) if end > at => return None,
                Some(_) if index == self.cell_cursor => self.cell_cursor += 1,
                _ => {},
            }
            index += 1;
        }
    }

    fn emit(
        &mut self,
        from: fn(&mut Self) -> &mut Vec<Pending>,
        at: impl Fn(&Pending) -> Location,
    ) {
        let pending = std::mem::take(from(self));
        self.placed.extend(
            pending
                .into_iter()
                .map(|p| (p.order, p.category, at(&p), p.reason)),
        );
    }

    fn locate(&mut self, from: fn(&mut Self) -> &mut Vec<Pending>, index: usize) {
        let pending = std::mem::take(from(self));
        self.located.extend(
            pending
                .into_iter()
                .map(|p| (p.order, p.category, index, p.reason)),
        );
    }

    // `foreign` marks a control outside the main-story text, such as in a
    // note. When the parser still ended a cell there, the open paragraph's
    // text stays in the cell it entered and its other findings take the
    // table.
    fn cell_end(&mut self, row: bool, foreign: bool, at: usize, model: &Tree<'_>) {
        let document = |_: &Pending| Location::Document;
        if let Some(((table, row, column), skipped)) = self.match_cell(at, model) {
            if foreign {
                self.end_paragraph(Owner::Table, false);
            }
            if skipped {
                // Waiting findings may belong to the cell that closed first.
                self.emit(|m| &mut m.cell, document);
                self.emit(|m| &mut m.table, document);
            }
            self.row_table = Some(table);
            let cell = model
                .tables()
                .get(table)
                .and_then(|t| t.rows().get(row))
                .is_some_and(|r| column < r.cells().len());
            let known = table < model.tables().len();
            let location = |p: &Pending| match p.owner {
                Some(Owner::Cell) if cell => Location::TableCell { table, row, column },
                _ if known => Location::Table { index: table },
                _ => Location::Document,
            };
            self.emit(|m| &mut m.cell, location);
            self.emit(|m| &mut m.table, location);
        } else if !row {
            // The parser recorded no cell here, so no later cell owns them.
            self.emit(|m| &mut m.cell, document);
        }
        if row {
            // Row definitions after the last cell belong to that row's table.
            let location = match self.row_table.take() {
                Some(index) if index < model.tables().len() => Location::Table { index },
                _ => Location::Document,
            };
            self.emit(|m| &mut m.cell, |_| location);
            self.emit(|m| &mut m.table, |_| location);
            self.finished_rows |= std::mem::take(&mut self.row_cells);
        } else {
            self.row_cells = true;
        }
    }

    fn body_paragraph(&mut self, deleted: bool, hidden: bool) {
        // Definitions of a row that never started have no table.
        self.emit(|m| &mut m.table, |_| Location::Document);
        self.row_definition = false;
        if std::mem::take(&mut self.finished_rows) {
            self.row_cells = false;
            if hidden {
                self.emit(|m| &mut m.body, |_| Location::Document);
                return;
            }
        }
        if !deleted {
            self.locate(|m| &mut m.body, self.paragraphs);
            self.paragraphs += 1;
            self.trailing = false;
        }
    }

    // Report findings as soon as their location is known, so a finding
    // budget spent by later findings still keeps them.
    fn flush(&mut self, rec: &mut Recorder<'_>) -> Result<()> {
        if self.placed.len() > 1 {
            self.placed.sort_unstable_by_key(|f| f.0);
        }
        for (_, category, location, reason) in self.placed.drain(..) {
            rec.dropped(category, location, reason)?;
        }
        Ok(())
    }

    fn finish(&mut self, paragraphs: usize, rec: &mut Recorder<'_>) -> Result<()> {
        for p in std::mem::take(&mut self.paragraph) {
            match p.owner {
                Some(Owner::Body) => self.body.push(p),
                _ => self
                    .placed
                    .push((p.order, p.category, Location::Document, p.reason)),
            }
        }
        if self.trailing {
            self.locate(|m| &mut m.body, self.paragraphs);
        }
        self.emit(|m| &mut m.body, |_| Location::Document);
        self.emit(|m| &mut m.cell, |_| Location::Document);
        self.emit(|m| &mut m.table, |_| Location::Document);
        // A different total means the mirrored numbering went wrong.
        let exact = self.paragraphs + usize::from(self.trailing) == paragraphs;
        let located = self
            .located
            .drain(..)
            .map(|(order, category, index, reason)| {
                let location = if exact {
                    Location::Paragraph {
                        story: SourceStory::Main,
                        index,
                    }
                } else {
                    Location::Document
                };
                (order, category, location, reason)
            });
        let mut findings: Vec<_> = self.placed.drain(..).chain(located).collect();
        findings.sort_unstable_by_key(|f| f.0);
        for (_, category, location, reason) in findings {
            rec.dropped(category, location, reason)?;
        }
        Ok(())
    }
}

// Body content that makes the parser close an open table with finished rows.
fn ends_table(item: SourceToken<'_>) -> bool {
    match item {
        SourceToken::Text => true,
        SourceToken::Symbol(c) => !matches!(c, b'*' | b'\n' | b'\r'),
        SourceToken::Word { name, .. } => {
            matches!(name, "line" | "tab" | "u") || character_control(name)
        },
        SourceToken::GroupStart | SourceToken::GroupEnd => false,
    }
}

impl Tracker {
    fn source_location(&self) -> Location {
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
            // Main-story findings are placed by `MainStory`.
            Story::Body => return Location::Document,
            Story::Header => SourceStory::Header,
            Story::Footer => SourceStory::Footer,
        };
        Location::Paragraph {
            story,
            index: self.paragraph[self.state.story as usize].index,
        }
    }

    fn owner(&self) -> Owner {
        if self.state.nesting >= 2 {
            Owner::Table
        } else if self.state.in_table {
            Owner::Cell
        } else {
            Owner::Body
        }
    }

    fn main_text(&self) -> bool {
        self.state.story == Story::Body
            && matches!(self.state.dest, Destination::Text | Destination::Result)
            && !self.state.aside
    }

    // Paragraphs in successive headers, footers and text boxes share a
    // source-order index. A closing group can end the last one without \par.
    fn position(&mut self, item: SourceToken<'_>) {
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
            } else if story != Story::Body {
                self.paragraph[story as usize].observe(item, closing);
            }
        }
    }

    fn structure(&mut self, item: SourceToken<'_>, at: usize, model: &Tree<'_>) {
        let main = self.main_text();
        if main && produces_content(item) {
            let text = self.state.dest == Destination::Text;
            self.main.content(item, self.owner(), text);
        }
        let name = match item {
            SourceToken::Word { name, .. } => name,
            // An escaped line break is a paragraph mark.
            SourceToken::Symbol(b'\n' | b'\r') => "par",
            _ => return,
        };
        if matches!(name, "cell" | "row")
            && !self.state.fallback
            && matches!(
                self.state.dest,
                Destination::Text | Destination::Result | Destination::NestedTableProperties
            )
        {
            // The parser ends a top-level cell here in any destination.
            let foreign = !(main && self.state.dest == Destination::Text);
            if !foreign {
                let nested = name == "row" || self.state.nesting >= 2;
                let end = if nested { Owner::Table } else { Owner::Cell };
                self.main.end_paragraph(end, nested);
            }
            self.main.cell_end(name == "row", foreign, at, model);
            return;
        }
        if !main || self.state.dest != Destination::Text {
            return;
        }
        match name {
            "nestcell" => self.main.end_paragraph(Owner::Table, true),
            "par" | "sect" => {
                let owner = self.owner();
                self.main.end_paragraph(owner, owner == Owner::Table);
                if owner == Owner::Body {
                    if name == "par" {
                        self.main
                            .body_paragraph(self.state.deleted, self.state.hidden);
                    } else {
                        self.main.locate(|m| &mut m.body, self.main.paragraphs);
                    }
                }
            },
            _ => {},
        }
    }

    fn visit(
        &mut self,
        item: SourceToken<'_>,
        at: usize,
        model: &Tree<'_>,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        self.position(item);
        self.structure(item, at, model);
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
                match name {
                    "intbl" => self.state.in_table = true,
                    "trowd" => self.main.row_definition = true,
                    "itap" => {
                        self.state.nesting = argument.and_then(|n| n.parse().ok()).unwrap_or(0);
                    },
                    "pard" => {
                        self.state.in_table = false;
                        self.state.nesting = 0;
                    },
                    "clbrdrt" | "clbrdrl" | "clbrdrb" | "clbrdrr" | "cldglu" | "cldgll"
                    | "trbrdrt" | "trbrdrl" | "trbrdrb" | "trbrdrr" | "trbrdrh" | "trbrdrv" => {
                        self.main.table_border = true;
                    },
                    "brdrt" | "brdrl" | "brdrb" | "brdrr" | "brdrbtw" | "brdrbar" | "box"
                    | "chbrdr" => self.main.table_border = false,
                    _ => {},
                }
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
                    let reason = Reason::UnreadableColorSelector {
                        control: name.to_owned(),
                        index: index.to_owned(),
                    };
                    if self.state.story == Story::Body
                        && matches!(
                            self.state.dest,
                            Destination::Text
                                | Destination::Result
                                | Destination::NestedTableProperties
                        )
                    {
                        // Row and nested-table definitions name no single cell.
                        let definition =
                            matches!(name, "clcbpat" | "clcfpat" | "trcbpat" | "trcfpat")
                                || name == "brdrcf" && self.main.table_border;
                        let table = self.state.aside
                            || self.state.dest == Destination::NestedTableProperties
                            || definition
                                && (self.main.row_definition || self.owner() != Owner::Body);
                        self.main
                            .add(category, reason, table.then_some(Owner::Table));
                        return Ok(());
                    }
                    self.main.place(category, self.source_location(), reason);
                    return Ok(());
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
                    && self.main_text()
                    && self.state.dest == Destination::Text
                    && self.owner() != Owner::Body
                    && matches!(name, "footnote" | "endnote")
                {
                    // The note survives, but its reference moves out of the cell.
                    let reason = Reason::UnmappedSourceItem {
                        name: format!(r"Body/cell/Text/\{name}"),
                    };
                    self.main.add(Category::Tables, reason, Some(self.owner()));
                }
                if first && !self.state.deleted {
                    self.missing_pictures
                        .enter(&mut self.state.picture_context, name, rec)?;
                }
                if first && self.enter(name, argument, model) {
                    // Fields and note references are separate inlines with no
                    // guaranteed adjacent run from which to recover visibility.
                    if self.state.hidden && matches!(name, "field" | "footnote" | "endnote") {
                        self.unmapped("v", rec)?;
                    }
                    return Ok(());
                }
                if first && matches!(name, "nesttableprops" | "nonesttables") {
                    self.state.aside = true;
                    self.state.fallback = name == "nonesttables";
                }
                if first {
                    match name {
                        "shp" | "shpgrp" | "shpinst" | "shprslt" | "do" => {
                            self.state.dest = Destination::Drawing
                        },
                        "shptxt" | "dptxbxtext" => self.state.dest = Destination::ShapeText,
                        "nesttableprops"
                            if self.state.dest == Destination::Text && self.state.starred =>
                        {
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
            (D::Styles, "cs") if f.starred && self.stack.len() == 3 => D::Styles,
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
                        ("viewkind", Some("4"))
                            | ("nouicompat", None)
                            | ("cbpat", Some("0"))
                            | ("ftnbj", None)
                            | ("fet", Some("0" | "1" | "2"))
                    ) =>
            {
                true
            },
            // The native model has no value for this switch.
            D::Text | D::Styles if name == "hyphpar" && arg == Some("0") => false,
            D::Text if name == "pard" => {
                f.cell = false;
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
            D::Text if matches!(name, "deleted" | "mvf" | "revised") && f.story == Story::Body => {
                f.deleted = matches!(name, "deleted" | "mvf");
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
            D::Text
                if matches!(name, "trowd" | "intbl" | "itap" | "nesttableprops")
                    && f.story == Story::Body =>
            {
                f.cell = !(matches!(name, "intbl" | "itap") && arg == Some("0"));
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
                            | "additive"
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
                        | "macpict"
                        | "dibitmap"
                        | "picw"
                        | "pich"
                        | "picwgoal"
                        | "pichgoal"
                        | "picscalex"
                        | "picscaley"
                        | "piccropl"
                        | "piccropr"
                        | "piccropt"
                        | "piccropb"
                )
            },
            D::List => matches!(
                name,
                "listid" | "listtemplateid" | "listsimple" | "listhybrid"
            ),
            D::Level if run_control(name) => true,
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
                    | "tx"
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
            | "ulthd"
            | "ulthdash"
            | "ulthdashd"
            | "ulthdashdd"
            | "ulhwave"
            | "ulldash"
            | "ulthldash"
            | "ululdbwave"
            | "loch"
            | "hich"
            | "dbch"
            | "accnone"
            | "accdot"
            | "acccomma"
            | "acccircle"
            | "accunderdot"
            | "chbrdr"
            | "chcfpat"
            | "chshdng"
    ) || name.starts_with("chbg")
        || border_control(name)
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
            | "tlth"
            | "lisb"
            | "lisa"
            | "nocwrap"
            | "nowwrap"
            | "nooverflow"
            | "brdrt"
            | "brdrl"
            | "brdrb"
            | "brdrr"
            | "brdrbtw"
            | "brdrbar"
            | "box"
            | "cfpat"
            | "shading"
    ) || name.starts_with("bg")
        || border_control(name)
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
            | "pgnrestart"
            | "pgncont"
            | "pgndec"
            | "pgnucrm"
            | "pgnlcrm"
            | "pgnucltr"
            | "pgnlcltr"
            | "linemod"
            | "linex"
            | "linestarts"
            | "lineppage"
            | "linerestart"
            | "linecont"
            | "sectlinegrid"
            | "sectspecifyl"
            | "sectspecifycl"
            | "sectspecifygenN"
            | "sectdefaultcl"
            | "vertalt"
            | "vertalc"
            | "vertalj"
            | "vertalb"
    )
}
fn table_control(name: &str) -> bool {
    // The four sides of a distance and of its unit.
    let distance = |prefix| {
        name.strip_prefix(prefix).is_some_and(|side: &str| {
            matches!(
                side.strip_prefix('f').unwrap_or(side),
                "l" | "t" | "b" | "r"
            )
        })
    };
    matches!(
        name,
        "cellx"
            | "ts"
            | "trql"
            | "trqr"
            | "trqc"
            | "trgaph"
            | "trleft"
            | "trftsWidth"
            | "trwWidth"
            | "trautofit"
            | "tblind"
            | "tblindtype"
            | "taprtl"
            | "trcbpat"
            | "trcfpat"
            | "trshdng"
            | "trbrdrt"
            | "trbrdrl"
            | "trbrdrb"
            | "trbrdrr"
            | "trbrdrh"
            | "trbrdrv"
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
            | "clFitText"
            | "clNoWrap"
            | "cltxlrtb"
            | "cltxtbrl"
            | "cltxbtlr"
            | "cltxlrtbv"
            | "cltxtbrlv"
            | "clcbpat"
            | "clcfpat"
            | "clshdng"
            | "clbrdrt"
            | "clbrdrl"
            | "clbrdrb"
            | "clbrdrr"
    ) || border_control(name)
        || name.starts_with("clbg")
        || distance("clpad")
        || distance("trpadd")
        || distance("trspd")
}

/// The style, line and colour of a border.
fn border_control(name: &str) -> bool {
    matches!(
        name,
        "brdrw" | "brdrcf" | "brsp" | "brdrsh" | "brdrnone" | "brdrnil"
    ) || decoration::is_border_style(name)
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
