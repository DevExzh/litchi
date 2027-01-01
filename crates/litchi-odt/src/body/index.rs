//! One-pass construction of the body [`Tree`].

use litchi_core::{Error, Result};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

use super::xml::{Ns, Prefixes, attribute};
use super::{AutomaticInsert, Kind, NONE, NodeData, StyleData, StylePart, Tree};

/// The most nodes one body index holds.
const MAX_NODES: usize = 4_000_000;
/// The deepest element nesting the index follows.
const MAX_DEPTH: usize = 4_096;

/// What an open element contributes to the index.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Open {
    /// Outside `office:text`, or an element without index meaning.
    Plain,
    HeaderRows,
    Numbered(u32),
    CommentEnd(u32),
    Index(u32),
    Revision(u32),
    /// An indexed element.
    Node(u32),
    /// A subtree the index skips (tracked changes, forms, declarations).
    Excluded,
    Forms,
    Control(u32),
    /// `text:s`, `text:tab` or `text:line-break` written with an end tag.
    Space,
    /// `office:automatic-styles` of `content.xml`.
    AutomaticStyles,
    /// A `style:style` declaration being read.
    Style(u32),
    /// The `office:text` root.
    Body,
}

struct Builder<'x> {
    masters: bool,
    xml: &'x str,
    prefixes: Prefixes,
    nodes: Vec<NodeData>,
    numbered: Vec<super::numbering::Wrapper>,
    controls: Vec<super::controls::Source>,
    comment_ends: Vec<(u32, std::ops::Range<u32>)>,
    revisions: Option<Box<super::revisions::Index>>,
    indexes: Vec<std::ops::Range<u32>>,
    contents: Vec<u32>,
    native_ids: Vec<(Box<str>, u32)>,
    list_ids: Vec<(Box<str>, u32)>,
    styles: Vec<StyleData>,
    stack: Vec<Open>,
    /// The open character-data run and its container.
    segment: Option<(u32, u32)>,
    // Carry the paragraph's whitespace state across inline boundaries.
    last_space: bool,
    automatic_insert: Option<AutomaticInsert>,
    body_start: Option<u32>,
}

pub(super) fn build(content: &str, styles: Option<&str>) -> Result<Tree> {
    build_part(content, styles, false)
}

// The two parts have independent automatic style namespaces. Both inherit
// common styles from styles.xml.
pub(super) fn build_part(content: &str, styles: Option<&str>, masters: bool) -> Result<Tree> {
    if u32::try_from(content.len()).is_err() {
        return Err(Error::InvalidFormat(
            "ODT content.xml exceeds the body index's 4 GiB address space".to_string(),
        ));
    }
    let mut builder = Builder {
        masters,
        xml: content,
        prefixes: Prefixes::styles(content),
        nodes: Vec::new(),
        numbered: Vec::new(),
        list_ids: Vec::new(),
        controls: Vec::new(),
        comment_ends: Vec::new(),
        native_ids: Vec::new(),
        revisions: None,
        indexes: Vec::new(),
        contents: Vec::new(),
        styles: Vec::new(),
        stack: Vec::new(),
        segment: None,
        last_space: true,
        automatic_insert: None,
        body_start: None,
    };
    builder.run()?;
    if builder.nodes.is_empty() {
        return Err(Error::InvalidFormat(
            "ODT content.xml has no office:text body".to_string(),
        ));
    }
    let automatic_insert = match builder.automatic_insert {
        Some(insert) => insert,
        None => AutomaticInsert::Create(builder.body_start.ok_or_else(|| {
            Error::InvalidFormat("ODT content.xml has no office:body".to_string())
        })?),
    };
    let automatic_names = super::names::index(&mut builder.styles, 0, content, &builder.prefixes);
    let mut has_common_formatting = false;
    let mut styles_out = builder.styles;
    let style_prefixes = styles.map(Prefixes::styles).unwrap_or_default();
    let mut common_names = Vec::new();
    let mut common_insert = None;
    let mut shared_automatic = None;
    let mut story_changes = false;
    if let Some(styles_xml) = styles {
        let first = styles_out.len();
        shared_automatic = common_styles(
            styles_xml,
            &style_prefixes,
            &mut styles_out,
            &mut common_insert,
            &mut story_changes,
        )?;
        has_common_formatting = styles_out[first..]
            .iter()
            .any(|s| s.text.is_some() || s.paragraph.is_some());
        common_names = super::names::index(&mut styles_out, first, styles_xml, &style_prefixes);
    }
    super::names::sort_names(&mut builder.list_ids);
    super::names::sort_names(&mut builder.native_ids);
    Ok(Tree {
        prefixes: builder.prefixes,
        style_prefixes,
        nodes: builder.nodes,
        numbered: builder.numbered,
        list_ids: builder.list_ids,
        native_ids: builder.native_ids,
        revisions: builder.revisions,
        story_changes,
        indexes: builder.indexes,
        contents: builder.contents,
        lists: Default::default(),
        comments: Default::default(),
        comment_runs: Default::default(),
        controls: builder.controls,
        control_values: Default::default(),
        comment_ends: builder.comment_ends,
        links: Default::default(),
        rebound_prefixes: Default::default(),
        styles: styles_out,
        automatic_names,
        common_names,
        has_common_formatting,
        common_insert,
        display_names: Default::default(),
        data_formats: Default::default(),
        writer_grid: Default::default(),
        column_defaults: Default::default(),
        automatic_insert,
        shared_automatic,
    })
}

fn xml_error(error: impl std::fmt::Display) -> Error {
    Error::InvalidFormat(format!("ODT content.xml is not well-formed: {error}"))
}

impl Builder<'_> {
    fn run(&mut self) -> Result<()> {
        let offsets = crate::core::private::XmlOffsets::new(self.xml);
        let mut reader = Reader::from_str(self.xml);
        reader.config_mut().trim_text(false);
        reader.config_mut().expand_empty_elements = false;
        loop {
            let start = offsets.position_u32(reader.buffer_position())?;
            let event = reader.read_event().map_err(xml_error)?;
            let end = offsets.position_u32(reader.buffer_position())?;
            match event {
                Event::Start(tag) => {
                    if self.stack.len() >= MAX_DEPTH {
                        return Err(Error::InvalidFormat(format!(
                            "ODT content.xml nests deeper than {MAX_DEPTH} elements"
                        )));
                    }
                    let open = self.open(&tag, start, end, false)?;
                    self.stack.push(open);
                },
                Event::Empty(tag) => {
                    self.open(&tag, start, end, true)?;
                },
                Event::End(_) => {
                    let open = self.stack.pop().unwrap_or(Open::Plain);
                    self.close(open, start, end);
                },
                Event::Text(text) => {
                    let whitespace = text.iter().all(u8::is_ascii_whitespace);
                    self.character_data(
                        start,
                        end,
                        whitespace && text.contains(&b'\n'),
                        text.last().is_some_and(u8::is_ascii_whitespace),
                    );
                },
                Event::CData(data) => {
                    self.character_data(start, end, false, data.last() == Some(&b' '));
                },
                Event::GeneralRef(reference) => {
                    let space = matches!(reference.resolve_char_ref(), Ok(Some(' ')));
                    self.character_data(start, end, false, space);
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(())
    }

    /// The innermost indexed node and whether it is the direct parent.
    fn container(&self) -> Option<(u32, bool)> {
        let mut direct = true;
        for open in self.stack.iter().rev() {
            match open {
                Open::Node(id) => return Some((*id, direct)),
                Open::Excluded | Open::Forms => return None,
                Open::Body => return Some((0, direct)),
                Open::Plain
                | Open::Control(_)
                | Open::HeaderRows
                | Open::Space
                | Open::Numbered(_)
                | Open::Revision(_)
                | Open::Index(_)
                | Open::CommentEnd(_) => direct = false,
                Open::AutomaticStyles | Open::Style(_) => return None,
            }
        }
        None
    }

    fn in_body(&self) -> bool {
        self.stack.iter().any(|open| matches!(open, Open::Body))
            && !self
                .stack
                .iter()
                .any(|open| matches!(open, Open::Excluded | Open::Forms))
    }

    fn character_data(&mut self, start: u32, end: u32, formatting: bool, last_space: bool) {
        if !self.in_body() {
            return;
        }
        let Some((container, direct)) = self.container() else {
            return;
        };
        let preceding_space = std::mem::replace(&mut self.last_space, last_space);
        let owner = &mut self.nodes[container as usize];
        if !formatting && (owner.kind == Kind::Span || !direct && owner.kind.holds_runs()) {
            owner.owns_text = true;
        }
        if !direct || !owner.kind.holds_runs() {
            return;
        }
        match self.segment {
            Some((segment, owner)) if owner == container => {
                let data = &mut self.nodes[segment as usize];
                data.end = end;
                data.close_start = end;
            },
            _ => {
                if formatting {
                    return;
                }
                if let Ok(id) = self.push_node(Kind::Text, container, start, start, end, end) {
                    self.nodes[id as usize].preceding_space = preceding_space;
                    self.segment = Some((id, container));
                }
            },
        }
    }

    fn open(&mut self, tag: &BytesStart<'_>, start: u32, end: u32, empty: bool) -> Result<Open> {
        let name = tag.name();
        let name = name.as_ref();
        if !self.in_body() {
            let resolved = self.prefixes.style_name(start, name);
            return Ok(self.open_outside(resolved, start, end, empty));
        }
        let resolved = self.prefixes.resolve(name);
        let Some((ns, local)) = resolved else {
            self.segment = None;
            return Ok(Open::Plain);
        };
        // White space elements extend the current character-data run.
        if ns == Ns::Text && matches!(local, b"s" | b"tab" | b"line-break" | b"soft-page-break") {
            self.character_data(start, end, false, false);
            return Ok(if empty { Open::Plain } else { Open::Space });
        }
        self.segment = None;
        if super::text::separates_spaces(ns, local) {
            self.last_space = false;
        }
        if ns == Ns::Office
            && local == b"annotation-end"
            && let Some((mut parent, _)) = self.container()
        {
            while self.nodes[parent as usize].kind == Kind::Span {
                parent = self.nodes[parent as usize].parent;
            }
            let index = self.comment_ends.len();
            self.comment_ends.push((parent, start..end));
            return Ok(if empty {
                Open::Plain
            } else {
                Open::CommentEnd(index as u32)
            });
        }
        if ns == Ns::Office && local == b"forms" {
            return Ok(Open::Forms);
        }
        if excluded(ns, local) {
            if ns == Ns::Text && local == b"tracked-changes" && !empty {
                self.revisions.get_or_insert_with(Default::default);
            }
            return Ok(Open::Excluded);
        }
        if self.revisions.is_some()
            && ns == Ns::Text
            && matches!(local, b"change" | b"change-start" | b"change-end")
            && let Some((parent, direct)) = self.container()
            && let Some(index) = &mut self.revisions
        {
            index
                .markers
                .push((start..end, super::NodeId(parent), direct));
        }
        if (ns, local) == (Ns::Table, b"table-header-rows".as_slice()) {
            return Ok(Open::HeaderRows);
        }
        if ns == Ns::Text && matches!(local, b"numbered-paragraph" | b"list" | b"list-item") {
            // Keep an authored paragraph at its original address. A nested
            // list below the paragraph itself is still indexed normally.
            if self.numbered.last().is_some_and(|w| {
                w.group != 0 && w.node as usize == self.nodes.len() && w.end == w.open_end
            }) {
                return Ok(Open::Plain);
            }
            let tag = &self.xml[start as usize..end as usize];
            let mut first = None;
            if local == b"list"
                && tag.contains("xml:id")
                && let Some(id) = attribute(tag, &self.prefixes, Ns::Xml, "id")
            {
                // Earlier versions kept the identity in an empty list.
                let own = id.starts_with("litchiList");
                let anchor = own && empty && tag.matches('=').count() == 1;
                if own && tag.contains("litchi_") {
                    first = Some(id.clone());
                }
                self.native_ids
                    .push((id.into_owned().into_boxed_str(), start));
                if anchor {
                    return Ok(Open::Plain);
                }
            }
            let legacy = local == b"numbered-paragraph";
            let id = if legacy {
                attribute(tag, &self.prefixes, Ns::Text, "list-id")
            } else if local == b"list" && tag.contains("litchi_") {
                attribute(tag, &self.prefixes, Ns::Text, "continue-list").or(first)
            } else {
                None
            };
            let group = if legacy {
                0
            } else {
                id.as_deref()
                    .and_then(super::numbering::group_id)
                    .unwrap_or_default()
            };
            if !empty && (legacy || group != 0) {
                if let Some(id) = id
                    && self
                        .list_ids
                        .last()
                        .is_none_or(|(prev, _)| prev.as_ref() != id)
                {
                    self.list_ids
                        .push((id.into_owned().into_boxed_str(), self.nodes.len() as u32));
                }
                let i = self.numbered.len();
                self.numbered.push(super::numbering::Wrapper {
                    node: self.nodes.len() as u32,
                    group,
                    bullet: tag.contains("litchi_Bullet"),
                    start,
                    open_end: end,
                    close: end,
                    end,
                });
                return Ok(Open::Numbered(i as u32));
            }
        }
        let Some(kind) = self.kind(ns, local, start, end) else {
            if (ns == Ns::Draw && local == b"control")
                || (ns == Ns::Loext && local == b"content-control")
            {
                let mut owner = 0;
                if ns == Ns::Loext {
                    let Some((mut id, _)) = self.container() else {
                        return Ok(Open::Plain);
                    };
                    while matches!(self.nodes[id as usize].kind, Kind::Span | Kind::Hyperlink) {
                        id = self.nodes[id as usize].parent;
                    }
                    if !matches!(
                        self.nodes[id as usize].kind,
                        Kind::Paragraph | Kind::Heading
                    ) {
                        return Ok(Open::Plain);
                    }
                    owner = id;
                }
                return Ok(self.control(owner, start, end, empty));
            }
            if ns == Ns::Text
                && matches!(
                    local,
                    b"table-of-content"
                        | b"illustration-index"
                        | b"table-index"
                        | b"object-index"
                        | b"user-index"
                        | b"alphabetical-index"
                        | b"bibliography"
                )
            {
                let index = self.indexes.len() as u32;
                if local == b"table-of-content" {
                    self.contents.push(index);
                }
                self.indexes.push(start..end);
                return Ok(Open::Index(index));
            }
            return Ok(Open::Plain);
        };
        let Some((mut parent, _)) = self.container() else {
            return Ok(Open::Plain);
        };
        // Keep nested spans for effective formatting. Other nodes inside a
        // run (e.g. notes) still belong to the enclosing paragraph.
        while kind != Kind::Span && self.nodes[parent as usize].kind == Kind::Span {
            parent = self.nodes[parent as usize].parent;
        }
        if matches!(kind, Kind::Paragraph | Kind::Heading) {
            self.last_space = true;
        }
        let id = if empty {
            self.push_node(kind, parent, start, end, end, end)?
        } else {
            self.push_node(kind, parent, start, end, NONE, NONE)?
        };
        Ok(if empty { Open::Plain } else { Open::Node(id) })
    }

    fn control(&mut self, owner: u32, start: u32, end: u32, empty: bool) -> Open {
        let i = self.controls.len() as u32;
        self.controls.push(super::controls::Source {
            parent: super::NodeId(owner),
            start,
            open_end: end,
            close: end,
            end,
        });
        if empty { Open::Plain } else { Open::Control(i) }
    }

    fn open_outside(
        &mut self,
        resolved: Option<(Ns, &[u8])>,
        start: u32,
        end: u32,
        empty: bool,
    ) -> Open {
        let Some((ns, local)) = resolved else {
            return self.inside_style(None, start, end);
        };
        match (ns, local) {
            (Ns::Form, local) if self.stack.last() == Some(&Open::Forms) => {
                if local == b"form" {
                    Open::Forms
                } else {
                    self.control(0, start, end, empty)
                }
            },
            (Ns::Text, b"changed-region") if self.stack.last() == Some(&Open::Excluded) => {
                if let Some(index) = &mut self.revisions {
                    index.regions.push(start..end);
                    return Open::Revision((index.regions.len() - 1) as u32);
                }
                Open::Plain
            },
            (Ns::Office, b"automatic-styles") if self.stack.len() == 1 => {
                if empty {
                    self.automatic_insert = Some(AutomaticInsert::Expand(start, end));
                    Open::Plain
                } else {
                    Open::AutomaticStyles
                }
            },
            (Ns::Office, b"body") if self.stack.len() == 1 => {
                self.body_start = Some(start);
                Open::Plain
            },
            (Ns::Office, name)
                if self.nodes.is_empty()
                    && if self.masters {
                        name == b"master-styles" && self.stack.len() == 1
                    } else {
                        name == b"text" && self.stack.len() == 2 && self.body_start.is_some()
                    } =>
            {
                self.body_start.get_or_insert(start);
                let close = if empty { end } else { NONE };
                self.nodes.push(NodeData {
                    kind: Kind::Body,
                    preceding_space: true,
                    header_row: false,
                    owns_text: false,
                    parent: NONE,
                    first_child: NONE,
                    last_child: NONE,
                    next_sibling: NONE,
                    start,
                    open_end: end,
                    close_start: close,
                    end: close,
                });
                if empty { Open::Plain } else { Open::Body }
            },
            (Ns::Style, b"style") if matches!(self.stack.last(), Some(Open::AutomaticStyles)) => {
                let index = self.styles.len() as u32;
                self.styles.push(StyleData {
                    effective: Default::default(),
                    family: super::names::Family::Other,
                    part: StylePart::Automatic,
                    start,
                    open_end: end,
                    end,
                    text: None,
                    paragraph: None,
                    cell: None,
                });
                if empty {
                    Open::Plain
                } else {
                    Open::Style(index)
                }
            },
            _ => self.inside_style(Some((ns, local)), start, end),
        }
    }

    /// Record a property child of the style being read.
    fn inside_style(&mut self, resolved: Option<(Ns, &[u8])>, start: u32, end: u32) -> Open {
        if let (Some(Open::Style(index)), Some((Ns::Style, local))) = (self.stack.last(), resolved)
        {
            let style = &mut self.styles[*index as usize];
            match local {
                b"text-properties" => style.text = Some(start..end),
                b"paragraph-properties" => style.paragraph = Some(start..end),
                b"table-cell-properties" => style.cell = Some(start..end),
                _ => {},
            }
        }
        Open::Plain
    }

    fn kind(&self, ns: Ns, local: &[u8], start: u32, end: u32) -> Option<Kind> {
        Some(match (ns, local) {
            (Ns::Text, b"p") => Kind::Paragraph,
            (Ns::Text, b"h") => Kind::Heading,
            (Ns::Text, b"span") => Kind::Span,
            (Ns::Text, b"a") => Kind::Hyperlink,
            (Ns::Text, b"list") => Kind::List,
            (Ns::Text, b"list-item" | b"list-header") => Kind::ListItem,
            (Ns::Text, b"section") => Kind::Section,
            (Ns::Text, b"note") => {
                let tag = &self.xml[start as usize..end as usize];
                match attribute(tag, &self.prefixes, Ns::Text, "note-class").as_deref() {
                    Some("endnote") => Kind::Endnote,
                    _ => Kind::Footnote,
                }
            },
            (Ns::Text, b"bookmark" | b"bookmark-start") => Kind::Bookmark,
            (Ns::Table, b"table") => Kind::Table,
            (Ns::Table, b"table-row") => Kind::Row,
            (Ns::Table, b"table-cell") => Kind::Cell,
            (Ns::Table, b"covered-table-cell") => Kind::CoveredCell,
            (Ns::Draw, b"frame") => Kind::Frame,
            (Ns::Draw, b"image") => Kind::Image,
            (Ns::Draw, b"text-box") => Kind::TextBox,
            (Ns::Office, b"annotation") => Kind::Annotation,
            _ => return None,
        })
    }

    fn push_node(
        &mut self,
        kind: Kind,
        parent: u32,
        start: u32,
        open_end: u32,
        close_start: u32,
        end: u32,
    ) -> Result<u32> {
        if self.nodes.len() >= MAX_NODES {
            return Err(Error::InvalidFormat(format!(
                "ODT body holds more than {MAX_NODES} indexed elements"
            )));
        }
        let id = self.nodes.len() as u32;
        self.nodes.push(NodeData {
            kind,
            preceding_space: self.last_space,
            owns_text: kind == Kind::Text,
            header_row: kind == Kind::Row && self.stack.last() == Some(&Open::HeaderRows),
            parent,
            first_child: NONE,
            last_child: NONE,
            next_sibling: NONE,
            start,
            open_end,
            close_start,
            end,
        });
        let parent_data = &mut self.nodes[parent as usize];
        let previous = parent_data.last_child;
        parent_data.last_child = id;
        if previous == NONE {
            parent_data.first_child = id;
        } else {
            self.nodes[previous as usize].next_sibling = id;
        }
        Ok(id)
    }

    fn close(&mut self, open: Open, start: u32, end: u32) {
        match open {
            Open::Revision(i) => {
                if let Some(index) = &mut self.revisions {
                    index.regions[i as usize].end = end;
                }
            },
            Open::Index(i) => self.indexes[i as usize].end = end,
            Open::CommentEnd(i) => self.comment_ends[i as usize].1.end = end,
            Open::Numbered(i) => {
                let wrapper = &mut self.numbered[i as usize];
                wrapper.close = start;
                wrapper.end = end;
            },
            Open::Node(id) => {
                let data = &mut self.nodes[id as usize];
                if matches!(
                    data.kind,
                    Kind::Footnote | Kind::Endnote | Kind::Annotation | Kind::Frame
                ) {
                    self.last_space = data.preceding_space;
                }
                data.close_start = start;
                data.end = end;
                if self.segment.is_some_and(|(_, owner)| owner == id) {
                    self.segment = None;
                }
            },
            Open::Body => {
                let data = &mut self.nodes[0];
                data.close_start = start;
                data.end = end;
                self.segment = None;
            },
            Open::Space => {
                if let Some((segment, _)) = self.segment {
                    let data = &mut self.nodes[segment as usize];
                    data.end = end;
                    data.close_start = end;
                }
            },
            Open::AutomaticStyles => {
                self.automatic_insert = Some(AutomaticInsert::Before(start));
            },
            Open::Style(index) => {
                self.styles[index as usize].end = end;
            },
            Open::Plain | Open::HeaderRows => {
                if self.in_body() {
                    self.segment = None;
                }
            },
            Open::Control(i) => {
                let source = &mut self.controls[i as usize];
                source.close = start;
                source.end = end;
                if self.in_body() {
                    self.segment = None;
                }
            },
            Open::Excluded | Open::Forms => {},
        }
    }
}

/// Subtrees whose content is not part of the visible body.
fn excluded(ns: Ns, local: &[u8]) -> bool {
    matches!(
        (ns, local),
        (
            Ns::Text,
            b"tracked-changes"
                | b"sequence-decls"
                | b"variable-decls"
                | b"user-field-decls"
                | b"dde-connection-decls"
                | b"note-citation"
        ) | (Ns::Office, b"binary-data")
            | (Ns::Draw, b"object" | b"object-ole")
            | (Ns::Svg, b"title" | b"desc")
            | (Ns::Dc, _)
            | (Ns::Meta, b"date-string")
    )
}

/// Index the `style:style` declarations of `office:styles` in `styles.xml`.
fn common_styles(
    xml: &str,
    prefixes: &Prefixes,
    out: &mut Vec<StyleData>,
    common_insert: &mut Option<AutomaticInsert>,
    story_changes: &mut bool,
) -> Result<Option<std::ops::Range<u32>>> {
    let mut automatic = None;
    let mut insert = None;
    let offsets = crate::core::private::XmlOffsets::new(xml);
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);
    let mut depth = 0usize;
    let mut in_styles = false;
    let mut current: Option<usize> = None;
    loop {
        let start = offsets.position_u32(reader.buffer_position())?;
        let event = reader
            .read_event()
            .map_err(|error| Error::InvalidFormat(format!("ODT styles.xml: {error}")))?;
        let end = offsets.position_u32(reader.buffer_position())?;
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let empty = matches!(xml.as_bytes().get(end as usize - 2), Some(b'/'));
                let name = tag.name();
                let resolved = prefixes.style_name(start, name.as_ref());
                match resolved {
                    Some((Ns::Text, b"changed-region")) => *story_changes = true,
                    Some((Ns::Office, b"automatic-styles")) if depth == 1 && empty => {
                        automatic = Some(start..end);
                        insert.get_or_insert(AutomaticInsert::Create(start));
                    },
                    Some((Ns::Office, b"styles")) if depth == 1 => {
                        if empty {
                            insert = Some(AutomaticInsert::Expand(start, end));
                        } else {
                            in_styles = true;
                        }
                    },
                    Some((Ns::Office, b"automatic-styles" | b"master-styles"))
                        if depth == 1 && insert.is_none() =>
                    {
                        insert = Some(AutomaticInsert::Create(start))
                    },
                    Some((Ns::Style, b"style")) if in_styles && depth == 2 => {
                        out.push(StyleData {
                            effective: Default::default(),
                            family: super::names::Family::Other,
                            part: StylePart::Common,
                            start,
                            open_end: end,
                            end,
                            text: None,
                            paragraph: None,
                            cell: None,
                        });
                        if !empty {
                            current = Some(out.len() - 1);
                        }
                    },
                    Some((Ns::Style, local)) if current.is_some() && depth == 3 => {
                        if let Some(index) = current {
                            match local {
                                b"text-properties" => out[index].text = Some(start..end),
                                b"paragraph-properties" => {
                                    out[index].paragraph = Some(start..end);
                                },
                                b"table-cell-properties" => out[index].cell = Some(start..end),
                                _ => {},
                            }
                        }
                    },
                    _ => {},
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(tag) => {
                depth = depth.saturating_sub(1);
                if depth == 1 && prefixes.is(tag.name().as_ref(), Ns::Office, "automatic-styles") {
                    automatic = Some(start..start);
                }
                if depth == 2 {
                    if let Some(index) = current.take() {
                        out[index].end = end;
                    }
                }
                if depth == 0 && insert.is_none() {
                    insert = Some(AutomaticInsert::Create(start));
                }
                if depth == 1 && in_styles {
                    insert = Some(AutomaticInsert::Before(start));
                    in_styles = false;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    *common_insert = insert;
    Ok(automatic)
}
