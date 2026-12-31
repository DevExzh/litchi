//! Use the main-story change writers on a single story in its original
//! namespace scope. IDs belong to the part, including unselected notes.
use super::{
    Commit, Docx, DocxEditor, Kind, Metadata, Node, Reader, Result, element::refusal, identifiers,
    main_part, mark::bad_xml,
};
use crate::format::docx::{
    nav, nested,
    node::Value,
    parts::{self, PartValue, source_or},
    review::{self, boxes::Story, stories::StoryEdit},
};
use litchi_core::Position;
use litchi_docx::{
    BlockKind, Blocks, SemanticLimits,
    document::{raw::Tree, substitute::StoryKind},
};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{NsReader, events::Event};
use std::{ops::Range, sync::Arc};

pub(in crate::format::docx) fn secondary(node: &Node<'_>) -> bool {
    node.address.steps().iter().take(2).any(|s| {
        matches!(
            s.kind,
            Kind::Header
                | Kind::Footer
                | Kind::Footnote
                | Kind::Endnote
                | Kind::Comment
                | Kind::TextBox
        )
    })
}

fn blocked() -> crate::Error {
    refusal("select a paragraph or run in a single Word story")
}

pub(in crate::format::docx) struct Context<'a> {
    pub blocks: &'a Blocks,
    pub preceding: usize,
    pub limits: &'a SemanticLimits,
    pub allocate: &'a mut dyn FnMut() -> Result<i64>,
}

impl Context<'_> {
    fn apply(
        &mut self,
        story: &Story,
        before: &[u8],
        edit: Edit<'_>,
        changes: &mut Edits,
    ) -> Result<()> {
        let mut tree = Tree::from_xml(story.xml.as_ref().clone(), Default::default())?;
        let after = edit(&mut tree, self)?;
        let inner = story.interior(&after)?;
        if inner != &before[story.span.clone()] {
            changes.push((story.span.clone(), inner.to_vec()));
        }
        Ok(())
    }

    pub(in crate::format::docx) fn position(&self, node: &Node<'_>) -> Result<Position> {
        let p = node
            .address
            .steps()
            .iter()
            .rev()
            .find(|s| s.kind == Kind::Paragraph)
            .ok_or_else(blocked)?;
        self.blocks
            .nth(BlockKind::Paragraph, Position::new(p.ordinal as usize))
            .and_then(|b| b.direct_position())
            .and_then(|n| n.get().checked_sub(self.preceding))
            .map(Position::new)
            .ok_or_else(|| refusal("select a paragraph outside a wrapper"))
    }
}

type Edits = Vec<(Range<usize>, Vec<u8>)>;
type Edit<'a> = &'a mut dyn FnMut(&mut Tree, &mut Context<'_>) -> Result<Arc<Vec<u8>>>;

impl Metadata {
    pub(in crate::format::docx) fn in_story(
        &self,
        doc: &Docx,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        budget: usize,
        edit: Edit<'_>,
    ) -> Result<Commit> {
        let mut owner = nodes[0].clone();
        while matches!(owner.kind, Kind::Paragraph | Kind::Run) {
            owner = nested::parent_node(owner.docx, &owner)?;
        }
        if nodes
            .iter()
            .any(|n| !n.address.steps().starts_with(owner.address.steps()))
        {
            return Err(blocked());
        }
        let blocks = nav::container_of(&owner)?.ok_or_else(blocked)?;
        doc.publish_stories(editor, budget, nodes.len(), true, |main, limits, _, _| {
            let mut related = None;
            let mut item = None;
            let before = match &owner.value {
                Value::Mark(_) if owner.kind == Kind::TextBox => main.clone(),
                Value::Part(PartValue::Story(i)) => {
                    let name = parts::stories(doc)?
                        .get(*i as usize)
                        .ok_or_else(blocked)?
                        .part()
                        .name();
                    let kind = if owner.kind == Kind::Header {
                        StoryKind::Header
                    } else {
                        StoryKind::Footer
                    };
                    let xml = parts::story_xml(doc, *i as usize)?;
                    related = Some((name.to_owned(), kind));
                    xml
                },
                value => {
                    let (kind, tag, id) = match value {
                        Value::Comment(comment) => {
                            (StoryKind::Comments, b"comment".as_slice(), comment.id())
                        },
                        Value::Part(PartValue::Note(kind, i)) => {
                            let id = parts::notes(doc, *kind)?
                                .get(*i as usize)
                                .ok_or_else(blocked)?
                                .id();
                            if owner.kind == Kind::Footnote {
                                (StoryKind::Footnotes, b"footnote".as_slice(), id)
                            } else {
                                (StoryKind::Endnotes, b"endnote".as_slice(), id)
                            }
                        },
                        _ => return Err(blocked()),
                    };
                    item = Some((tag, id));
                    let parts = source_or(doc, |p| p.story_parts(), |p| p.story_parts())?;
                    let mut matches = parts.iter().filter(|p| p.kind() == kind);
                    let name = matches.next().ok_or_else(blocked)?.name();
                    if matches.next().is_some() {
                        return Err(refusal(
                            "resolve the duplicate story relationships before tracking this change",
                        ));
                    }
                    related = Some((name.to_owned(), kind));
                    source_or(doc, |p| p.part_xml(name), |p| p.part_xml(name))?
                        .ok_or_else(blocked)?
                },
            };
            let reader = Reader::new(limits.revisions_value());
            let records = reader.main_xml(&before)?;
            let mut ids = identifiers(&records);
            let mut requested = self.id.as_ref();
            let mut ctx = Context {
                preceding: 0,
                blocks: &blocks,
                limits,
                allocate: &mut || ids(requested.take()),
            };
            let mut changes = Vec::new();
            if let Some((_, kind)) = &related {
                if !review::stories::matches_root(&before, *kind)? {
                    return Err(refusal("the story root does not match its relationship"));
                }
                let story = locate(&before, item)?;
                ctx.apply(&story, &before, edit, &mut changes)?;
            } else {
                self.track_box(
                    main,
                    &owner,
                    &nodes[0],
                    &records,
                    &mut ctx,
                    edit,
                    &mut changes,
                )?;
            }
            if changes.is_empty() {
                return Ok((main.clone(), Vec::new()));
            }
            // An outer table deletion is outside a text box's own snapshot.
            if related.is_none() {
                super::change::check_deletions(&before, &records, &changes)?;
            }
            let after = main_part::splice(&before, changes, budget)?;
            reader.main_xml(&after)?;
            let Some((name, _)) = related else {
                return Ok((after, Vec::new()));
            };
            let name = litchi_opc::PackURI::new(name).map_err(litchi_docx::Error::Uri)?;
            Ok((
                main.clone(),
                vec![StoryEdit {
                    name,
                    before,
                    after,
                }],
            ))
        })
    }
}

// Select by the reader's Word ID. Markup compatibility can strip
// attributes from the visible fragment, so it need not match bytewise.
fn locate(xml: &[u8], item: Option<(&[u8], u32)>) -> Result<Story> {
    let mut reader = NsReader::from_reader(xml);
    let mut root = true;
    let mut found = None;
    loop {
        match reader.read_event().map_err(bad_xml)? {
            Event::Start(tag) => {
                if root && item.is_some() {
                    root = false;
                    continue;
                }
                let mut selected = item.is_none();
                if let Some((name, id)) = item
                    && tag.local_name().as_ref() == name
                    && review::word(reader.resolver().resolve_element(tag.name()).0)
                {
                    for attr in tag.checked_attributes() {
                        let attr = attr.map_err(|_| blocked())?;
                        if attr.key.local_name().as_ref() == b"id"
                            && review::word(reader.resolver().resolve_attribute(attr.key).0)
                        {
                            let value = attr
                                .normalized_value(quick_xml::XmlVersion::Explicit1_0)
                                .map_err(|_| blocked())?;
                            selected = value.trim().parse() == Ok(id);
                        }
                    }
                }
                if selected {
                    if found.is_some() {
                        return Err(blocked());
                    }
                    found = Some(Story::read(&mut reader, &tag, xml, false, true)?);
                } else {
                    reader.read_to_end(tag.name()).map_err(bad_xml)?;
                }
            },
            Event::End(_) | Event::Eof => break,
            _ => {},
        }
    }
    found.ok_or_else(blocked)
}

impl Metadata {
    pub(in crate::format::docx) fn add_story(
        &self,
        doc: &Docx,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &crate::NewNode<'_>,
        props: &crate::Props<'_>,
        paragraph: bool,
    ) -> Result<(Commit, litchi_core::selector::Path<'static>)> {
        use super::{ElementPath, Target, element::path_with, paragraph_at};
        let budget = match &editor {
            DocxEditor::Source(e) => e.max_snapshot_bytes_value(),
            DocxEditor::Edit(e) => e.max_snapshot_bytes_value(),
            DocxEditor::Unsigned(_) => None,
        }
        .unwrap_or(usize::MAX);
        let fill = doc.covers_fill(props, parent)?;
        let mut added = None;
        let commit = self.in_story(
            doc,
            editor,
            std::slice::from_ref(parent),
            budget,
            &mut |tree, ctx| {
                let target = if paragraph && parent.kind != Kind::Paragraph {
                    let p = super::super::new_paragraph(props, fill)?;
                    let anchor = doc.story_anchor(parent, node.placement())?;
                    let at = tree.insert_paragraph_at(&ElementPath::body(), anchor, &p)?;
                    let pos = super::story::added_position(parent, Kind::Paragraph, at)?;
                    added = Some((Kind::Paragraph, pos));
                    Target::Paragraph(at, !p.runs().is_empty())
                } else if !paragraph && parent.kind == Kind::Paragraph {
                    let run = super::super::new_run(props, fill)?;
                    let (at, index) = doc.story_run_anchor(parent, node)?;
                    let p = ctx.position(parent)?;
                    let r = tree.insert_run_at(&paragraph_at(p), at, &run)?;
                    added = Some((Kind::Run, Position::new(index)));
                    Target::Run(p, r)
                } else {
                    return Err(blocked());
                };
                let reader = Reader::new(ctx.limits.revisions_value());
                let revisions = reader.main_xml(tree.source().xml_bytes())?;
                super::insertions(
                    tree.projected(),
                    &[(self.clone(), target)],
                    &revisions,
                    &mut |_| (ctx.allocate)(),
                    &reader,
                    budget,
                )
            },
        )?;
        Ok((commit, path_with(parent, added)))
    }
}
impl Metadata {
    fn track_box(
        &self,
        main: &[u8],
        owner: &Node<'_>,
        node: &Node<'_>,
        records: &[litchi_docx::revision::Revision],
        ctx: &mut Context<'_>,
        edit: Edit<'_>,
        changes: &mut Edits,
    ) -> Result<()> {
        use crate::format::docx::{review::boxes, shape};
        let index = owner.address.steps()[1].ordinal;
        let selected = shape::text_box(owner.docx, index as usize)?;
        let p = node
            .address
            .steps()
            .get(2)
            .map(|s| Position::new(s.ordinal as usize));
        let (span, preceding) = selected
            .story
            .as_ref()
            .ok_or_else(blocked)?
            .source_member(main, &selected.shape, p)?
            .ok_or_else(|| refusal("select a paragraph of a uniquely identified text box"))?;
        ctx.preceding = preceding;
        let mut found = false;
        boxes::for_each_pair(main, true, &mut |group| {
            if !group
                .copies
                .iter()
                .any(|copy| span.contains(&copy.span.start))
            {
                return Ok(());
            }
            if found || !group.paired && group.number != 0 {
                return Err(refusal("the text box has no unique DrawingML and VML pair"));
            }
            found = true;
            let copies = group.copies;
            if group.paired {
                boxes::pair(&copies[0], &copies[1], &Default::default()).map_err(|_| {
                    crate::Error::new(
                        crate::Code::UnsupportedCapability,
                        format!("the copies of /body/textbox[{}] differ. Synchronize them in Word before tracking edits", index+1),
                    )
                })?;
            }
            let origin = litchi_core::xml::ReaderOrigin::of(main);
            for &at in group.owners {
                if !records.iter().any(|r| {
                    r.source_offset().and_then(|pos| origin.offset(pos as u64)) == Some(at)
                        && r.revision_type() == litchi_docx::revision::RevisionType::Insert
                        && r.author() == Some(&self.author)
                }) {
                    return Err(refusal(
                        "review the text box insertion or deletion before editing its contents",
                    ));
                }
            }
            for story in copies {
                ctx.apply(story, main, edit, changes)?;
            }
            Ok(())
        })?;
        if !found {
            return Err(blocked());
        }
        Ok(())
    }
}
