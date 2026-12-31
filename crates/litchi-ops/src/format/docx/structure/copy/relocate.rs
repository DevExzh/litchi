//! Both endpoints are resolved before editing. Stage all story changes on
//! one package so two notes or two boxes can share their physical part.
use super::super::{cut, tracked::stories::secondary};
use super::{
    Commit, Docx, DocxEditor, ElementAnchor, ElementPath, InScopeNamespaces, Kind, Node, Owner,
    Paste, Placement, Result, block_anchor,
    identity::{Action, Copy},
    refusal, resolve_path, splice,
};
use litchi_docx::document::{Edit, Snapshot, raw::Tree};
use std::sync::Arc;

fn block(node: &Node<'_>) -> bool {
    matches!(node.kind, Kind::Paragraph | Kind::Table | Kind::Sdt)
}

impl Docx {
    pub(in crate::format::docx::structure) fn swap_stories<'f>(
        &self,
        editor: &DocxEditor,
        a: &Node<'f>,
        b: &Node<'f>,
        budget: usize,
    ) -> Result<Option<Commit>> {
        if !block(a) || !block(b) || (!secondary(a) && !secondary(b)) {
            return Ok(None);
        }
        // A text box writes through the main part. Replace the outer block last.
        let (a, b) = if secondary(a) { (a, b) } else { (b, a) };
        let left = Owner::of(a)?;
        let right = Owner::of(b)?;
        if left == right {
            return Ok(None);
        }
        let first = left.path(a)?;
        let second = right.path(b)?;
        let mut plan = Transfer::new(self, editor, budget)?;
        let into_right = plan.extract(a, &left, &first, &right)?;
        let into_left = plan.extract(b, &right, &second, &left)?;
        plan.remove(&left, &first, Some((b.kind, into_left)))?;
        plan.remove(&right, &second, Some((a.kind, into_right)))?;
        plan.publish(&left, &right).map(Some)
    }

    pub(in crate::format::docx::structure) fn move_story(
        &self,
        editor: &DocxEditor,
        node: &Node<'_>,
        placement: &Placement<'_>,
        budget: usize,
    ) -> Result<Option<Commit>> {
        if !block(node) {
            return Ok(None);
        }
        let (target, index) = match placement {
            Placement::Into(target, index) => (target, *index),
            Placement::Before(target) | Placement::After(target) => (target, None),
            _ => return Ok(None),
        };
        if !secondary(node)
            && matches!(target.path().steps(), [body, rest @ ..] if body.name() == "body" && rest.first().is_none_or(|s| matches!(s.name(), "p" | "tbl" | "sdt")))
        {
            return Ok(None);
        }
        let other = resolve_path(self, target)?;
        if !secondary(node) && !secondary(&other) {
            return Ok(None);
        }
        let from = Owner::of(node)?;
        let to = Owner::of(&other)?;
        if from == to {
            return Ok(None);
        }
        let path = to.path(&other)?;
        let (parent, anchor) = match placement {
            Placement::Into(..) => {
                super::check_container(&other, &path, false)?;
                let anchor = block_anchor(self, &other, &path, None, index)?;
                (path, anchor)
            },
            _ => {
                let (parent, step) = path
                    .split_last()
                    .ok_or_else(|| refusal("choose a sibling block"))?;
                if matches!(
                    parent.steps().last(),
                    Some(litchi_docx::document::ElementStep::Paragraph(_))
                ) {
                    return Err(refusal(
                        "choose a block outside a paragraph as the move anchor",
                    ));
                }
                (
                    parent,
                    if matches!(placement, Placement::Before(_)) {
                        ElementAnchor::Before(step)
                    } else {
                        ElementAnchor::After(step)
                    },
                )
            },
        };
        let source = from.path(node)?;
        let step = *source
            .steps()
            .last()
            .ok_or_else(|| refusal("select a block to move"))?;
        let mut plan = Transfer::new(self, editor, budget)?;
        let mut paste = Paste {
            parent: &parent,
            step,
            anchor,
            bytes: plan.extract(node, &from, &source, &to)?,
            scope: None,
            budget,
        };
        // Boxes are embedded in the main XML. Apply their edits first,
        // then locate the main block on that projection.
        if matches!(from, Owner::Main) {
            plan.insert(&to, &mut paste)?;
            plan.remove(&from, &source, None)?;
        } else {
            plan.remove(&from, &source, None)?;
            plan.insert(&to, &mut paste)?;
        }
        plan.publish(&from, &to).map(Some)
    }
}

struct Transfer<'a> {
    doc: &'a Docx,
    main: Snapshot,
    edit: Edit,
    after: Option<Arc<Vec<u8>>>,
    graph: Option<litchi_docx::opc::Edit>,
    budget: usize,
}

impl<'a> Transfer<'a> {
    fn new(doc: &'a Docx, editor: &DocxEditor, budget: usize) -> Result<Self> {
        doc.edit_policy()?;
        let package = doc.property_package()?;
        if package.preferences()?.flag("trackRevisions") == Some(true) {
            return Err(refusal(
                "Word cannot track a move between stories. Turn off Track Changes first",
            ));
        }
        Ok(Self {
            doc,
            main: editor.transfer_source()?,
            edit: package.edit()?,
            after: None,
            graph: None,
            budget,
        })
    }

    fn extract(
        &mut self,
        node: &Node<'_>,
        from: &Owner,
        path: &ElementPath,
        to: &Owner,
    ) -> Result<Vec<u8>> {
        if node.kind == Kind::Sdt {
            super::check_container(node, path, true)?;
        }
        let snapshot = from.source(self.doc, &self.main)?;
        let (source, boundaries) = cut::story_block(&snapshot, path, self.budget)?;
        let span = source.copy_range(path)?;
        let scope =
            InScopeNamespaces::at_offset(source.xml_bytes(), span.start, &Default::default())
                .map_err(litchi_docx::Error::from)?;
        let mut plan = Copy::new(from, to);
        plan.action = Action::Move;
        plan.graph = self.graph.take();
        let mut selected = std::borrow::Cow::Borrowed(&source.xml_bytes()[span]);
        if let Some(mark) = from.note_label(&source, path)? {
            selected.to_mut().drain(mark);
            plan.action = Action::NoteText;
        }
        let bytes = plan.duplicate(
            self.doc,
            self.main.xml_bytes(),
            &selected,
            &scope,
            source.word_namespace(),
            node.kind,
        )?;
        self.graph = plan.graph;
        boundaries.enclose(
            scope
                .make_self_contained(&bytes, &Default::default())
                .map_err(litchi_docx::Error::from)?
                .into_owned(),
        )
    }

    fn change(
        &mut self,
        owner: &Owner,
        apply: &mut dyn FnMut(&Snapshot) -> Result<Arc<Vec<u8>>>,
    ) -> Result<()> {
        if matches!(owner, Owner::Main) {
            self.after = Some(apply(&self.edit.projected()?)?);
            return Ok(());
        }
        owner.stage(&mut self.edit, &mut |tree| {
            let after = apply(tree.source())?;
            *tree = Tree::from_xml(Arc::unwrap_or_clone(after), tree.limits())?;
            Ok(())
        })
    }

    fn insert(&mut self, owner: &Owner, paste: &mut Paste<'_>) -> Result<()> {
        let mut at = None;
        self.change(owner, &mut |snapshot| {
            let (xml, raw) = paste.insert(snapshot, matches!(owner, Owner::Box(_)))?;
            if at.replace(raw).is_some_and(|p| p != raw) {
                return Err(refusal("match both versions of the text box in Word first"));
            }
            Ok(xml)
        })
    }

    fn remove(
        &mut self,
        owner: &Owner,
        path: &ElementPath,
        replacement: Option<(Kind, Vec<u8>)>,
    ) -> Result<()> {
        let budget = self.budget;
        let original = owner.source(self.doc, &self.main)?;
        let selected = &original.xml_bytes()[original.copy_range(path)?];
        let mut position = None;
        let doc = self.doc;
        let mut alternate_links = false;
        self.change(owner, &mut |snapshot| {
            let changed = &snapshot.xml_bytes()[snapshot.copy_range(path)?] != selected;
            if changed
                && !(matches!(owner, Owner::Box(_))
                    && equivalent_links(doc, owner, path, &original, snapshot)?)
            {
                return Err(refusal(
                    "choose matching text box content outside the block being moved",
                ));
            }
            alternate_links |= changed;
            let (source, _) = cut::story_block(snapshot, path, budget)?;
            let table = matches!(replacement, Some((Kind::Table, _)));
            let (span, edges, index) = source.cut_slot(path, table)?;
            if position.replace(index).is_some_and(|old| old != index) {
                return Err(refusal(
                    "match the block order in both versions of the text box first",
                ));
            }
            let bytes = match &replacement {
                _ if let Some(label) = owner.note_label(&source, path)? => {
                    let block = &source.xml_bytes()[span.clone()];
                    if let Some((Kind::Paragraph, incoming)) = &replacement {
                        let offset = span.start + label.start;
                        let scope = InScopeNamespaces::at_offset(
                            source.xml_bytes(),
                            offset,
                            &Default::default(),
                        )
                        .map_err(litchi_docx::Error::from)?;
                        let run = scope
                            .make_self_contained(&block[label], &Default::default())
                            .map_err(litchi_docx::Error::from)?;
                        let mut paragraph = incoming.clone();
                        let at = Snapshot::note_label_offset(&paragraph)?;
                        paragraph.splice(at..at, run.iter().copied());
                        return splice(source.xml_bytes(), vec![(span, paragraph)], budget);
                    }
                    let tail = memchr::memrchr(b'<', block)
                        .ok_or_else(|| refusal("repair the note in Word"))?;
                    let mut rest = block[..label.end].to_vec();
                    rest.extend_from_slice(&block[tail..]);
                    if let Some((_, bytes)) = &replacement {
                        rest.extend_from_slice(bytes);
                    }
                    rest
                },
                Some((_, bytes)) => {
                    let mut bytes = bytes.clone();
                    if table {
                        super::stories::separate(&mut bytes, edges, source.word_namespace());
                    }
                    bytes
                },
                None if edges[0] => {
                    format!(r#"<w:p xmlns:w="{}"/>"#, source.word_namespace()).into_bytes()
                },
                None => Vec::new(),
            };
            splice(source.xml_bytes(), vec![(span, bytes)], budget)
        })?;
        if alternate_links && self.graph.is_none() {
            self.graph = Some(doc.property_package()?.edit_opc());
        }
        Ok(())
    }

    fn publish(self, a: &Owner, b: &Owner) -> Result<Commit> {
        let mut stories = Vec::new();
        let owners = [a, b];
        let bytes = super::related_bytes(
            self.doc,
            self.graph.as_ref(),
            &owners[..1 + usize::from(a.part() != b.part())],
        )?;
        for owner in [a, b] {
            owner.collect(self.doc, &self.edit, &mut stories)?;
        }
        let after = match self.after {
            Some(after) => after,
            None => self.edit.projected()?.shared_xml()?,
        };
        let pending = self.graph.is_none().then_some(&self.main);
        let commit = self.doc.publish_parts(
            (self.main.shared_xml()?, after),
            usize::from(stories.is_empty()),
            false,
            stories,
            self.budget,
            (self.graph, pending),
        )?;
        Ok(commit.with_related_bytes(bytes))
    }
}

// Compare the original blocks in place, changing only the spelling of IDs
// with the same external hyperlink target. No normalized XML is published.
fn equivalent_links(
    doc: &Docx,
    owner: &Owner,
    path: &ElementPath,
    a: &Snapshot,
    b: &Snapshot,
) -> Result<bool> {
    let package = doc.property_package()?;
    let mut proof = Copy::new(owner, owner);
    proof.action = Action::Compare(
        package.opc_package().main_document_part()?.rels(),
        Default::default(),
    );
    let mut normalized = |source: &Snapshot| {
        let span = source.copy_range(path)?;
        let scope =
            InScopeNamespaces::at_offset(source.xml_bytes(), span.start, &Default::default())
                .map_err(litchi_docx::Error::from)?;
        proof.duplicate(
            doc,
            &[],
            &source.xml_bytes()[span],
            &scope,
            source.word_namespace(),
            Kind::Paragraph,
        )
    };
    Ok(normalized(a)? == normalized(b)?)
}
