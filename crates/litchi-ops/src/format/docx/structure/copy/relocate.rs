//! Both endpoints are resolved before editing. Stage all story changes on
//! one package so two notes or two boxes can share their physical part.
use super::super::{
    cut,
    tracked::{self, Side, stories::secondary},
};
use super::{
    Commit, Docx, DocxEditor, ElementAnchor, ElementPath, Kind, Node, Owner, Paste, Placement,
    Result, block_anchor,
    identity::{Action, Copy},
    refusal, resolve_path, splice,
};
use litchi_docx::document::{Edit, ElementStep, Snapshot, raw::Tree};
use std::sync::Arc;

fn block(node: &Node<'_>) -> bool {
    matches!(node.kind, Kind::Paragraph | Kind::Table | Kind::Sdt)
}

impl Docx {
    /// A table may replace a paragraph in a different cell. Resolve both
    /// original slots together so the first replacement cannot shift the second.
    pub(in crate::format::docx::structure) fn swap_table(
        &self,
        editor: DocxEditor,
        table: &Node<'_>,
        other: &Node<'_>,
        budget: usize,
    ) -> Result<Commit> {
        let a = super::structural_path(table)?;
        let b = super::structural_path(other)?;
        self.change_main(editor, budget, 1, |xml, _, source, _| {
            let (left, left_edges, i) = source.cut_slot(&a, other.kind == Kind::Table)?;
            if a == b {
                return Ok(xml.clone());
            }
            let (right, mut edges, j) = source.cut_slot(&b, true)?;
            if left.start < right.end && right.start < left.end {
                return Err(refusal(
                    "choose a paragraph or table outside the selected table",
                ));
            }
            if !super::compatible_scopes(
                &super::scope_at(source, left.start)?,
                &super::scope_at(source, right.start)?,
                &xml[left.clone()],
                &xml[right.clone()],
            ) {
                return Err(refusal("choose blocks with the same namespace bindings"));
            }
            let mut incoming = xml[left.clone()].to_vec();
            let mut outgoing = xml[right.clone()].to_vec();
            // For neighbouring slots the left replacement already supplies
            // the separator (or is itself a paragraph).
            if a.split_last().map(|p| p.0) == b.split_last().map(|p| p.0) && i.abs_diff(j) == 1 {
                edges[usize::from(i > j)] = false;
            }
            super::stories::separate(&mut incoming, edges, source.word_namespace());
            if other.kind == Kind::Table {
                super::stories::separate(&mut outgoing, left_edges, source.word_namespace());
            }
            splice(xml, vec![(left, outgoing), (right, incoming)], budget)
        })
    }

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
        if plan.tracking && a.kind != b.kind {
            return Err(refusal(
                "swap two paragraphs or two tables, or turn off Track Changes first",
            ));
        }
        let (left_source, into_right) = plan.extract(a, &left, &first, &right)?;
        let (right_source, into_left) = plan.extract(b, &right, &second, &left)?;
        plan.remove(&left, &first, &left_source, Some((b.kind, into_left)))?;
        plan.remove(&right, &second, &right_source, Some((a.kind, into_right)))?;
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
                if matches!(parent.steps().last(), Some(ElementStep::Paragraph(_))) {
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
        let (original, bytes) = plan.extract(node, &from, &source, &to)?;
        let mut paste = Paste {
            parent: &parent,
            step,
            anchor,
            bytes,
            scope: None,
            budget,
        };
        // Boxes are embedded in the main XML. Apply their edits first,
        // then locate the main block on that projection.
        if matches!(from, Owner::Main) {
            plan.insert(&to, &mut paste)?;
            plan.remove(&from, &source, &original, None)?;
        } else {
            plan.remove(&from, &source, &original, None)?;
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
    ids: Option<super::Reserved>,
    tracking: bool,
    budget: usize,
}

impl<'a> Transfer<'a> {
    fn new(doc: &'a Docx, editor: &DocxEditor, budget: usize) -> Result<Self> {
        doc.edit_policy()?;
        let package = doc.property_package()?;
        let tracking = package.preferences()?.flag("trackRevisions") == Some(true);
        if tracking {
            package.check_revision_review_policy()?;
        }
        Ok(Self {
            tracking,
            doc,
            main: editor.transfer_source()?,
            edit: package.edit()?,
            after: None,
            graph: None,
            ids: None,
            budget,
        })
    }

    fn extract(
        &mut self,
        node: &Node<'_>,
        from: &Owner,
        path: &ElementPath,
        to: &Owner,
    ) -> Result<(Snapshot, Vec<u8>)> {
        if node.kind == Kind::Sdt {
            super::check_container(node, path, true)?;
        }
        let (snapshot, copies) = from.source(self.doc, &self.main)?;
        let (source, boundaries) = cut::story_block(&snapshot, path, self.budget)?;
        let mut plan = Copy::new(from, to);
        plan.action = if self.tracking {
            Action::Tracked
        } else {
            Action::Move
        };
        plan.graph = self.graph.take();
        plan.ids = self.ids.take();
        let (bytes, _) =
            plan.fragment(self.doc, self.main.xml_bytes(), &source, path, node.kind)?;
        self.graph = plan.graph.take();
        let bytes = super::ranges::renumber(
            boundaries.enclose(bytes)?,
            self.doc,
            &self.main,
            to,
            if from.part() == to.part() { copies } else { 0 },
            &mut || plan.reserve(self.doc, self.main.xml_bytes())?.take(),
        )?;
        if self.tracking {
            if source.xml_bytes() != snapshot.xml_bytes() || matches!(node.kind, Kind::Sdt) {
                return Err(refusal(
                    "move the entire range or control with Track Changes off",
                ));
            }
            plan.reserve(self.doc, self.main.xml_bytes())?;
        }
        self.ids = plan.ids;
        Ok((snapshot, bytes))
    }

    fn change(
        &mut self,
        owner: &Owner,
        apply: &mut dyn FnMut(&Snapshot, Option<&mut super::Reserved>) -> Result<Arc<Vec<u8>>>,
    ) -> Result<()> {
        let mut reserved = self.ids.as_mut().filter(|_| self.tracking);
        if matches!(owner, Owner::Main) {
            self.after = Some(apply(&self.edit.projected()?, reserved)?);
            return Ok(());
        }
        owner.stage(&mut self.edit, &mut |tree| {
            let after = apply(tree.source(), reserved.as_deref_mut())?;
            *tree = Tree::from_xml(Arc::unwrap_or_clone(after), tree.limits())?;
            Ok(())
        })
    }

    fn insert(&mut self, owner: &Owner, paste: &mut Paste<'_>) -> Result<()> {
        let mut at = None;
        let doc = self.doc;
        self.change(owner, &mut |snapshot, ids| {
            let (_, _, edges) = snapshot.paste_slot(paste.step, paste.parent, paste.anchor)?;
            let (xml, raw) = paste.insert(snapshot, matches!(owner, Owner::Box(_)))?;
            if at.replace(raw).is_some_and(|p| p != raw) {
                return Err(refusal("match both versions of the text box in Word first"));
            }
            if let Some(ids) = ids {
                let step = match paste.step {
                    ElementStep::Paragraph(_) => ElementStep::Paragraph(raw),
                    _ => ElementStep::Table(raw),
                };
                let tree = Tree::from_xml(Arc::unwrap_or_clone(xml), Default::default())?;
                return tracked::record(
                    tree.source(),
                    &paste.parent.child(step),
                    Side::Add(edges),
                    doc.property_package()?.semantic_limits(),
                    paste.budget,
                    &mut || ids.take().map(i64::from),
                );
            }
            Ok(xml)
        })
    }

    fn remove(
        &mut self,
        owner: &Owner,
        path: &ElementPath,
        original: &Snapshot,
        replacement: Option<(Kind, Vec<u8>)>,
    ) -> Result<()> {
        let budget = self.budget;
        let selected = &original.xml_bytes()[original.copy_range(path)?];
        let mut position = None;
        let doc = self.doc;
        let mut alternate_links = false;
        self.change(owner, &mut |snapshot, ids| {
            let changed = &snapshot.xml_bytes()[snapshot.copy_range(path)?] != selected;
            if changed
                && !(matches!(owner, Owner::Box(_))
                    && equivalent_links(doc, owner, path, original, snapshot)?)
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
            if let Some(ids) = ids {
                let side = replacement
                    .as_ref()
                    .map_or(Side::Remove { keep: edges[0] }, |(_, bytes)| {
                        Side::Exchange(bytes)
                    });
                return tracked::record(
                    &source,
                    path,
                    side,
                    doc.property_package()?.semantic_limits(),
                    budget,
                    &mut || ids.take().map(i64::from),
                );
            }
            let bytes = match &replacement {
                _ if let Some(label) = owner.note_label(&source, path)? => {
                    let block = &source.xml_bytes()[span.clone()];
                    if let Some((Kind::Paragraph, incoming)) = &replacement {
                        let offset = span.start + label.start;
                        let scope = super::scope_at(&source, offset)?;
                        let run = scope
                            .make_self_contained(&block[label], &Default::default())
                            .map_err(litchi_docx::Error::from)?;
                        let at = Snapshot::note_label_offset(incoming)
                            .map_err(super::stories::note_error)?;
                        let paragraph = [&incoming[..at], &*run, &incoming[at..]].concat();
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
            self.tracking,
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
    let left = proof.fragment(doc, &[], a, path, Kind::Paragraph)?.0;
    let right = proof.fragment(doc, &[], b, path, Kind::Paragraph)?.0;
    Ok(left == right)
}
