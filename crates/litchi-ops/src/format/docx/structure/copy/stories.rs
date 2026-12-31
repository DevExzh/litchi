//! Resolve a block inside its own story. The main document and its text
//! boxes share relationships but have separate block indices.
use super::{
    Docx, ElementAnchor, ElementPath, ElementStep, Kind, Node, Position, Result, refusal, splice,
};
use crate::format::docx::{
    element::{self, StoryKey},
    picture,
    review::stories::StoryEdit,
    shape, story,
};
use litchi_docx::document::{Edit, Snapshot, raw::Tree};
use litchi_opc::PackURI;
use std::sync::Arc;

pub(super) enum Owner {
    Main,
    Box(u32),
    Part(StoryKey, PackURI),
}

impl Owner {
    pub(super) fn of(node: &Node<'_>) -> Result<Self> {
        if let [_, step, ..] = node.address.steps()
            && step.kind == Kind::TextBox
        {
            let id = shape::text_box(node.docx, step.ordinal as usize)?
                .shape
                .id
                .ok_or_else(|| refusal("choose a text box with a unique drawing identifier"))?;
            return Ok(Self::Box(id));
        }
        let Some(key) = picture::story_of(node)? else {
            return Ok(Self::Main);
        };
        let name = node
            .docx
            .property_package()?
            .copy_part_name(picture::story(Some(&key)))?;
        Ok(Self::Part(key, name))
    }

    pub(super) fn part(&self) -> Option<&PackURI> {
        match self {
            Self::Part(_, name) => Some(name),
            _ => None,
        }
    }

    pub(super) fn path(&self, node: &Node<'_>) -> Result<ElementPath> {
        if matches!(
            node.kind,
            Kind::Body
                | Kind::TextBox
                | Kind::Header
                | Kind::Footer
                | Kind::Footnote
                | Kind::Endnote
        ) {
            return Ok(ElementPath::body());
        }
        match self {
            Self::Main => element::structural_path(node),
            Self::Part(..) | Self::Box(_) => element::story_structure(node),
        }
    }

    fn edit(&self, doc: &Docx, apply: &mut dyn FnMut(&mut Tree) -> Result<()>) -> Result<Edit> {
        let mut edit = doc.property_package()?.edit()?;
        match self {
            Self::Main => unreachable!(),
            Self::Part(key, _) => edit.edit_story(story::target(key), apply)?,
            Self::Box(id) => {
                let mut failure = None;
                let result = edit.edit_text_box(*id, &mut |tree| {
                    apply(tree).map_err(|e| {
                        failure = Some(e);
                        litchi_docx::document::Error::Refused {
                            position: 0,
                            reason: litchi_docx::document::Refusal::ComplexContent,
                        }
                    })
                });
                if let Some(error) = failure {
                    return Err(error);
                }
                result?;
            },
        }
        Ok(edit)
    }

    pub(super) fn source(&self, doc: &Docx, main: &Snapshot) -> Result<Snapshot> {
        if matches!(self, Self::Main) {
            return Ok(main.clone());
        }
        let mut source = None;
        self.edit(doc, &mut |tree| {
            source.get_or_insert_with(|| tree.source().clone());
            Ok(())
        })?;
        source.ok_or_else(|| refusal("the selected story has no content"))
    }
}

pub(super) struct Paste<'a> {
    pub parent: &'a ElementPath,
    pub step: ElementStep,
    pub anchor: ElementAnchor,
    pub bytes: Vec<u8>,
    pub scope: Option<&'a litchi_ooxml_common::mce::InScopeNamespaces>,
    pub budget: usize,
}

impl Paste<'_> {
    fn insert(&mut self, snapshot: &Snapshot, repeat: bool) -> Result<(Arc<Vec<u8>>, Position)> {
        let (at, raw, [left, right]) = snapshot.paste_slot(self.step, self.parent, self.anchor)?;
        if let Some(scope) = self.scope {
            let dest = litchi_ooxml_common::mce::InScopeNamespaces::at_offset(
                snapshot.xml_bytes(),
                at,
                &Default::default(),
            )
            .map_err(litchi_docx::Error::from)?;
            if !super::compatible_scopes(scope, &dest, &self.bytes, &[]) {
                return Err(refusal(
                    "choose a copy destination with the same namespace bindings",
                ));
            }
        }
        let mut fragment = if repeat {
            self.bytes.clone()
        } else {
            std::mem::take(&mut self.bytes)
        };
        if left || right {
            let separator = format!(r#"<w:p xmlns:w="{}"/>"#, snapshot.word_namespace());
            if left {
                fragment.splice(0..0, separator.bytes());
            }
            if right {
                fragment.extend_from_slice(separator.as_bytes());
            }
        }
        Ok((
            splice(snapshot.xml_bytes(), vec![(at..at, fragment)], self.budget)?,
            raw,
        ))
    }

    pub(super) fn apply(
        mut self,
        doc: &Docx,
        main: &Snapshot,
        owner: &Owner,
        stories: &mut Vec<StoryEdit>,
    ) -> Result<(Arc<Vec<u8>>, Position)> {
        if matches!(owner, Owner::Main) {
            return self.insert(main, false);
        }
        let mut position = None;
        let edit = owner.edit(doc, &mut |tree| {
            let (xml, raw) = self.insert(tree.source(), matches!(owner, Owner::Box(_)))?;
            if position.replace(raw).is_some_and(|p| p != raw) {
                return Err(refusal(
                    "match the paragraphs and tables in both versions of the text box in Word",
                ));
            }
            *tree = Tree::from_xml(Arc::unwrap_or_clone(xml), tree.limits())?;
            Ok(())
        })?;
        if let Owner::Part(_, name) = owner {
            let missing = || refusal("restore the missing story in Word");
            let before = doc
                .property_package()?
                .part_xml(name.as_str())?
                .ok_or_else(missing)?;
            let after = edit.part_payload(name.as_str())?.ok_or_else(missing)?;
            stories.push(StoryEdit {
                name: name.clone(),
                before,
                after,
            });
        }
        Ok((
            edit.projected()?.shared_xml()?,
            position.ok_or_else(|| refusal("the selected story has no content"))?,
        ))
    }
}
