//! Add a main-story insertion using the ordinary writer's physical position.
//! The run and paragraph properties are encoded and checked by that writer.

use super::{PlannedAnchor, PlannedNode, paragraph_path};
use crate::format::docx::{
    Docx, DocxEditor, Kind, element, main_part,
    node::Node,
    setters::Setter,
    spec::RUN_REGISTRY,
    story,
    write::{Commit, WorkEdit},
};
use crate::{
    Code, Error, Props, Result,
    registry::{Access, Operation},
    value::Scalar,
};
use litchi_core::{Position, selector::Path, xml::escape_xml};
use litchi_docx::{
    document::{ElementPath, ElementStep, Snapshot},
    revision::Reader,
};
use litchi_ooxml_common::properties::time::DateTime;
use std::collections::HashSet;

pub(in crate::format::docx) mod change;
mod deletion;
mod mark;
mod relocate;
pub(super) use relocate::{Side, record};
pub(in crate::format::docx) mod stories;
pub(in crate::format::docx) mod table;

pub(in crate::format::docx) struct Insertion<'a> {
    pub(in crate::format::docx) props: Props<'a>,
    pub(in crate::format::docx) metadata: Option<Metadata>,
}

#[derive(Clone)]
pub(in crate::format::docx) struct Metadata {
    pub(in crate::format::docx) key: String,
    author: String,
    date: Option<String>,
    id: Option<(i64, String)>,
}

fn unsupported(name: &str, reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason).with_property_wire(name)
}

pub(in crate::format::docx) enum Action {
    Add,
    Remove,
    Set,
}

pub(in crate::format::docx) fn revision(key: &str) -> bool {
    key.get(..9)
        .is_some_and(|s| s.eq_ignore_ascii_case("revision."))
}

impl<'a> Insertion<'a> {
    pub(in crate::format::docx) fn parse(props: &'a Props<'_>) -> Result<Option<Self>> {
        Self::parse_for(props, Action::Add)
    }

    pub(in crate::format::docx) fn parse_for(
        props: &'a Props<'_>,
        action: Action,
    ) -> Result<Option<Self>> {
        if !props.iter().any(|(k, _)| revision(k.as_str())) {
            return Ok(None);
        }
        let mut rest = Props::new();
        let mut result = Metadata {
            key: String::new(),
            author: "OfficeCLI".into(),
            date: None,
            id: None,
        };
        let mut seen = 0u8;
        let mut refused = None;
        for (key, value) in props.iter() {
            let name = key.as_str();
            let Some((entry, field)) =
                RUN_REGISTRY.lookup(name).and_then(|(_, e)| match e.access {
                    Access::SetAndAdd(Setter::Insertion(field)) => Some((e, field)),
                    _ => None,
                })
            else {
                rest.push(key.reborrow(), value.reborrow());
                continue;
            };
            if seen == 0 {
                result.key = name.to_owned();
            }
            if seen & (1 << field) != 0 {
                return Err(
                    Error::new(Code::InvalidValue, "duplicate revision property")
                        .with_property_wire(name),
                );
            }
            seen |= 1 << field;
            // Validate the entire metadata group before a warning can drop it.
            if field == 3
                && let Some(text) = value.as_text()
            {
                let (kind, reason) = match action {
                    Action::Add => ("ins", "add supports only revision.type=ins"),
                    Action::Remove => ("del", "remove supports only revision.type=del"),
                    Action::Set => (
                        "format",
                        "set supports revision.type=format for formatting. Omit the type for text replacements",
                    ),
                };
                if text.eq_ignore_ascii_case(kind) {
                    continue;
                }
                if ["ins", "del", "format", "moveFrom", "moveTo"]
                    .iter()
                    .any(|kind| kind.eq_ignore_ascii_case(text))
                {
                    refused = Some(unsupported(name, reason));
                    continue;
                }
            }
            entry.prepare(Operation::Add,value,|_,value|{
                    match (field, value) {
                        (0, Some(Scalar::Text(text))) => {
                            if text
                                .chars()
                                .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
                            {
                                return Err(Error::new(
                                    Code::InvalidValue,
                                    "invalid revision author",
                                ));
                            }
                            result.author = text.into();
                        },
                        (1, Some(Scalar::Text(text))) if DateTime::new(text.to_owned()).is_ok() => {
                            let date=text.trim();
                            if date.starts_with("0001-") {
                                refused.get_or_insert_with(||unsupported(name, "Word displays revision year 0001 as 1900. Supply a different date or omit it"));
                            }
                            result.date = Some(date.into());
                        },
                        (2, Some(Scalar::Int(id))) => result.id = Some((id, name.to_owned())),
                        _ => {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "invalid revision property value",
                            ));
                        },
                    }
                    Ok(())
                })
                .map_err(|e| e.with_property_wire(name))?;
        }
        if let Some(error) = refused {
            return Err(error);
        }
        // OfficeCLI treats a lone empty author on add as an ordinary insertion.
        let ordinary = seen == 1 && result.author.is_empty();
        if result.author.is_empty() {
            result.author = "OfficeCLI".into();
        }
        Ok((seen != 0).then_some(Self {
            props: rest,
            metadata: (!ordinary).then_some(result),
        }))
    }
}

pub(in crate::format::docx) enum Target {
    Paragraph(Position, bool),
    Run(Position, Position),
}

fn identifiers(
    revisions: &[litchi_docx::revision::Revision],
) -> impl FnMut(Option<&(i64, String)>) -> Result<i64> + use<> {
    let mut ids = revisions
        .iter()
        .filter_map(|r| r.id().parse::<i64>().ok())
        .collect::<HashSet<_>>();
    let mut next = 1;
    move |requested: Option<&(i64, String)>| -> Result<i64> {
        if let Some((id, name)) = requested {
            if !ids.insert(*id) {
                return Err(unsupported(name, "revision ID already in use"));
            }
            return Ok(*id);
        }
        while !ids.insert(next) {
            next += 1;
        }
        Ok(next)
    }
}

impl Metadata {
    fn attributes(&self, snapshot: &Snapshot) -> String {
        self.attributes_in(snapshot.word_namespace())
    }
    fn attributes_in(&self, namespace: &str) -> String {
        let mut attributes = format!(
            r#"xmlns:w="{}" w:author="{}""#,
            namespace,
            escape_xml(&self.author)
        );
        if let Some(date) = &self.date {
            attributes.push_str(&format!(r#" w:date="{date}""#));
        }
        attributes
    }

    pub(in crate::format::docx) fn refusal(&self, error: Error) -> Error {
        if error.code() == Code::UnsupportedCapability {
            Error::new(Code::UnsupportedProperty, error.message().to_owned())
                .with_property_wire(self.key.as_str())
        } else {
            error
        }
    }

    pub(super) fn add(
        self,
        docx: &Docx,
        editor: DocxEditor,
        parent: &Node<'_>,
        plan: (PlannedNode, PlannedAnchor),
        budget: usize,
        command: bool,
    ) -> Result<(Commit, Path<'static>)> {
        let mut edit = WorkEdit::from(editor)?;
        let (path, target) = match plan {
            (
                PlannedNode::Run(run),
                PlannedAnchor::Run {
                    paragraph,
                    at,
                    ordinal,
                },
            ) => {
                let inserted = edit.insert_run(paragraph, at, &run)?;
                (
                    element::path_with(parent, Some((Kind::Run, ordinal))),
                    Target::Run(paragraph, inserted),
                )
            },
            (PlannedNode::Paragraph(p, None), PlannedAnchor::Body(anchor)) => {
                if command
                    && p.runs()
                        .iter()
                        .any(|r| r.text().contains(['\r', '\n', '\u{b}']))
                {
                    return Err(unsupported(&self.key, "track one paragraph at a time"));
                }
                let inserted = edit.insert_paragraph(anchor, &p)?;
                (
                    paragraph_path(story::body_paragraph(docx, anchor)?),
                    Target::Paragraph(inserted, !p.runs().is_empty()),
                )
            },
            _ => {
                return Err(unsupported(
                    &self.key,
                    "tracking a new list definition is not supported",
                ));
            },
        };
        Ok((publish(docx, edit, budget, &[(self, target)])?, path))
    }
}

pub(in crate::format::docx) fn publish(
    docx: &Docx,
    work: WorkEdit,
    budget: usize,
    inserts: &[(Metadata, Target)],
) -> Result<Commit> {
    let editor = match work {
        WorkEdit::Eager(e) => DocxEditor::Edit(e),
        WorkEdit::Source(e) => DocxEditor::Source(e),
    };
    docx.publish_main(
        editor,
        budget,
        inserts.len(),
        true,
        |before, limits, _, edit| {
            let snapshot = match edit {
                WorkEdit::Eager(e) => e.projected()?,
                WorkEdit::Source(e) => e.projected()?,
            };
            let reader = Reader::new(limits.revisions_value());
            let revisions = reader.main_xml(before)?;
            let mut ids = identifiers(&revisions);
            insertions(&snapshot, inserts, &revisions, &mut ids, &reader, budget)
        },
    )
}

fn paragraph_at(at: Position) -> ElementPath {
    ElementPath::body().child(ElementStep::Paragraph(at))
}

fn insertions(
    snapshot: &Snapshot,
    inserts: &[(Metadata, Target)],
    revisions: &[litchi_docx::revision::Revision],
    ids: &mut dyn FnMut(Option<&(i64, String)>) -> Result<i64>,
    reader: &Reader,
    budget: usize,
) -> Result<std::sync::Arc<Vec<u8>>> {
    let mut changes = Vec::new();
    let mut wrappers = Vec::new();
    let mut marks = mark::Cursor::new(snapshot, inserts, revisions);
    for (meta, target) in inserts {
        let id = ids(meta.id.as_ref())?;
        let attributes = meta.attributes(snapshot);
        let (range, extend) = match *target {
            Target::Run(p, run) => marks
                .run(p, run, meta.id.is_none().then_some(&attributes))
                .map_err(|e| meta.refusal(e))?,
            Target::Paragraph(p, has_run) => {
                marks
                    .insert(
                        p,
                        &attributes,
                        mark::Break {
                            id,
                            has_run,
                            author: &meta.author,
                        },
                        &mut || ids(None),
                        &mut changes,
                    )
                    .map_err(|e| meta.refusal(e))?;
                if !has_run {
                    continue;
                }
                (
                    snapshot.element_range(
                        &paragraph_at(p).child(ElementStep::Run(Position::new(0))),
                    )?,
                    None,
                )
            },
        };
        if let Some(closing) = extend {
            wrappers.push((closing, Vec::new()));
        } else {
            wrappers.push((
                range.start..range.start,
                format!(r#"<w:ins {attributes} w:id="{id}">"#).into_bytes(),
            ));
        }
        wrappers.push((range.end..range.end, b"</w:ins>".to_vec()));
    }
    // A paragraph with no properties starts at the same offset as its first run.
    changes.extend(wrappers);
    let after = main_part::splice(snapshot.xml_bytes(), changes, budget)?;
    reader.main_xml(&after)?;
    Ok(after)
}
