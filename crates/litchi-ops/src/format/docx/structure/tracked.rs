//! Add a main-story insertion using the ordinary writer's physical position.
//! The run and paragraph properties are encoded and checked by that writer.

use super::{PlannedAnchor, PlannedNode, internal, paragraph_path};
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

mod mark;

pub(in crate::format::docx) struct Insertion<'a> {
    pub(in crate::format::docx) props: Props<'a>,
    pub(in crate::format::docx) metadata: Option<Metadata>,
}

pub(in crate::format::docx) struct Metadata {
    key: String,
    author: String,
    date: Option<String>,
    id: Option<(i64, String)>,
}

fn unsupported(name: &str, reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason).with_property_wire(name)
}

impl<'a> Insertion<'a> {
    pub(in crate::format::docx) fn parse(props: &'a Props<'_>) -> Result<Option<Self>> {
        let revision = |key: &str| {
            key.get(..9)
                .is_some_and(|s| s.eq_ignore_ascii_case("revision."))
        };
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
        for (key, value) in props.iter() {
            let name = key.as_str();
            let Some((_, entry)) = RUN_REGISTRY
                .lookup(name)
                .filter(|(_, e)| matches!(e.access, Access::Add(Setter::Insertion(_))))
            else {
                rest.push(key.reborrow(), value.reborrow());
                continue;
            };
            if seen == 0 {
                result.key = name.to_owned();
            }
            entry
                .prepare(Operation::Add, value, |setter, value| {
                    let Setter::Insertion(field) = setter else {
                        return Err(internal("expected revision metadata"));
                    };
                    if seen & (1 << field) != 0 {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "duplicate revision property",
                        ));
                    }
                    seen |= 1 << field;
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
                            result.author = escape_xml(text);
                        },
                        (1, Some(Scalar::Text(text))) if DateTime::new(text.to_owned()).is_ok() => {
                            let date=text.trim();
                            if date.starts_with("0001-") {
                                return Err(unsupported(name, "Word displays revision year 0001 as 1900. Supply a different date or omit it"));
                            }
                            result.date = Some(date.into());
                        },
                        (2, Some(Scalar::Int(id))) => result.id = Some((id, name.to_owned())),
                        (3, Some(Scalar::Token("ins"))) => {},
                        _ => {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "invalid revision property value",
                            ));
                        },
                    }
                    Ok(())
                })
                .map_err(|e| {
                    if matches!(entry.access, Access::Add(Setter::Insertion(3)))
                        && value.as_text().is_some_and(|text| {
                            ["del", "format", "moveFrom", "moveTo"]
                                .iter()
                                .any(|s| s.eq_ignore_ascii_case(text))
                        })
                    {
                        unsupported(name, "add supports only revision.type=ins")
                    } else {
                        e.with_property_wire(name)
                    }
                })?;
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

impl Metadata {
    fn refusal(&self) -> Error {
        unsupported(
            &self.key,
            "tracking this insertion would lose the original paragraph or its formatting",
        )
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
                let inserted = edit.insert_run_at(&paragraph_at(paragraph), at, &run)?;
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
            let mut ids = reader
                .main_xml(before)?
                .iter()
                .filter_map(|r| r.id().parse::<i64>().ok())
                .collect::<HashSet<_>>();
            let mut next = 1;
            let mut changes = Vec::new();
            let mut wrappers = Vec::new();
            let mut marks = mark::Cursor::new(&snapshot, inserts.len() > 1);
            for (meta, target) in inserts {
                let mut allocate = |requested: Option<&(i64, String)>| -> Result<i64> {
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
                };
                let id = allocate(meta.id.as_ref())?;
                let mut attributes = format!(
                    r#"xmlns:w="{}" w:author="{}""#,
                    snapshot.word_namespace(),
                    meta.author
                );
                if let Some(date) = &meta.date {
                    attributes.push_str(&format!(r#" w:date="{date}""#));
                }
                let (range, extend) = match *target {
                    Target::Run(p, run) => marks
                        .run(p, run, meta.id.is_none().then_some(&attributes))
                        .map_err(|e| {
                            if e.code() == Code::UnsupportedCapability {
                                meta.refusal()
                            } else {
                                e
                            }
                        })?,
                    Target::Paragraph(p, has_run) => {
                        let mark_id = id;
                        marks
                            .insert(
                                p,
                                &attributes,
                                mark_id,
                                has_run,
                                &mut || allocate(None),
                                &mut changes,
                            )
                            .map_err(|e| {
                                if e.code() == Code::UnsupportedCapability {
                                    meta.refusal()
                                } else {
                                    e
                                }
                            })?;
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
        },
    )
}

fn paragraph_at(at: Position) -> ElementPath {
    ElementPath::body().child(ElementStep::Paragraph(at))
}
