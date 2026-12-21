//! Range boundaries and positional tabs. These marks have their own
//! paragraph ordinals, independent of the run and tab stop axes.

use litchi_core::selector::Path;
use litchi_core::{FileFormat, Position};
use litchi_docx::document::marks::{self, Change, Kind as Leaf, Properties};

use super::super::node::{Node, Value};
use super::super::spec::Kind;
use super::super::write::{Commit, WorkEdit};
use super::super::{Docx, DocxEditor, element, nested, story};
use super::{MarkValue, NodeValue, PropSpec, Tokens, ValueType, text_value};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::props::Props;
use crate::registry::{Access, Constraint, Entry, Operation};
use crate::value::Scalar;

pub(in super::super) const KINDS: [Kind; 4] = [
    Kind::BookmarkEnd,
    Kind::PermStart,
    Kind::PermEnd,
    Kind::Ptab,
];

fn leaf(kind: Kind) -> Result<Leaf> {
    Ok(match kind {
        Kind::BookmarkEnd => Leaf::BookmarkEnd,
        Kind::PermStart => Leaf::PermStart,
        Kind::PermEnd => Leaf::PermEnd,
        Kind::Ptab => Leaf::Ptab,
        _ => {
            return Err(element::refusal(
                "expected a range marker or positional tab",
            ));
        },
    })
}

pub(super) fn items(parent: &Value, kind: Kind) -> Result<Vec<MarkValue>> {
    let Value::Paragraph { paragraph, .. } = parent else {
        return Ok(Vec::new());
    };
    Ok(paragraph
        .inline_marks(leaf(kind)?)?
        .into_iter()
        .map(|props| MarkValue::Inline(kind, Box::new(props)))
        .collect())
}

pub(super) fn has_id(mark: &MarkValue, id: &str) -> bool {
    matches!(mark, MarkValue::Inline(_, p) if p.id.is_some_and(|i| id.parse() == Ok(i)))
}

static GROUP: Tokens = Tokens::new("editing group", marks::GROUPS, &[]);
static ALIGN: Tokens = Tokens::new("position tab alignment", marks::ALIGNMENTS, &[]);
static BASE: Tokens = Tokens::new("position tab base", marks::BASES, &[]);
static LEADER: Tokens = Tokens::new("position tab leader", marks::LEADERS, &[]);

const fn entry(name: &'static str, ty: ValueType) -> Entry<()> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = !matches!(name.as_bytes(), b"name");
    let access = if matches!(name.as_bytes(), b"name" | b"id") {
        Access::Add(())
    } else {
        Access::SetAndAdd(())
    };
    let constraint = match ty {
        ValueType::Int => Constraint::Int {
            min: 0,
            max: i32::MAX as i64,
        },
        ValueType::Text => Constraint::NotEmpty,
        _ => Constraint::None,
    };
    Entry {
        spec,
        access,
        constraint,
        clear: false,
    }
}
const ID: Entry<()> = entry("id", ValueType::Int);
crate::registry::registry! {
    pub(crate) BOOKMARK_END_PROPS, BOOKMARK_END: () {
        ID, entry("name", ValueType::Text)
    }
}
crate::registry::registry! {
    pub(crate) PERM_START_PROPS, PERM_START: () {
        ID,
        entry("edGrp", ValueType::Token(&GROUP)),
        entry("ed", ValueType::Text),
        entry("colFirst", ValueType::Int),
        entry("colLast", ValueType::Int)
    }
}
crate::registry::registry! {
    pub(crate) PERM_END_PROPS, PERM_END: () { ID }
}
const PTAB: crate::registry::Table<(), 3, 1> = crate::registry::Table::new(
    [
        entry("align", ValueType::Token(&ALIGN)),
        entry("relativeTo", ValueType::Token(&BASE)),
        entry("leader", ValueType::Token(&LEADER)),
    ],
    [crate::registry::Alias {
        name: "alignment",
        entry: 0,
    }],
);
pub(crate) const PTAB_PROPS: &[PropSpec] = &PTAB.readable();

pub(super) fn value(kind: Kind, p: &Properties, index: usize) -> Option<NodeValue<'static>> {
    match (kind == Kind::Ptab, index) {
        (true, 0) => ALIGN.get(p.align.as_deref()?).map(NodeValue::Token),
        (true, 1) => BASE
            .get(p.relative_to.as_deref().unwrap_or("margin"))
            .map(NodeValue::Token),
        (true, 2) => LEADER
            .get(p.leader.as_deref().unwrap_or("none"))
            .map(NodeValue::Token),
        (false, 0) => p.id.map(NodeValue::Int),
        (false, 1) => GROUP.get(p.ed_grp.as_deref()?).map(NodeValue::Token),
        (false, 2) => p.ed.as_deref().map(text_value),
        (false, 3) => p.col_first.map(NodeValue::Int),
        (false, 4) => p.col_last.map(NodeValue::Int),
        _ => None,
    }
}

fn admit(target: &Node<'_>, kind: Kind, props: &Props<'_>, op: Operation) -> Result<Properties> {
    let mut p = Properties::default();
    for (key, value) in props.iter() {
        let key = key.as_str();
        let (_, entry) = match kind {
            Kind::BookmarkEnd => BOOKMARK_END.resolve(key),
            Kind::PermStart => PERM_START.resolve(key),
            Kind::PermEnd => PERM_END.resolve(key),
            _ => PTAB.resolve(key),
        }
        .map_err(|e| {
            e.with_format(FileFormat::Docx)
                .with_property_wire(key.to_owned())
        })?;
        entry
            .prepare(op, value, |(), v| {
                match (entry.spec.name, v) {
                    ("id", Some(Scalar::Int(id))) => p.id = Some(id),
                    ("colFirst", Some(Scalar::Int(n))) => p.col_first = Some(n),
                    ("colLast", Some(Scalar::Int(n))) => p.col_last = Some(n),
                    ("name", Some(Scalar::Text(s))) => p.name = Some(s.to_owned()),
                    ("ed", Some(Scalar::Text(s))) => p.ed = Some(s.to_owned()),
                    ("edGrp", Some(Scalar::Token(s))) => p.ed_grp = Some(s.to_owned()),
                    ("align", Some(Scalar::Token(s))) => p.align = Some(s.to_owned()),
                    ("relativeTo", Some(Scalar::Token(s))) => p.relative_to = Some(s.to_owned()),
                    ("leader", Some(Scalar::Token(s))) => p.leader = Some(s.to_owned()),
                    _ => return Err(Error::new(Code::InvalidValue, "unexpected mark value")),
                }
                Ok(())
            })
            .map_err(|e| {
                let e = if matches!(entry.spec.ty, ValueType::Int) && e.code() == Code::InvalidValue
                {
                    Error::new(
                        Code::InvalidValue,
                        format!(
                            "{} requires {key} to be an integer from 0 through 2147483647",
                            target.canonical_path()
                        ),
                    )
                } else {
                    e
                };
                e.with_format(FileFormat::Docx)
                    .with_property_wire(key.to_owned())
            })?;
    }
    Ok(p)
}

fn apply(
    edit: &mut WorkEdit,
    parent: &Node<'_>,
    kind: Kind,
    change: Change<'_>,
) -> Result<Position> {
    let WorkEdit::Eager(edit) = edit else {
        return Err(element::refusal(
            "inline marks need the owning package editor",
        ));
    };
    let kind = leaf(kind)?;
    let result = if let Some((key, path)) = element::story_path(parent)? {
        edit.edit_story_inline_mark(story::target(&key), &path, kind, change)
    } else {
        edit.edit_inline_mark(&element::element_path(parent)?, kind, change)
    };
    result.map_err(|error| {
        if let litchi_docx::document::Error::Refused { reason, .. } = error {
            Error::new(
                crate::error::refusal_code(reason.kind()),
                format!("{} {reason}", parent.canonical_path()),
            )
            .with_format(FileFormat::Docx)
        } else {
            Error::from(error)
        }
    })
}

impl Docx {
    pub(super) fn add_inline_mark(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        kind: Kind,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        if parent.kind != Kind::Paragraph {
            return Err(element::refusal(
                "add a range marker or positional tab under an existing paragraph",
            ));
        }
        let props = admit(parent, kind, node.props(), Operation::Add)?;
        let required = match kind {
            Kind::Ptab if props.align.is_none() => Some("align"),
            Kind::Ptab => None,
            Kind::BookmarkEnd if props.name.is_some() => None,
            _ if props.id.is_none() => Some("id"),
            _ => None,
        };
        if let Some(key) = required {
            return Err(Error::new(
                Code::MissingProperty,
                "missing required inline mark property",
            )
            .with_property_wire(key));
        }
        let at = self.mark_run_position(parent, node)?;
        let mut edit = self.eager_work(editor)?;
        let ordinal = apply(&mut edit, parent, kind, Change::Insert(at, &props))?;
        Ok((
            edit.commit(self)?,
            element::path_with(parent, Some((kind, ordinal))),
        ))
    }

    pub(in super::super) fn change_inline_marks(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: Option<&Props<'_>>,
    ) -> Result<Commit> {
        let kind = nodes[0].kind;
        if nodes.iter().any(|n| n.kind != kind) {
            return Err(element::refusal("edit one kind of inline mark at a time"));
        }
        let values = props
            .map(|p| admit(&nodes[0], kind, p, Operation::Set))
            .transpose()?;
        let mut edit = self.eager_work(editor)?;
        // A path selects one mark and a query walks marks in paragraph order.
        // Work backwards so removals cannot shift the remaining ordinals.
        for node in nodes.iter().rev() {
            let step = node
                .address
                .steps()
                .last()
                .ok_or_else(|| element::refusal("missing mark position"))?;
            let pos = Position::new(step.ordinal as usize);
            let change = values
                .as_ref()
                .map_or(Change::Remove(pos), |v| Change::Set(pos, v));
            apply(&mut edit, &nested::parent_node(self, node)?, kind, change)?;
        }
        edit.commit(self)
    }
}
