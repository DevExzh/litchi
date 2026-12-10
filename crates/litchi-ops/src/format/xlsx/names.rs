//! Workbook and worksheet-scoped defined names.

use super::{
    Nav, Xlsx,
    node::{Item, Node},
    write::Commit,
};
use crate::error::{Code, Error, Result};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::value::{Scalar, ValueType};
use crate::{NewNode, Props, target::TargetArg, transaction::SemanticLimits};
use litchi_core::{
    FileFormat, Position,
    selector::{Path, Predicate, Step},
};
use litchi_xlsx::raw::DefinedName;

#[derive(Clone, Copy)]
enum Key {
    Name,
    Ref,
    Scope,
    Comment,
    Volatile,
}
const fn field(name: &'static str, ty: ValueType, key: Key, clear: bool) -> Entry<Key> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(key),
        constraint: Constraint::None,
        clear,
    }
}
const TABLE: Table<Key, 5, 0> = Table::new(
    [
        field("name", ValueType::Text, Key::Name, false),
        field("ref", ValueType::Text, Key::Ref, false),
        field("scope", ValueType::Text, Key::Scope, false),
        field("comment", ValueType::Text, Key::Comment, true),
        field("volatile", ValueType::Bool, Key::Volatile, false),
    ],
    [],
);
pub(super) const PROPS: &[PropSpec] = &TABLE.readable();

fn invalid(k: &'static str) -> Error {
    Error::new(Code::InvalidValue, format!("invalid defined-name {k}"))
        .with_property_wire(k)
        .with_format(FileFormat::Xlsx)
}

impl Xlsx {
    fn change_name(
        &self,
        index: usize,
        props: &Props<'_>,
        op: Operation,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let mut names = super::node::defined_names(self).to_vec();
        let mut name = names.get(index).cloned().unwrap_or_default();
        let mut seen = [false; 5];
        for (k, v) in props.iter() {
            let (i, entry) = TABLE.resolve(k.as_str())?;
            if std::mem::replace(&mut seen[i], true) {
                return Err(invalid(entry.spec.name));
            }
            entry.prepare(op, v, |key, value| {
                let text = || match &value {
                    Some(Scalar::Text(s)) => Ok(*s),
                    _ => Err(invalid(entry.spec.name)),
                };
                match key {
                    Key::Name => {
                        let s = text()?;
                        let mut chars = s.chars();
                        if s.encode_utf16().count() > 255
                            || !chars
                                .next()
                                .is_some_and(|c| c == '_' || c == '\\' || c.is_alphabetic())
                            || !chars
                                .all(|c| c == '_' || c == '.' || c == '\\' || c.is_alphanumeric())
                            || litchi_sheet::Cell::from_a1(s).is_ok()
                            || ["R", "C", "TRUE", "FALSE"]
                                .iter()
                                .any(|v| s.eq_ignore_ascii_case(v))
                        {
                            return Err(invalid("name"));
                        }
                        name.name = s.to_owned();
                    },
                    Key::Ref => {
                        let s = text()?.trim();
                        litchi_sheet::formula::text::parse(s).map_err(|_| invalid("ref"))?;
                        name.reference = s.strip_prefix('=').unwrap_or(s).to_owned();
                    },
                    Key::Comment => {
                        name.comment = value.as_ref().and_then(|s| match s {
                            Scalar::Text(v) => Some((*v).to_owned()),
                            _ => None,
                        })
                    },
                    Key::Volatile => {
                        let Some(Scalar::Bool(v)) = value else {
                            return Err(invalid("volatile"));
                        };
                        name.function = v;
                    },
                    Key::Scope => {
                        let s = text()?;
                        name.local_sheet_id = if s.eq_ignore_ascii_case("workbook") {
                            None
                        } else {
                            let mut pos = None;
                            for i in 0..self.0.owner.len() {
                                if super::node::sheet_name(self, i).eq_ignore_ascii_case(s) {
                                    pos = Some(i);
                                    break;
                                }
                            }
                            Some(
                                u32::try_from(pos.ok_or_else(|| invalid("scope"))?)
                                    .map_err(|_| invalid("scope"))?,
                            )
                        };
                    },
                }
                Ok(())
            })?;
        }
        if name.name.is_empty() || name.reference.is_empty() {
            return Err(Error::new(
                Code::MissingProperty,
                "a defined name requires name and ref",
            )
            .with_format(FileFormat::Xlsx));
        }
        let folded = name.name.to_lowercase();
        if names.iter().enumerate().any(|(i, n)| {
            i != index && n.local_sheet_id == name.local_sheet_id && n.name.to_lowercase() == folded
        }) {
            return Err(Error::new(
                Code::DuplicateName,
                "a defined name already exists in this scope",
            )
            .with_format(FileFormat::Xlsx));
        }
        let changing_identity = names.get(index).is_some_and(|old| {
            old.name.to_lowercase() != folded || old.local_sheet_id != name.local_sheet_id
        });
        if let Some(old) = names.get_mut(index) {
            *old = name;
        } else {
            names.push(name);
        }
        self.publish_names(&names, changing_identity.then_some(index), limits)
    }

    fn publish_names(
        &self,
        names: &[DefinedName],
        check_dependency: Option<usize>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let base = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        if let Some(index) = check_dependency
            && let Some(path) = base.workbook_ref().defined_name_dependency(index)?
        {
            return Err(Error::new(
                Code::InvalidArgument,
                format!("the defined name is used by the formula at {path}"),
            )
            .with_format(FileFormat::Xlsx));
        }
        let mut edit = base.edit_worksheet_settings(super::feature_write::part_edit_options(
            &base,
            limits.max_snapshot_bytes(),
        ))?;
        edit.replace_defined_names(names)?;
        let commit = edit.commit()?;
        let size = commit.patch().retained_bytes();
        let changed = commit.diagnostics().changed();
        self.publish_with_limit(
            base,
            commit.into_package(),
            changed,
            size,
            limits.max_snapshot_bytes(),
        )
    }

    pub(super) fn add_name(
        &self,
        parent: &Node<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        if !matches!(parent.item(), Item::Workbook) {
            return Err(Error::new(
                Code::UnsupportedType,
                "add a defined name under the workbook root",
            )
            .with_format(FileFormat::Xlsx));
        }
        if !matches!(
            node.placement(),
            None | Some(crate::placement::Placement::End)
        ) {
            return Err(Error::new(
                Code::InvalidArgument,
                "defined names are appended in workbook order",
            )
            .with_format(FileFormat::Xlsx));
        }
        let i = super::node::defined_names(self).len();
        let commit = self.change_name(i, node.props(), Operation::Add, limits)?;
        Ok((
            commit,
            Path::from_steps(vec![
                Step::new("namedrange").with(Predicate::Index(Position::new(i))),
            ]),
        ))
    }

    pub(super) fn edit_name(
        &self,
        target: &TargetArg<'_>,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path
            .path()
            .steps()
            .last()
            .is_some_and(|s| s.name().eq_ignore_ascii_case("namedrange"))
        {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let Item::NamedRange(index) = node.item() else {
            return Ok(None);
        };
        if let Some(props) = props {
            return self
                .change_name(*index, props, Operation::Set, limits)
                .map(Some);
        }
        let mut names = super::node::defined_names(self).to_vec();
        names.remove(*index);
        self.publish_names(&names, Some(*index), limits).map(Some)
    }
}
