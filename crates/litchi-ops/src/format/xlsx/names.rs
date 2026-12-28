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
    Hidden,
}
const fn field(name: &'static str, ty: ValueType, key: Key, clear: bool) -> Entry<Key> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(key),
        constraint: Constraint::None,
        clear,
    }
}
static TABLE: Table<Key, 6, 0> = Table::new(
    [
        field("name", ValueType::Text, Key::Name, false),
        field("ref", ValueType::Text, Key::Ref, false),
        field("scope", ValueType::Text, Key::Scope, false),
        field("comment", ValueType::Text, Key::Comment, true),
        Entry::read(PropSpec::new("volatile", ValueType::Bool)),
        crate::format::workbook::feature::entry(
            crate::format::workbook::feature::write_only("hidden", ValueType::Bool),
            Access::Add(Key::Hidden),
        ),
    ],
    [],
);
pub(super) static PROPS: &[PropSpec] = &TABLE.readable();

fn invalid(k: &'static str) -> Error {
    Error::new(Code::InvalidValue, format!("invalid defined-name {k}"))
        .with_property_wire(k)
        .with_format(FileFormat::Xlsx)
}

#[inline(never)]
pub(super) fn valid_name(s: &str) -> bool {
    let mut chars = s.chars();
    !(s.encode_utf16().count() > 255
        || !chars
            .next()
            .is_some_and(|c| c == '_' || c == '\\' || c.is_alphabetic())
        || !chars.all(|c| c == '_' || c == '.' || c == '\\' || c.is_alphanumeric())
        || litchi_sheet::Cell::from_a1(s).is_ok()
        || ["R", "C", "TRUE", "FALSE"]
            .iter()
            .any(|v| s.eq_ignore_ascii_case(v)))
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
        let mut seen = [false; 6];
        for (k, v) in props.iter() {
            let named = |e: Error| e.with_property_wire(k.as_str());
            let (i, entry) = TABLE.resolve(k.as_str()).map_err(named)?;
            if std::mem::replace(&mut seen[i], true) {
                return Err(invalid(entry.spec.name).with_property_wire(k.as_str()));
            }
            let prepared = entry.prepare(op, v, |key, value| {
                let text = || match &value {
                    Some(Scalar::Text(s)) => Ok(*s),
                    _ => Err(invalid(entry.spec.name)),
                };
                match key {
                    Key::Name => {
                        let s = text()?;
                        if !valid_name(s) {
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
                    Key::Hidden => {
                        let Some(Scalar::Bool(flag)) = value else {
                            return Err(invalid("hidden"));
                        };
                        name.hidden = flag;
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
            });
            prepared.map_err(named)?;
        }
        if name.name.is_empty() || name.reference.is_empty() {
            return Err(Error::new(
                Code::MissingProperty,
                "a defined name requires name and ref",
            )
            .with_format(FileFormat::Xlsx));
        }
        let identity = name.binding(index);
        if names
            .iter()
            .enumerate()
            .any(|(i, n)| i != index && n.binding(i).same_identity(&identity))
        {
            return Err(Error::new(
                Code::DuplicateName,
                "a defined name already exists in this scope",
            )
            .with_format(FileFormat::Xlsx));
        }
        if let Some(old) = names.get_mut(index) {
            *old = name;
        } else {
            names.push(name);
        }
        self.publish_names(&names, limits)
    }

    fn publish_names(&self, names: &[DefinedName], limits: &SemanticLimits) -> Result<Commit> {
        let base = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut edit = base.edit_worksheet_settings(super::feature_write::part_edit_options(
            &base,
            limits.max_snapshot_bytes(),
        ))?;
        if let Err(error) = edit.replace_defined_names(names) {
            if matches!(&error,litchi_xlsx::Error::Refused(refusal) if refusal.operation()=="replace_defined_names")
                && let Some(path) = base.workbook_ref().defined_name_change_dependency(names)?
            {
                return Err(Error::new(
                    Code::InvalidArgument,
                    format!("the proposed name catalog changes the formula binding at {path}"),
                )
                .with_format(FileFormat::Xlsx));
            }
            return Err(Error::from(error));
        }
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
        self.publish_names(&names, limits).map(Some)
    }
}

type Rename<'a> = Option<(&'a str, &'a str)>;

pub(super) fn table_changes<'a>(
    props: &'a Props<'_>,
    before: &litchi_xlsx::Table,
) -> Result<(Rename<'a>, crate::format::workbook::table::Change)> {
    let mut names = [None; 2];
    let mut rest = Props::new();
    for (key, value) in props.iter() {
        let spelling = key.as_str();
        if super::tables::totals::slot(spelling).is_some() {
            continue;
        }
        let Some(index) = super::tables::PROPS[..2]
            .iter()
            .position(|prop| spelling.eq_ignore_ascii_case(prop.name))
        else {
            rest.push(
                crate::Key::wire(super::tables::canonical(spelling)),
                value.reborrow(),
            );
            continue;
        };
        if names[index].is_some() {
            return Err(
                Error::new(Code::InvalidArgument, "assign a table name only once")
                    .with_property_wire(spelling),
            );
        }
        let name = value.as_text().ok_or_else(|| {
            Error::new(Code::InvalidValue, "expected a table name").with_property_wire(spelling)
        })?;
        names[index] = Some((spelling, name));
    }
    let [name, display] = names;
    let current = |(_, value): (&str, &str), stored: &str| value == stored;
    if name.is_some_and(|v| current(v, &before.name))
        && display.is_some_and(|v| current(v, &before.display_name))
    {
        return Ok((None, crate::format::workbook::table::Change::read(&rest)?));
    }
    if let (Some((_, a)), Some((key, b))) = (name, display)
        && a != b
    {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "displayName must agree with name",
        )
        .with_property_wire(key));
    }
    let rename = name
        .filter(|&(_, value)| value != before.name)
        .or_else(|| display.filter(|&(_, value)| value != before.display_name));
    Ok((rename, crate::format::workbook::table::Change::read(&rest)?))
}
