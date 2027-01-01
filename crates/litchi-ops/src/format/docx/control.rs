//! Read and change direct properties of a Word content control.

use super::spec::Kind as NodeKind;
use super::spec::index_of;
use super::{
    Docx, DocxEditor, Node,
    element::{control_path, refusal},
    write::Commit,
};
use crate::{Code, Error, NewNode, Placement};
use crate::{Result, props::Props, registry::Operation, value::Scalar};
use crate::{
    node::spec::PropSpec,
    registry::Constraint,
    value::{Tokens, ValueType},
};
use litchi_core::{Position, selector::Path};
use litchi_docx::content_control::{Kind, Lock};
use litchi_ooxml_common::mce::InScopeNamespaces;

mod display;
mod ids;
mod markup;
mod selection;
pub(super) use ids::Ids;

static SDT_LOCK: Tokens = Tokens::new(
    "content control lock",
    &["unlocked", "sdtLocked", "contentLocked", "sdtContentLocked"],
    &[],
);

// `SdtBlockToNode`: the content control's identity.
static SDT_REGISTRY: crate::registry::Table<(), 19, 0> = crate::registry::Table::new(
    [
        property("type", ValueType::Text, crate::registry::Access::Add(())),
        writable("lock", ValueType::Token(&SDT_LOCK)),
        writable("alias", ValueType::Text),
        writable("tag", ValueType::Text),
        read("sdtId", ValueType::Int),
        writable("checked", ValueType::Bool),
        writable("format", ValueType::Text),
        writable("items", ValueType::Text),
        writable("placeholder", ValueType::Bool),
        writable("placeholderText", ValueType::Text),
        writable("date.fullDate", ValueType::Text),
        writable("date.calendar", ValueType::Text),
        writable("date.lid", ValueType::Text),
        writable("date.storeMappedDataAs", ValueType::Text),
        writable("comboBox.lastValue", ValueType::Text),
        writable("dropDown.lastValue", ValueType::Text),
        read("editable", ValueType::Bool),
        {
            let mut text = writable("text", ValueType::Text);
            // The visible text is already returned by the node.
            text.spec.access.get = false;
            text
        },
        {
            let mut find = property(
                crate::find::FIND,
                ValueType::Text,
                crate::registry::Access::Add(()),
            );
            find.spec.access.get = false;
            find
        },
    ],
    [],
);
pub(crate) const SDT_PROPS: &[PropSpec] = &SDT_REGISTRY.readable();

const fn read(name: &'static str, ty: ValueType) -> crate::registry::Entry<()> {
    crate::registry::Entry::read(PropSpec::new(name, ty))
}

const fn writable(name: &'static str, ty: ValueType) -> crate::registry::Entry<()> {
    property(name, ty, crate::registry::Access::SetAndAdd(()))
}

const fn property(
    name: &'static str,
    ty: ValueType,
    access: crate::registry::Access<()>,
) -> crate::registry::Entry<()> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access,
        constraint: Constraint::None,
        clear: false,
    }
}

const EDITABLE: usize = index_of(SDT_PROPS, "editable");
const PLACEHOLDER: usize = index_of(SDT_PROPS, "placeholder");
const PLACEHOLDER_TEXT: usize = index_of(SDT_PROPS, "placeholderText");
const CHECKED: usize = index_of(SDT_PROPS, "checked");
const FORMAT: usize = index_of(SDT_PROPS, "format");
const DATE: usize = index_of(SDT_PROPS, "date.fullDate");
const CALENDAR: usize = index_of(SDT_PROPS, "date.calendar");
const LANGUAGE: usize = index_of(SDT_PROPS, "date.lid");
const MAPPING: usize = index_of(SDT_PROPS, "date.storeMappedDataAs");
const COMBO_VALUE: usize = index_of(SDT_PROPS, "comboBox.lastValue");
const DROPDOWN_VALUE: usize = index_of(SDT_PROPS, "dropDown.lastValue");
const ITEMS: usize = index_of(SDT_PROPS, "items");
const TAG: usize = index_of(SDT_PROPS, "tag");
const ALIAS: usize = index_of(SDT_PROPS, "alias");
const TYPE: usize = index_of(SDT_PROPS, "type");
const TEXT: usize = index_of(SDT_PROPS, "text");
const FIND: usize = index_of(SDT_PROPS, crate::find::FIND);
const LOCK: usize = index_of(SDT_PROPS, "lock");

pub(super) fn value(
    details: &litchi_docx::document::ControlDetails,
    kind: Kind,
    lock: Lock,
    index: usize,
) -> Option<crate::node::Value<'static>> {
    use crate::node::Value;
    let text = |s: &Option<String>| s.clone().map(|s| Value::Text(s.into()));
    match index {
        EDITABLE => Some(Value::Bool(!lock.locks_content())),
        PLACEHOLDER => Some(Value::Bool(details.showing_placeholder)),
        PLACEHOLDER_TEXT => text(&details.placeholder),
        CHECKED => details.checked.map(Value::Bool),
        FORMAT => text(&details.format),
        DATE => text(&details.date),
        CALENDAR => text(&details.calendar),
        LANGUAGE => text(&details.language),
        MAPPING => text(&details.mapping),
        COMBO_VALUE if kind == Kind::ComboBox => text(&details.last_value),
        DROPDOWN_VALUE if kind == Kind::Dropdown => text(&details.last_value),
        ITEMS if matches!(kind, Kind::ComboBox | Kind::Dropdown) => {
            let mut result = String::new();
            for (i, (label, stored)) in details.items.iter().enumerate() {
                if i > 0 {
                    result.push(',');
                }
                result.push_str(label);
                if label != stored {
                    result.push('|');
                    result.push_str(stored);
                }
            }
            Some(Value::Text(result.into()))
        },
        _ => None,
    }
}

fn unsupported(reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason)
}

struct Change {
    index: usize,
    wire: String,
    token: String,
}

fn changes(props: &Props<'_>, op: Operation) -> Result<Vec<Change>> {
    let mut changes = Vec::new();
    for (k, v) in props.iter() {
        let named = |e| super::structure::property_error(e, k);
        let (index, entry) = SDT_REGISTRY.resolve(k.as_str()).map_err(named)?;
        if changes.iter().any(|c: &Change| c.index == index) {
            return Err(named(Error::new(
                Code::InvalidValue,
                "repeated content control property",
            )));
        }
        let token = entry
            .prepare(op, v, |(), val| match val {
                Some(Scalar::Bool(b)) => Ok(b.to_string()),
                Some(Scalar::Text(s) | Scalar::Token(s))
                    if !s.chars().any(|ch| {
                        (ch < ' ' && !(index == TEXT && matches!(ch, '\n' | '\r' | '\t' | '\u{b}')))
                            || matches!(ch, '\u{fffe}' | '\u{ffff}')
                    }) =>
                {
                    Ok(s.to_owned())
                },
                _ => Err(Error::new(
                    Code::InvalidValue,
                    "invalid content control value",
                )),
            })
            .map_err(named)?;
        let token = if index == DATE && token.len() == 10 {
            format!("{token}T00:00:00Z")
        } else if index == TEXT && token.contains(['\r', '\u{b}']) {
            token.replace("\r\n", "\n").replace(['\r', '\u{b}'], "\n")
        } else {
            token
        };
        changes.push(Change {
            index,
            wire: k.as_str().to_owned(),
            token,
        });
    }
    Ok(changes)
}

fn control_kind(changes: &[Change]) -> Result<Kind> {
    let Some(change) = changes.iter().find(|c| c.index == TYPE) else {
        return Ok(Kind::RichText);
    };
    let kind = match change.token.to_ascii_lowercase().as_str() {
        "text" => Kind::Text,
        "richtext" => Kind::RichText,
        "checkbox" => Kind::Checkbox,
        "picture" => Kind::Picture,
        "date" => Kind::Date,
        "dropdown" => Kind::Dropdown,
        "combobox" => Kind::ComboBox,
        "group" => Kind::Group,
        _ => {
            return Err(
                Error::new(Code::InvalidValue, "unknown content control type")
                    .with_property_wire(&*change.wire),
            );
        },
    };
    Ok(kind)
}

impl Change {
    fn editable(
        &self,
        control: &litchi_docx::document::BlockContentControl,
        bound: bool,
    ) -> Result<()> {
        if self.index != LOCK {
            if control.lock()?.locks_content()
                || (matches!(self.index, TAG | ALIAS) && control.lock()?.locks_control())
            {
                return Err(
                    unsupported("the content control is locked").with_property_wire(&*self.wire)
                );
            }
            if bound || control.details()?.bound {
                return Err(unsupported("the content control is data-bound")
                    .with_property_wire(&*self.wire));
            }
        }
        Ok(())
    }

    fn check(&self, kind: Kind) -> Result<()> {
        let valid = match self.index {
            CHECKED => kind == Kind::Checkbox,
            FORMAT | DATE | CALENDAR | LANGUAGE | MAPPING => kind == Kind::Date,
            COMBO_VALUE => kind == Kind::ComboBox,
            DROPDOWN_VALUE => kind == Kind::Dropdown,
            ITEMS => matches!(kind, Kind::ComboBox | Kind::Dropdown),
            _ => true,
        };
        let v = self.token.as_str();
        if match self.index {
            FIND => v.is_empty(),
            DATE => litchi_ooxml_common::properties::time::DateTime::new(v).is_err(),
            MAPPING => !matches!(v, "dateTime" | "date" | "text"),
            CALENDAR => !matches!(
                v,
                "gregorian"
                    | "hijri"
                    | "hebrew"
                    | "taiwan"
                    | "japan"
                    | "thai"
                    | "korea"
                    | "saka"
                    | "gregorianXlitEnglish"
                    | "gregorianXlitFrench"
                    | "gregorianUs"
                    | "gregorianMeFrench"
                    | "gregorianArabic"
                    | "none"
            ),
            _ => false,
        } {
            return Err(Error::new(
                Code::InvalidValue,
                "invalid content control property value",
            ));
        }
        if !valid {
            return Err(unsupported(
                "this property does not apply to this content control type",
            ));
        }
        Ok(())
    }

    fn equal(&self, control: &litchi_docx::document::BlockContentControl) -> Result<bool> {
        let v = self.token.as_str();
        Ok(match self.index {
            TAG => control.tag()? == Some(v),
            ALIAS => control.alias()? == Some(v),
            LOCK => control.lock()?.as_str() == v,
            TEXT => control.text()? == v,
            DATE => control.details()?.date.as_deref().is_some_and(|old| {
                old == v || (old.len() == 10 && v.strip_suffix("T00:00:00Z") == Some(old))
            }),
            _ => value(
                control.details()?,
                control.kind()?,
                control.lock()?,
                self.index,
            )
            .is_some_and(|old| old.to_string() == v),
        })
    }
}

pub(super) struct Ancestors {
    pub(super) adding: bool,
    pub(super) structural: bool,
    pub(super) bound: bool,
}

impl Ancestors {
    pub(super) fn visit(
        &mut self,
        parent: &litchi_docx::document::BlockContentControl,
    ) -> Result<()> {
        let details = parent.details()?;
        self.bound |= details.bound;
        if self.structural
            && (self.bound
                || details.showing_placeholder
                || parent.lock()?.locks_content()
                || !matches!(
                    parent.kind()?,
                    Kind::RichText | Kind::Group | Kind::RepeatingItem
                ))
        {
            return Err(refusal(
                "the enclosing control restricts its content, edit the control itself",
            ));
        }
        if self.adding
            && (self.bound
                || matches!(
                    parent.kind()?,
                    Kind::Text
                        | Kind::Picture
                        | Kind::Date
                        | Kind::Checkbox
                        | Kind::Dropdown
                        | Kind::ComboBox
                ))
        {
            return Err(refusal(
                "the enclosing control cannot contain another content control",
            ));
        }
        Ok(())
    }
}

impl Docx {
    pub(super) fn set_controls(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
        budget: usize,
    ) -> Result<Commit> {
        let changes = changes(props, Operation::Set)?;
        self.change_main(editor, budget, nodes.len(), |xml, _, snapshot, _| {
            let mut edits = Vec::new();
            for node in nodes {
                let control = node
                    .own_block()
                    .ok_or_else(|| refusal("expected a content control"))?
                    .indexed()?
                    .content_control()
                    .ok_or_else(|| refusal("missing content control"))?;
                // The visible value can be read even when a table wrapper
                // prevents proving a raw position for an actual edit.
                let mut equal = [false; SDT_PROPS.len()];
                for change in &changes {
                    equal[change.index] = change.equal(&control)?;
                }
                if !equal[CHECKED] && changes.iter().all(|c| equal[c.index]) {
                    continue;
                }
                let (path, bound) = control_path(node, false)?;
                let span = snapshot.element_range(&path)?;
                let scope = InScopeNamespaces::at_offset(xml, span.start, &Default::default())
                    .map_err(litchi_docx::Error::from)?;
                let before = &xml[span.clone()];
                let kind = control.kind()?;
                let inline = is_inline(node);
                let mut fragment = std::borrow::Cow::Borrowed(before);
                let explicit = changes.iter().find(|c| c.index == PLACEHOLDER);
                let mut filled = None;
                // Decide the display and the prompt against this target's
                // original state before changing any property.
                let checked = changes
                    .iter()
                    .find(|c| c.index == CHECKED && kind == Kind::Checkbox);
                let mut changed_box = false;
                if let Some(state) = checked {
                    let requested = changes.iter().find(|c| c.index == TEXT);
                    changed_box = !equal[CHECKED];
                    let repaint = display::repaint(
                        before,
                        &scope,
                        state.token == "true",
                        equal[CHECKED],
                        requested.filter(|_| changed_box),
                    )
                    .map_err(|e| {
                        if e.property_wire().is_some() {
                            e
                        } else {
                            e.with_property_wire(&*state.wire)
                        }
                    })?;
                    if let Some(bytes) = repaint {
                        state.editable(&control, bound)?;
                        fragment = std::borrow::Cow::Owned(bytes);
                        filled = Some(state);
                    }
                }
                for change in &changes {
                    let named = |e: Error| e.with_property_wire(&*change.wire);
                    if equal[change.index] || (change.index == TEXT && changed_box) {
                        continue;
                    }
                    change.check(kind).map_err(named)?;
                    change.editable(&control, bound)?;
                    if change.index == TEXT && matches!(kind, Kind::Picture | Kind::Checkbox) {
                        return Err(named(unsupported(
                            "the control determines its own displayed content",
                        )));
                    }
                    if change.index == TEXT && control.details()?.showing_placeholder {
                        display::join_prompt(fragment.to_mut(), &scope).map_err(named)?;
                    }
                    markup::apply(fragment.to_mut(), &scope, kind, change, inline)
                        .map_err(named)?;
                    // A date or a list choice alone leaves the prompt on show.
                    if matches!(change.index, TEXT | PLACEHOLDER) {
                        filled = Some(change);
                    }
                }
                if let Some(change) = filled
                    && control.details()?.showing_placeholder
                    && explicit.is_none_or(|c| c.token == "false")
                {
                    // Without a readable styles part only the usual id is known.
                    let styles = super::parts::styles(self).ok().flatten();
                    display::clear_prompt(fragment.to_mut(), &scope, styles)
                        .map_err(|e| e.with_property_wire(&*change.wire))?;
                }
                if let std::borrow::Cow::Owned(bytes) = fragment {
                    edits.push((span, bytes));
                }
            }
            if edits.is_empty() {
                Ok(xml.clone())
            } else {
                super::main_part::splice(xml, edits, budget)
            }
        })
    }

    pub(super) fn add_control<'f>(
        &'f self,
        editor: DocxEditor,
        parent: &Node<'f>,
        node: &NewNode<'_>,
        budget: usize,
    ) -> Result<(Commit, Path<'static>)> {
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(refusal("content controls can only be appended"));
        }
        let body;
        let parent = if parent.element_kind() == NodeKind::Document {
            body = super::nav::body_node(self)?;
            &body
        } else {
            parent
        };
        let changes = changes(node.props(), Operation::Add)?;
        let kind = control_kind(&changes)?;
        let find = changes.iter().find(|c| c.index == FIND);
        let run = parent.element_kind() == NodeKind::Run;
        let wrap = run || find.is_some();
        let inline = run || parent.element_kind() == NodeKind::Paragraph;
        if let Some(f) = find {
            f.check(kind).map_err(|e| e.with_property_wire(&*f.wire))?;
            if run {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "select a run or pass find on its paragraph",
                )
                .with_property_wire(&*f.wire));
            }
            if !inline {
                return Err(unsupported("use find on a paragraph to wrap its text")
                    .with_property_wire(&*f.wire));
            }
        }
        let mut position = if wrap {
            0
        } else if inline {
            inline_controls(parent)?.map_or(0, |b| b.count(litchi_docx::BlockKind::ContentControl))
        } else if matches!(parent.element_kind(), NodeKind::Body | NodeKind::Cell) {
            super::nav::container_of(parent)?
                .ok_or_else(|| refusal("missing block container"))?
                .count(litchi_docx::BlockKind::ContentControl)
        } else {
            return Err(refusal("a content control needs a body, paragraph or cell"));
        };
        let mut id = 0;
        let commit = self.change_main(editor, budget, 1, |xml, _, source, edit| {
            id = Ids::next(self, xml)?;
            let mut fragment = markup::empty_control(source.word_namespace(), id, kind);
            let scope = InScopeNamespaces::default();
            let mut display = "";
            for change in &changes {
                let named = |e: Error| e.with_property_wire(&*change.wire);
                change.check(kind).map_err(named)?;
                match change.index {
                    TYPE if wrap && matches!(kind, Kind::Picture | Kind::Group) => {
                        return Err(named(unsupported(
                            "choose a text, list, date or checkbox control for selected text",
                        )));
                    },
                    TYPE | FIND => {},
                    TEXT if kind == Kind::Picture => {},
                    TEXT => display = &change.token,
                    _ => {
                        markup::apply(&mut fragment, &scope, kind, change, inline).map_err(named)?
                    },
                }
            }
            if kind == Kind::Checkbox {
                let checked = changes
                    .iter()
                    .any(|c| c.index == CHECKED && c.token == "true");
                display = if checked { "☒" } else { "☐" };
            }
            if matches!(kind, Kind::Checkbox | Kind::Picture)
                && let Some(c) = changes
                    .iter()
                    .find(|c| c.index == TEXT && c.token != display)
            {
                return Err(
                    unsupported("the control determines its own displayed content")
                        .with_property_wire(&*c.wire),
                );
            }
            if wrap {
                let (xml, ordinal) =
                    selection::wrap(parent, source, edit, &changes, kind, fragment, budget)?;
                position = ordinal.get();
                return Ok(xml);
            }
            markup::text(&mut fragment, &scope, inline, display, kind)?;
            let edit = if parent.element_kind() == NodeKind::Body {
                let end = source.body_content_end();
                (end..end, fragment)
            } else {
                let span = source.element_range(&control_path(parent, true)?.0)?;
                markup::append(xml, span, fragment)?
            };
            super::main_part::splice(xml, vec![edit], budget)
        })?;
        Ids::published(commit.file(), id);
        let paragraph;
        let parent = if run {
            paragraph = super::nested::parent_node(self, parent)?;
            &paragraph
        } else {
            parent
        };
        Ok((
            commit,
            super::element::path_with(parent, Some((NodeKind::Sdt, Position::new(position)))),
        ))
    }
}

fn is_inline(node: &Node<'_>) -> bool {
    node.address
        .steps()
        .iter()
        .rev()
        .nth(1)
        .is_some_and(|s| s.kind == NodeKind::Paragraph)
}

pub(super) fn inline_controls(parent: &Node<'_>) -> Result<Option<litchi_docx::Blocks>> {
    let Some(parent_block) = parent.own_block() else {
        return Ok(None);
    };
    let block = parent_block.indexed()?;
    if !has_sdt(block.xml_bytes()) {
        return Ok(None);
    }
    Ok(Some(block.inline_controls()?))
}

// Dump flattens even controls inside a hyperlink. A lexical start-tag
// check also avoids indexing an entire paragraph to issue one warning.
fn has_sdt(xml: &[u8]) -> bool {
    memchr::memmem::find_iter(xml, b"sdt").any(|at| {
        if !xml
            .get(at + 3)
            .is_some_and(|b| b.is_ascii_whitespace() || matches!(b, b'/' | b'>'))
        {
            return false;
        }
        let before = &xml[..at];
        before.ends_with(b"<")
            || before.strip_suffix(b":").is_some_and(|s| {
                s.iter()
                    .rev()
                    .find(|c| {
                        c.is_ascii_whitespace()
                            || matches!(c, b'<' | b'>' | b'/' | b':' | b'"' | b'\'')
                    })
                    .is_some_and(|&b| b == b'<')
            })
    })
}
