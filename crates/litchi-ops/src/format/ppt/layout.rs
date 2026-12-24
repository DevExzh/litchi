//! Stable names for the native layout hints. Layout names are display
//! strings, while layoutType uses the MS-PPT SlideLayoutType names without
//! their SL_ prefix.
use litchi_ppt::writer::spec::SlideLayoutType as Layout;

#[inline(never)]
pub(crate) const fn names(layout: Layout) -> (&'static str, &'static str) {
    match layout {
        Layout::TitleSlide => ("Title Slide", "titleSlide"),
        Layout::TitleBody => ("Title and Content", "titleBody"),
        Layout::MasterTitle => ("Master Title", "masterTitle"),
        Layout::TitleOnly => ("Title Only", "titleOnly"),
        Layout::TwoColumns => ("Two Content", "twoColumns"),
        Layout::TwoRows => ("Two Rows", "twoRows"),
        Layout::ColumnTwoRows => ("Column and Two Rows", "columnTwoRows"),
        Layout::TwoRowsColumn => ("Two Rows and Column", "twoRowsColumn"),
        Layout::TwoColumnsRow => ("Two Columns and Row", "twoColumnsRow"),
        Layout::FourObjects => ("Four Objects", "fourObjects"),
        Layout::BigObject => ("Big Object", "bigObject"),
        Layout::Blank => ("Blank", "blank"),
        Layout::VerticalTitleBody => ("Vertical Title and Text", "verticalTitleBody"),
        Layout::VerticalTwoRows => ("Vertical Two Rows", "verticalTwoRows"),
    }
}

/// The layouts that a slide can take.
const ALL: [Layout; 13] = [
    Layout::TitleSlide,
    Layout::TitleBody,
    Layout::TitleOnly,
    Layout::TwoColumns,
    Layout::TwoRows,
    Layout::ColumnTwoRows,
    Layout::TwoRowsColumn,
    Layout::TwoColumnsRow,
    Layout::FourObjects,
    Layout::BigObject,
    Layout::Blank,
    Layout::VerticalTitleBody,
    Layout::VerticalTwoRows,
];

/// What to use instead of an unknown layout name.
pub(super) fn suggestion() -> String {
    format!(
        "available layouts are {}",
        ALL.map(|l| names(l).0).join(", ")
    )
}

pub(super) fn parse(value: &str) -> Option<Layout> {
    if value.eq_ignore_ascii_case("title") {
        return Some(Layout::TitleSlide);
    }
    if value.eq_ignore_ascii_case("obj") || value.eq_ignore_ascii_case("tx") {
        return Some(Layout::TitleBody);
    }
    if value.eq_ignore_ascii_case("twoObj") || value.eq_ignore_ascii_case("twoColTx") {
        return Some(Layout::TwoColumns);
    }
    let number = value.parse::<u32>().ok();
    ALL.into_iter().find(|&layout| {
        let (name, kind) = names(layout);
        number == Some(layout as u32)
            || value.eq_ignore_ascii_case(name)
            || value.eq_ignore_ascii_case(kind)
    })
}

use super::{elements::Element, node::Node, spec::Kind};
use crate::{
    Result,
    node::{PathStep, Value},
};
use litchi_core::Position;
use std::borrow::Cow;

/// Master facts are resolved only for an explicit master query.
#[derive(Clone)]
pub(crate) struct Master {
    pub(super) kind: Kind,
    name: Option<String>,
    pub(super) id: Option<u32>,
    background: Option<std::sync::Arc<litchi_ppt::slide_order::BackgroundEdit>>,
    parent: Option<u32>,
    persist: u32,
    title_size: Option<i32>,
    body_size: Option<i32>,
}

impl Master {
    pub(super) fn value(&self, key: &str) -> Option<Value<'_>> {
        Some(match key {
            "name" => Value::Text(Cow::Borrowed(self.name.as_deref()?)),
            "background" | "background.mode" | "background.alpha" => {
                super::styles::background::value(self.background.as_deref()?, key)?
            },
            "masterId" => Value::Int(i64::from(self.id?)),
            "parentMasterId" => Value::Int(i64::from(self.parent?)),
            "persistId" => Value::Int(i64::from(self.persist)),
            "masterType" => Value::Text(Cow::Borrowed(if self.parent.is_some() {
                "title"
            } else {
                "main"
            })),
            "titleSizePt" => Value::Int(i64::from(self.title_size?)),
            "bodySizePt" => Value::Int(i64::from(self.body_size?)),
            _ => return None,
        })
    }
}

pub(super) fn masters<'f>(parent: &Node<'f>, kind: Kind) -> Result<Vec<Node<'f>>> {
    use litchi_ppt::master::Master as Source;
    let inventory = parent.file().reader()?.masters()?;
    let mut nodes = Vec::new();
    if kind == Kind::NotesMaster {
        if let Some(notes) = inventory.notes() {
            nodes.push(Node::element_node(
                parent.file(),
                parent.steps(),
                PathStep::new(kind.name()),
                Element::Master(Master {
                    kind,
                    name: notes.name()?.map(|n| n.into_string()),
                    id: None,
                    background: None,
                    parent: None,
                    persist: notes.persist().id(),
                    title_size: None,
                    body_size: None,
                }),
            ));
        }
        return Ok(nodes);
    }
    for (i, master) in inventory.masters().enumerate() {
        let (based_on, styles) = match master {
            Source::Main(main) => (None, main.text_styles()?),
            Source::Title(title) => (Some(title.based_on().master_id()), Vec::new()),
        };
        let size = |text_type| {
            let mut matching = styles.iter().filter(|s| s.text_type == text_type);
            let first = matching.next()?.levels.first()?;
            if matching.next().is_some() {
                return None;
            }
            first
                .character
                .get_value("font.size")
                .filter(|value| *value > 0)
        };
        nodes.push(Node::element_node(
            parent.file(),
            parent.steps(),
            PathStep::at(kind.name(), Position::new(i)),
            Element::Master(Master {
                kind,
                name: master.name()?.map(|n| n.into_string()),
                id: Some(master.identity().master_id()),
                background: parent
                    .file()
                    .reader()?
                    .local_background(master.identity().persist().id())
                    .map(std::sync::Arc::new),
                parent: based_on,
                persist: master.identity().persist().id(),
                title_size: size(0),
                body_size: size(1),
            }),
        ));
    }
    Ok(nodes)
}
