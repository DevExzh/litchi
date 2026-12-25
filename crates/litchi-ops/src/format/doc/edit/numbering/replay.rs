//! Describe the lists of a document as commands on a new one.

use super::{Doc, Target, assign, parts, spec};
use crate::ElementKind;
use crate::error::Result;
use crate::format::doc::metadata::replay_value;
use crate::props::{Key, PropValue, Props};
use crate::transaction::SemanticLimits;
use litchi_doc::body_text::ListEdits;
use litchi_doc::parts::numbering::{ListLevel, ListTables, NumberFormat};

/// Commands that create lists on a document without any.
#[derive(Default)]
pub(crate) struct Lists {
    /// The definition that is the parent, the kind and the properties of
    /// each new element.
    pub(crate) items: Vec<(Option<usize>, ElementKind, Props<'static>)>,
    /// The new number of each instance, and whether it has all levels.
    pub(crate) numbers: Vec<Option<(i64, bool)>>,
    /// The font records that the levels use.
    pub(crate) fonts: Vec<u16>,
    /// The first key that the commands do not reproduce, after its element:
    /// a number of an instance, or a definition and perhaps its level.
    pub(crate) lost: Option<(Element, &'static str)>,
    /// The number of commands after which no more are tried.
    room: usize,
}

#[derive(Clone, Copy)]
pub(crate) enum Element {
    Instance(usize),
    Definition(usize),
    Level(usize, u8),
}

impl Lists {
    fn lose(&mut self, element: Element, key: &'static str) {
        self.lost.get_or_insert((element, key));
    }

    /// Try a command on a new document and keep the properties it accepts.
    fn add(
        &mut self,
        group: &mut ListEdits<'_>,
        element: Element,
        target: Target,
        mut props: Props<'static>,
    ) -> Result<()> {
        let (parent, kind) = match target {
            Target::AddLevel(definition) => (Some(definition), ElementKind::Level),
            Target::AddInstance => (None, ElementKind::Num),
            _ => (None, ElementKind::AbstractNum),
        };
        if self.items.len() > self.room {
            return Ok(());
        }
        while let Err(error) = assign(group, target, &props, &SemanticLimits::default()) {
            let Some(spec) = (error.property_wire())
                .and_then(|key| target.property(key))
                .filter(|spec| spec.name != "ilvl")
            else {
                return Err(error);
            };
            self.lose(element, spec.name);
            let before = props.len();
            props.retain(&mut |key, _| key != spec.name);
            if props.len() == before {
                return Err(error);
            }
        }
        self.items.push((parent, kind, props));
        Ok(())
    }
}

/// The lists of `doc`, or only those with an instance in `used`. They are
/// incomplete if there are more than `room` commands.
pub(crate) fn lists(doc: &Doc, used: Option<&[u32]>, room: usize) -> Result<Option<Lists>> {
    let Some(tables) = doc.parsed().list_tables() else {
        return Ok(None);
    };
    if tables.structures().is_empty() && tables.overrides().is_empty() {
        return Ok(None);
    }
    let mut lists = Lists {
        room,
        ..Default::default()
    };
    let skipped = |number: u32| used.is_some_and(|used| !used.contains(&number));
    // Each command is tried on empty tables, so that the ones returned hold
    // nothing that a new document refuses.
    let mut group = ListEdits::detached()?;
    // The source and the new index of each definition.
    let mut definitions = Vec::new();
    for (index, structure) in tables.structures().iter().enumerate() {
        let element = Element::Definition(index);
        let mut users =
            (tables.overrides().iter()).filter(|instance| instance.list_id == structure.list_id);
        if used.is_some() && users.all(|instance| skipped(instance.lfo_id)) {
            lists.lose(element, "abstractNum");
            continue;
        }
        // One format for all levels, unless the template says the same.
        let [first, others @ ..] = &*structure.levels else {
            continue;
        };
        let format = first.number_format;
        let shared = first.is_bullet()
            || !others.is_empty() && others.iter().all(|level| level.number_format == format);
        let format = shared.then(|| parts::number_format(format));
        let mut props = Props::new();
        if let Some(format) = format {
            props.push(Key::wire("format"), format);
        }
        for (at, key) in [(1, "type"), (2, "name")] {
            if let Some(value) = parts::abstract_num_value(doc, index, at)
                && value.as_str() != Some("hybridMultilevel")
            {
                props.push(Key::wire(key), replay_value(value));
            }
        }
        let new = definitions.len();
        lists.add(&mut group, element, Target::AddDefinition, props)?;
        definitions.push(index);
        let metadata = tables.metadata().definition(index);
        if metadata.is_some_and(|list| list.style_links.iter().any(Option::is_some)) {
            lists.lose(element, "styleLink");
        }
        for level in &structure.levels {
            if let Some(props) = level_props(doc, tables, index, level, format, &mut lists) {
                let element = Element::Level(index, level.level);
                lists.add(&mut group, element, Target::AddLevel(new), props)?;
            }
        }
    }
    let mut number = 0;
    for (index, instance) in tables.overrides().iter().enumerate() {
        let element = Element::Instance(index);
        // The first definition with an identifier is the one it names.
        let definition = (definitions.iter())
            .position(|&source| tables.structures()[source].list_id == instance.list_id);
        let Some(definition) = definition.filter(|_| !skipped(instance.lfo_id)) else {
            lists.lose(element, "abstractNumId");
            lists.numbers.push(None);
            continue;
        };
        let mut props = Props::new().with(Key::wire("abstractNumId"), definition as i64);
        for (at, key) in spec::NUM_PROPS.iter().enumerate().skip(2) {
            if let Some(value) = parts::num_value(doc, index, at) {
                props.push(Key::wire(key.name), replay_value(value));
            }
        }
        if props.get(Key::wire("startOverride.0")).is_none() {
            props.push(Key::wire("continue"), true);
        }
        if (instance.level_overrides.iter()).any(|change| change.format.is_some()) {
            lists.lose(element, "level");
        }
        lists.add(&mut group, element, Target::AddInstance, props)?;
        number += 1;
        let deep = !tables.structures()[definitions[definition]].is_simple;
        lists.numbers.push(Some((number, deep)));
    }
    Ok(Some(lists))
}

/// The properties of a level, or None if a new definition has the same.
fn level_props(
    doc: &Doc,
    tables: &ListTables,
    definition: usize,
    level: &ListLevel,
    shared: Option<&'static str>,
    lists: &mut Lists,
) -> Option<Props<'static>> {
    let metadata = tables.metadata().level(definition, level.level)?;
    let depth = i64::from(level.level);
    let view = parts::LevelView::of(doc, definition, level.level);
    let mut props = Props::new();
    for (index, key) in spec::LEVEL_PROPS.iter().enumerate() {
        if let Some(value) = parts::level_value(doc, definition, level, &view, index) {
            props.push(Key::wire(key.name), replay_value(value));
        }
    }
    let (fonts, left, lost) =
        other_formatting(&metadata.paragraph_properties, &metadata.number_properties);
    if let Some(key) = lost {
        lists.lose(Element::Level(definition, level.level), key);
    }
    lists.fonts.extend(fonts);
    let plain = format!("%{}.", depth + 1);
    let step = usize::from(level.level % 3);
    let format = shared.unwrap_or(["decimal", "lowerLetter", "lowerRoman"][step]);
    let text = if format == "bullet" {
        ["•", "◦", "▪"][step]
    } else {
        &*plain
    };
    let same = |key: &str, value: &PropValue<'_>| {
        let number = |expected: i64| *value == PropValue::Int(expected);
        match key {
            "ilvl" => true,
            "start" => number(1),
            "format" => value.as_text() == Some(format),
            "lvlText" => value.as_text() == Some(text),
            "justification" => value.as_text() == Some("left"),
            "suff" => value.as_text() == Some("tab"),
            "indent" => number(720 * (depth + 1)),
            "hanging" => number(360),
            _ => false,
        }
    };
    if props.len() == 8 && left && props.iter().all(|(key, value)| same(key.as_str(), value)) {
        return None;
    }
    // An added level starts as a plain decimal one.
    let decimal = level.number_format == NumberFormat::Arabic;
    props.retain(&mut |key, value| match key {
        "start" => *value != PropValue::Int(1),
        "format" => !decimal,
        "lvlText" => value.as_text() != Some(&*plain),
        "justification" => value.as_text() != Some("left"),
        "suff" => value.as_text() != Some("tab"),
        _ => true,
    });
    Some(props)
}

/// The fonts of a level, whether it has a left indent, and the key of the
/// first formatting that the properties of a level do not show.
fn other_formatting(layout: &[u8], number: &[u8]) -> (Vec<u16>, bool, Option<&'static str>) {
    let mut fonts = Vec::new();
    let mut left = None;
    let mut lost = None;
    let mut tabs = Vec::new();
    for sprm in litchi_doc::sprm::parse_sprms(layout).unwrap_or_default() {
        match sprm.opcode {
            0x840f | 0x845e => left = sprm.operand_i16(),
            0x8411 | 0x8460 => {
                if sprm.operand_i16().is_some_and(|first| first > 0) {
                    lost = Some("hanging");
                }
            },
            0xc60d | 0xc615 => tabs = sprm.operand.to_vec(),
            _ => lost = lost.or(Some("ind")),
        }
    }
    // Text after a hanging number moves to the left indent on its own, so a
    // single tab stop there says nothing.
    if !tabs.is_empty()
        && !matches!(tabs[..], [0, 1, a, b, _] if Some(i16::from_le_bytes([a, b])) == left)
    {
        lost = lost.or(Some("tabs"));
    }
    for sprm in litchi_doc::sprm::parse_sprms(number).unwrap_or_default() {
        match sprm.opcode {
            0x4a4f => fonts.extend(sprm.operand_word()),
            // The other font slots, which `font` sets or leaves alone, the
            // size, weight, slant and colour, and what only records how or
            // in which language the number was typed.
            0x4a50 | 0x4a51 | 0x4a5e | 0x4a43 | 0x4a61 | 0x0835 | 0x0836 | 0x085c | 0x085d
            | 0x6870 | 0x2a42 | 0x286f | 0x6887 | 0x4888 | 0x486d | 0x486e | 0x4873 | 0x4874
            | 0x485f | 0x6815 | 0x6816 | 0x6817 => {},
            _ if sprm.operand.iter().all(|byte| *byte == 0) => {},
            _ => lost = lost.or(Some("rPr")),
        }
    }
    (fonts, left.is_some(), lost)
}
