//! Describe the lists of a document as commands on a new one.

use super::{Doc, Target, assign, parts, spec};
use crate::ElementKind;
use crate::error::Result;
use crate::format::doc::metadata::replay_value;
use crate::props::{Key, PropValue, Props};
use crate::transaction::SemanticLimits;
use litchi_doc::parts::numbering::{ListLevel, ListTables, NumberFormat};
use std::collections::{HashMap, HashSet};

/// Commands that create lists on a document without any.
pub(crate) struct Lists {
    /// The parent path, the kind and the properties of each new element.
    pub(crate) items: Vec<(String, ElementKind, Props<'static>)>,
    /// The new number of each instance, and whether it has all levels.
    pub(crate) numbers: HashMap<u32, (i64, bool)>,
    /// The font records that the levels use.
    pub(crate) fonts: Vec<u16>,
    /// The first element and key that the commands do not reproduce.
    pub(crate) lost: Option<(String, &'static str)>,
}

impl Lists {
    fn lose(&mut self, element: &str, key: &'static str) {
        self.lost.get_or_insert_with(|| (element.to_owned(), key));
    }
}

/// The lists of `doc`, or only those with an instance in `used`.
pub(crate) fn lists(doc: &Doc, used: Option<&HashSet<u32>>) -> Result<Option<Lists>> {
    let Some(tables) = doc.parsed().list_tables() else {
        return Ok(None);
    };
    let mut lists = Lists {
        items: Vec::new(),
        numbers: HashMap::new(),
        fonts: Vec::new(),
        lost: None,
    };
    let instances = || {
        (tables.overrides().iter())
            .filter(|instance| used.is_none_or(|used| used.contains(&instance.lfo_id)))
    };
    let wanted: Option<HashSet<_>> =
        used.map(|_| instances().map(|instance| instance.list_id).collect());
    // Each command is tried on a new document, so that the ones returned
    // hold nothing it refuses.
    let blank = Doc::create(&crate::CreateOptions::default())?;
    let limits = SemanticLimits::default();
    let mut edit = blank.native_edit(&limits)?;
    let mut group = edit.lists()?;
    let mut add = |lists: &mut Lists, element: &str, kind, target, mut props: Props<'static>| {
        let parent = match target {
            Target::AddLevel(index) => format!("/numbering/abstractNum[{}]", index + 1),
            _ => "/numbering".to_owned(),
        };
        loop {
            let error = match assign(&mut group, target, &props, &limits) {
                Ok(_) => break,
                Err(error) => error,
            };
            let refused = (props.iter())
                .find(|(key, _)| error.property_wire() == Some(key.as_str()))
                .and_then(|(key, _)| (target.keys().iter()).find(|spec| spec.name == key.as_str()));
            let Some(spec) = refused.filter(|spec| spec.name != "ilvl") else {
                return Err(error);
            };
            lists.lose(element, spec.name);
            props.retain(&mut |key, _| key != spec.name);
        }
        lists.items.push((parent, kind, props));
        Ok(())
    };
    let mut definitions = HashMap::new();
    for (index, structure) in tables.structures().iter().enumerate() {
        if wanted
            .as_ref()
            .is_some_and(|ids| !ids.contains(&structure.list_id))
        {
            lists.lose(
                &format!("/numbering/abstractNum[{}]", index + 1),
                "abstractNum",
            );
            continue;
        }
        let element = format!("/numbering/abstractNum[{}]", index + 1);
        let new = definitions.len();
        if definitions.contains_key(&structure.list_id) {
            lists.lose(&element, "id");
        }
        let bullet = structure.level(0).is_some_and(ListLevel::is_bullet);
        let mut props = Props::new();
        if bullet {
            props.push(Key::wire("format"), "bullet");
        }
        for (at, key) in [(1, "type"), (2, "name")] {
            if let Some(value) = parts::abstract_num_value(doc, index, at)
                && value.as_str() != Some("hybridMultilevel")
            {
                props.push(Key::wire(key), replay_value(value));
            }
        }
        add(
            &mut lists,
            &element,
            ElementKind::AbstractNum,
            Target::AddDefinition,
            props,
        )?;
        if (tables.metadata().definition(index))
            .is_some_and(|d| d.style_links.iter().any(Option::is_some))
        {
            lists.lose(&element, "styleLink");
        }
        definitions.insert(structure.list_id, (new, !structure.is_simple));
        for level in &structure.levels {
            let Some(props) = level_props(doc, tables, index, level, bullet, &mut lists) else {
                continue;
            };
            let element = format!("{element}/level[{}]", level.level + 1);
            add(
                &mut lists,
                &element,
                ElementKind::Level,
                Target::AddLevel(new),
                props,
            )?;
        }
    }
    for instance in instances() {
        let index = instance.lfo_id as usize - 1;
        let element = format!("/numbering/num[{}]", instance.lfo_id);
        let Some(&(definition, deep)) = definitions.get(&instance.list_id) else {
            lists.lose(&element, "abstractNumId");
            continue;
        };
        let mut props = Props::new().with(Key::wire("abstractNumId"), definition as i64);
        let mut continues = true;
        for change in &instance.level_overrides {
            if change.format.is_some() {
                lists.lose(&element, "level");
            }
            if let Some(value) = parts::num_value(doc, index, 2 + usize::from(change.level)) {
                continues &= change.level != 0;
                let key = spec::NUM_READ[2 + usize::from(change.level)].name;
                props.push(Key::wire(key), replay_value(value));
            }
        }
        if continues {
            props.push(Key::wire("continue"), true);
        }
        let number = lists.numbers.len() as i64 + 1;
        add(
            &mut lists,
            &element,
            ElementKind::Num,
            Target::AddInstance,
            props,
        )?;
        lists.numbers.insert(instance.lfo_id, (number, deep));
    }
    Ok(Some(lists))
}

/// The properties of a level, or None if a new definition has the same.
fn level_props(
    doc: &Doc,
    tables: &ListTables,
    definition: usize,
    level: &ListLevel,
    bullet: bool,
    lists: &mut Lists,
) -> Option<Props<'static>> {
    let metadata = tables.metadata().level(definition, level.level)?;
    let element = || {
        format!(
            "/numbering/abstractNum[{definition}]/level[{}]",
            level.level
        )
    };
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
        lists.lose(&element(), key);
    }
    lists.fonts.extend(fonts);
    let plain = format!("%{}.", depth + 1);
    let (format, text) = match (bullet, depth % 3) {
        (true, 0) => ("bullet", "•"),
        (true, 1) => ("bullet", "◦"),
        (true, _) => ("bullet", "▪"),
        (false, 0) => ("decimal", &*plain),
        (false, 1) => ("lowerLetter", &*plain),
        (false, _) => ("lowerRoman", &*plain),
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
