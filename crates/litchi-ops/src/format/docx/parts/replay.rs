//! Describe the lists of a document as commands on another one.

use std::collections::HashMap;

use litchi_docx::UnderlineStyle;
use litchi_docx::numbering::catalog::{AbstractNum, Catalog, Lvl};
use litchi_docx::properties as direct;

use super::{
    Docx, From, LEVEL_PROPS, LEVEL_SOURCES, NodeValue, STYLE_PROPS, STYLE_SOURCES, sourced,
};
use super::{LEVEL_JUSTIFICATION, LEVEL_SUFFIX, MULTI_LEVEL_TYPE};
use crate::ElementKind;
use crate::error::Result;
use crate::props::{Key, PropValue, Props};
use crate::value::Tokens;

/// The identifiers of the first definition and the first instance of a
/// dump. A new document uses lower ones for its own lists; a replay changes
/// them where a document uses them already.
pub(crate) const FIRST: i64 = 100;

/// Commands that create lists.
#[derive(Default)]
pub(crate) struct Lists {
    /// The parent, the kind and the properties of each new element.
    pub(crate) items: Vec<(String, ElementKind, Props<'static>)>,
    /// The new number of each wanted instance; 0 for one that the document
    /// does not define, which numbers nothing.
    pub(crate) numbers: Vec<i64>,
    /// The levels that the definition of each wanted instance has, by bit.
    pub(crate) levels: Vec<u16>,
    /// The wanted instances that the document does not define.
    pub(crate) undefined: Vec<u32>,
    /// The definitions that the commands do not reproduce whole, each with
    /// the keys or elements that are left out.
    pub(crate) losses: Vec<(usize, Vec<&'static str>)>,
}

/// The lists of `docx` that hold the instances `nums`.
pub(crate) fn lists(docx: &Docx, nums: &[u32]) -> Result<Lists> {
    let mut lists = Lists::default();
    let Some(catalog) = super::numbering(docx)? else {
        lists.numbers = vec![0; nums.len()];
        lists.levels = vec![0; nums.len()];
        lists.undefined = nums.to_vec();
        return Ok(lists);
    };
    // All maps are of one type, which is compiled once.
    let mut places: HashMap<u32, usize> = HashMap::new();
    for (place, definition) in catalog.abstract_nums().iter().enumerate() {
        places.entry(definition.id()).or_insert(place);
    }
    let mut by_id: HashMap<u32, usize> = HashMap::new();
    for (at, num) in catalog.nums().iter().enumerate() {
        by_id.entry(num.id()).or_insert(at);
    }
    // An instance, and the place and the identifier of its definition.
    let found = |num: u32| {
        let num = catalog.nums().get(*by_id.get(&num)?)?;
        let definition = num.abstract_num_id()?;
        Some((num, *places.get(&definition)?, definition))
    };
    let mut users: HashMap<u32, usize> = HashMap::new();
    for (_, _, definition) in nums.iter().filter_map(|num| found(*num)) {
        *users.entry(definition).or_default() += 1;
    }
    let mut losses: HashMap<u32, usize> = HashMap::new();
    // The new definitions that instances without levels of their own share.
    let mut shared: HashMap<u32, usize> = HashMap::new();
    // The levels of each new definition.
    let mut defined = Vec::new();
    let mut instances = Vec::new();
    for (&wanted, number) in nums.iter().zip(FIRST..) {
        let Some((num, place, id)) = found(wanted) else {
            lists.numbers.push(0);
            lists.levels.push(0);
            lists.undefined.push(wanted);
            continue;
        };
        let mut lost = Vec::new();
        let replaced = catalog.replaced_levels(wanted).unwrap_or_else(|_error| {
            lost.push("lvlOverride");
            None
        });
        // Word counts on through all instances of a definition, also through
        // those with levels of their own, which become a definition here.
        if replaced.is_some() && users.get(&id).is_some_and(|users| *users > 1) {
            lost.push("lvlOverride");
        }
        // An instance with levels of its own gets a definition of its own.
        let count = defined.len();
        let new = if replaced.is_some() {
            count
        } else {
            *shared.entry(id).or_insert(count)
        };
        let definition = FIRST + new as i64;
        if new == count {
            let source = &catalog.abstract_nums()[linked(catalog, place)];
            defined.push(lists.define(catalog, source, replaced.as_ref(), definition, &mut lost));
        }
        if !lost.is_empty() {
            let known = losses.entry(id).or_insert(lists.losses.len());
            match lists.losses.get_mut(*known) {
                Some((_, known)) => {
                    lost.retain(|key| !known.contains(key));
                    known.append(&mut lost);
                },
                None => lists.losses.push((place, lost)),
            }
        }
        let mut props = Props::new()
            .with(Key::wire("id"), number)
            .with(Key::wire("abstractNumId"), definition);
        let mut restarts = false;
        for (level, start) in num.overrides() {
            // An own level restarts at its own start.
            let own = replaced.as_ref().and_then(|replaced| {
                let levels = replaced.abstract_nums().first()?.levels();
                levels.iter().find(|own| own.ilvl() == *level)?.start()
            });
            let start = start.as_deref().map(|start| own.unwrap_or(start));
            let start = start.and_then(|start| start.trim().parse().ok());
            if let Some(start @ 0..=32_767_i64) = start
                && *level <= 8
            {
                restarts |= *level == 0;
                props.push(Key::wire(format!("startOverride.{level}")), start);
            }
        }
        if !restarts {
            props.push(Key::wire("continue"), true);
        }
        instances.push((NUMBERING.to_owned(), ElementKind::Num, props));
        lists.numbers.push(number);
        lists.levels.push(defined[new]);
    }
    lists.items.append(&mut instances);
    Ok(lists)
}

const NUMBERING: &str = "/numbering";

/// The definition that holds the levels of the one at `place`: a numbering
/// style can stand between them.
fn linked(catalog: &Catalog, place: usize) -> usize {
    let definitions = catalog.abstract_nums();
    let definition = &definitions[place];
    if !definition.levels().is_empty() {
        return place;
    }
    let Some(link) = definition.num_style_link() else {
        return place;
    };
    definitions
        .iter()
        .position(|other| other.style_link() == Some(link))
        .unwrap_or(place)
}

impl Lists {
    /// Returns the levels that the definition has.
    fn define(
        &mut self,
        catalog: &Catalog,
        source: &AbstractNum,
        replaced: Option<&Catalog>,
        id: i64,
        lost: &mut Vec<&'static str>,
    ) -> u16 {
        let own = replaced
            .into_iter()
            .flat_map(|replaced| Some((replaced, replaced.abstract_nums().first()?)));
        // Without a restart, the start of the definition holds for the own
        // levels of an instance too.
        let mut levels: [Option<(&Catalog, &Lvl, Option<&str>)>; 9] = [None; 9];
        for (catalog, definition) in std::iter::once((catalog, source)).chain(own) {
            for level in definition.levels() {
                if let Some(slot) = levels.get_mut(usize::from(level.ilvl())) {
                    let start = slot.map_or(level.start(), |(_, _, start)| start);
                    *slot = Some((catalog, level, start));
                }
            }
        }
        if source.style_link().is_some() {
            lost.push("styleLink");
        }
        let mut levels: Vec<Level> = levels
            .iter()
            .flatten()
            .map(|(catalog, level, start)| Level::new(catalog, level, *start, lost))
            .collect();
        let defined = levels.iter().map(|level| 1 << level.index).sum();
        let mut props = Props::new().with(Key::wire("id"), id);
        if let Some(kind) = source.multi_level_type() {
            match MULTI_LEVEL_TYPE.get(kind) {
                Some("hybridMultilevel") => {},
                Some(kind) => props.push(Key::wire("type"), kind),
                None => lost.push("type"),
            }
        }
        if let Some(name) = source.name().filter(|name| !name.is_empty()) {
            props.push(Key::wire("name"), name.to_owned());
        }
        // One format for all levels changes what a new definition has.
        let mut shared = levels.first().map(|level| level.format.clone());
        if levels.len() < 2
            || levels
                .iter()
                .any(|level| Some(&level.format) != shared.as_ref())
        {
            shared = None;
        }
        if let Some(format) = &shared {
            props.push(Key::wire("format"), format.clone());
        }
        levels.retain_mut(|level| {
            if level.alone {
                return true;
            }
            let at = level.index;
            level.props.retain(&mut |key, value| {
                !is_template(at, key, value, &level.format, shared.as_deref())
            });
            for (key, value) in level.props.iter() {
                // The key of a new definition is `text`.
                let key = if *key == "lvlText" {
                    "text"
                } else {
                    key.as_str()
                };
                props.push(Key::wire(format!("level{at}.{key}")), value.clone());
            }
            false
        });
        self.items
            .push((NUMBERING.to_owned(), ElementKind::AbstractNum, props));
        let parent = format!("{NUMBERING}/abstractNum[@id={id}]");
        for level in levels {
            let mut props = Props::new().with(Key::wire("ilvl"), i64::from(level.index));
            props.extend(level.props);
            self.items.push((parent.clone(), ElementKind::Level, props));
        }
        defined
    }
}

/// Whether the level `at` of a new definition has this value already.
fn is_template(
    at: u8,
    key: &str,
    value: &PropValue<'_>,
    format: &str,
    shared: Option<&str>,
) -> bool {
    let step = usize::from(at % 3);
    let number = |expected: i64| *value == PropValue::Int(expected);
    let text = |expected: &str| value.as_text() == Some(expected);
    match key {
        "start" => number(1),
        "format" => text(shared.unwrap_or(["decimal", "lowerLetter", "lowerRoman"][step])),
        "lvlText" if format == "bullet" => text(["\u{2022}", "\u{25E6}", "\u{25AA}"][step]),
        "lvlText" => text(&format!("%{}.", at + 1)),
        "justification" => text("left"),
        "suff" => text("tab"),
        "indent" => number(720 * (i64::from(at) + 1)),
        "hanging" => number(360),
        _ => false,
    }
}

/// One level as the properties of `add level`.
struct Level {
    index: u8,
    format: String,
    props: Props<'static>,
    /// Whether the keys of a new definition cannot state the level.
    alone: bool,
}

impl Level {
    fn new(
        catalog: &Catalog,
        level: &Lvl,
        start: Option<&str>,
        lost: &mut Vec<&'static str>,
    ) -> Self {
        let mut lose = |key| {
            if !lost.contains(&key) {
                lost.push(key);
            }
        };
        let mut format = level.format().unwrap_or("decimal").to_owned();
        for other in catalog.other_level_content(level) {
            lose(other);
            if other == "format" && format == "custom" {
                // What Word shows for a custom format without its text.
                "decimal".clone_into(&mut format);
            }
        }
        let mut props = Props::new();
        // A level without a start begins at 0.
        match start.unwrap_or("0").trim().parse() {
            Ok(start @ 0..=32_767_i64) => props.push(Key::wire("start"), start),
            _ => lose("start"),
        }
        props.push(Key::wire("format"), format.clone());
        props.push(Key::wire("lvlText"), level.text().unwrap_or("").to_owned());
        let mut token = |key, tokens: &'static Tokens, value: Option<&str>| {
            if let Some(value) = value {
                match tokens.get(value) {
                    Some(value) => props.push(Key::wire(key), value),
                    None => lose(key),
                }
            }
        };
        token("justification", &LEVEL_JUSTIFICATION, level.justification());
        token("suff", &LEVEL_SUFFIX, level.suffix());
        let mut alone = false;
        if let Some(restart) = level.restart() {
            match restart.trim().parse() {
                Ok(restart @ 0..=9_i64) => {
                    alone = true;
                    props.push(Key::wire("lvlRestart"), restart);
                },
                _ => lose("lvlRestart"),
            }
        }
        if level.legal() == Some(true) {
            alone = true;
            props.push(Key::wire("isLgl"), true);
        }
        match catalog.level_paragraph_properties(level) {
            Ok(paragraph) => alone |= layout(paragraph, &mut props, &mut lose),
            Err(_) => lose("pPr"),
        }
        match catalog.level_run_properties(level) {
            Ok(run) => {
                let complex = is_complex(&format, level.text().unwrap_or(""));
                marker(run, complex, &mut props, &mut lose);
            },
            Err(_) => lose("rPr"),
        }
        Self {
            index: level.ilvl(),
            format,
            props,
            alone,
        }
    }
}

/// Write the indents and the direction of a level. Returns whether only a
/// level of its own can state them.
fn layout(
    mut paragraph: direct::Paragraph,
    props: &mut Props<'static>,
    lose: &mut impl FnMut(&'static str),
) -> bool {
    let mut alone = false;
    let mut indent = paragraph.indentation.take().unwrap_or_default();
    let left = indent.leading().map(|twips| twips.0);
    (indent.left, indent.start) = (None, None);
    if let Some(tabs) = paragraph.tabs.take() {
        // Text after a hanging number moves to the left indent on its own,
        // so a tab stop there says nothing.
        if tabs.iter().any(|tab| Some(tab.position.0) != left) {
            lose("tabs");
        }
    }
    let first = indent.first_line.take().map_or(0, |twips| twips.0);
    let hanging = indent.hanging.take().map(|twips| twips.0);
    if indent != direct::Indentation::default() || first != 0 && hanging.is_none() {
        lose("ind");
    }
    match left {
        Some(left @ -31_680..=31_680) => props.push(Key::wire("indent"), left),
        _ => alone = true,
    }
    if left.is_some_and(|left| left.abs() > 31_680) {
        lose("ind");
    }
    match hanging.or(left.map(|_| 0)) {
        Some(hanging @ 0..=31_680) => props.push(Key::wire("hanging"), hanging),
        Some(_) => lose("ind"),
        None => {},
    }
    if paragraph.bidi.take() == Some(true) {
        alone = true;
        props.push(Key::wire("direction"), "rtl");
    }
    if paragraph != direct::Paragraph::default() {
        lose("pPr");
    }
    alone
}

/// Whether the numbers of a level are written in a complex script, for which
/// they have a font of its own.
fn is_complex(format: &str, text: &str) -> bool {
    ["arabic", "hebrew", "hindi", "thai"]
        .iter()
        .any(|script| format.starts_with(script))
        || text
            .chars()
            .any(|c| matches!(c, '\u{590}'..='\u{109F}' | '\u{1780}'..='\u{17FF}'))
}

/// Write the font, size, colour, weight and slant of the number.
fn marker(
    mut run: direct::Run,
    complex: bool,
    props: &mut Props<'static>,
    lose: &mut impl FnMut(&'static str),
) {
    for (spec, from) in LEVEL_PROPS.iter().zip(LEVEL_SOURCES) {
        if matches!(from, From::Own(_)) {
            continue;
        }
        let Some(value) = sourced(from, None, Some(&run)) else {
            continue;
        };
        let value = match value {
            NodeValue::Bool(value) => PropValue::Bool(value),
            value => {
                let text = value.to_string();
                if spec.ty.coerce(&text).is_err() {
                    lose(spec.name);
                    continue;
                }
                PropValue::from(text)
            },
        };
        props.push(Key::wire(spec.name), value);
    }
    // A level is given one font, for the Latin scripts. Word names the same
    // font for the complex ones in every bullet, where it shows nothing.
    if let Some(fonts) = run.fonts.take()
        && (fonts.ascii != fonts.h_ansi
            || fonts.east_asia.is_some()
            || fonts.complex_script.is_some() && (complex || fonts.complex_script != fonts.ascii)
            || fonts.hint == Some(direct::FontHint::EastAsia)
            || [
                fonts.ascii_theme,
                fonts.h_ansi_theme,
                fonts.east_asia_theme,
                fonts.complex_script_theme,
            ]
            .iter()
            .any(Option::is_some))
    {
        lose("font");
    }
    // What is written, the settings for complex scripts, which a number has
    // only in such a text, the language, and what is switched off.
    let mut rest = direct::Run::default();
    rest.bold = run.bold;
    rest.bold_complex_script = run.bold_complex_script;
    rest.italic = run.italic;
    rest.italic_complex_script = run.italic_complex_script;
    rest.size = run.size;
    rest.size_complex_script = run.size_complex_script;
    rest.color = run.color;
    rest.kerning = run.kerning;
    rest.no_proof = run.no_proof;
    rest.snap_to_grid = run.snap_to_grid;
    rest.language = run.language.take();
    run.language.clone_from(&rest.language);
    for (off, value) in [
        (&mut rest.caps, run.caps),
        (&mut rest.small_caps, run.small_caps),
        (&mut rest.strike, run.strike),
        (&mut rest.double_strike, run.double_strike),
        (&mut rest.outline, run.outline),
        (&mut rest.shadow, run.shadow),
        (&mut rest.emboss, run.emboss),
        (&mut rest.imprint, run.imprint),
        (&mut rest.vanish, run.vanish),
        (&mut rest.web_hidden, run.web_hidden),
        (&mut rest.special_vanish, run.special_vanish),
        (&mut rest.right_to_left, run.right_to_left),
        (&mut rest.complex_script, run.complex_script),
    ] {
        *off = value.filter(|on| !on);
    }
    rest.vertical_align = run
        .vertical_align
        .filter(|align| *align == direct::VerticalAlign::Baseline);
    rest.effect = run
        .effect
        .filter(|effect| *effect == direct::TextEffect::None);
    rest.character_spacing = run.character_spacing.filter(|twips| twips.0 == 0);
    rest.position = run.position.filter(|raise| raise.0 == 0);
    rest.scale = run.scale.filter(|scale| *scale == 100);
    rest.underline = run
        .underline
        .filter(|line| line.style == UnderlineStyle::None);
    if run != rest {
        lose("rPr");
    }
}

/// A style that a new document has too, but with other numbering.
pub(crate) struct KeptStyle {
    pub(crate) id: String,
    pub(crate) num: Option<u32>,
    pub(crate) level: Option<u8>,
    /// The indents that the new document's style lacks or has otherwise.
    pub(crate) indents: Props<'static>,
    /// Whether the new document defines the same list under the same number,
    /// so that only a paragraph in that list needs the style to follow it.
    pub(crate) same: bool,
}

/// The styles of `docx` that `blank` has with other numbering.
pub(crate) fn kept_styles(docx: &Docx, blank: &Docx) -> Result<Vec<KeptStyle>> {
    let mut kept = Vec::new();
    let (Some(styles), Some(plain)) = (super::styles(docx)?, super::styles(blank)?) else {
        return Ok(kept);
    };
    if memchr::memmem::find(styles.xml(), b"numPr").is_none() {
        return Ok(kept);
    }
    let numbering = super::numbering(docx).ok().flatten();
    let known = super::numbering(blank)?;
    for entry in plain.entries() {
        let Some(own) = styles.get(entry.id()) else {
            continue;
        };
        let Ok(own) = styles.paragraph_properties(own) else {
            continue;
        };
        let plain = plain.paragraph_properties(entry)?;
        let indents = indents(&own, &plain);
        let own = own.numbering.unwrap_or_default();
        let old = plain.numbering.unwrap_or_default();
        if own.id.is_none() && old.id.is_none() {
            continue;
        }
        let same = own == old
            && indents.is_empty()
            && numbering.is_some_and(|numbering| {
                known.is_some_and(|known| {
                    let num = own.id.unwrap_or(0);
                    let markup = numbering.markup_of(num);
                    markup.is_some() && markup == known.markup_of(num)
                })
            });
        kept.push(KeptStyle {
            id: entry.id().to_owned(),
            num: own.id,
            level: style_level(docx, entry.id()),
            indents,
            same,
        });
    }
    Ok(kept)
}

/// The indents of `own` that differ from those of `old`. A style's own win
/// over those of its list.
fn indents(own: &direct::Paragraph, old: &direct::Paragraph) -> Props<'static> {
    let mut props = Props::new();
    for (spec, from) in STYLE_PROPS.iter().zip(STYLE_SOURCES) {
        if !spec.name.ends_with("Indent") && !spec.name.ends_with("Chars") {
            continue;
        }
        let [own, old] = [own, old]
            .map(|paragraph| sourced(from, Some(paragraph), None).map(|value| value.to_string()));
        if own != old {
            props.push(
                Key::wire(spec.name),
                own.map_or(PropValue::Null, PropValue::from),
            );
        }
    }
    props
}

/// The level that the style `id` has in its list. A style without a level of
/// its own has the one that is linked to it.
pub(crate) fn style_level(docx: &Docx, id: &str) -> Option<u8> {
    let styles = super::styles(docx).ok()??;
    let own = styles.paragraph_properties(styles.get(id)?).ok()?;
    let own = own.numbering?;
    own.level.or_else(|| {
        let catalog = super::numbering(docx).ok()??;
        let definition = catalog.num(own.id?)?.abstract_num_id()?;
        let place = catalog
            .abstract_nums()
            .iter()
            .position(|other| other.id() == definition)?;
        let mut levels = catalog.abstract_nums()[linked(catalog, place)]
            .levels()
            .iter();
        levels
            .find(|level| level.paragraph_style() == Some(id))
            .map(|level| level.ilvl())
    })
}

/// The definitions that the instances `nums` belong to.
pub(crate) fn definitions(docx: &Docx, nums: &[u32]) -> Vec<Option<u32>> {
    let catalog = super::numbering(docx).ok().flatten();
    let of = |num: &u32| catalog?.num(*num)?.abstract_num_id();
    nums.iter().map(of).collect()
}
