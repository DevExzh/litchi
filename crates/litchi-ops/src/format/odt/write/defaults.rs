//! Document-wide defaults. The Western face also supplies unset script
//! slots on a font change, regardless of the order of the assignments.
use super::super::{OdtOwner, document::DEFAULT_PROPS as PROPS, props};
use super::{
    Code, Coerced, Odt, PropValue, Result, ValueType, coerce, formatting, refusal, spec, wrong,
};
use crate::node::{Value, spec::PropSpec};
use crate::value::{Length, LengthContext, Tokens, parse_number};
use crate::vocab::TokenEnum;
use litchi_odf_common::value::{LineHeight, Percent};
use litchi_odt::metadata::{Defaults, DefaultsUpdate, Edit};

static ALIGN: Tokens = Tokens::new(
    "paragraph alignment",
    &[
        "left",
        "center",
        "right",
        "justify",
        "start",
        "end",
        "distribute",
        "mediumKashida",
        "highKashida",
        "lowKashida",
        "thaiDistribute",
        "numTab",
    ],
    &[("both", 3)],
);

use super::super::document::{NUMBER_CODES, NUMBERS};
use spec::write;
pub(in crate::format::odt) static FIELDS: [PropSpec; 20] = [
    write("docDefaults.font", ValueType::Text),
    write("docDefaults.font.eastAsia", ValueType::Text),
    write("docDefaults.font.complexScript", ValueType::Text),
    write("docDefaults.fontSize", spec::RUN_PROPS[6].ty),
    write("docDefaults.color", spec::RUN_PROPS[7].ty),
    write("docDefaults.bold", ValueType::Bool),
    write("docDefaults.italic", ValueType::Bool),
    write("docDefaults.rtl", ValueType::Bool),
    write("docDefaults.alignment", ValueType::Token(&ALIGN)),
    write("docDefaults.spaceBefore", ValueType::Length(spec::SPACING)),
    write("docDefaults.spaceAfter", ValueType::Length(spec::SPACING)),
    write("docDefaults.lineSpacing", ValueType::Text),
    write("defaultTabStop", ValueType::Text),
    write("autoHyphenation", ValueType::Bool),
    write("kinsoku", ValueType::Bool),
    write("overflowPunct", ValueType::Bool),
    write("footnotePr.numFmt", ValueType::Token(&NUMBERS)),
    write("footnotePr.numStart", ValueType::Int),
    write("endnotePr.numFmt", ValueType::Token(&NUMBERS)),
    write("endnotePr.numStart", ValueType::Int),
];

fn valid_font(name: &str) -> bool {
    !name.trim().is_empty() && name.len() <= 256 && !name.chars().any(char::is_control)
}

fn line_value(height: LineHeight) -> Option<String> {
    match height {
        LineHeight::Percent(v) if v.value() > 0. && v.value() <= 13200. => {
            let multiple = v.value() / 100.;
            // Keep the percentage spelling when scaling to a multiplier
            // would lose a significant digit or underflow.
            Some(if percentage(multiple) == v.value() {
                format!("{multiple}x")
            } else {
                v.to_string()
            })
        },
        LineHeight::Length(_) => {
            let length = Length::parse(&height.to_string()).ok()?;
            // Match the twip precision accepted by the setter. Word saves
            // fixed line heights as truncated fractions of an inch.
            let length = Length::from_emu((length.emu() as f64 / 635.).round() as i64 * 635);
            (length.emu() > 0 && length.points() <= 1584.).then(|| super::odf_length(length))
        },
        _ => None,
    }
}

fn equal_length(old: Option<Value<'_>>, new: Option<litchi_odf_common::value::Length>) -> bool {
    let (Some(Value::Length(old)), Some(new)) = (old, new) else {
        return false;
    };
    let Ok(new) = Length::parse(&new.to_string()) else {
        return false;
    };
    // All three fields are nonnegative and displayed to a hundredth of
    // a point (127 EMU), rounded to the nearest display value.
    (old.emu() + 63) / 127 == (new.emu() + 63) / 127
}

fn tab_stop(s: &str) -> Option<Length> {
    let s = s.trim();
    let bare = s
        .strip_suffix("dxa")
        .or_else(|| s.strip_suffix("DXA"))
        .unwrap_or(s)
        .trim();
    let n = if let Ok(v) = bare.parse::<u32>() {
        i64::from(v)
    } else {
        Length::parse_in(s, LengthContext::WordSpacing).ok()?.emu() / 635
    };
    (0..=32767).contains(&n).then(|| Length::from_emu(n * 635))
}

fn value(d: &Defaults<'_>, i: usize) -> Option<Value<'static>> {
    let t = &d.text;
    match i {
        0..=2 => {
            let name = if i == 0 {
                t.font()?
            } else {
                t.script_fonts()[i - 1]?
            };
            valid_font(name).then(|| Value::from(name.to_owned()))
        },
        3..=6 => props::character(t, [4, 5, 0, 1][i - 3])
            .filter(|v| !matches!(v,Value::Length(l) if !(6350..=50_800_000).contains(&l.emu())))
            .map(Value::into_owned),
        7 => d.rtl.map(Value::Bool),
        8 => Some(Value::Token(d.alignment?.as_str())),
        9 | 10 => props::paragraph_value(&d.paragraph, i - 6)
            .filter(|v| !matches!(v,Value::Length(l) if !(0..=i32::MAX as i64).contains(&l.emu())))
            .map(Value::into_owned),
        11 => line_value(d.paragraph.line_height()?).map(Value::from),
        12 => {
            let v = Length::parse(&d.tab_stop?.to_string()).ok()?;
            let twips = (v.emu() as f64 / 635.).round() as i64;
            (1..=32767)
                .contains(&twips)
                .then(|| Value::from(super::odf_length(Length::from_emu(twips * 635))))
        },
        13 => d.hyphenate.map(Value::Bool),
        14 => d.strict.map(Value::Bool),
        15 => d.hanging.map(Value::Bool),
        16 | 18 => {
            let code = d.note_numbering((i - 16) / 2)?.format?;
            let n = NUMBER_CODES.iter().position(|s| s.starts_with(code))?;
            Some(Value::Token(NUMBERS.values()[n]))
        },
        17 | 19 => Some(Value::Int(i64::from(
            d.note_numbering((i - 17) / 2)?.start?,
        ))),
        _ => None,
    }
}

const SCRIPT_KEYS: [usize; 3] = [3, 5, 6];
pub(in crate::format::odt) struct Values {
    pub(in crate::format::odt) visible: [Option<Value<'static>>; FIELDS.len()],
    // Preserve the individual declarations that a scalar would overwrite.
    omitted: bool,
    scripts: Vec<(usize, Vec<String>)>,
}

impl super::Node<'_> {
    pub(crate) fn dump_default_scripts(&self, props: &mut crate::Props<'static>) -> Result<bool> {
        let Some(d) = self.odt.default_values()? else {
            return Ok(false);
        };
        for (i, slots) in &d.scripts {
            let key = PROPS[*i].name;
            props.retain(&mut |name, _| name != key);
            if !slots.is_empty() {
                props.push(crate::Key::wire(key), slots.clone());
            }
        }
        Ok(d.omitted)
    }
}

impl Odt {
    fn defaults(&self) -> Result<Option<Defaults<'_>>> {
        match self.owner() {
            OdtOwner::Eager(doc) => Ok(doc.document_defaults()),
            #[cfg(any(unix, windows))]
            OdtOwner::Source(doc) => self.owner().finish(doc.document_defaults()),
        }
    }

    pub(in crate::format::odt) fn default_values(&self) -> Result<Option<&Values>> {
        if let Some(v) = self.0.defaults.get() {
            return Ok(v.as_deref());
        }
        let defaults = self.defaults()?;
        Ok(self
            .0
            .defaults
            .get_or_init(|| {
                // An absent style projects to empty defaults. None means an
                // existing declaration could not be resolved safely.
                let unreadable = defaults.is_none();
                let d = defaults.unwrap_or_default();
                let mut visible = [const { None }; FIELDS.len()];
                super::super::document::project(&mut visible, &mut |i| value(&d, i));
                let mut scripts = Vec::new();
                let [asian, complex] = d.text.script_fonts();
                let mut omitted = unreadable
                    || d.text.has_unmapped_script_defaults()
                    || [d.text.font(), asian, complex]
                        .into_iter()
                        .zip(&visible)
                        .any(|(raw, shown)| raw.is_some() && shown.is_none());
                for (group, key) in SCRIPT_KEYS.into_iter().enumerate() {
                    let mut slots = d.text.default_slots(group);
                    if slots == [""; 3] {
                        continue;
                    }
                    for v in &mut slots {
                        if !DefaultsUpdate::valid_slot(group, v) {
                            omitted = true;
                            *v = "";
                        }
                    }
                    // The scalar point display rounds to two places. Collapse
                    // only declarations that it can reproduce exactly.
                    if slots == [slots[0]; 3]
                        && match visible[key] {
                            Some(Value::Length(n)) => {
                                n.display(crate::value::LengthStyle::Points).to_string() == slots[0]
                            },
                            Some(Value::Bool(_)) => {
                                matches!(slots[0], "bold" | "italic" | "normal")
                            },
                            _ => false,
                        }
                    {
                        continue;
                    }
                    scripts.push((
                        key,
                        if slots != [""; 3] {
                            slots.iter().map(|s| s.to_string()).collect()
                        } else {
                            Vec::new()
                        },
                    ));
                }
                (omitted || !scripts.is_empty() || visible.iter().any(Option::is_some)).then(|| {
                    Box::new(Values {
                        visible,
                        scripts,
                        omitted,
                    })
                })
            })
            .as_deref())
    }
}

fn unsupported() -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "the ODT default style cannot represent this value",
    )
}

fn percentage(multiple: f64) -> f64 {
    // Avoid binary rounding just below an integral percentage (e.g. 1.15x).
    let scaled = multiple * 100.;
    if scaled.round() / 100. == multiple {
        scaled.round()
    } else {
        scaled
    }
}

fn spacing(s: &str) -> Result<LineHeight> {
    let s = s.trim();
    let invalid = || {
        refusal(
            Code::InvalidValue,
            "lineSpacing expects a positive value such as '1.15x' or '12pt'",
        )
    };
    if s.get(s.len().saturating_sub(2)..)
        .is_some_and(|u| ["pt", "cm", "in"].iter().any(|v| u.eq_ignore_ascii_case(v)))
    {
        let length = Length::parse_in(s, LengthContext::WordSpacing).map_err(|_| invalid())?;
        if length.emu() <= 0 || length.points() > 1584. {
            return Err(invalid());
        }
        return super::odf_length(length).parse().map_err(|_| invalid());
    }
    let n =
        parse_number(s.strip_suffix(['x', 'X', '%']).unwrap_or(s).trim()).map_err(|_| invalid())?;
    let pct = if s.ends_with('%') { n } else { percentage(n) };
    if pct <= 0. || pct > 13200. {
        return Err(invalid());
    }
    Ok(LineHeight::Percent(
        Percent::new(pct).map_err(|_| invalid())?,
    ))
}

#[derive(Default)]
pub(super) struct Assignments<'a> {
    names: [Option<&'a str>; FIELDS.len()],
    change: DefaultsUpdate,
    replay: bool,
}

impl<'a> Assignments<'a> {
    pub(super) fn new(replay: bool) -> Self {
        Self {
            replay,
            ..Default::default()
        }
    }
    pub(super) fn accept(&mut self, name: &'a str, v: &PropValue<'_>) -> Result<bool> {
        let Some(i) = PROPS.iter().position(|p| p.name.eq_ignore_ascii_case(name)) else {
            return Ok(false);
        };
        self.assign(i, name, v)
            .map_err(|e| e.with_property_wire(name.to_owned()))?;
        Ok(true)
    }

    #[cold]
    fn assign(&mut self, i: usize, name: &'a str, v: &PropValue<'_>) -> Result<()> {
        if self.names[i].replace(name).is_some() {
            return Err(refusal(Code::InvalidArgument, "repeated document default"));
        }
        let key = PROPS[i].name;
        if self.replay
            && let PropValue::List(slots) = v
            && let Some(group) = SCRIPT_KEYS.iter().position(|k| *k == i)
        {
            return self
                .change
                .replay_slots(group, slots)
                .then_some(())
                .ok_or_else(|| wrong(key));
        }
        let c = coerce(v, PROPS[i].ty, key)
            .map_err(|e| {
                if matches!(i, 16 | 18)
                    && v.as_text()
                        .and_then(crate::tokens::NoteNumFmt::from_wire)
                        .is_some()
                {
                    unsupported()
                } else {
                    e
                }
            })?
            .ok_or_else(unsupported)?;
        let d = &mut self.change;
        match (i, c) {
            (0..=2, Coerced::Text(font)) => {
                if font.trim().is_empty() || font.chars().any(char::is_control) {
                    return Err(wrong(key));
                }
                if !valid_font(&font) {
                    return Err(unsupported());
                }
                if i == 0 {
                    d.text.font = Some(font);
                } else {
                    d.text.scripts.get_or_insert_default().fonts[i - 1] = Some(font);
                }
            },
            (12, Coerced::Text(s)) => {
                let n = tab_stop(&s).ok_or_else(|| {
                    refusal(
                        Code::InvalidValue,
                        "expected a tab interval from 0 to 32767 twips",
                    )
                })?;
                if n.emu() == 0 {
                    return Err(unsupported());
                }
                d.tab_stop = Some(super::typed(&super::odf_length(n), key)?);
            },
            (13, Coerced::Bool(v)) => d.hyphenate = Some(v),
            (14, Coerced::Bool(v)) => d.strict = Some(v),
            (15, Coerced::Bool(v)) => d.hanging = Some(v),
            (16 | 18, Coerced::Token(v)) => {
                d.notes[(i - 16) / 2].format =
                    super::super::document::odf_token(7, v).chars().next();
            },
            (17 | 19, Coerced::Int(n @ 0..=2_147_483_647)) => {
                d.notes[(i - 17) / 2].start = Some(
                    u16::try_from(n)
                        .ok()
                        .filter(|&n| n > 0)
                        .ok_or_else(unsupported)?,
                );
            },
            (7, Coerced::Bool(rtl)) => d.rtl = Some(rtl),
            (8, Coerced::Token(align)) => {
                d.paragraph.align = Some(align.parse().map_err(|_| unsupported())?)
            },
            (11, Coerced::Text(s)) => d.paragraph.line_height = Some(spacing(&s)?),
            (3..=6 | 9 | 10, c) => {
                formatting::set(
                    [16, 17, 12, 13, 0, 0, 3, 4][i - 3],
                    Some(c),
                    &mut d.text,
                    &mut d.paragraph,
                )
                .map_err(|e| if i == 4 { unsupported() } else { e })?;
            },
            _ => return Err(wrong(key)),
        }
        Ok(())
    }

    #[cold]
    #[inline(never)]
    pub(super) fn stage(mut self, file: &Odt, edit: &mut Edit) -> Result<()> {
        let Some(first) = self.names.iter().flatten().next() else {
            return Ok(());
        };
        let unavailable = || unsupported().with_property_wire((*first).to_owned());
        let held = file.defaults()?.ok_or_else(unavailable)?;
        let d = &mut self.change;
        if !self.replay
            && let Some(font) = &d.text.font
            && held.text.font() != Some(font)
        {
            for slot in &mut d.text.scripts.get_or_insert_default().fonts {
                slot.get_or_insert_with(|| font.clone());
            }
        }
        // A conflicting script weight must not rewrite an unrelated
        // font reference or synthesize an explicit italic declaration.
        let text = &mut d.text;
        let mut one = super::TextPropertyUpdate::default();
        macro_rules! skip_equal {
            ($field:ident, $equal:expr) => {
                if text.$field.is_some() && $equal {
                    one.$field = text.$field;
                    if !held.text.has_conflicting_attributes(&one) {
                        text.$field = None;
                    }
                    one.$field = None;
                }
            };
        }
        skip_equal!(bold, text.bold == held.text.bold());
        skip_equal!(italic, text.italic == held.text.italic());
        skip_equal!(color, text.color == held.text.color());
        skip_equal!(size, equal_length(value(&held, 3), text.size));
        one.font = text.font.take();
        one.scripts = text.scripts.take();
        if !held.text.has_conflicting_attributes(&one) {
            if let Some(s) = &mut one.scripts {
                for (slot, old) in s.fonts.iter_mut().zip(held.text.script_fonts()) {
                    if slot.as_deref() == old {
                        *slot = None;
                    }
                }
                if s.fonts == [None, None] {
                    one.scripts = None;
                }
            }
            if one.font.as_deref() == held.text.font() {
                one.font = None;
            }
        }
        text.font = one.font;
        text.scripts = one.scripts;
        if d.rtl == held.rtl && !held.automatic {
            d.rtl = None;
        }
        let p = &mut d.paragraph;
        if p.align == held.alignment {
            p.align = None;
        }
        if equal_length(value(&held, 9), p.space_before) {
            p.space_before = None;
        }
        if equal_length(value(&held, 10), p.space_after) {
            p.space_after = None;
        }
        if p.line_height.and_then(line_value) == held.paragraph.line_height().and_then(line_value)
            && !held.relative
        {
            p.line_height = None;
        }
        if d.hyphenate == held.hyphenate {
            d.hyphenate = None;
        }
        if d.strict == held.strict {
            d.strict = None;
        }
        if d.hanging == held.hanging {
            d.hanging = None;
        }
        if let Some(n) = d.tab_stop
            && value(&held, 12) == Some(Value::from(n.to_string()))
        {
            d.tab_stop = None;
        }
        if held.footnotes_restart() && d.notes[0].start.is_some_and(|n| n > 1) {
            return Err(
                unsupported().with_property_wire(self.names[17].unwrap_or("footnotePr.numStart"))
            );
        }
        for (index, note) in d.notes.iter_mut().enumerate() {
            if *note == Default::default() {
                continue;
            }
            let key = self.names[16 + index * 2]
                .or(self.names[17 + index * 2])
                .unwrap_or(first);
            let Some(old) = held.note_numbering(index) else {
                return Err(unsupported().with_property_wire(key));
            };
            if file.body()?.has_rebound_prefixes() {
                return Err(super::comment::rebound(key));
            }
            if old.start == note.start {
                note.start = None;
            }
            if old.format == note.format {
                note.format = None;
            }
        }
        if d.notes == [litchi_odt::metadata::NoteNumbering::default(); 2]
            && !d.has_slots()
            && d.tab_stop.is_none()
            && d.hyphenate.is_none()
            && d.strict.is_none()
            && d.hanging.is_none()
            && d.rtl.is_none()
            && d.text.is_empty()
            && d.paragraph.is_empty()
        {
            return Ok(());
        }
        edit.set_defaults(d).map_err(|e| match e {
            litchi_odf_common::Error::Core(
                litchi_core::Error::InvalidFormat(_) | litchi_core::Error::Unsupported(_),
            ) => unavailable(),
            _ => super::odf_error(e),
        })
    }
}
