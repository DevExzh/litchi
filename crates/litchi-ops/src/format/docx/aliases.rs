//! DOCX spellings resolve to the same registry entry on add and set.
use super::setters::{self, Setter};
use crate::registry::{Access, Alias, Entry, Operation, PropAlias, Table};
use crate::{Code, Error, PropValue, Result};

type Pair = (&'static str, &'static str);

pub(super) static CHARACTER: &[Pair] = &[
    ("font.bold", "bold"),
    ("font.color", "color"),
    ("font.italic", "italic"),
    ("font.underline", "underline"),
    ("underlineColor", "underline.color"),
    ("font.underline.color", "underline.color"),
    ("strikethrough", "strike"),
    ("font.strike", "strike"),
    ("font.strikethrough", "strike"),
    ("doubleStrike", "dstrike"),
    ("allCaps", "caps"),
    ("dir", "direction"),
    ("font.complexScript", "font.cs"),
    ("font.complex", "font.cs"),
    ("font.eastAsia", "font.ea"),
    ("font.eastAsian", "font.ea"),
    ("font.eastAsiaTheme", "font.eaTheme"),
    ("font.bold.cs", "bold.cs"),
    ("boldcs", "bold.cs"),
    ("font.italic.cs", "italic.cs"),
    ("italiccs", "italic.cs"),
    ("font.size.cs", "size.cs"),
    ("sizecs", "size.cs"),
    ("lang", "lang.latin"),
    ("lang.val", "lang.latin"),
    ("lang.eastAsia", "lang.ea"),
    ("lang.eastAsian", "lang.ea"),
    ("lang.complexScript", "lang.cs"),
    ("lang.bidi", "lang.cs"),
    ("letterSpacing", "charSpacing"),
    ("fontname", "font"),
    ("fontFamily", "font"),
    ("font.name", "font"),
    ("fontSize", "size"),
    ("font.size", "size"),
];

pub(super) static RUN: &[Pair] = &[
    ("shd", "shading"),
    ("spacing", "charSpacing"),
    ("emphasis", "em"),
    ("emphasisMark", "em"),
];

pub(super) static PARAGRAPH: &[Pair] = &[
    ("tabstops", "tabs"),
    ("alignment", "align"),
    ("halign", "align"),
    ("beforeAutospacing", "spaceBeforeAuto"),
    ("afterAutospacing", "spaceAfterAuto"),
    ("ilvl", "numLevel"),
    ("listLevel", "numLevel"),
    ("level", "numLevel"),
    ("bidi", "direction"),
    ("indentRight", "rightIndent"),
    ("hanging", "hangingIndent"),
    ("keepTogether", "keepLines"),
    ("break", "pageBreakBefore"),
    ("leftIndent", "indent"),
];

pub(super) static CELL: &[Pair] = &[
    ("shd", "fill"),
    ("shading", "fill"),
    ("fontname", "font"),
    ("fontFamily", "font"),
    ("fontSize", "size"),
    ("alignment", "align"),
    ("gridspan", "colspan"),
    ("textdir", "textDirection"),
    ("dir", "direction"),
    ("bidi", "direction"),
    ("border", "border.all"),
];

pub(super) static TABLE: &[Pair] = &[
    ("tblLook.firstRow", "firstRow"),
    ("tblLook.lastRow", "lastRow"),
    ("firstColumn", "firstCol"),
    ("tblLook.firstColumn", "firstCol"),
    ("lastColumn", "lastCol"),
    ("tblLook.lastColumn", "lastCol"),
    ("bandRow", "bandedRows"),
    ("tblLook.bandRow", "bandedRows"),
    ("bandCol", "bandedCols"),
    ("tblLook.bandCol", "bandedCols"),
    ("dir", "direction"),
    ("bidi", "direction"),
    ("alignment", "align"),
    ("border", "border.all"),
    ("border.insideH", "border.horizontal"),
    ("border.insideV", "border.vertical"),
    ("tableStyle", "style"),
    ("tableStyleId", "style"),
    ("columnBandSize", "colBandSize"),
];

pub(super) const fn registry<S: Copy, const N: usize, const A: usize>(
    entries: [Entry<S>; N],
    shared: &[Pair],
    local: &[Pair],
) -> Table<S, N, A> {
    let mut aliases = [Alias { name: "", entry: 0 }; A];
    let mut i = 0;
    while i < A {
        let (alias, name) = if i < shared.len() {
            shared[i]
        } else {
            local[i - shared.len()]
        };
        aliases[i] = Alias::of(&entries, alias, name);
        i += 1;
    }
    Table::new(entries, aliases)
}

// A template and an inline list share all nine levels.
macro_rules! seeds {
    ($($level:literal),*) => {
        pub(super) static SEEDS: &[Pair] = &[
            ("fmt", "format"), ("numFmt", "format"), ("lvlText", "text"),
            $(
                (concat!($level,".fmt"), concat!($level,".format")),
                (concat!($level,".numFmt"), concat!($level,".format")),
                (concat!($level,".lvlText"), concat!($level,".text")),
                (concat!($level,".jc"), concat!($level,".justification")),
            )*
        ];
    }
}
seeds!(
    "level0", "level1", "level2", "level3", "level4", "level5", "level6", "level7", "level8"
);

// A bit per entry, including the paragraph's initial run properties.
const WORDS: usize = super::spec::PARAGRAPH_PROPS.len().div_ceil(64);

/// Keep the wire spelling for diagnostics. Existing ordered assignments
/// of a canonical key are unaffected when no alternate name was used.
#[derive(Default)]
pub(super) struct Assigned {
    seen: [u64; WORDS],
    aliases: [u64; WORDS],
}

impl Assigned {
    pub(super) const CAPACITY: usize = 64 * WORDS;

    pub(super) fn repeated(&mut self, index: usize, name: &str, wire: &str) -> bool {
        let slot = index / 64;
        let mask = 1 << (index % 64);
        // Established aliases such as shd and tabstops have their own
        // ordering and conflict rules in the writer.
        if is_new_alias(name, wire) {
            self.aliases[slot] |= mask;
        }
        let duplicate = self.seen[slot] & self.aliases[slot] & mask != 0;
        self.seen[slot] |= mask;
        duplicate
    }
}

/// Recover the original spellings only on conflict. The primary diagnostic
/// names the first alias even when a canonical key came after it.
#[cold]
pub(super) fn duplicate(props: &crate::Props<'_>, aliases: &[PropAlias], name: &str) -> Error {
    let error = Error::new(
        Code::InvalidValue,
        "use only one spelling of each DOCX formatting property",
    );
    conflicting_aliases(props, aliases, &[name], error.with_property_wire(name))
}

#[cold]
pub(super) fn conflicting_aliases(
    props: &crate::Props<'_>,
    aliases: &[PropAlias],
    names: &[&str],
    error: Error,
) -> Error {
    let mut keys = props.iter().filter_map(|(k, _)| {
        aliases
            .iter()
            .any(|a| names.contains(&a.name) && k.eq_ignore_ascii_case(a.alias))
            .then_some(k.as_str())
    });
    let Some(first) = keys.next() else {
        return error;
    };
    let mut extra: Vec<String> = Vec::new();
    for key in keys {
        if !key.eq_ignore_ascii_case(first) && !extra.iter().any(|s| key.eq_ignore_ascii_case(s)) {
            extra.push(key.to_owned());
        }
    }
    error.with_property_wire(first).optional_spellings(extra)
}

/// Check conflicts on resolved names without cloning text or formatting values.
pub(super) fn character_names<'a>(
    props: &'a crate::Props<'_>,
    kind: crate::ElementKind,
) -> Result<Option<crate::Props<'a>>> {
    use super::setters::ParagraphEdge::{Bottom, Left, Right, Top};
    use super::spec::{PARAGRAPH_REGISTRY, RUN_REGISTRY};
    use crate::ElementKind::{Paragraph, Run};
    if !matches!(kind, Paragraph | Run) {
        return Ok(None);
    }
    let mut names = None;
    let mut assigned = Assigned::default();
    let mut border = None;
    let mut edge = false;
    for (i, (key, _)) in props.iter().enumerate() {
        let wire = key.as_str();
        let found = if kind == Paragraph {
            PARAGRAPH_REGISTRY.lookup(wire)
        } else {
            RUN_REGISTRY.lookup(wire)
        };
        let mut name = wire;
        if let Some((index, entry)) = found {
            name = entry.spec.name;
            if assigned.repeated(index, name, wire) {
                let aliases = if kind == Run {
                    super::RUN_ALIASES
                } else {
                    super::PARAGRAPH_ALIASES
                };
                return Err(duplicate(props, aliases, name));
            }
            if kind == Paragraph {
                let repeated = name == "border" && border.replace(wire).is_some();
                edge |= matches!(
                    entry.access,
                    Access::SetAndAdd(Setter::ParagraphBorder(Top | Bottom | Left | Right))
                );
                if let Some(key) = border
                    && (edge || repeated)
                {
                    return Err(
                        Error::new(Code::InvalidValue, "conflicting paragraph borders")
                            .with_property_wire(key)
                            .optional_value(),
                    );
                }
            }
            if !wire.eq_ignore_ascii_case(name) && names.is_none() {
                names = Some(crate::Props::from_wire(
                    props
                        .iter()
                        .take(i)
                        .map(|(k, _)| (k.as_str(), PropValue::Null)),
                ));
            }
        }
        if let Some(keys) = &mut names {
            keys.push(crate::Key::wire(name), PropValue::Null);
        }
    }
    Ok(names)
}

// Preserve strict validation for the established aliases.
fn is_new_alias(name: &str, wire: &str) -> bool {
    !wire.eq_ignore_ascii_case(name)
        && !matches!(
            name,
            "shading"
                | "tabs"
                | "fill"
                | "firstRow"
                | "lastRow"
                | "firstCol"
                | "lastCol"
                | "bandedRows"
                | "bandedCols"
        )
}

fn optional(name: &str, wire: &str) -> bool {
    name == "border" || is_new_alias(name, wire)
}

/// Mark only scalar failures from the new spellings. The command layer
/// can skip them in warning mode while retaining strict validation elsewhere.
pub(super) fn value_error(error: Error, wire: &str) -> Error {
    if error.code() == Code::InvalidValue
        && let Some(name) = error.property_wire()
        && optional(name, wire)
    {
        error.optional_value()
    } else {
        error
    }
}

/// Attribute text is otherwise checked after the edits have been combined,
/// when the spelling of a bad value is no longer available.
pub(super) fn check_text(name: &str, wire: &str, raw: &PropValue<'_>) -> Result<()> {
    if optional(name, wire)
        && let Some(text) = raw.as_text()
        && !litchi_core::xml::is_xml_text(text)
    {
        return Err(Error::new(
            Code::InvalidValue,
            "the value contains an XML-forbidden character",
        )
        .with_property_wire(wire)
        .optional_value());
    }
    Ok(())
}

pub(super) fn normalize<'a>(
    wire: &str,
    entry: &Entry<Setter>,
    raw: &'a PropValue<'_>,
) -> Result<PropValue<'a>> {
    let name = entry.spec.name;
    if !wire.eq_ignore_ascii_case(name) {
        check_text(name, wire, raw)?;
        match entry.access {
            Access::SetAndAdd(Setter::ParagraphPageBreakBefore)
                if raw
                    .as_text()
                    .is_some_and(|s| s.trim().eq_ignore_ascii_case("newPage")) =>
            {
                return Ok(true.into());
            },
            Access::SetAndAdd(Setter::ParagraphDirection) if wire.eq_ignore_ascii_case("bidi") => {
                let flag = match raw {
                    PropValue::Bool(b) => Some(*b),
                    PropValue::Int(n @ 0..=1) => Some(*n == 1),
                    _ => raw
                        .as_text()
                        .and_then(|s| crate::value::parse_bool(s.trim()).ok()),
                };
                if let Some(rtl) = flag {
                    return Ok(if rtl { "rtl" } else { "ltr" }.into());
                }
            },
            // The stored count is unsigned. Check after conversion to
            // twips so a tiny offset that rounds to zero keeps working.
            Access::SetAndAdd(Setter::ParagraphHangingIndent) => {
                entry
                    .prepare(Operation::Set, raw, |_, value| {
                        if let Some(crate::value::Scalar::Length(length)) = value
                            && setters::twips(length)?.0 < 0
                        {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "a hanging indent cannot be negative",
                            ));
                        }
                        Ok(())
                    })
                    .map_err(|e| value_error(e, wire).with_property_wire(wire))?;
            },
            _ => {},
        }
    }
    Ok(raw.reborrow())
}
