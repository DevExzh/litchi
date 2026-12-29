//! DOCX spellings resolve to the same registry entry on add and set.
use crate::registry::{Access, Alias, Entry, Table};
use crate::{Code, Error, Result};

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

    pub(super) fn record(&mut self, index: usize, name: &str, wire: &str) -> Result<()> {
        let slot = index / 64;
        let mask = 1 << (index % 64);
        if !wire.eq_ignore_ascii_case(name) {
            self.aliases[slot] |= mask;
        }
        if self.seen[slot] & self.aliases[slot] & mask != 0 {
            return Err(Error::new(
                Code::InvalidValue,
                "use only one spelling of each DOCX formatting property",
            )
            .with_property_wire(wire));
        }
        self.seen[slot] |= mask;
        Ok(())
    }
}

/// Check conflicts on resolved names without cloning text or formatting values.
pub(super) fn character_names<'a>(
    props: &'a crate::Props<'_>,
    kind: crate::ElementKind,
) -> Result<Option<crate::Props<'a>>> {
    use super::setters::{
        ParagraphEdge::{Bottom, Left, Right, Top},
        Setter,
    };
    use super::spec::{PARAGRAPH_REGISTRY, RUN_REGISTRY};
    use crate::ElementKind::{Paragraph, Run};
    if !matches!(kind, Paragraph | Run) {
        return Ok(None);
    }
    let mut names = None;
    let mut assigned = Assigned::default();
    let mut border = false;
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
            assigned.record(index, name, wire)?;
            if kind == Paragraph {
                let repeated = border && name == "border";
                border |= name == "border";
                edge |= matches!(
                    entry.access,
                    Access::SetAndAdd(Setter::ParagraphBorder(Top | Bottom | Left | Right))
                );
                if border && edge || repeated {
                    return Err(
                        Error::new(Code::InvalidValue, "conflicting paragraph borders")
                            .with_property_wire(wire),
                    );
                }
            }
            if !wire.eq_ignore_ascii_case(name) && names.is_none() {
                names = Some(crate::Props::from_wire(
                    props
                        .iter()
                        .take(i)
                        .map(|(k, _)| (k.as_str(), crate::PropValue::Null)),
                ));
            }
        }
        if let Some(keys) = &mut names {
            keys.push(crate::Key::wire(name), crate::PropValue::Null);
        }
    }
    Ok(names)
}
