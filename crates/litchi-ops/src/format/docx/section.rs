//! Local page layout for a logical section of the main story.

use super::{Docx, DocxOwner};
use crate::Result;
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Constraint, Entry};
use crate::value::{Length, LengthSpec, Tokens, ValueType};
use SectionKey as K;
use litchi_docx::section::{Descriptor, Inventory, layout::raw::Field as F};

pub(super) fn inventory(docx: &Docx) -> Result<&Inventory> {
    let cache = &docx.parts().sections;
    if let Some(sections) = cache.get() {
        docx.owner().check_source()?;
        return Ok(sections);
    }
    let sections = match docx.owner() {
        DocxOwner::Source(p) => p.document()?.visible_sections()?,
        DocxOwner::Eager(p) => p.document()?.section_inventory()?,
    };
    docx.owner().finish(Ok(cache.get_or_init(|| sections)))
}

#[derive(Clone, Copy)]
enum SectionKey {
    Start,
    Width,
    Height,
    Orientation,
    Top,
    Bottom,
    Left,
    Right,
    Header,
    Footer,
    Gutter,
    Count,
    Space,
    Separator,
    EqualWidth,
    Attr(F),
    Borders,
    Detail(F),
    Reference,
    Spaces,
}

static ORIENTATION: Tokens = Tokens::new("orientation", &["portrait", "landscape"], &[]);
static START: Tokens = Tokens::new(
    "section break",
    &[
        "continuous",
        "nextColumn",
        "nextPage",
        "evenPage",
        "oddPage",
    ],
    &[
        ("column", 1),
        ("even", 3),
        ("newpage", 2),
        ("next", 2),
        ("odd", 4),
        ("page", 2),
    ],
);

// ECMA-376 Part 1 §17.18.59. The last spelling is the OfficeCLI
// page-only alias for japaneseDigitalTenThousand.
static NUMBER_FORMATS: &[&str] = &[
    "decimal",
    "upperRoman",
    "lowerRoman",
    "upperLetter",
    "lowerLetter",
    "ordinal",
    "cardinalText",
    "ordinalText",
    "hex",
    "chicago",
    "ideographDigital",
    "japaneseCounting",
    "aiueo",
    "iroha",
    "decimalFullWidth",
    "decimalHalfWidth",
    "japaneseLegal",
    "japaneseDigitalTenThousand",
    "decimalEnclosedCircle",
    "decimalFullWidth2",
    "aiueoFullWidth",
    "irohaFullWidth",
    "decimalZero",
    "bullet",
    "ganada",
    "chosung",
    "decimalEnclosedFullstop",
    "decimalEnclosedParen",
    "decimalEnclosedCircleChinese",
    "ideographEnclosedCircle",
    "ideographTraditional",
    "ideographZodiac",
    "ideographZodiacTraditional",
    "taiwaneseCounting",
    "ideographLegalTraditional",
    "taiwaneseCountingThousand",
    "taiwaneseDigital",
    "chineseCounting",
    "chineseLegalSimplified",
    "chineseCountingThousand",
    "koreanDigital",
    "koreanCounting",
    "koreanLegal",
    "koreanDigital2",
    "vietnameseCounting",
    "russianLower",
    "russianUpper",
    "none",
    "numberInDash",
    "hebrew1",
    "hebrew2",
    "arabicAlpha",
    "arabicAbjad",
    "hindiVowels",
    "hindiConsonants",
    "hindiNumbers",
    "hindiCounting",
    "thaiLetters",
    "thaiNumbers",
    "thaiCounting",
    "bahtText",
    "dollarText",
    "custom",
    "japaneseDigitalTen",
];
static PAGE_FORMAT: Tokens = Tokens::new("page format", NUMBER_FORMATS, &[]);
static NOTE_FORMAT: Tokens = Tokens::new(
    "note format",
    NUMBER_FORMATS.split_at(NUMBER_FORMATS.len() - 1).0,
    &[],
);
static LINE_RESTART: Tokens = Tokens::new(
    "line restart",
    &["continuous", "restartPage", "restartSection"],
    &[("page", 1), ("section", 2)],
);
static BORDERS: Tokens = Tokens::new("borders", &["box", "none"], &[]);
static BORDER_OFFSET: Tokens = Tokens::new("border offset", &["page", "text"], &[]);
static BORDER_ORDER: Tokens = Tokens::new("border order", &["front", "back"], &[]);
static BORDER_DISPLAY: Tokens = Tokens::new(
    "border display",
    &["allPages", "firstPage", "notFirstPage"],
    &[],
);
static VERTICAL_ALIGNMENT: Tokens = Tokens::new(
    "vertical alignment",
    &["top", "center", "both", "bottom"],
    &[],
);
static TEXT_DIRECTION: Tokens = Tokens::new(
    "text direction",
    &["lrTb", "tbRl", "btLr", "lrTbV", "tbRlV", "tbLrV"],
    &[
        ("lr", 2),
        ("lrv", 5),
        ("rl", 1),
        ("rlv", 4),
        ("tb", 0),
        ("tbv", 3),
    ],
);
// ST_TextDirection in Strict documents uses the line progression names
// (ECMA-376 Part 1 §17.18.93, [MS-OI29500] §2.1.558).
static STRICT_DIRECTION: &[&str] = &["tb", "rl", "lr", "tbV", "rlV", "lrV"];
static NOTE_RESTART: Tokens =
    Tokens::new("note restart", &["continuous", "eachSect", "eachPage"], &[]);
static FOOT_POSITION: Tokens =
    Tokens::new("foot position", &["pageBottom", "beneath", "sectEnd"], &[]);
static END_POSITION: Tokens = Tokens::new("end position", &["sectEnd", "docEnd"], &[]);
static GRID: Tokens = Tokens::new(
    "grid",
    &["default", "lines", "linesAndChars", "snapToChars"],
    &[],
);
static CHAPTER: Tokens = Tokens::new(
    "chapter",
    &["hyphen", "period", "colon", "emDash", "enDash"],
    &[],
);

const fn property(name: &'static str, ty: ValueType, key: SectionKey) -> Entry<SectionKey> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = !matches!(key, K::Borders);
    Entry {
        spec,
        access: match key {
            K::Reference | K::Spaces | K::Detail(_) => Access::ReadOnly,
            _ => Access::SetAndAdd(key),
        },
        clear: matches!(
            key,
            K::Attr(F::PageStart | F::VerticalAlignment | F::TextDirection | F::FormProtection)
        ),
        constraint: match key {
            K::Count => Constraint::Int { min: 1, max: 45 },
            K::Attr(F::FirstTray | F::OtherTray) => Constraint::Int { min: 0, max: 65535 },
            K::Attr(F::ChapterStyle) => Constraint::Int { min: 1, max: 9 },
            K::Attr(F::LineCount | F::LinePitch) => Constraint::Int {
                min: 1,
                max: i32::MAX as i64,
            },
            K::Attr(F::PageStart | F::LineDistance | F::FootStart | F::EndStart) => {
                Constraint::Int {
                    min: 0,
                    max: i32::MAX as i64,
                }
            },
            K::Attr(F::CharacterSpace) => Constraint::Int {
                min: i32::MIN as i64,
                max: i32::MAX as i64,
            },
            _ => Constraint::None,
        },
    }
}

const fn alias(name: &'static str, target: &str) -> crate::registry::Alias {
    crate::registry::Alias {
        name,
        entry: super::spec::index_of(SECTION_PROPS, target),
    }
}

static ALIASES: [crate::registry::Alias; 18] = [
    alias("break", "type"),
    alias("width", "pageWidth"),
    alias("height", "pageHeight"),
    alias("columns.count", "columns"),
    alias("columns.space", "columnSpace"),
    alias("titlepg", "titlePage"),
    alias("dir", "direction"),
    alias("bidi", "direction"),
    alias("pageNumberFormat", "pageNumFmt"),
    alias("pageNumberFmt", "pageNumFmt"),
    alias("pageNumberStart", "pageStart"),
    alias("pageNumStart", "pageStart"),
    alias("footnotePr.format", "footnotePr.numFmt"),
    alias("footnotePr.restart", "footnotePr.numRestart"),
    alias("footnotePr.position", "footnotePr.pos"),
    alias("endnotePr.format", "endnotePr.numFmt"),
    alias("endnotePr.restart", "endnotePr.numRestart"),
    alias("endnotePr.position", "endnotePr.pos"),
];

macro_rules! section_properties {
    ($(($name:literal, $ty:expr, $key:expr)),* $(,)?) => {
        static KEYS: &[SectionKey] = &[$($key),*];
        pub(super) static SECTION_PROPS: &[PropSpec] = &[$(property($name, $ty, $key).readable()),*];
    };
}

section_properties! {
    ("type", ValueType::Token(&START), K::Start),
    ("pageWidth", ValueType::Length(LengthSpec::EXTENT), K::Width),
    ("pageHeight", ValueType::Length(LengthSpec::EXTENT), K::Height),
    ("orientation", ValueType::Token(&ORIENTATION), K::Orientation),
    ("marginTop", ValueType::Length(super::spec::SIGNED_POINTS), K::Top),
    ("marginBottom", ValueType::Length(super::spec::SIGNED_POINTS), K::Bottom),
    ("marginLeft", ValueType::Length(LengthSpec::EXTENT), K::Left),
    ("marginRight", ValueType::Length(LengthSpec::EXTENT), K::Right),
    ("marginHeader", ValueType::Length(LengthSpec::EXTENT), K::Header),
    ("marginFooter", ValueType::Length(LengthSpec::EXTENT), K::Footer),
    ("marginGutter", ValueType::Length(LengthSpec::EXTENT), K::Gutter),
    ("columns", ValueType::Int, K::Count),
    ("columnSpace", ValueType::Length(LengthSpec::EXTENT), K::Space),
    ("columns.separator", ValueType::Bool, K::Separator),
    ("columns.equalWidth", ValueType::Bool, K::EqualWidth),
    ("titlePage", ValueType::Bool, K::Attr(F::TitlePage)),
    ("pageNumFmt", ValueType::Token(&PAGE_FORMAT), K::Attr(F::PageFormat)),
    ("direction", ValueType::Token(&super::spec::DIRECTION), K::Attr(F::Bidi)),
    ("rtlGutter", ValueType::Bool, K::Attr(F::RtlGutter)),
    ("pageStart", ValueType::Int, K::Attr(F::PageStart)),
    ("lineNumbers", ValueType::Token(&LINE_RESTART), K::Attr(F::LineRestart)),
    ("lineNumberCountBy", ValueType::Int, K::Attr(F::LineCount)),
    ("lineNumberDistance", ValueType::Int, K::Attr(F::LineDistance)),
    ("pgBorders", ValueType::Token(&BORDERS), K::Borders),
    ("pgBorders.top", ValueType::Text, K::Attr(F::TopVal)),
    ("pgBorders.left", ValueType::Text, K::Attr(F::LeftVal)),
    ("pgBorders.bottom", ValueType::Text, K::Attr(F::BottomVal)),
    ("pgBorders.right", ValueType::Text, K::Attr(F::RightVal)),
    ("pgBorders.offsetFrom", ValueType::Token(&BORDER_OFFSET), K::Attr(F::BorderOffset)),
    ("pgBorders.zOrder", ValueType::Token(&BORDER_ORDER), K::Attr(F::BorderOrder)),
    ("pgBorders.display", ValueType::Token(&BORDER_DISPLAY), K::Attr(F::BorderDisplay)),
    ("paperSrc.first", ValueType::Int, K::Attr(F::FirstTray)),
    ("paperSrc.other", ValueType::Int, K::Attr(F::OtherTray)),
    ("formProt", ValueType::Bool, K::Attr(F::FormProtection)),
    ("vAlign", ValueType::Token(&VERTICAL_ALIGNMENT), K::Attr(F::VerticalAlignment)),
    ("textDirection", ValueType::Token(&TEXT_DIRECTION), K::Attr(F::TextDirection)),
    ("footnotePr.numFmt", ValueType::Token(&NOTE_FORMAT), K::Attr(F::FootFormat)),
    ("footnotePr.numRestart", ValueType::Token(&NOTE_RESTART), K::Attr(F::FootRestart)),
    ("footnotePr.numStart", ValueType::Int, K::Attr(F::FootStart)),
    ("footnotePr.pos", ValueType::Token(&FOOT_POSITION), K::Attr(F::FootPosition)),
    ("endnotePr.numFmt", ValueType::Token(&NOTE_FORMAT), K::Attr(F::EndFormat)),
    ("endnotePr.numRestart", ValueType::Token(&NOTE_RESTART), K::Attr(F::EndRestart)),
    ("endnotePr.numStart", ValueType::Int, K::Attr(F::EndStart)),
    ("endnotePr.pos", ValueType::Token(&END_POSITION), K::Attr(F::EndPosition)),
    ("noEndnote", ValueType::Bool, K::Attr(F::NoEndnote)),
    ("docGrid.type", ValueType::Token(&GRID), K::Attr(F::GridType)),
    ("docGrid.linePitch", ValueType::Int, K::Attr(F::LinePitch)),
    ("docGrid.charSpace", ValueType::Int, K::Attr(F::CharacterSpace)),
    ("pageNumChapterStyle", ValueType::Int, K::Attr(F::ChapterStyle)),
    ("pageNumChapterSeparator", ValueType::Token(&CHAPTER), K::Attr(F::ChapterSeparator)),
    ("headerRef", ValueType::Text, K::Reference),
    ("headerRef.default", ValueType::Text, K::Reference),
    ("headerRef.first", ValueType::Text, K::Reference),
    ("headerRef.even", ValueType::Text, K::Reference),
    ("footerRef", ValueType::Text, K::Reference),
    ("footerRef.default", ValueType::Text, K::Reference),
    ("footerRef.first", ValueType::Text, K::Reference),
    ("footerRef.even", ValueType::Text, K::Reference),
    ("colSpaces", ValueType::Text, K::Spaces),
    ("pgBorders.top.sz", ValueType::Int, K::Detail(F::TopSz)),
    ("pgBorders.top.color", ValueType::Text, K::Detail(F::TopColor)),
    ("pgBorders.top.space", ValueType::Int, K::Detail(F::TopSpace)),
    ("pgBorders.left.sz", ValueType::Int, K::Detail(F::LeftSz)),
    ("pgBorders.left.color", ValueType::Text, K::Detail(F::LeftColor)),
    ("pgBorders.left.space", ValueType::Int, K::Detail(F::LeftSpace)),
    ("pgBorders.bottom.sz", ValueType::Int, K::Detail(F::BottomSz)),
    ("pgBorders.bottom.color", ValueType::Text, K::Detail(F::BottomColor)),
    ("pgBorders.bottom.space", ValueType::Int, K::Detail(F::BottomSpace)),
    ("pgBorders.right.sz", ValueType::Int, K::Detail(F::RightSz)),
    ("pgBorders.right.color", ValueType::Text, K::Detail(F::RightColor)),
    ("pgBorders.right.space", ValueType::Int, K::Detail(F::RightSpace)),
}

// Share the read table with write admission. Only the selected property's
// setter is needed, and its constraints are already in the schema.
fn resolve(key: &str) -> Result<Entry<SectionKey>> {
    let index = SECTION_PROPS
        .iter()
        .position(|p| p.name.eq_ignore_ascii_case(key))
        .or_else(|| {
            ALIASES
                .iter()
                .find(|a| a.name.eq_ignore_ascii_case(key))
                .map(|a| a.entry)
        })
        .ok_or_else(|| {
            let error = crate::Error::new(
                crate::Code::UnsupportedProperty,
                "the section has no such property",
            );
            match crate::value::suggest::nearest(key, SECTION_PROPS.iter().map(|p| p.name)) {
                Some(name) => error.with_suggestion(format!("did you mean '{name}'?")),
                None => error,
            }
        })?;
    let spec = SECTION_PROPS[index];
    Ok(Entry {
        spec,
        access: if spec.access.set {
            Access::SetAndAdd(KEYS[index])
        } else {
            Access::ReadOnly
        },
        clear: spec.admission.clear,
        constraint: spec.admission.constraint,
    })
}

pub(super) fn valid_input(key: &str, value: &crate::props::PropValue<'_>) -> bool {
    resolve(key)
        .and_then(|entry| entry.prepare(crate::registry::Operation::Set, value, |_, _| Ok(())))
        .is_ok()
}

pub(super) fn value(docx: &Docx, section: &Descriptor, index: usize) -> Option<Value<'static>> {
    let emu = |value: litchi_docx::section::Emu| Value::Length(Length::from_emu(value.get()));
    let spec = SECTION_PROPS.get(index)?;
    Some(match *KEYS.get(index)? {
        K::Start => Value::Token(section.start()?.to_xml()),
        K::Width => emu(section.page_size()?.width?),
        K::Height => emu(section.page_size()?.height?),
        K::Orientation => Value::Token(section.page_size()?.orientation.to_xml()),
        K::Top => emu(section.margins()?.top?),
        K::Bottom => emu(section.margins()?.bottom?),
        K::Left => emu(section.margins()?.left?),
        K::Right => emu(section.margins()?.right?),
        K::Header => emu(section.margins()?.header?),
        K::Footer => emu(section.margins()?.footer?),
        K::Gutter => emu(section.margins()?.gutter?),
        K::Count => Value::Int(i64::from(section.columns_ref()?.count)),
        K::Space => emu(section.columns_ref()?.space?),
        K::Separator => Value::Bool(section.columns_ref()?.separator),
        K::EqualWidth => Value::Bool(section.columns_ref()?.equal_width),
        K::Reference => {
            use litchi_docx::header_footer::Role;
            let (name, kind) = spec.name.split_once('.').unwrap_or((spec.name, "default"));
            let (role, refs) = if name == "headerRef" {
                (Role::Header, section.headers())
            } else {
                (Role::Footer, section.footers())
            };
            let r = refs.iter().find(|r| r.kind.to_xml() == kind)?;
            let part = super::parts::stories(docx)
                .ok()?
                .iter()
                .map(|s| s.part())
                .find(|p| p.role() == role && p.relationship_id() == r.relationship_id)?;
            Value::Text(part.name().to_owned().into())
        },
        K::Spaces => {
            let spaces = section
                .columns_ref()?
                .columns
                .iter()
                .filter_map(|c| c.space.map(|space| space.to_twips().to_string()))
                .collect::<Vec<_>>();
            if spaces.is_empty() {
                return None;
            }
            Value::Text(spaces.join(",").into())
        },
        K::Attr(field) | K::Detail(field) => {
            let raw = section.attribute(field)?;
            let flag = || match raw {
                "1" | "true" | "on" => Some(true),
                "0" | "false" | "off" => Some(false),
                _ => None,
            };
            match spec.ty {
                ValueType::Bool => Value::Bool(flag()?),
                ValueType::Int => Value::Int(raw.parse().ok()?),
                ValueType::Text => Value::Text(raw.to_owned().into()),
                ValueType::Token(tokens) => Value::Token(tokens.get(match (field, raw) {
                    (F::Bidi, _) => {
                        if flag()? {
                            "rtl"
                        } else {
                            "ltr"
                        }
                    },
                    (F::LineRestart, "newPage") => "restartPage",
                    (F::LineRestart, "newSection") => "restartSection",
                    (F::FootPosition, "beneathText") => "beneath",
                    _ => raw,
                })?),
                _ => return None,
            }
        },
        K::Borders => return None,
    })
}

mod write;
pub(super) use write::rewrite_sections;
