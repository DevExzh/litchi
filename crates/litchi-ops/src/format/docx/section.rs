//! Local page layout for a logical section of the main story.

use super::{Docx, DocxOwner};
use crate::Result;
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Constraint, Entry, Operation};
use crate::value::{Length, LengthSpec, Scalar, Tokens, ValueType};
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

static SIDES: &[(F, F, F, F)] = &[
    (F::TopVal, F::TopSz, F::TopColor, F::TopSpace),
    (F::LeftVal, F::LeftSz, F::LeftColor, F::LeftSpace),
    (F::BottomVal, F::BottomSz, F::BottomColor, F::BottomSpace),
    (F::RightVal, F::RightSz, F::RightColor, F::RightSpace),
];

struct Layout {
    size: Option<litchi_docx::section::PageSize>,
    margins: Option<litchi_docx::section::Margins>,
    columns: Option<litchi_docx::section::Columns>,
    start: Option<litchi_docx::section::Start>,
    reorient: bool,
    width_set: bool,
    height_set: bool,
    attrs: Vec<(F, Option<String>)>,
    clear_borders: bool,
    box_border: bool,
}

impl Layout {
    fn of(section: &Descriptor) -> Self {
        Self {
            size: section.page_size(),
            margins: section.margins(),
            columns: section.columns(),
            start: section.start(),
            reorient: false,
            width_set: false,
            height_set: false,
            attrs: Vec::new(),
            clear_borders: false,
            box_border: false,
        }
    }

    fn border(&mut self, side: F, text: &str) -> Result<()> {
        use litchi_docx::properties::HexColor;
        let (_, sz, color, space) = SIDES
            .iter()
            .find(|s| s.0 == side)
            .ok_or_else(|| super::element::refusal("unknown page border side"))?;
        let b = super::setters::parse_border(text)?;
        if text.split(';').count() > 4
            || b.size.is_some_and(|s| s.0 > 96)
            || b.space.is_some_and(|s| s.0 > 31)
        {
            return Err(crate::Error::new(
                crate::Code::InvalidValue,
                "invalid page border size, spacing or extra component",
            ));
        }
        self.attrs.extend([
            (side, Some(b.style.as_str().to_owned())),
            (*sz, b.size.map(|n| n.0.to_string())),
            (
                *color,
                b.color.map(|c| match c {
                    HexColor::Auto => "auto".to_owned(),
                    HexColor::Rgb([r, g, b]) => format!("{r:02X}{g:02X}{b:02X}"),
                }),
            ),
            (*space, b.space.map(|n| n.0.to_string())),
        ]);
        Ok(())
    }

    fn prepare(
        &mut self,
        key: &str,
        input: &crate::props::PropValue<'_>,
        operation: Operation,
    ) -> Result<()> {
        use crate::props::PropValue;
        let mut entry = resolve(key)?;
        // Keep direction=rtl/ltr and allow boolean input under its bidi alias.
        if key.eq_ignore_ascii_case("bidi")
            && (matches!(input, PropValue::Bool(_))
                || input
                    .as_text()
                    .is_some_and(|v| super::spec::DIRECTION.get(v).is_none()))
        {
            entry.spec.ty = ValueType::Bool;
        }
        if matches!(operation, Operation::Add)
            && matches!(entry.access, Access::SetAndAdd(K::Count))
            && let Some((count, space)) = input.as_text().and_then(|s| s.split_once(','))
        {
            resolve("columnSpace")?
                .prepare(operation, &PropValue::from(space), |k, v| self.apply(k, v))?;
            return entry.prepare(operation, &PropValue::from(count), |k, v| self.apply(k, v));
        }
        let clear = entry.clear
            && input
                .as_text()
                .is_some_and(|s| s.eq_ignore_ascii_case("none") || s.eq_ignore_ascii_case("off"));
        entry.prepare(
            operation,
            if clear { &PropValue::Null } else { input },
            |k, v| self.apply(k, v),
        )
    }

    fn apply(&mut self, key: SectionKey, val: Option<Scalar<'_>>) -> Result<()> {
        use litchi_docx::section::{Emu, Orientation, Start};
        let invalid =
            || crate::Error::new(crate::Code::InvalidValue, "invalid section property value");
        let length = || match val {
            Some(Scalar::Length(value)) => {
                Ok(Some(Emu::from_twips(super::setters::twips(value)?.0)))
            },
            _ => Err(invalid()),
        };
        match (key, val) {
            (K::Start, Some(Scalar::Token(v))) => {
                self.start = Some(Start::from_xml(v).ok_or_else(invalid)?)
            },
            (K::Orientation, Some(Scalar::Token(v))) => {
                self.size.get_or_insert_default().orientation =
                    Orientation::from_xml(v).ok_or_else(invalid)?;
                self.reorient = true;
            },
            (K::Width, _) => {
                self.size.get_or_insert_default().width = length()?;
                self.width_set = true;
            },
            (K::Height, _) => {
                self.size.get_or_insert_default().height = length()?;
                self.height_set = true;
            },
            (K::Top, _) => self.margins.get_or_insert_default().top = length()?,
            (K::Bottom, _) => self.margins.get_or_insert_default().bottom = length()?,
            (K::Left, _) => self.margins.get_or_insert_default().left = length()?,
            (K::Right, _) => self.margins.get_or_insert_default().right = length()?,
            (K::Footer, _) => self.margins.get_or_insert_default().footer = length()?,
            (K::Header, _) => self.margins.get_or_insert_default().header = length()?,
            (K::Gutter, _) => self.margins.get_or_insert_default().gutter = length()?,
            (K::Space, _) => self.columns.get_or_insert_default().space = length()?,
            (K::Count, Some(Scalar::Int(v))) => {
                self.columns.get_or_insert_default().count =
                    u16::try_from(v).map_err(|_| invalid())?
            },
            (K::Separator, Some(Scalar::Bool(v))) => {
                self.columns.get_or_insert_default().separator = v
            },
            (K::EqualWidth, Some(Scalar::Bool(v))) => {
                self.columns.get_or_insert_default().equal_width = v
            },
            (K::Borders, Some(Scalar::Token(v))) => {
                self.clear_borders = v == "none";
                self.box_border = v == "box";
            },
            (K::Attr(field), Some(Scalar::Text(v))) => self.border(field, v)?,
            (K::Attr(field), scalar) => {
                let value = match scalar {
                    None => None,
                    Some(Scalar::Bool(v)) => Some(u8::from(v).to_string()),
                    Some(Scalar::Int(v)) => Some(v.to_string()),
                    Some(Scalar::Token(v)) => Some(
                        match (field, v) {
                            (F::Bidi, "rtl") => "1",
                            (F::Bidi, _) => "0",
                            (F::LineRestart, "restartPage") => "newPage",
                            (F::LineRestart, "restartSection") => "newSection",
                            (F::FootPosition, "beneath") => "beneathText",
                            (F::PageFormat, "japaneseDigitalTen") => "japaneseDigitalTenThousand",
                            _ => v,
                        }
                        .to_owned(),
                    ),
                    _ => return Err(invalid()),
                };
                self.attrs.push((field, value));
            },
            _ => return Err(invalid()),
        }
        Ok(())
    }
}

impl Docx {
    pub(super) fn set_sections(
        &self,
        editor: super::DocxEditor,
        nodes: &[super::Node<'_>],
        props: &crate::props::Props<'_>,
        budget: usize,
    ) -> Result<super::write::Commit> {
        use super::{marks::MarkValue, node::Value as V};
        use litchi_docx::section::Selector;

        let mut selectors = Vec::with_capacity(nodes.len());
        for node in nodes {
            let selector = match &node.value {
                V::Section(_) => Selector::body_final(),
                V::Mark(mark) => match mark.as_ref() {
                    MarkValue::Section(_, index) => Selector::from(*index),
                    _ => return Err(super::element::refusal("expected a section")),
                },
                _ => return Err(super::element::refusal("expected a section")),
            };
            selectors.push(selector);
        }
        self.change_main(
            editor,
            budget,
            selectors.len(),
            |before, limits, document, _| {
                rewrite_sections(
                    before,
                    limits.sections_value(),
                    document,
                    Some(&selectors),
                    props,
                    Operation::Set,
                    budget,
                )
            },
        )
    }
}

pub(super) fn rewrite_sections(
    before: &std::sync::Arc<Vec<u8>>,
    limits: &litchi_docx::section::Limits,
    document: &litchi_docx::document::Snapshot,
    selectors: Option<&[litchi_docx::section::Selector]>,
    props: &crate::props::Props<'_>,
    operation: Operation,
    budget: usize,
) -> Result<std::sync::Arc<Vec<u8>>> {
    use litchi_docx::section::layout;
    let snapshot = layout::Snapshot::from_document(document, limits)?;
    let mut replacements = Vec::new();
    let mut expected = Vec::new();
    let mut seen = std::collections::BTreeSet::new();
    // The last logical section can be implicit until a root write.
    let last = [(snapshot.inventory().sections().len() - 1).into()];
    let root = selectors.is_none();
    for &selector in selectors.unwrap_or(&last) {
        let section = snapshot
            .section(selector)
            .ok_or_else(|| super::element::refusal("section is missing"))?;
        if !seen.insert(section.position().get()) {
            continue;
        }
        let adding = matches!(operation, Operation::Add);
        let preceding = &snapshot.inventory().sections()[..section.position().get()];
        let implicit = section.ownership() == litchi_docx::section::Ownership::Implicit;
        let body_prefix = if adding {
            document.body_word_prefix()?
        } else {
            None
        };
        let mut empty = None;
        let mut tree = if implicit {
            let namespace = document.word_namespace();
            let section = if body_prefix.as_deref() == Some("w") {
                "<w:sectPr/>".to_owned()
            } else {
                format!(r#"<w:sectPr xmlns:w="{namespace}"/>"#)
            };
            let xml = format!(
                r#"<w:document xmlns:w="{namespace}"><w:body>{section}</w:body></w:document>"#
            );
            if root {
                empty = Some((0..0, section.into_bytes()));
            }
            layout::raw::Tree::from_xml_at(xml.into_bytes(), 0, limits)?
        } else {
            snapshot.raw_tree_at(selector, limits)?
        };
        let mut changed = Layout::of(section);
        if adding {
            changed.start = Some(litchi_docx::section::Start::NewPage);
        }
        for (key, input) in props.iter() {
            changed
                .prepare(key.as_str(), input, operation)
                .map_err(|error| {
                    error
                        .with_property_wire(key.as_str().to_owned())
                        .with_format(litchi_core::FileFormat::Docx)
                })?;
        }
        if document.word_namespace() == "http://purl.oclc.org/ooxml/wordprocessingml/main" {
            for (field, value) in &mut changed.attrs {
                if *field == F::TextDirection
                    && let Some(text) = value
                    && let Some(i) = TEXT_DIRECTION
                        .values()
                        .iter()
                        .position(|t| *t == text.as_str())
                {
                    *text = STRICT_DIRECTION[i].to_owned();
                }
            }
        }
        if changed.box_border {
            for &(side, ..) in SIDES {
                if !changed.attrs.iter().any(|p| p.0 == side) {
                    changed.border(side, "single;32;auto")?;
                }
            }
        }
        let Layout {
            mut size,
            mut margins,
            columns,
            start,
            reorient,
            width_set,
            height_set,
            mut attrs,
            clear_borders,
            box_border: _,
        } = changed;
        // Word and LibreOffice lay a page out by its width and height;
        // the orientation attribute alone does not turn the page.
        if reorient
            && !(width_set && height_set)
            && let Some(page) = size.as_mut()
        {
            let old = section.page_size().unwrap_or_default();
            let mut oriented = litchi_docx::section::PageSize {
                orientation: page.orientation,
                ..old
            };
            orient_page(&mut oriented, old.orientation, preceding, root);
            if !width_set {
                page.width = oriented.width;
            }
            if !height_set {
                page.height = oriented.height;
            }
        }
        if root
            && reorient
            && let Some(page) = size.as_ref()
            && let (Some(w), Some(h)) = (page.width, page.height)
            && w != h
            && (w > h) != (page.orientation == litchi_docx::section::Orientation::Landscape)
        {
            return Err(crate::Error::new(
                crate::Code::InvalidValue,
                "page dimensions conflict with orientation",
            )
            .with_property_wire("orientation"));
        }
        // A new CT_PageMar needs all seven distances, even when the
        // source omitted some and no margin override changed a value.
        if (adding || margins != section.margins())
            && let Some(local) = margins.as_mut()
        {
            complete_margins(local, preceding);
        }
        // The native tree has already decoded the source. These setters
        // validate the requested geometry before they mutate their snapshot.
        let invalid_layout = |error, keys: &[&str]| match error {
            litchi_docx::Error::InvalidFormat(reason) => {
                let mut error = crate::Error::new(crate::Code::InvalidValue, reason)
                    .with_format(litchi_core::FileFormat::Docx);
                if let Some((key, _)) = props.iter().find(|(key, _)| keys.contains(&key.as_str())) {
                    error = error.with_property_wire(key.as_str().to_owned());
                }
                error
            },
            other => crate::Error::from(other),
        };
        if section.page_size() != size {
            tree.set_page_size(size)
                .map_err(|e| invalid_layout(e, &["pageWidth", "pageHeight", "orientation"]))?;
        }
        if section.margins() != margins {
            tree.set_margins(margins).map_err(|e| {
                invalid_layout(
                    e,
                    &[
                        "marginTop",
                        "marginBottom",
                        "marginLeft",
                        "marginRight",
                        "marginFooter",
                        "marginHeader",
                        "marginGutter",
                    ],
                )
            })?;
        }
        if section.columns_ref() != columns.as_ref() {
            tree.set_columns(columns.clone()).map_err(|e| {
                invalid_layout(
                    e,
                    &[
                        "columns",
                        "columns.equalWidth",
                        "columns.separator",
                        "columnSpace",
                    ],
                )
            })?;
        }
        if section.start() != start {
            tree.set_start(start)?;
        }
        // ECMA-376 Part 1 §17.6.17. The break governs the preceding
        // content, so copy its final layout and leave the body owner intact.
        let replacement = if adding {
            let fragment = tree.section_break_fragment(&mut attrs, clear_borders)?;
            let prefix = body_prefix.map_or_else(String::new, |p| format!("{p}:"));
            let mut para = format!("<{prefix}p><{prefix}pPr>").into_bytes();
            para.extend_from_slice(&fragment);
            para.extend_from_slice(format!("</{prefix}pPr></{prefix}p>").as_bytes());
            let end = document.body_content_end();
            (end..end, para)
        } else if let Some(replacement) = tree
            .section_fragment_with(&mut attrs, clear_borders)?
            .or(empty)
        {
            if implicit {
                let end = document.body_content_end();
                if !before
                    .get(end..)
                    .is_some_and(|tail| tail.starts_with(b"</"))
                {
                    return Err(super::element::refusal(
                        "the implicit section has no body end tag",
                    ));
                }
                (end..end, replacement.1)
            } else {
                replacement
            }
        } else {
            continue;
        };
        replacements.push(replacement);
        expected.push((selector, size, margins, columns, start, attrs));
    }
    if replacements.is_empty() {
        return Ok(before.clone());
    }
    let xml = super::main_part::splice(before, replacements, budget)?;
    let inventory = Inventory::parse(&xml, limits)?;
    for (selector, size, margins, columns, start, attrs) in expected {
        if !inventory.section(selector).is_some_and(|s| {
            s.page_size() == size
                && s.margins() == margins
                && s.columns_ref() == columns.as_ref()
                && s.start() == start
                && attrs
                    .iter()
                    .all(|(field, wanted)| s.attribute(*field) == wanted.as_deref())
        }) {
            return Err(super::element::refusal(
                "section properties differ after rewriting the main part",
            ));
        }
    }
    Ok(xml)
}

/// Complete missing page dimensions from the preceding section or the
/// Word-compatible Letter default. An authored A4 dimension identifies its
/// companion on a partial page size. ECMA-376 Part 1 §17.6.13 makes the
/// printer paper code descriptive only.
fn orient_page(
    page: &mut litchi_docx::section::PageSize,
    old: litchi_docx::section::Orientation,
    preceding: &[Descriptor],
    root: bool,
) {
    use litchi_docx::section::{Emu, Orientation};
    if !root && page.orientation == old && page.width.is_some() && page.height.is_some() {
        return;
    }
    let inherited = preceding
        .iter()
        .rev()
        .filter_map(Descriptor::page_size)
        .find_map(|p| Some((p.width?, p.height?)));
    let (short, long) = if let Some((w, h)) = inherited {
        (w.min(h), w.max(h))
    } else {
        let a4 = litchi_docx::builder::SectionProperties::a4();
        let a4_dimension = [page.width, page.height].into_iter().flatten().any(|v| {
            [a4.page_width, a4.page_height]
                .into_iter()
                .any(|twips| v.get().abs_diff(Emu::from_twips(i64::from(twips)).get()) <= 635)
        });
        let paper = if a4_dimension {
            a4
        } else {
            litchi_docx::builder::SectionProperties::letter()
        };
        (
            Emu::from_twips(i64::from(paper.page_width)),
            Emu::from_twips(i64::from(paper.page_height)),
        )
    };
    let (mut w, mut h) = if old == Orientation::Landscape {
        (long, short)
    } else {
        (short, long)
    };
    w = page.width.unwrap_or(w);
    h = page.height.unwrap_or(h);
    if (page.orientation == Orientation::Landscape && w < h)
        || (page.orientation == Orientation::Portrait && w > h)
    {
        std::mem::swap(&mut w, &mut h);
    }
    page.width = Some(w);
    page.height = Some(h);
}

/// CT_PageMar requires all seven distances. Preserve inherited values before
/// falling back to the page margins used by the DOCX authoring model.
fn complete_margins(local: &mut litchi_docx::section::Margins, preceding: &[Descriptor]) {
    use litchi_docx::section::{Emu, Margins};
    fn inherit(local: &mut Margins, ancestor: Margins) {
        local.top = local.top.or(ancestor.top);
        local.bottom = local.bottom.or(ancestor.bottom);
        local.left = local.left.or(ancestor.left);
        local.right = local.right.or(ancestor.right);
        local.header = local.header.or(ancestor.header);
        local.footer = local.footer.or(ancestor.footer);
        local.gutter = local.gutter.or(ancestor.gutter);
    }
    for ancestor in preceding.iter().rev().filter_map(Descriptor::margins) {
        inherit(local, ancestor);
    }
    let defaults = litchi_docx::builder::SectionProperties::default();
    let distance = |value| Some(Emu::from_twips(i64::from(value)));
    inherit(
        local,
        Margins {
            top: distance(defaults.margin_top),
            bottom: distance(defaults.margin_bottom),
            left: distance(defaults.margin_left),
            right: distance(defaults.margin_right),
            header: distance(defaults.header_distance),
            footer: distance(defaults.footer_distance),
            gutter: distance(defaults.gutter),
        },
    );
}
