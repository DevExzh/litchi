//! Admission of a complete PPTX set. A property can own a slot, affect
//! another assignment and consume staging space even when its value is
//! already present in the source. Decide those facts before projecting a
//! request onto the individual native writers.
use super::super::{frame, spec::*};
use super::{Kind, bound, error, text};
use crate::format::metadata;
use crate::path::navigate::ElementKind as _;
use crate::registry::{Access, Operation};
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, PropValue, Props, Result};
use litchi_core::FileFormat;
use std::mem::size_of;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(in crate::format::pptx) enum Owner {
    Frame,
    Hyperlink,
    Theme,
    Body,
    // Image bytes and expanded table dividers are measured by the native
    // payload reader. Their entire allowance excludes the other fields.
    Payload,
}

enum Rule {
    /// This assignment cannot share a mutation with any other field.
    Alone(&'static str),
    /// Different input representations for one source.
    Exclusive(&'static [&'static str]),
    /// Only a nonempty paint replaces another fill choice.
    Paint(&'static str, &'static str),
    /// Shorthand writing a set of individual properties.
    Covers(&'static str, &'static [&'static str], Code),
    /// Script-specific fonts may repeat the general assignment.
    Same(&'static str, &'static [&'static str]),
    /// The segments after the color in a compound outline are optional.
    Compound(&'static str, &'static [&'static str]),
    /// A nonempty assignment restricts a companion value, if specified.
    Requires(&'static [&'static str], &'static str, &'static str),
    /// A replacement would erase an explicitly supplied sibling.
    Retain(&'static str, &'static str),
}

struct Rules {
    kinds: &'static [Kind],
    rules: &'static [Rule],
}

// Existing text and click replacements retain the original companion
// keys. New shapes and runs have no producer markup to replace.
const TEXT_OR_CLICK: &[&str] = &["text", "link", "tooltip"];
const CLICK: &[&str] = &["link", "tooltip"];
static PARAGRAPH_OVERRIDES: [&str; 8] = [
    "level",
    "marginLeft",
    "marginRight",
    "indent",
    "lineSpacing",
    "list",
    "tabs",
    "lang",
];
/// The formats of glyphs that a text replacement cannot carry along.
static PARAGRAPH_GLYPHS: [&str; 5] = [
    "textOutline",
    "textOutline.color",
    "textOutline.width",
    "superscript",
    "subscript",
];
const REPLACEMENT_RULES: &[Rules] = &[
    Rules {
        kinds: &[Kind::Paragraph],
        rules: &[
            Rule::Covers("text", &PARAGRAPH_OVERRIDES, Code::UnsupportedProperty),
            Rule::Covers("text", &PARAGRAPH_GLYPHS, Code::UnsupportedProperty),
        ],
    },
    Rules {
        kinds: &[Kind::Cell],
        rules: &[
            Rule::Paint("image", "fill"),
            Rule::Retain("fill", "opacity"),
        ],
    },
    // A group click is a separate operation. Warning mode must never retry
    // it on its own after dropping a requested group frame assignment.
    Rules {
        kinds: &[Kind::Group],
        rules: &[
            Rule::Covers("name", CLICK, Code::UnsupportedCapability),
            Rule::Covers("height", CLICK, Code::UnsupportedCapability),
            Rule::Covers("width", CLICK, Code::UnsupportedCapability),
            Rule::Covers("x", CLICK, Code::UnsupportedCapability),
            Rule::Covers("y", CLICK, Code::UnsupportedCapability),
        ],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Group],
        rules: &[Rule::Covers(
            "alt",
            TEXT_OR_CLICK,
            Code::UnsupportedProperty,
        )],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Picture],
        rules: &[Rule::Covers(
            "name",
            TEXT_OR_CLICK,
            Code::UnsupportedProperty,
        )],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder],
        rules: &[
            Rule::Covers("opacity", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineOpacity", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("gradient", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineGradient", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("pattern", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("shadow", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("innerShadow", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("glow", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("softEdge", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("reflection", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("textWarp", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("bevel", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("bevelBottom", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("depth", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lighting", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("material", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("autoFit", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("cmpd", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("columns", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("direction", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("fontScale", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("headEnd", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("indent", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("line", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineAlign", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineCap", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineDash", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineJoin", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineSpacing", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lineWidth", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("list", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lnSpcReduction", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("margin", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("marginLeft", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("marginRight", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("miterLimit", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("spaceAfter", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("spaceBefore", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("tailEnd", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("textDirection", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("valign", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("wrap", TEXT_OR_CLICK, Code::UnsupportedProperty),
        ],
    },
    Rules {
        kinds: &[Kind::Run],
        rules: &[Rule::Covers(
            "baseline",
            TEXT_OR_CLICK,
            Code::UnsupportedProperty,
        )],
    },
    Rules {
        kinds: &[Kind::Picture],
        rules: &[
            Rule::Covers("brightness", CLICK, Code::UnsupportedProperty),
            Rule::Covers("compressionState", CLICK, Code::UnsupportedProperty),
            Rule::Covers("contrast", CLICK, Code::UnsupportedProperty),
            Rule::Covers("crop", CLICK, Code::UnsupportedProperty),
            Rule::Covers("cropBottom", CLICK, Code::UnsupportedProperty),
            Rule::Covers("cropLeft", CLICK, Code::UnsupportedProperty),
            Rule::Covers("cropRight", CLICK, Code::UnsupportedProperty),
            Rule::Covers("cropTop", CLICK, Code::UnsupportedProperty),
            Rule::Covers("opacity", CLICK, Code::UnsupportedProperty),
        ],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Run],
        rules: &[
            Rule::Covers("cap", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("font.cs", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("font.ea", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("highlight", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("kern", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("lang", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("spacing", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("textFill", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("textOutline", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers(
                "textOutline.color",
                TEXT_OR_CLICK,
                Code::UnsupportedProperty,
            ),
            Rule::Covers(
                "textOutline.width",
                TEXT_OR_CLICK,
                Code::UnsupportedProperty,
            ),
            Rule::Covers("superscript", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("subscript", TEXT_OR_CLICK, Code::UnsupportedProperty),
        ],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Picture, Kind::Group],
        rules: &[
            Rule::Covers("flipH", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("flipV", TEXT_OR_CLICK, Code::UnsupportedProperty),
            Rule::Covers("rotation", TEXT_OR_CLICK, Code::UnsupportedProperty),
        ],
    },
];

const RULES: &[Rules] = &[
    Rules {
        kinds: &[Kind::Slide, Kind::SlideMaster, Kind::SlideLayout],
        rules: &[
            Rule::Retain("background", "background.alpha"),
            Rule::Retain("background", "background.mode"),
            Rule::Retain("background", "background.scale"),
            Rule::Retain("background.mode", "background.scale"),
            Rule::Requires(&["background.scale"], "background.mode", "tile"),
        ],
    },
    // Check the entire request before the no-op filter can discard a
    // preset inferred from the current aspect ratio.
    Rules {
        kinds: &[Kind::Presentation],
        rules: &[Rule::Requires(
            &["slideWidth", "slideHeight"],
            "slideSize",
            "custom",
        )],
    },
    Rules {
        kinds: &[Kind::Slide],
        rules: &[
            Rule::Alone("notes"),
            Rule::Retain("transition", "advanceTime"),
            Rule::Retain("transition", "advanceClick"),
        ],
    },
    Rules {
        kinds: &[Kind::Equation],
        rules: &[Rule::Exclusive(&["latex", "omml", "mtef"])],
    },
    Rules {
        kinds: &[
            Kind::Shape,
            Kind::Placeholder,
            Kind::Picture,
            Kind::Group,
            Kind::Run,
            Kind::Hyperlink,
        ],
        rules: &[Rule::Retain("link", "tooltip")],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Run],
        rules: &[Rule::Covers(
            "textFill",
            &["color"],
            Code::UnsupportedProperty,
        )],
    },
    // Shapes and paragraphs have no `baseline` to contradict.
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Paragraph],
        rules: &[Rule::Covers(
            "superscript",
            &["subscript"],
            Code::UnsupportedProperty,
        )],
    },
    Rules {
        kinds: &[Kind::Run, Kind::Cell],
        rules: &[
            Rule::Covers(
                "superscript",
                &["subscript", "baseline"],
                Code::UnsupportedProperty,
            ),
            Rule::Covers("subscript", &["baseline"], Code::UnsupportedProperty),
        ],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Run, Kind::Cell],
        rules: &[Rule::Same("font", &["font.latin", "font.ea", "font.cs"])],
    },
    Rules {
        kinds: &[Kind::Picture],
        rules: &[Rule::Covers(
            "crop",
            &["cropLeft", "cropTop", "cropRight", "cropBottom"],
            Code::InvalidValue,
        )],
    },
    Rules {
        kinds: &[Kind::Table, Kind::Cell],
        rules: &[
            Rule::Retain("border.all", "border.left"),
            Rule::Retain("border.all", "border.right"),
            Rule::Retain("border.all", "border.top"),
            Rule::Retain("border.all", "border.bottom"),
            Rule::Retain("border.all", "border.horizontal"),
            Rule::Retain("border.all", "border.vertical"),
        ],
    },
    Rules {
        kinds: &[Kind::Cell],
        rules: &[Rule::Covers(
            "padding",
            &[
                "padding.left",
                "padding.right",
                "padding.top",
                "padding.bottom",
            ],
            Code::InvalidArgument,
        )],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder],
        rules: &[
            Rule::Paint("gradient", "fill"),
            Rule::Paint("gradient", "pattern"),
            Rule::Paint("pattern", "fill"),
            Rule::Paint("lineGradient", "line"),
            Rule::Paint("image", "fill"),
            Rule::Paint("image", "gradient"),
            Rule::Paint("image", "pattern"),
            Rule::Covers("fillRect", PAINTS, Code::UnsupportedProperty),
            Rule::Covers("srcRect", PAINTS, Code::UnsupportedProperty),
            Rule::Retain("image", "fillRect"),
            Rule::Retain("image", "srcRect"),
            Rule::Retain("fill", "opacity"),
            Rule::Retain("gradient", "opacity"),
            Rule::Retain("pattern", "opacity"),
            Rule::Retain("line", "lineOpacity"),
            Rule::Retain("lineGradient", "lineOpacity"),
            Rule::Retain("geometry", "adj"),
            Rule::Compound("line", &["lineWidth", "lineDash"]),
            Rule::Requires(&["fontScale", "lnSpcReduction"], "autoFit", "normal"),
        ],
    },
    Rules {
        kinds: &[Kind::Group],
        rules: &[
            Rule::Retain("keepAspect", "width"),
            Rule::Retain("keepAspect", "height"),
        ],
    },
    Rules {
        kinds: &[Kind::Connector],
        rules: &[Rule::Compound("color", &["lineWidth", "lineDash"])],
    },
    Rules {
        kinds: &[Kind::Shape, Kind::Placeholder, Kind::Connector],
        rules: &[Rule::Requires(&["miterLimit"], "lineJoin", "miter")],
    },
];

/// The fills that take the place of a picture.
const PAINTS: &[&str] = &["fill", "gradient", "pattern"];

pub(in crate::format::pptx) fn target_kind(target: &TargetArg<'_>) -> Option<Kind> {
    if metadata::is_root(target) || metadata::is_target(target) {
        return Some(Kind::Presentation);
    }
    let kind = |name: &str| Kind::VOCABULARY.canonical(name).and_then(Kind::from_name);
    if let Some(path) = target.path() {
        return kind(path.path().steps().last()?.name());
    }
    let mut names = target
        .query()?
        .query()?
        .alternatives()
        .iter()
        .map(|a| a.subject().element().name().and_then(kind));
    let first = names.next()??;
    names.all(|k| k == Some(first)).then_some(first)
}

/// Connector sides have OfficeCLI aliases in addition to their wire names.
pub(in crate::format::pptx) fn frame_key(key: &str) -> &str {
    if key.eq_ignore_ascii_case("startSide") {
        "fromSide"
    } else if key.eq_ignore_ascii_case("endSide") {
        "toSide"
    } else if key.eq_ignore_ascii_case("autoStart") {
        "autoPlay"
    } else {
        key
    }
}

/// A warning can only remove an assignment if it names the supplied key.
pub(in crate::format::pptx) fn spelled(props: &Props<'_>, err: crate::Error) -> crate::Error {
    if let Some(key) = err.property_wire()
        && let Some((name, _)) = props.iter().find(|(k, _)| {
            frame_key(k.as_str()).eq_ignore_ascii_case(key)
                || (key == "zorder" && super::super::stacking::key(k.as_str()))
                || super::names_style(k.as_str(), key)
        })
        && key != name.as_str()
        // A repeated chart key already names the later assignment exactly.
        && !props.iter().any(|(k, _)| k.as_str() == key)
    {
        return err.with_property_wire(name.as_str());
    }
    err
}

fn canonical(kind: Kind, key: &str) -> &str {
    if kind == Kind::Connector {
        let key = frame_key(key);
        if let Some(p) = kind
            .spec()
            .props
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(key))
        {
            return p.name;
        }
    }
    if super::super::stacking::supported(kind) && super::super::stacking::key(key) {
        return "zorder";
    }
    macro_rules! lookup {
        ($table:expr) => {
            $table.lookup(key).map(|(_, entry)| entry.spec.name)
        };
    }
    match kind {
        Kind::Shape | Kind::Placeholder => lookup!(SHAPE_WRITE_TABLE),
        Kind::Run | Kind::LineBreak => lookup!(RUN_WRITE_TABLE),
        Kind::Cell => lookup!(CELL_WRITE_TABLE),
        Kind::Paragraph => lookup!(PARAGRAPH_WRITE_TABLE),
        Kind::Table => TABLE_WRITE_TABLE.name(key),
        Kind::Picture => lookup!(PICTURE_WRITE_TABLE),
        Kind::Hyperlink => lookup!(HYPERLINK_WRITE_TABLE),
        Kind::Chart => lookup!(CHART_WRITE_TABLE),
        Kind::Presentation => lookup!(SETTINGS),
        Kind::Theme => THEME_WRITE_TABLE.name(key),
        Kind::Equation => lookup!(EQUATION_WRITE_TABLE),
        Kind::Slide => SLIDE_WRITE_TABLE.name(key),
        Kind::Audio | Kind::Video | Kind::Media => lookup!(MEDIA_WRITE_TABLE),
        Kind::SmartArt => lookup!(SMARTART_WRITE_TABLE),
        Kind::Comment => lookup!(COMMENT_WRITE_TABLE),
        Kind::ModernComment => lookup!(MODERN_COMMENT_WRITE_TABLE),
        _ => None,
    }
    .or_else(|| kind.spec().prop(key).map(|(_, p)| p.name))
    .unwrap_or(key)
}

struct Field<'a> {
    key: &'a str,
    value: &'a PropValue<'a>,
}

impl Field<'_> {
    /// Use the registry's own text conversion, including its scratch buffer,
    /// so a typed property reserves exactly the bytes a text setter retains.
    fn with_text<T>(&self, f: impl FnOnce(Option<&str>) -> Result<T>) -> Result<T> {
        if matches!(self.value, PropValue::List(_)) {
            // Lists are reserved by metadata admission, not as scalars.
            return f(None);
        }
        self.value
            .with_coerced(crate::value::ValueType::Text, |value| match value {
                Some(crate::value::Scalar::Text(text)) => f(Some(text)),
                None => f(None),
                _ => unreachable!("text coercion produces a text scalar"),
            })
            .map_err(|e| e.with_property_wire(self.key.to_owned()))
    }

    fn bytes(&self) -> Result<usize> {
        if self.key == "tabs" {
            let count = match self.value {
                PropValue::List(items) => items.len(),
                PropValue::Text(text) => text.split(',').count(),
                PropValue::Null => 0,
                _ => 1,
            };
            return Ok(count.saturating_mul(size_of::<text::Tab>()));
        }
        self.with_text(|text| {
            Ok(text.map_or(0, |input| {
                if self.key == "adj" {
                    text::adjustment_charge(input)
                } else {
                    input.len()
                }
            }))
        })
    }
}

fn companion(field: &Field<'_>, required: &str) -> Result<bool> {
    if field.key.eq_ignore_ascii_case("autoFit") {
        // The registry also accepts aliases such as `shrink`.
        return SHAPE_WRITE_TABLE.resolve(field.key)?.1.prepare(
            Operation::Set,
            field.value,
            |_, v| Ok(matches!(v,Some(crate::value::Scalar::Token(t)) if t==required)),
        );
    }
    field.with_text(|text| Ok(text.is_some_and(|s| s.trim().eq_ignore_ascii_case(required))))
}

#[derive(Default)]
pub(in crate::format::pptx) struct Request {
    charges: [usize; 5],
    dependents: Vec<(usize, usize)>,
    // The paragraph mark remains a character target even when the local
    // paragraph override is filtered out as unchanged.
    pub(super) include_paragraph_mark: bool,
}

impl Request {
    pub(super) fn admit(kind: Kind, props: &Props<'_>, limits: &SemanticLimits) -> Result<Self> {
        Self::prepare(kind, props, limits, Operation::Set)
    }

    pub(in crate::format::pptx) fn for_add(
        kind: Kind,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        Self::prepare(kind, props, limits, Operation::Add)
    }

    fn prepare(
        kind: Kind,
        props: &Props<'_>,
        limits: &SemanticLimits,
        operation: Operation,
    ) -> Result<Self> {
        let mut request = Self::default();
        let mut fields = Vec::new();
        fields
            .try_reserve_exact(props.len())
            .map_err(super::allocation)?;
        for (name, value) in props.iter() {
            let key = canonical(kind, name.as_str());
            if fields
                .iter()
                .any(|field: &Field<'_>| field.key.eq_ignore_ascii_case(key))
            {
                if kind == Kind::Chart {
                    return Err(crate::format::chart::Assigned::duplicate(
                        key,
                        name.as_str(),
                    ));
                }
                return Err(error(
                    Code::InvalidArgument,
                    "a property was assigned more than once",
                )
                .with_property_wire(key.to_owned()));
            }
            if key == "id" && super::super::stacking::supported(kind) {
                return Err(error(
                    Code::UnsupportedProperty,
                    "drawing IDs are allocated automatically",
                )
                .with_property_wire(name.as_str()));
            }
            if kind == Kind::Connector && key.eq_ignore_ascii_case("text") {
                return Err(error(
                    Code::UnsupportedProperty,
                    "PresentationML connectors have no text body",
                )
                .with_property_wire(name.as_str()));
            }
            fields.push(Field { key, value });
        }
        if fields.len() > 1 {
            if matches!(kind, Kind::Shape | Kind::Placeholder | Kind::Cell) {
                for (key, opacity) in [("fill", "opacity"), ("line", "lineOpacity")] {
                    let assigned = |key| fields.iter().position(|f| f.key == key);
                    if let (Some(paint), Some(i)) = (assigned(key), assigned(opacity))
                        && super::paint::contradicts(fields[paint].value, fields[i].value)
                        && let Some((name, _)) = props.iter().nth(i)
                    {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "the color already supplies an alpha channel",
                        )
                        .with_property_wire(name.as_str()));
                    }
                }
            }
            if matches!(kind, Kind::Slide | Kind::SlideMaster | Kind::SlideLayout) {
                crate::format::presentation_values::check_background_alpha(props)
                    .map_err(|e| e.with_format(FileFormat::Pptx))?;
            }
            // Explicit bounds and reflections override the frame inferred
            // from connector ends, even if they match the old frame.
            if kind == Kind::Connector
                && let Some(driver) = fields.iter().position(|f| {
                    matches!(
                        f.key,
                        "from" | "to" | "fromIdx" | "toIdx" | "fromSide" | "toSide"
                    )
                })
            {
                for (i, field) in fields.iter().enumerate() {
                    if matches!(
                        field.key,
                        "x" | "y" | "width" | "height" | "flipH" | "flipV"
                    ) {
                        request.dependents.push((driver, i));
                    }
                }
            }
            request.include_paragraph_mark = kind == Kind::Paragraph
                && fields
                    .iter()
                    .any(|field| PARAGRAPH_OVERRIDES.contains(&field.key));
            if kind == Kind::Cell
                && matches!(operation, Operation::Set)
                && fields.iter().any(|f| f.key == "text")
            {
                // Warning mode removes one key and retries. Follow the cell
                // registry in input order and report the caller's spelling.
                for (key, _) in props.iter() {
                    let name = key.as_str();
                    let (_, entry) = CELL_WRITE_TABLE.resolve(name).map_err(|err| {
                        err.with_format(FileFormat::Pptx)
                            .with_property_wire(name.to_owned())
                    })?;
                    if matches!(
                        entry.access,
                        Access::Set(
                            TextSetter::Direction
                                | TextSetter::LineSpacing
                                | TextSetter::SpaceBefore
                                | TextSetter::SpaceAfter
                                | TextSetter::BodyDirection
                                | TextSetter::Wrap
                                | TextSetter::Baseline
                                | TextSetter::TextOutline(_)
                                | TextSetter::Script(_)
                                | TextSetter::Border(_)
                        )
                    ) {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "set this cell property separately from replacement text",
                        )
                        .with_property_wire(name.to_owned()));
                    }
                }
            }
            let replacements = match operation {
                Operation::Set => REPLACEMENT_RULES,
                _ => &[],
            };
            for owner in replacements
                .iter()
                .chain(RULES)
                .filter(|o| o.kinds.contains(&kind))
            {
                for rule in owner.rules {
                    request.check(rule, &fields)?;
                }
            }
        }
        if matches!(operation, Operation::Add) {
            request.charge_insert(kind, &fields)?;
        } else {
            request.charge(kind, props, &fields)?;
        }
        request.check_limit(limits)?;
        Ok(request)
    }

    fn check(&mut self, rule: &Rule, fields: &[Field<'_>]) -> Result<()> {
        let at = |name: &str| fields.iter().position(|f| f.key.eq_ignore_ascii_case(name));
        let get = |name: &str| at(name).map(|i| &fields[i]);
        let conflict = |key: &'static str, code| {
            error(code, "conflicting PowerPoint property assignments").with_property_wire(key)
        };
        match *rule {
            Rule::Alone(key) if at(key).is_some() => {
                return Err(error(
                    Code::UnsupportedProperty,
                    "speaker notes must be set separately",
                )
                .with_property_wire(key));
            },
            Rule::Exclusive(keys) if keys.iter().filter(|k| at(k).is_some()).count() > 1 => {
                return Err(error(
                    Code::InvalidArgument,
                    "an equation takes one of latex, omml and mtef",
                ));
            },
            Rule::Covers(key, parts, code)
                if at(key).is_some() && parts.iter().any(|k| at(k).is_some()) =>
            {
                return Err(conflict(key, code));
            },
            Rule::Paint(key, other) => {
                if let (Some(a), Some(b)) = (get(key), get(other)) {
                    let clears = |field: &Field<'_>| {
                        field.with_text(|v| {
                            Ok(v.is_none_or(|s| s.trim().eq_ignore_ascii_case("none")))
                        })
                    };
                    if !clears(a)? && (other != "pattern" || !clears(b)?) {
                        return Err(conflict(key, Code::UnsupportedProperty));
                    }
                }
            },
            Rule::Same(key, parts) => {
                if let Some(all) = get(key) {
                    for part in parts.iter().filter_map(|k| get(k)) {
                        if !all.with_text(|lhs| part.with_text(|rhs| Ok(lhs == rhs)))? {
                            return Err(conflict(key, Code::InvalidValue));
                        }
                    }
                }
            },
            Rule::Compound(key, parts) => {
                if let Some(field) = get(key) {
                    field.with_text(|raw| {
                        for (_, part) in raw.unwrap_or_default().split(':').skip(1).zip(parts) {
                            if at(part).is_some() {
                                return Err(conflict(part, Code::InvalidValue));
                            }
                        }
                        Ok(())
                    })?;
                }
            },
            Rule::Requires(keys, key, required) => {
                if let Some(field) = get(key)
                    && keys
                        .iter()
                        .filter_map(|k| get(k))
                        .any(|p| !p.value.is_null())
                    && !companion(field, required)?
                {
                    return Err(conflict(key, Code::InvalidValue));
                }
            },
            Rule::Retain(key, dependent) => {
                if let (Some(a), Some(b)) = (at(key), at(dependent)) {
                    self.dependents.push((a, b));
                }
            },
            _ => {},
        }
        Ok(())
    }
    pub(super) fn retain_dependents(&self, unchanged: &mut [bool]) {
        for &(parent, child) in &self.dependents {
            if !unchanged[parent] {
                unchanged[child] = false;
            }
        }
    }
    fn add(&mut self, owner: Owner, bytes: usize) {
        let total = &mut self.charges[owner as usize];
        *total = total.saturating_add(bytes);
    }
    /// Reserve every retained part of the insertion before any owner
    /// starts staging. The picture reader uses the balance for decoded
    /// image bytes, including when the source is a file rather than a URI.
    fn charge_insert(&mut self, kind: Kind, fields: &[Field<'_>]) -> Result<()> {
        if matches!(
            kind,
            Kind::Shape
                | Kind::Connector
                | Kind::Picture
                | Kind::Table
                | Kind::Media
                | Kind::SmartArt
                | Kind::Chart
                | Kind::Placeholder
        ) {
            self.add(Owner::Frame, size_of::<[i64; 4]>());
        }
        let mut format = matches!(kind, Kind::Run | Kind::Paragraph);
        for field in fields {
            if kind == Kind::Equation {
                // Geometry is reserved by the slide owner. A supplied ProgID
                // is emitted in its canonical spelling, independently of case.
                match field.key {
                    "x" | "y" | "size" => {},
                    "progId" => self.add(
                        Owner::Frame,
                        super::super::equations::MATHTYPE_PROG_ID.len(),
                    ),
                    _ => self.add(Owner::Body, field.bytes()?),
                }
                continue;
            }
            if kind == Kind::Table && matches!(field.key, "rows" | "cols") {
                TABLE_WRITE_TABLE.resolve(field.key)?.1.prepare(
                    Operation::Add,
                    field.value,
                    |_, value| {
                        if let Some(crate::value::Scalar::Int(count)) = value {
                            self.add(Owner::Body, count.to_string().len());
                        }
                        Ok(())
                    },
                )?;
                continue;
            }
            let bytes = field.bytes()?;
            if matches!(
                kind,
                Kind::Chart | Kind::Table | Kind::Media | Kind::SmartArt | Kind::Placeholder
            ) {
                match field.key {
                    "x" | "y" | "width" | "height" => {},
                    "src" | "poster" if kind == Kind::Media => {},
                    "name" => self.add(Owner::Frame, bytes),
                    _ => self.add(Owner::Body, bytes),
                }
                continue;
            }
            match field.key {
                "src" if kind == Kind::Picture => {},
                "x" | "y" | "width" | "height" => {},
                "link" | "tooltip" => self.add(Owner::Hyperlink, bytes),
                "name" | "alt" => self.add(Owner::Frame, bytes),
                "from" | "to" if kind == Kind::Connector => self.add(Owner::Frame, bytes),
                "text" => self.add(Owner::Body, bytes),
                key => {
                    format = true;
                    if matches!(
                        key,
                        "font"
                            | "font.latin"
                            | "font.ea"
                            | "font.cs"
                            | "lang"
                            | "tabs"
                            | "adj"
                            | "gradient"
                            | "lineGradient"
                    ) {
                        self.add(Owner::Body, bytes);
                    }
                },
            }
        }
        if format {
            self.add(Owner::Body, text::FORMAT_BYTES);
        }
        Ok(())
    }

    fn charge(&mut self, kind: Kind, props: &Props<'_>, fields: &[Field<'_>]) -> Result<()> {
        let mut metadata_fields = Props::new();
        let mut frame = false;
        let mut body = false;
        let mut format = false;
        let mut geometry = false;
        for ((key, value), field) in props.iter().zip(fields) {
            let k = field.key;
            let bytes = field.bytes()?;
            if kind == Kind::Presentation && SETTINGS.lookup(k).is_some() {
                self.add(Owner::Body, bytes);
            } else if kind == Kind::Presentation
                && !ROOT_THEME
                    .iter()
                    .any(|(name, _)| name.eq_ignore_ascii_case(k))
            {
                metadata_fields.push(key.reborrow(), value.reborrow());
            } else if matches!(kind, Kind::Presentation | Kind::Theme) {
                self.add(Owner::Theme, bytes);
            } else if matches!(
                kind,
                Kind::Hyperlink
                    | Kind::Run
                    | Kind::Shape
                    | Kind::Placeholder
                    | Kind::Picture
                    | Kind::Group
            ) && matches!(k, "link" | "tooltip")
            {
                self.add(Owner::Hyperlink, bytes);
            } else if frame::owns(kind, k) {
                frame = true;
                if matches!(k, "name" | "alt" | "from" | "to") {
                    self.add(Owner::Frame, bytes);
                }
            } else if matches!(
                kind,
                Kind::Shape
                    | Kind::Placeholder
                    | Kind::Run
                    | Kind::LineBreak
                    | Kind::Paragraph
                    | Kind::Cell
            ) {
                body = true;
                match k {
                    "x" | "y" | "width" | "height" => geometry = true,
                    "text" => self.add(Owner::Body, bytes),
                    _ => {
                        format = true;
                        if matches!(
                            k,
                            "font"
                                | "font.latin"
                                | "font.ea"
                                | "font.cs"
                                | "lang"
                                | "tabs"
                                | "adj"
                                | "gradient"
                                | "lineGradient"
                        ) {
                            self.add(Owner::Body, bytes);
                        }
                        if kind == Kind::Cell
                            && let Some((_, entry)) = CELL_WRITE_TABLE.lookup(k)
                            && let Access::Set(TextSetter::Border(edge))
                            | Access::SetAndAdd(TextSetter::Border(edge)) = entry.access
                        {
                            self.add(
                                Owner::Body,
                                text::border_charge(super::super::borders::edges(edge).len()),
                            );
                        }
                    },
                }
            } else if kind == Kind::Table && k == "colWidths" {
                let n = field.with_text(|v| Ok(v.map_or(0, |v| v.split([',', ';']).count())))?;
                self.add(Owner::Body, n.saturating_mul(size_of::<i64>()));
            } else if kind == Kind::Picture && k == "src" {
                // The payload reader charges the decoded file against the balance.
            } else {
                self.add(Owner::Body, bytes);
            }
        }
        if !metadata_fields.is_empty() {
            let data = metadata::admit(&metadata_fields, FileFormat::Pptx)?;
            self.add(Owner::Body, data.retained_bytes());
        }
        if frame {
            self.add(Owner::Frame, frame::TARGET_BYTES);
        }
        if body {
            if matches!(kind, Kind::Shape | Kind::Placeholder) {
                self.add(Owner::Body, super::shape_charge(geometry));
            } else {
                format = true;
            }
            if format {
                self.add(Owner::Body, text::FORMAT_BYTES);
            }
        }
        Ok(())
    }

    pub(super) fn expand(&mut self, count: usize, limits: &SemanticLimits) -> Result<()> {
        bound(
            LimitKind::ExpandedTargets,
            count,
            limits.max_expanded_targets(),
        )?;
        for charge in &mut self.charges {
            *charge = charge.saturating_mul(count);
        }
        self.check_limit(limits)
    }
    pub(super) fn bytes(&self) -> usize {
        self.charges.iter().copied().fold(0, usize::saturating_add)
    }
    fn check_limit(&self, limits: &SemanticLimits) -> Result<()> {
        bound(
            LimitKind::StagedBytes,
            self.bytes(),
            limits.max_staged_bytes(),
        )
    }
    /// Each sub-writer can use its own reservation plus any unallocated
    /// space. It cannot spend the allowance of another writer.
    pub(in crate::format::pptx) fn limits(
        &self,
        owner: Owner,
        limits: &SemanticLimits,
    ) -> SemanticLimits {
        let other = self.bytes().saturating_sub(self.charges[owner as usize]);
        limits.with_staged_budget(limits.max_staged_bytes().saturating_sub(other))
    }
}
