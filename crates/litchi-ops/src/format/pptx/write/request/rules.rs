//! Which PPTX properties of one request replace, repeat or exclude each
//! other, by the kind of element they are set on.
use super::Kind;
use crate::Code;

pub(super) enum Rule {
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

pub(super) struct Rules {
    pub(super) kinds: &'static [Kind],
    pub(super) rules: &'static [Rule],
}

/// The fills that take the place of a picture.
const PAINTS: &[&str] = &["fill", "gradient", "pattern"];

// Existing text and click replacements retain the original companion
// keys. New shapes and runs have no producer markup to replace.
const TEXT_OR_CLICK: &[&str] = &["text", "link", "tooltip"];
const CLICK: &[&str] = &["link", "tooltip"];
pub(super) static PARAGRAPH_OVERRIDES: [&str; 8] = [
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
pub(super) const REPLACEMENT_RULES: &[Rules] = &[
    // A matching value is still an explicit override of the new preset.
    Rules {
        kinds: &[Kind::Chart],
        rules: &[
            Rule::Retain("preset", "legend"),
            Rule::Retain("preset", "legendFont"),
            Rule::Retain("preset", "axisFont"),
            Rule::Retain("preset", "gridlines"),
            Rule::Retain("preset", "title.color"),
            Rule::Retain("preset", "colors"),
            Rule::Retain("preset", "markerColor"),
            Rule::Retain("preset", "varyColors"),
            Rule::Retain("preset", "gradient"),
            Rule::Retain("preset", "chartFill"),
            Rule::Retain("preset", "plotFill"),
            Rule::Retain("preset", "minorGridlines"),
            Rule::Retain("preset", "axisLine"),
            Rule::Retain("preset", "catAxisLine"),
            Rule::Retain("preset", "valAxisLine"),
            Rule::Retain("preset", "majorTickMark"),
            Rule::Retain("preset", "minorTickMark"),
            Rule::Retain("preset", "tickLabelPos"),
            Rule::Retain("preset", "axisVisible"),
            Rule::Retain("preset", "catAxisVisible"),
            Rule::Retain("preset", "valAxisVisible"),
            Rule::Retain("preset", "title.size"),
            Rule::Retain("preset", "title.bold"),
            Rule::Retain("preset", "dataLabels"),
            Rule::Retain("preset", "labelPos"),
            Rule::Retain("preset", "labelfont"),
            Rule::Retain("preset", "labelFont.size"),
            Rule::Retain("preset", "labelFont.color"),
            Rule::Retain("preset", "chartborder"),
            Rule::Retain("preset", "plotborder"),
            Rule::Retain("preset", "roundedCorners"),
            Rule::Retain("preset", "gapWidth"),
        ],
    },
    Rules {
        kinds: &[Kind::Ole],
        rules: &[Rule::Retain("src", "progId")],
    },
    Rules {
        kinds: &[Kind::Table],
        rules: &[
            Rule::Covers("width", &["colWidths"], Code::InvalidArgument),
            Rule::Covers("height", &["rowHeight"], Code::InvalidArgument),
        ],
    },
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
            Rule::Covers("colspan", &["merge.right"], Code::InvalidArgument),
            Rule::Covers("rowspan", &["merge.down"], Code::InvalidArgument),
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

pub(super) const RULES: &[Rules] = &[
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
        // Replacing the content can resize an auto-fitting frame.
        rules: &[
            Rule::Exclusive(&["latex", "omml", "mtef"]),
            Rule::Retain("latex", "width"),
            Rule::Retain("latex", "height"),
            Rule::Retain("omml", "width"),
            Rule::Retain("omml", "height"),
            Rule::Retain("mtef", "width"),
            Rule::Retain("mtef", "height"),
        ],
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
