//! Generates the typed vocabulary (`src/vocab/{kinds,tokens,keys}.rs`) from
//! the public schema export, and fails when the checked-in files are stale.
//!
//! The schema export is built from the static spec tables, so the vocabulary
//! follows the same public source used by clients and schema consumers.
//!
//! Regenerate with `LITCHI_BLESS=1 cargo test -p litchi-ops --all-features
//! --test registry --test vocabulary` after a spec change. A new element kind must be in
//! `src/vocab/kinds.rs` before the spec table that names it compiles: add
//! its `Variant => "name",` line by hand, then bless, which rewrites the file
//! in its canonical form.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use litchi_core::FileFormat;
use serde_json::Value;

fn manifest() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
}

/// One property name across every format and element that declares it.
#[derive(Default, Clone)]
struct Property {
    /// Schema types (`bool`, `enum`, `font-size`, ...).
    types: BTreeSet<String>,
    /// Enumerated values, in first-seen order, deduplicated ASCII
    /// case-insensitively.
    tokens: Vec<String>,
    elements: BTreeSet<String>,
    formats: BTreeSet<String>,
    writable: bool,
}

impl Property {
    fn add_token(&mut self, token: &str) {
        if !self.tokens.iter().any(|t| t.eq_ignore_ascii_case(token)) {
            self.tokens.push(token.to_owned());
        }
    }
}

#[derive(Default)]
struct Kind {
    formats: BTreeSet<String>,
}

struct Registry {
    kinds: BTreeMap<String, Kind>,
    properties: BTreeMap<String, Property>,
    element_properties: BTreeMap<String, BTreeMap<String, Property>>,
    format_element_properties: BTreeMap<String, BTreeMap<String, BTreeMap<String, Property>>>,
}

fn read_registry() -> Registry {
    let mut kinds = BTreeMap::<String, Kind>::new();
    let mut properties = BTreeMap::<String, Property>::new();
    let mut element_properties = BTreeMap::<String, BTreeMap<String, Property>>::new();
    let mut format_element_properties =
        BTreeMap::<String, BTreeMap<String, BTreeMap<String, Property>>>::new();
    for format in enabled_formats() {
        let json: Value = serde_json::to_value(litchi_ops::schema(format)).unwrap();
        let format = json["format"].as_str().unwrap().to_owned();
        for element in json["elements"].as_array().unwrap() {
            let name = element["element"].as_str().unwrap().to_owned();
            kinds
                .entry(name.clone())
                .or_default()
                .formats
                .insert(format.clone());
            let Some(props) = element.get("properties").and_then(Value::as_object) else {
                continue;
            };
            for (key, spec) in props {
                let property = properties.entry(key.clone()).or_default();
                let ty = spec["type"].as_str().unwrap();
                property.types.insert(ty.to_owned());
                let write = spec["writeType"].as_str();
                if let Some(input) = write {
                    property.types.insert(input.to_owned());
                }
                if let Some(values) = spec.get("values").and_then(Value::as_array) {
                    for value in values {
                        property.add_token(value.as_str().unwrap());
                    }
                }
                property.elements.insert(name.clone());
                property.formats.insert(format.clone());
                let flag = |name: &str| spec.get(name).and_then(Value::as_bool) == Some(true);
                property.writable |= flag("set") || flag("add");

                let local = element_properties
                    .entry(name.clone())
                    .or_default()
                    .entry(key.clone())
                    .or_default();
                local.types.insert(ty.to_owned());
                if let Some(input) = write {
                    local.types.insert(input.to_owned());
                }
                if let Some(values) = spec.get("values").and_then(Value::as_array) {
                    for value in values {
                        local.add_token(value.as_str().unwrap());
                    }
                }
                local.elements.insert(name.clone());
                local.formats.insert(format.clone());
                local.writable |= flag("set") || flag("add");

                let format_local = format_element_properties
                    .entry(format.clone())
                    .or_default()
                    .entry(name.clone())
                    .or_default()
                    .entry(key.clone())
                    .or_default();
                format_local.types.insert(ty.to_owned());
                if let Some(input) = write {
                    format_local.types.insert(input.to_owned());
                }
                if let Some(values) = spec.get("values").and_then(Value::as_array) {
                    for value in values {
                        format_local.add_token(value.as_str().unwrap());
                    }
                }
                format_local.elements.insert(name.clone());
                format_local.formats.insert(format.clone());
                format_local.writable |= flag("set") || flag("add");
            }
        }
    }
    // Binary formats contribute subsets before the corresponding XML
    // formats. Preserve the published token order and shared enum types.
    for (format, keys) in [
        ("pptx", ["autoFit", "slideSize"]),
        ("docx", ["valign", "textDirection"]),
    ] {
        let Some(elements) = format_element_properties.get(format) else {
            continue;
        };
        for name in keys {
            if let Some(domain) = elements.values().find_map(|props| props.get(name)) {
                let property = properties.get_mut(name).expect("registered property");
                property.tokens.sort_by_key(|t| {
                    domain
                        .tokens
                        .iter()
                        .position(|v| v == t)
                        .unwrap_or(usize::MAX)
                });
            }
        }
    }
    // Preserve the original DOC prefix of the public underline enum.
    if let Some(property) = properties.get_mut("underline") {
        let prefix = [
            "none",
            "single",
            "double",
            "dotted",
            "dash",
            "wave",
            "thick",
            "words",
            "dotDash",
            "dotDotDash",
        ];
        property
            .tokens
            .sort_by_key(|t| prefix.iter().position(|s| s == t).unwrap_or(usize::MAX));
    }
    for (name, formats) in NODE_TYPES {
        let kind = kinds.entry((*name).to_owned()).or_default();
        kind.formats
            .extend(formats.iter().map(|format| (*format).to_owned()));
    }
    Registry {
        kinds,
        properties,
        element_properties,
        format_element_properties,
    }
}

/// Every format whose registry can contribute to the public vocabulary.
/// Disabled formats are omitted because `schema` intentionally exports an
/// empty pending schema for them.
fn enabled_formats() -> impl Iterator<Item = FileFormat> {
    [
        (FileFormat::Doc, cfg!(feature = "doc")),
        (FileFormat::Docx, cfg!(feature = "docx")),
        (FileFormat::Ppt, cfg!(feature = "ppt")),
        (FileFormat::Pptx, cfg!(feature = "pptx")),
        (FileFormat::Rtf, cfg!(feature = "rtf")),
        (FileFormat::Odt, cfg!(feature = "odt")),
        (FileFormat::Xls, cfg!(feature = "xls")),
        (FileFormat::Xlsb, cfg!(feature = "xlsb")),
        (FileFormat::Xlsx, cfg!(feature = "xlsx")),
        (FileFormat::Ods, cfg!(feature = "ods")),
        (FileFormat::Odp, cfg!(feature = "odp")),
        (FileFormat::Oth, cfg!(feature = "oth")),
        (FileFormat::Odm, cfg!(feature = "odm")),
        (FileFormat::Odg, cfg!(feature = "odg")),
        (FileFormat::Odc, cfg!(feature = "odc")),
        (FileFormat::Odi, cfg!(feature = "odi")),
        (FileFormat::Odb, cfg!(feature = "odb")),
        (FileFormat::Odf, cfg!(feature = "odf-formula")),
        (FileFormat::Pages, cfg!(feature = "pages")),
        (FileFormat::Keynote, cfg!(feature = "keynote")),
        (FileFormat::Numbers, cfg!(feature = "numbers")),
    ]
    .into_iter()
    .filter_map(|(format, enabled)| enabled.then_some(format))
}

/// Node types the presentation views write that are not element specs of
/// their own: a title placeholder is a `shape` element whose `type` is
/// `title` (OfficeCLI's presentation node builders).
const NODE_TYPES: &[(&str, &[&str])] = &[("title", &["odp", "ppt", "pptx"])];

/// `abstractNum` -> `AbstractNum`, `as-char` -> `AsChar`.
fn camel(text: &str) -> String {
    let mut out = String::new();
    let mut upper = true;
    for c in text.chars() {
        if c.is_ascii_alphanumeric() {
            if upper {
                out.push(c.to_ascii_uppercase());
            } else {
                out.push(c);
            }
            upper = false;
        } else {
            upper = true;
        }
    }
    out
}

/// `asciiTheme` -> `ASCII_THEME`, `hAnsi` -> `H_ANSI`, `level0` -> `LEVEL0`.
fn screaming(text: &str) -> String {
    let mut out = String::new();
    let mut previous_lower = false;
    for c in text.chars() {
        if c.is_ascii_uppercase() && previous_lower {
            out.push('_');
        }
        out.push(c.to_ascii_uppercase());
        previous_lower = c.is_ascii_lowercase() || c.is_ascii_digit();
    }
    if out.starts_with(|c: char| c.is_ascii_digit()) {
        out.insert_str(0, "LEVEL_");
    }
    out
}

/// `basedOn` -> `based_on`.
fn snake(text: &str) -> String {
    screaming(text).to_ascii_lowercase()
}

/// Element kind variant names that read better than their camel-cased type.
const KIND_NAMES: &[(&str, &str)] = &[
    ("autofilter", "AutoFilter"),
    ("colbreak", "ColBreak"),
    ("detectedtable", "DetectedTable"),
    ("formfield", "FormField"),
    ("linebreak", "LineBreak"),
    ("namedrange", "NamedRange"),
    ("pivottable", "PivotTable"),
    ("rowbreak", "RowBreak"),
    ("smartart", "SmartArt"),
    ("textbox", "TextBox"),
];

fn kind_variant(name: &str) -> String {
    KIND_NAMES
        .iter()
        .find(|(wire, _)| *wire == name)
        .map_or_else(|| camel(name), |(_, variant)| (*variant).to_owned())
}

/// Token variant names for spellings that do not start with a letter.
const TOKEN_NAMES: &[(&str, &str)] = &[("16:10", "Ratio16x10"), ("35mm", "Film35mm")];

fn token_variant(token: &str) -> String {
    TOKEN_NAMES
        .iter()
        .find(|(wire, _)| *wire == token)
        .map_or_else(|| camel(token), |(_, variant)| (*variant).to_owned())
}

/// Token enum names chosen by hand where the property name alone says too
/// little, keyed by a property that uses the enum.
const ENUM_NAMES: &[(&str, &str)] = &[
    ("font.asciiTheme", "ThemeFont"),
    ("framePr.hAnchor", "FrameAnchor"),
    ("framePr.wrap", "FrameWrap"),
    ("border.left", "BorderStyle"),
    ("lineRule", "LineRule"),
    ("hmerge", "MergeState"),
    ("mode", "Mode"),
    ("calc.mode", "CalcMode"),
    ("docGrid.type", "GridType"),
    ("revision.type", "RevisionType"),
    ("footnotePr.numFmt", "NoteNumFmt"),
    ("numFmt", "NumFmt"),
    ("footnotePr.numRestart", "NoteNumRestart"),
    ("endnotePr.pos", "EndnotePosition"),
    ("footnotePr.pos", "FootnotePosition"),
];

const HEADER: &str = "// @generated by `tests/vocabulary.rs` from `tests/golden/registry`.\n\
// Do not edit by hand; regenerate with `LITCHI_BLESS=1`.\n\n";

fn render_kinds(registry: &Registry) -> String {
    let mut out = String::from(HEADER);
    out.push_str("element_kinds! {\n");
    for (name, kind) in &registry.kinds {
        let formats: Vec<&str> = kind.formats.iter().map(String::as_str).collect();
        writeln!(
            out,
            "    /// The `{name}` element ({}).",
            formats.join(", ")
        )
        .unwrap();
        writeln!(out, "    {} => \"{name}\",", kind_variant(name)).unwrap();
    }
    out.push_str("}\n");
    out
}

/// A Rust module spelling that remains usable for wire names which are
/// reserved words.
fn module_name(text: &str) -> String {
    let name = snake(text);
    if matches!(
        name.as_str(),
        "as" | "break"
            | "const"
            | "continue"
            | "crate"
            | "else"
            | "enum"
            | "extern"
            | "false"
            | "fn"
            | "for"
            | "if"
            | "impl"
            | "in"
            | "let"
            | "loop"
            | "match"
            | "mod"
            | "move"
            | "mut"
            | "pub"
            | "ref"
            | "return"
            | "self"
            | "Self"
            | "static"
            | "struct"
            | "super"
            | "trait"
            | "true"
            | "type"
            | "unsafe"
            | "use"
            | "where"
            | "while"
            | "async"
            | "await"
            | "dyn"
            | "abstract"
            | "become"
            | "box"
            | "do"
            | "final"
            | "macro"
            | "override"
            | "priv"
            | "typeof"
            | "unsized"
            | "virtual"
            | "yield"
            | "try"
            | "union"
    ) {
        format!("{name}_")
    } else {
        name
    }
}

/// What a property's typed key carries.
enum KeyType {
    Plain(&'static str),
    Tokens(String),
}

impl KeyType {
    fn rust(&self) -> String {
        match self {
            Self::Plain(ty) => (*ty).to_owned(),
            Self::Tokens(name) => format!("tokens::{name}"),
        }
    }
}

fn base(ty: &str) -> &str {
    match ty {
        "font-size" => "length",
        other => other,
    }
}

/// The resolution rule for a property name's value type: one schema type
/// maps to its Rust type; integers and numbers widen to `f64`; scalars and
/// strings stay scalars; a type that is free text elsewhere becomes
/// `OrText`; every other mixture is `AnyValue`.
fn key_type(name: &str, property: &Property, enum_name: Option<&String>) -> KeyType {
    if name == "arrayformula"
        && property.types.contains("bool")
        && property.types.contains("string")
    {
        return KeyType::Plain("FormulaFlag");
    }
    // Keep the shared padding and exact-height keys source compatible.
    // RTF uses integer table padding and a length for exact row height.
    // Slicer row heights and worksheet tab positions use integers.
    // Keep the shared length keys.
    if matches!(name, "padding" | "rowHeight" | "position") && property.types.contains("length") {
        return KeyType::Plain("Length");
    }
    // The shared effective strike key was published for presentation text.
    // Word styles have their own boolean key.
    if matches!(name, "height.exact" | "effective.strike") && property.types.contains("string") {
        return KeyType::Plain("Text");
    }
    // Binary PowerPoint published integer image adjustments. Fractional
    // PPTX inputs are available through the format-qualified picture keys.
    if matches!(name, "brightness" | "contrast") && property.types.contains("int") {
        return KeyType::Plain("i64");
    }
    // Keep the published text key when a numeric picture opacity joins
    // formats that still accept free text. The format-scoped key is numeric.
    // DOC and RTF published free-text page formats before DOCX added
    // a closed vocabulary. Keep the shared key source-compatible.
    // DOCX row heights were published as text. ODF also has a length key.
    if matches!(name, "pageNumFmt" | "opacity" | "autoFilter" | "format")
        && property.types.contains("string")
    {
        return KeyType::Plain("Text");
    }
    let types: BTreeSet<&str> = property.types.iter().map(|t| base(t)).collect();
    let mut types: Vec<&str> = types.into_iter().collect();
    let or_text = types.len() > 1 && types.contains(&"string") && !types.contains(&"scalar");
    if or_text {
        types.retain(|ty| *ty != "string");
    }
    let plain = |ty: &'static str| KeyType::Plain(ty);
    match types.as_slice() {
        ["bool"] => plain("bool"),
        ["int"] => plain("i64"),
        ["number"] | ["int", "number"] => plain("f64"),
        ["string"] => KeyType::Plain("Text"),
        ["scalar"] | ["scalar", "string"] => KeyType::Plain("AnyScalar"),
        ["list"] => plain("List"),
        ["length"] => plain("Length"),
        ["color"] => plain("Color"),
        ["bool", "enum"] => KeyType::Tokens(enum_name.unwrap().clone()),
        ["enum"] if or_text => KeyType::Tokens(enum_name.unwrap().clone()),
        ["enum"] => KeyType::Tokens(enum_name.unwrap().clone()),
        _ => KeyType::Plain("AnyValue"),
    }
}

fn scoped_key_type(
    element: &str,
    name: &str,
    property: &Property,
    enum_name: Option<&String>,
) -> KeyType {
    // Worksheet attachment positions count cells. The existing OLE keys
    // for word processors and presentations continue to take lengths.
    if element == "ole"
        && matches!(name, "x" | "y" | "width" | "height")
        && property.types.contains("length")
    {
        return KeyType::Plain("Length");
    }
    // Keep the published integer key while the wire format accepts fractions.
    if (element, name) == ("watermark", "rotation") {
        return KeyType::Plain("i64");
    }
    // Watermark colors were exposed as text before they became writable.
    if (element, name) == ("watermark", "color") {
        return KeyType::Plain("Text");
    }
    // The published run key takes a color. The format-qualified keys
    // also accept a shading pattern and two colors as text.
    if (element, name) == ("run", "shading") && property.formats.len() > 1 {
        return KeyType::Plain("Color");
    }
    // The shared keys accept DOCX text. RTF has integer indent and list keys.
    if matches!(
        (element, name),
        ("table", "indent") | ("style", "numId" | "numLevel")
    ) && property.types.contains("string")
    {
        return KeyType::Plain("Text");
    }
    // Keep the shared picture anchor key textual for spreadsheet drawings.
    // DOCX has its own boolean anchor flag.
    if (element, name) == ("picture", "anchor") && property.types.contains("string") {
        return KeyType::Plain("Text");
    }
    // Keep the published free-text keys for DOC form fields and DOCX tables.
    if matches!((element, name), ("formfield", "type") | ("table", "indent"))
        && property.types.contains("string")
    {
        return KeyType::Plain("Text");
    }
    // Keep existing text keys for spreadsheet and binary PowerPoint
    // drawings. The narrower PPTX types are exported under keys::pptx.
    if matches!(
        (element, name),
        ("shape" | "placeholder", "valign") | ("tc", "spaceBefore" | "spaceAfter")
    ) && property.types.contains("string")
    {
        return KeyType::Plain("Text");
    }
    // The style highlight key takes Word's named colors. ODF exposes RGB
    // through its format-qualified keys.
    if (element, name) == ("style", "highlight") && property.types.contains("enum") {
        return KeyType::Tokens(enum_name.unwrap().clone());
    }
    let terminal = name.rsplit('.').next().unwrap_or(name);
    if (matches!(terminal, "x" | "y" | "width" | "height")
        && matches!(
            element,
            "shape"
                | "picture"
                | "placeholder"
                | "connector"
                | "textbox"
                | "image"
                | "group"
                | "equation"
                | "media"
        ))
        || (name.starts_with("padding.") && matches!(element, "cell" | "table" | "tc"))
    {
        return KeyType::Plain("Length");
    }
    key_type(name, property, enum_name)
}

fn scoped_rust_type(element: &str, key_type: KeyType) -> String {
    match key_type {
        KeyType::Tokens(name) => format!("tokens::{}::{name}", module_name(element)),
        other => other.rust(),
    }
}

fn has_tokens(property: &Property) -> bool {
    property.types.contains("enum")
}

/// Token enums: one per distinct token list, named after the properties that
/// use it.
fn token_enums(registry: &Registry) -> (BTreeMap<String, Vec<String>>, BTreeMap<String, String>) {
    let mut by_tokens = BTreeMap::<Vec<String>, Vec<String>>::new();
    for (name, property) in &registry.properties {
        if has_tokens(property) {
            // Paragraph marks use the public run enums. The DOCX registry
            // still restricts the spelling to its supported subset.
            let tokens = match name.strip_prefix("markRPr.") {
                Some(key @ ("highlight" | "underline")) => {
                    let shared = &registry.properties[key].tokens;
                    assert!(property.tokens.iter().all(|t| shared.contains(t)), "{name}");
                    shared
                },
                _ => &property.tokens,
            };
            by_tokens
                .entry(tokens.clone())
                .or_default()
                .push(name.clone());
        }
    }
    let mut enums = BTreeMap::<String, Vec<String>>::new();
    let mut property_enum = BTreeMap::<String, String>::new();
    // Name the most shared lists first, so they get the plain names.
    let mut groups: Vec<(Vec<String>, Vec<String>)> = by_tokens.into_iter().collect();
    groups.sort_by(|a, b| b.1.len().cmp(&a.1.len()).then_with(|| a.1.cmp(&b.1)));
    for (tokens, users) in groups {
        let chosen = users
            .iter()
            .find_map(|user| {
                ENUM_NAMES
                    .iter()
                    .find(|(key, _)| key == user)
                    .map(|(_, name)| (*name).to_owned())
            })
            .unwrap_or_else(|| {
                let mut counts = BTreeMap::<String, usize>::new();
                for user in &users {
                    *counts
                        .entry(camel(user.rsplit('.').next().unwrap()))
                        .or_default() += 1;
                }
                let mut candidates: Vec<(String, usize)> = counts.into_iter().collect();
                candidates.sort_by(|a, b| {
                    b.1.cmp(&a.1)
                        .then_with(|| a.0.len().cmp(&b.0.len()))
                        .then_with(|| a.0.cmp(&b.0))
                });
                candidates[0].0.clone()
            });
        let mut name = chosen.clone();
        if enums.contains_key(&name) {
            // Qualify with the namespace or first element of a user.
            let user = &users[0];
            let qualifier = match user.rsplit_once('.') {
                Some((namespace, _)) => camel(namespace),
                None => camel(registry.properties[user].elements.first().unwrap()),
            };
            name = format!("{qualifier}{chosen}");
            let mut counter = 2;
            while enums.contains_key(&name) {
                name = format!("{qualifier}{chosen}{counter}");
                counter += 1;
            }
        }
        for user in &users {
            property_enum.insert(user.clone(), name.clone());
        }
        enums.insert(name, tokens);
    }
    (enums, property_enum)
}

fn render_tokens(registry: &Registry, enums: &BTreeMap<String, Vec<String>>) -> String {
    let mut users = BTreeMap::<&str, Vec<&str>>::new();
    let (_, property_enum) = token_enums(registry);
    for (property, name) in &property_enum {
        users.entry(name).or_default().push(property);
    }
    let mut out = String::from(HEADER);
    for (name, tokens) in enums {
        let list: Vec<String> = users[name.as_str()]
            .iter()
            .map(|user| format!("`{user}`"))
            .collect();
        out.push_str("token_enum! {\n");
        writeln!(out, "    /// The values of {}.", list.join(", ")).unwrap();
        writeln!(out, "    {name} {{").unwrap();
        for token in tokens {
            writeln!(out, "        /// `{token}`").unwrap();
            writeln!(out, "        {} => \"{token}\",", token_variant(token)).unwrap();
        }
        out.push_str("    }\n}\n");
    }
    // Keep the shared enum declarations available through the element that
    // declares them. This makes a property such as `type` unambiguous when
    // its token vocabulary differs between elements while preserving one
    // wire spelling per declaration.
    for (element, properties) in &registry.element_properties {
        let mut scoped = BTreeSet::new();
        for (property, declaration) in properties {
            if !has_tokens(declaration) {
                continue;
            }
            if let Some(name) = property_enum.get(property) {
                scoped.insert(name);
            }
        }
        if scoped.is_empty() {
            continue;
        }
        writeln!(out, "\npub mod {} {{", module_name(element)).unwrap();
        for name in scoped {
            writeln!(out, "    pub use super::{name};").unwrap();
        }
        out.push_str("}\n");
    }
    out
}

/// A namespace of keys: its own items, then its child namespaces.
#[derive(Default)]
struct Namespace {
    items: Vec<String>,
    children: BTreeMap<String, Namespace>,
    item_names: BTreeSet<String>,
}

impl Namespace {
    fn push_item(&mut self, name: String, item: String) {
        if self.item_names.insert(name) {
            self.items.push(item);
        }
    }

    fn render(&self, out: &mut String, path: &str, indent: usize) {
        let pad = "    ".repeat(indent);
        for item in &self.items {
            out.push('\n');
            for line in item.lines() {
                writeln!(out, "{pad}{line}").unwrap();
            }
        }
        for (name, child) in &self.children {
            let full = if path.is_empty() {
                name.clone()
            } else {
                format!("{path}.{name}")
            };
            writeln!(out, "\n{pad}/// The `{full}.*` properties.").unwrap();
            writeln!(out, "{pad}pub mod {} {{", module_name(name)).unwrap();
            writeln!(out, "{pad}    use super::*;").unwrap();
            child.render(out, &full, indent + 1);
            writeln!(out, "{pad}}}").unwrap();
        }
    }
}

fn scoped_ident(element: &str, name: &str) -> String {
    let last = name.rsplit('.').next().unwrap();
    // KERN already selects markRPr.kern. The bare key seeds the initial run.
    if (element, name) == ("paragraph", "kern") {
        return "RUN_KERN".to_owned();
    }
    // paragraph::RTL already selects the paragraph mark's character direction.
    if element == "paragraph" && name == "rtl" {
        return "LAYOUT_RTL".to_owned();
    }
    // Style sides already name pbdr.*. Keep those keys and distinguish
    // paragraph padding from the corresponding border.
    if (element == "style" && name.starts_with("border."))
        || (matches!(element, "paragraph" | "heading" | "style") && name.starts_with("padding."))
    {
        return name.split('.').map(screaming).collect::<Vec<_>>().join("_");
    }
    // row::TYPE already denotes a Word revision.
    if (element, name) == ("row", "type") {
        return "CELL_TYPE".to_owned();
    }
    // sheet::SORT already controls protection.sort.
    if (element, name) == ("sheet", "sort") {
        return "ROW_SORT".to_owned();
    }
    // Cell padding already publishes TOP, LEFT, BOTTOM and RIGHT.
    if element == "tc" && (name.starts_with("border.") || name.starts_with("merge.")) {
        name.split('.').map(screaming).collect::<Vec<_>>().join("_")
    } else if element == "cell" && matches!(name, "bold" | "italic" | "size" | "color") {
        // Spreadsheet BOLD, ITALIC and SIZE name font.*. COLOR names border.all.color.
        format!("TEXT_{}", screaming(last))
    } else if element == "paragraph" && name == "rtl" {
        // Paragraph RTL already denotes markRPr.rtl. The bare key seeds the initial run.
        "RUN_RTL".to_owned()
    } else if element == "cell" && name.starts_with("padding.") {
        format!("PADDING_{}", screaming(last))
    } else if element == "chart"
        && let Some((group @ ("title" | "labelFont" | "view3d"), _)) = name.split_once('.')
    {
        // COLOR and OVERLAY already mean series1.color and legend.overlay.
        format!("{}_{}", screaming(group), screaming(last))
    } else if (element, name) == ("style", "font.latin") {
        // LATIN already selects lang.latin.
        "FONT_LATIN".to_owned()
    } else if matches!(
        element,
        "shape" | "placeholder" | "run" | "paragraph" | "style"
    ) && name.starts_with("effective.")
    {
        // Preserve the writable font keys and distinguish every source pointer.
        let field = name.trim_end_matches(".src").rsplit('.').next().unwrap();
        let suffix = if last == "src" { "_SRC" } else { "" };
        format!("EFFECTIVE_{}{suffix}", screaming(field))
    } else if element == "section" && name.contains('.') && !name.starts_with("columns.")
        || element == "document"
            && (name.starts_with("footnotePr.") || name.starts_with("endnotePr."))
    {
        // Keep note classes, page sides and story references distinct
        // when several paths end in the same key.
        name.split('.').map(screaming).collect::<Vec<_>>().join("_")
    } else {
        screaming(last)
    }
}

// The shared cell constants already name font.bold, font.italic, font.size
// and border.all.color. Keep the bare Word spellings format-qualified.
fn cell_shortcut(element: &str, name: &str) -> bool {
    element == "cell" && matches!(name, "bold" | "italic" | "size" | "color")
}

fn render_keys(registry: &Registry) -> String {
    let (_, property_enum) = token_enums(registry);
    let mut root = Namespace::default();
    for (name, property) in &registry.properties {
        // The original flat chart keys accept style text. Axis and sheet gridlines
        // have their own boolean key in the scoped vocabulary.
        let flat_type = if matches!(name.as_str(), "minorGridlines" | "gridlines") {
            KeyType::Plain("Text")
        } else {
            key_type(name, property, property_enum.get(name))
        };
        // The paragraph's initial run already owns HIGHLIGHT and UNDERLINE
        // in the element namespace. Keep the mark keys in their own namespace.
        if matches!(
            flat_type,
            KeyType::Plain("AnyValue") | KeyType::Plain("AnyScalar")
        ) || (matches!(flat_type, KeyType::Tokens(_))
            && !matches!(name.as_str(), "markRPr.highlight" | "markRPr.underline"))
        {
            continue;
        }
        let ty = flat_type.rust();
        let mut segments: Vec<&str> = name.split('.').collect();
        let last = segments.pop().unwrap();
        let types: Vec<&str> = property.types.iter().map(String::as_str).collect();
        let elements: Vec<&str> = property.elements.iter().map(String::as_str).collect();
        let formats: Vec<&str> = property.formats.iter().map(String::as_str).collect();
        let mut item = String::new();
        writeln!(
            item,
            "/// `{name}` ({}{}): {} in {}.",
            types.join(" | "),
            if property.writable { "" } else { ", read only" },
            elements.join(", "),
            formats.join(", ")
        )
        .unwrap();
        if ty == "AnyValue"
            && let Some(tokens) = property_enum.get(name)
        {
            writeln!(item, "/// Its enumerated values are [`tokens::{tokens}`].").unwrap();
        }
        // A dotted property may share a module with an element, e.g.
        // theme.name and the theme element's name. Reserve the element's
        // identifiers before assigning any flat keys to this module.
        let mut ident = screaming(last);
        if let [element] = segments.as_slice()
            && let Some(properties) = registry.element_properties.get(*element)
        {
            let reserved = |id: &str| {
                properties
                    .keys()
                    .any(|key| key != name && scoped_ident(element, key) == id)
            };
            if reserved(&ident) {
                ident = format!("{}_{ident}", screaming(element));
                assert!(!reserved(&ident), "ambiguous key identifier for {name}");
            }
        }
        writeln!(
            item,
            "pub const {ident}: PropKey<{ty}> = PropKey::new(\"{name}\");",
        )
        .unwrap();
        let mut namespace = &mut root;
        for segment in segments {
            namespace = namespace.children.entry(segment.to_owned()).or_default();
        }
        assert!(
            !namespace.item_names.contains(&ident),
            "duplicate flat key identifier for {name}"
        );
        namespace.push_item(ident, item);
    }

    // Element-scoped keys retain the local schema type when a property has
    // different meanings in different elements. Dotted wire names are
    // flattened inside the element namespace, so `workbook.date1904` is
    // addressed as `keys::workbook::DATE1904`.
    for (element, properties) in &registry.element_properties {
        let namespace = root.children.entry(element.clone()).or_default();
        let mut scoped_properties: Vec<_> = properties.iter().collect();
        scoped_properties.sort_by(|(left, _), (right, _)| {
            left.contains('.')
                .cmp(&right.contains('.'))
                .then_with(|| left.cmp(right))
        });
        for (name, property) in scoped_properties {
            // keys::LOCKED already names the write-only spelling. Preserve
            // keys::cell::LOCKED for reading and writing protection.locked.
            // Numbered point keys already live in keys::point1 and its peers.
            // Keep keys::chart::COLOR bound to series1.color.
            if (element == "cell" && name == "locked")
                || cell_shortcut(element, name)
                || (element == "chart" && name.starts_with("point"))
            {
                continue;
            }
            let ty = scoped_rust_type(
                element,
                scoped_key_type(element, name, property, property_enum.get(name)),
            );
            let ident = scoped_ident(element, name);
            let types: Vec<&str> = property.types.iter().map(String::as_str).collect();
            let formats: Vec<&str> = property.formats.iter().map(String::as_str).collect();
            let mut item = String::new();
            writeln!(
                item,
                "/// `{name}` ({}{}), scoped to the `{element}` element.",
                types.join(" | "),
                if property.writable { "" } else { ", read only" },
            )
            .unwrap();
            writeln!(item, "/// Declared by {}.", formats.join(", ")).unwrap();
            writeln!(
                item,
                "pub const {}: PropKey<{ty}> = PropKey::new(\"{name}\");",
                ident
            )
            .unwrap();
            namespace.push_item(ident, item);
        }
    }
    let mut out = String::from(HEADER);
    out.push_str("use super::*;\n");
    root.render(&mut out, "", 0);
    // A format-qualified key is emitted when one format's semantic domain
    // differs from the merged element domain. This keeps ODP's boolean
    // underline and XLSX's cell-count chart geometry typed without weakening
    // the shared element key.
    for (format, elements) in &registry.format_element_properties {
        let mut rendered_format = false;
        let mut format_text = String::new();
        for (element, properties) in elements {
            let Some(merged) = registry.element_properties.get(element) else {
                continue;
            };
            let mut items = Vec::new();
            for (name, property) in properties {
                let Some(merged_property) = merged.get(name) else {
                    continue;
                };
                let merged_type = scoped_rust_type(
                    element,
                    scoped_key_type(element, name, merged_property, property_enum.get(name)),
                );
                let format_type = if format == "xls" && element == "cell" && name == "arrayformula"
                {
                    // Keep the published boolean read key. The shared cell key accepts expressions.
                    "bool".to_owned()
                } else if format == "odp" && name == "underline" {
                    "tokens::Underline".to_owned()
                } else if format == "odp" && element == "connector" && name == "shape" {
                    // ODP published this key as text before preset validation.
                    "Text".to_owned()
                } else {
                    scoped_rust_type(
                        element,
                        scoped_key_type(element, name, property, property_enum.get(name)),
                    )
                };
                if merged_type == format_type
                    && !(format == "odp" && name == "underline")
                    && !cell_shortcut(element, name)
                {
                    continue;
                }
                let last = name.rsplit('.').next().unwrap();
                items.push((name, property, format_type, screaming(last)));
            }
            if items.is_empty() {
                continue;
            }
            if !rendered_format {
                writeln!(format_text, "\npub mod {} {{", module_name(format)).unwrap();
                rendered_format = true;
            }
            writeln!(format_text, "    pub mod {} {{", module_name(element)).unwrap();
            writeln!(format_text, "        use super::super::*;").unwrap();
            for (name, property, format_type, constant) in items {
                writeln!(
                    format_text,
                    "        /// `{name}` in `{format}`'s `{element}` element.",
                )
                .unwrap();
                writeln!(
                    format_text,
                    "        /// Declared by the format-qualified schema domain.",
                )
                .unwrap();
                writeln!(
                    format_text,
                    "        pub const {constant}: PropKey<{format_type}> = PropKey::new(\"{name}\");",
                )
                .unwrap();
                let _ = property;
            }
            format_text.push_str("    }\n");
        }
        if rendered_format {
            format_text.push_str("}\n");
            out.push_str(&format_text);
        }
    }
    out
}

fn check(path: &Path, actual: &str) {
    if std::env::var_os("LITCHI_BLESS").is_some() {
        std::fs::write(path, actual).unwrap();
    }
    let expected = std::fs::read_to_string(path).unwrap_or_default();
    assert!(
        expected == actual,
        "{} is stale; regenerate with LITCHI_BLESS=1",
        path.display()
    );
}

#[test]
fn vocabulary_is_generated_from_the_schema_export() {
    let registry = read_registry();
    let (enums, _) = token_enums(&registry);
    let dir = manifest().join("src/vocab");
    check(&dir.join("kinds.rs"), &render_kinds(&registry));
    check(&dir.join("tokens.rs"), &render_tokens(&registry, &enums));
    check(&dir.join("keys.rs"), &render_keys(&registry));
}

#[test]
fn dynamic_keys_are_explicitly_accounted_for() {
    let registry = read_registry();
    let (_, property_enum) = token_enums(&registry);
    let allowed = [
        "cachedValue",
        "col",
        "height",
        "highlight",
        "hyperlink",
        "indent",
        "lineWidth",
        "merge",
        "outline",
        "padding.bottom",
        "padding.left",
        "padding.right",
        "padding.top",
        "value",
        "width",
        "x",
        "y",
    ];
    for (name, property) in &registry.properties {
        let dynamic = matches!(
            key_type(name, property, property_enum.get(name)),
            KeyType::Plain("AnyValue") | KeyType::Plain("AnyScalar")
        );
        if dynamic {
            assert!(
                allowed.contains(&name.as_str()),
                "unaccounted dynamic property {name}"
            );
        }
    }
    for (element, properties) in &registry.element_properties {
        for (name, property) in properties {
            let dynamic = matches!(
                scoped_key_type(element, name, property, property_enum.get(name)),
                KeyType::Plain("AnyValue") | KeyType::Plain("AnyScalar")
            );
            if dynamic {
                assert!(
                    allowed.contains(&name.as_str()),
                    "unaccounted dynamic scoped property {element}.{name}"
                );
            }
        }
    }
    for (format, elements) in &registry.format_element_properties {
        for (element, properties) in elements {
            for (name, property) in properties {
                let dynamic = matches!(
                    scoped_key_type(element, name, property, property_enum.get(name)),
                    KeyType::Plain("AnyValue") | KeyType::Plain("AnyScalar")
                );
                if dynamic {
                    assert!(
                        allowed.contains(&name.as_str()),
                        "unaccounted dynamic {format}-qualified property {element}.{name}"
                    );
                }
            }
        }
    }
}

/// The top-level `lineWidth` key published before the name became mixed
/// still compiles, with its chart number type.
#[test]
#[allow(deprecated, reason = "the deprecated key must keep compiling")]
fn the_deprecated_line_width_key_keeps_its_type() {
    let key: litchi_ops::PropKey<f64> = litchi_ops::keys::LINE_WIDTH;
    assert_eq!(key.name(), "lineWidth");
    assert_eq!(
        litchi_ops::keys::chart::LINE_WIDTH.name(),
        litchi_ops::keys::LINE_WIDTH.name()
    );
}

#[test]
fn chart_color_keeps_its_series_target() {
    assert_eq!(litchi_ops::keys::chart::COLOR.name(), "series1.color");
    assert_eq!(litchi_ops::keys::point1::COLOR.name(), "point1.color");
}

#[test]
fn cell_lock_keys_keep_their_wire_names() {
    assert_eq!(litchi_ops::keys::LOCKED.name(), "locked");
    assert_eq!(litchi_ops::keys::cell::LOCKED.name(), "protection.locked");
}

#[test]
fn word_cell_shortcuts_keep_existing_cell_wire_names() {
    use litchi_ops::keys::{cell, docx::cell as word};

    assert_eq!(cell::BOLD.name(), "font.bold");
    assert_eq!(cell::ITALIC.name(), "font.italic");
    assert_eq!(cell::SIZE.name(), "font.size");
    assert_eq!(cell::COLOR.name(), "border.all.color");
    assert_eq!(word::BOLD.name(), "bold");
    assert_eq!(word::ITALIC.name(), "italic");
    assert_eq!(word::SIZE.name(), "size");
    assert_eq!(word::COLOR.name(), "color");
}

#[test]
fn cell_padding_keys_keep_their_published_meanings() {
    use litchi_ops::keys::tc;
    for (key, wire) in [
        (tc::TOP, "padding.top"),
        (tc::BOTTOM, "padding.bottom"),
        (tc::LEFT, "padding.left"),
        (tc::RIGHT, "padding.right"),
    ] {
        assert_eq!(key.name(), wire);
    }
}

#[test]
fn table_formatting_keeps_spreadsheet_and_word_keys() {
    use litchi_ops::{PropKey, keys, vocab::Text};
    let _: [PropKey<Text>; 3] = [keys::height::EXACT, keys::row::EXACT, keys::table::INDENT];
    assert_eq!(keys::row::TYPE.name(), "revision.type");
    assert_eq!(keys::row::CELL_TYPE.name(), "type");
    assert_eq!(keys::column::TYPE.name(), "type");
    assert_eq!(keys::cell::BOLD.name(), "font.bold");
    assert_eq!(keys::cell::ITALIC.name(), "font.italic");
    assert_eq!(keys::cell::SIZE.name(), "font.size");
    assert_eq!(keys::cell::COLOR.name(), "border.all.color");
}

#[test]
fn presentation_keys_keep_their_existing_types() {
    use litchi_ops::{PropKey, keys, value::Length, vocab::Text};
    let _: [PropKey<i64>; 4] = [
        keys::BRIGHTNESS,
        keys::CONTRAST,
        keys::picture::BRIGHTNESS,
        keys::picture::CONTRAST,
    ];
    let _: [PropKey<Text>; 4] = [
        keys::effective::STRIKE,
        keys::placeholder::VALIGN,
        keys::tc::SPACE_AFTER,
        keys::tc::SPACE_BEFORE,
    ];
    let _: [PropKey<f64>; 2] = [
        keys::pptx::picture::BRIGHTNESS,
        keys::pptx::picture::CONTRAST,
    ];
    let _: [PropKey<Length>; 2] = [keys::pptx::tc::SPACE_AFTER, keys::pptx::tc::SPACE_BEFORE];
    assert_eq!(keys::pptx::placeholder::VALIGN.name(), "valign");
    assert_eq!(keys::shape::EA.name(), "font.ea");
    assert_eq!(keys::shape::LATIN.name(), "font.latin");
}

#[test]
fn paragraph_effective_keys_keep_direct_and_mark_keys_distinct() {
    use litchi_ops::keys::paragraph;
    assert_eq!(paragraph::ASCII.name(), "font.ascii");
    assert_eq!(paragraph::H_ANSI.name(), "font.hAnsi");
    assert_eq!(paragraph::RTL.name(), "markRPr.rtl");
}

#[test]
fn theme_element_name_keeps_its_wire_spelling() {
    use litchi_ops::keys;
    assert_eq!(keys::theme::NAME.name(), "name");
    assert_eq!(keys::document::NAME.name(), "theme.name");
    assert_eq!(keys::workbook::NAME.name(), "theme.name");
}

#[test]
fn document_defaults_and_theme_typefaces_have_distinct_wire_keys() {
    use litchi_ops::keys::{doc_defaults, document, theme};
    assert_eq!(document::EAST_ASIA.name(), "docDefaults.font.eastAsia");
    assert_eq!(
        doc_defaults::font::EAST_ASIA.name(),
        document::EAST_ASIA.name()
    );
    assert_eq!(
        theme::font::major::EAST_ASIA.name(),
        "theme.font.major.eastAsia"
    );
    assert_eq!(
        theme::font::minor::EAST_ASIA.name(),
        "theme.font.minor.eastAsia"
    );
}
