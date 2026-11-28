//! Generates the typed vocabulary (`src/vocab/{kinds,tokens,keys}.rs`) from
//! the registry goldens, and fails when the checked-in files are stale.
//!
//! The registry goldens (`tests/golden/registry/<format>.json`) are dumps of
//! the static spec tables, checked by `tests/registry.rs`; this generator
//! reads them, so the vocabulary follows the spec tables through one reviewed
//! file set. It does not depend on the features of the build: every format's
//! golden is read from disk.
//!
//! Regenerate with `LITCHI_BLESS=1 cargo test -p litchi-ops --all-features
//! --test registry --test vocabulary` after a spec change (the registry
//! goldens first, then this vocabulary). A new element kind must be in
//! `src/vocab/kinds.rs` before the spec table that names it compiles: add
//! its `Variant => "name",` line by hand, then bless, which rewrites the file
//! in its canonical form.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use serde_json::Value;

fn manifest() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
}

/// One property name across every format and element that declares it.
#[derive(Default)]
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
}

fn read_registry() -> Registry {
    let dir = manifest().join("tests/golden/registry");
    let mut files: Vec<PathBuf> = std::fs::read_dir(&dir)
        .unwrap()
        .map(|entry| entry.unwrap().path())
        .filter(|path| path.extension().is_some_and(|ext| ext == "json"))
        .collect();
    files.sort();
    let mut kinds = BTreeMap::<String, Kind>::new();
    let mut properties = BTreeMap::<String, Property>::new();
    for file in files {
        let json: Value = serde_json::from_str(&std::fs::read_to_string(&file).unwrap()).unwrap();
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
                if let Some(values) = spec.get("values").and_then(Value::as_array) {
                    for value in values {
                        property.add_token(value.as_str().unwrap());
                    }
                }
                property.elements.insert(name.clone());
                property.formats.insert(format.clone());
                let flag = |name: &str| spec.get(name).and_then(Value::as_bool) == Some(true);
                property.writable |= flag("set") || flag("add");
            }
        }
    }
    for (name, formats) in NODE_TYPES {
        let kind = kinds.entry((*name).to_owned()).or_default();
        kind.formats
            .extend(formats.iter().map(|format| (*format).to_owned()));
    }
    Registry { kinds, properties }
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
    ("border.left", "BorderStyle"),
    ("lineRule", "LineRule"),
    ("hmerge", "MergeState"),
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

/// What a property's typed key carries.
enum KeyType {
    Plain(&'static str),
    Tokens(String),
    OrText(String),
}

impl KeyType {
    fn rust(&self) -> String {
        match self {
            Self::Plain(ty) => (*ty).to_owned(),
            Self::Tokens(name) => format!("tokens::{name}"),
            Self::OrText(inner) => format!("OrText<{inner}>"),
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
fn key_type(property: &Property, enum_name: Option<&String>) -> KeyType {
    let types: BTreeSet<&str> = property.types.iter().map(|t| base(t)).collect();
    let mut types: Vec<&str> = types.into_iter().collect();
    let or_text = types.len() > 1 && types.contains(&"string") && !types.contains(&"scalar");
    if or_text {
        types.retain(|ty| *ty != "string");
    }
    let plain = |ty: &'static str| {
        if or_text {
            KeyType::OrText(ty.to_owned())
        } else {
            KeyType::Plain(ty)
        }
    };
    match types.as_slice() {
        ["bool"] => plain("bool"),
        ["int"] => plain("i64"),
        ["number"] | ["int", "number"] => plain("f64"),
        ["string"] => KeyType::Plain("Text"),
        ["scalar"] | ["scalar", "string"] => KeyType::Plain("AnyScalar"),
        ["list"] => plain("List"),
        ["length"] => plain("Length"),
        ["color"] => plain("Color"),
        ["enum"] if or_text => KeyType::OrText(format!("tokens::{}", enum_name.unwrap())),
        ["enum"] => KeyType::Tokens(enum_name.unwrap().clone()),
        _ => KeyType::Plain("AnyValue"),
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
            by_tokens
                .entry(property.tokens.clone())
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
    out
}

/// A namespace of keys: its own items, then its child namespaces.
#[derive(Default)]
struct Namespace {
    items: Vec<String>,
    children: BTreeMap<String, Namespace>,
}

impl Namespace {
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
            writeln!(out, "{pad}pub mod {} {{", snake(name)).unwrap();
            writeln!(out, "{pad}    use super::*;").unwrap();
            child.render(out, &full, indent + 1);
            writeln!(out, "{pad}}}").unwrap();
        }
    }
}

fn render_keys(registry: &Registry) -> String {
    let (_, property_enum) = token_enums(registry);
    let mut root = Namespace::default();
    for (name, property) in &registry.properties {
        let ty = key_type(property, property_enum.get(name)).rust();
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
        writeln!(
            item,
            "pub const {}: PropKey<{ty}> = PropKey::new(\"{name}\");",
            screaming(last)
        )
        .unwrap();
        let mut namespace = &mut root;
        for segment in segments {
            namespace = namespace.children.entry(segment.to_owned()).or_default();
        }
        namespace.items.push(item);
    }
    let mut out = String::from(HEADER);
    out.push_str("use super::*;\n");
    root.render(&mut out, "", 0);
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
fn vocabulary_is_generated_from_the_registry_goldens() {
    let registry = read_registry();
    let (enums, _) = token_enums(&registry);
    let dir = manifest().join("src/vocab");
    check(&dir.join("kinds.rs"), &render_kinds(&registry));
    check(&dir.join("tokens.rs"), &render_tokens(&registry, &enums));
    check(&dir.join("keys.rs"), &render_keys(&registry));
}
