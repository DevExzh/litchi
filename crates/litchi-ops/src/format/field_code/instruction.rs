//! Edit field operands without resetting unrelated switches or cached results.

use super::tokens::{Token, decoded, named, quoted, unclosed, words};
use super::{Code, Error, Operands, Result, dated as date, error, field_word, spaced, typed};
use crate::props::Props;

/// The typed properties of a field, as `add` and `set` name them.
#[derive(Default)]
pub(in crate::format) struct FieldValues {
    pub(in crate::format) field_type: Option<String>,
    pub(in crate::format) instruction: Option<String>,
    pub(in crate::format) id: Option<String>,
    pub(in crate::format) field_name: Option<String>,
    pub(in crate::format) format: Option<String>,
    pub(in crate::format) hyperlink: Option<bool>,
    pub(in crate::format) expression: Option<String>,
    pub(in crate::format) true_text: Option<String>,
    pub(in crate::format) false_text: Option<String>,
}

/// Other spellings of the field properties, each with the property's name.
pub(in crate::format) const FIELD_ALIASES: [crate::registry::PropAlias; 10] = [
    alias("type", "fieldType"),
    alias("instr", "instruction"),
    alias("code", "instruction"),
    alias("fieldName", "name"),
    alias("bookmark", "name"),
    alias("bookmarkName", "name"),
    alias("styleName", "name"),
    alias("propertyName", "name"),
    alias("identifier", "id"),
    alias("condition", "expression"),
];

const fn alias(alias: &'static str, name: &'static str) -> crate::registry::PropAlias {
    crate::registry::PropAlias { alias, name }
}

/// The name of the property that `key` spells.
pub(in crate::format) fn canonical(key: &str) -> &str {
    static NAMES: &[&str] = &[
        "fieldType",
        "instruction",
        "fldLock",
        "text",
        "name",
        "id",
        "format",
        "hyperlink",
        "expression",
        "trueText",
        "falseText",
        "vertAlign",
        "superscript",
        "subscript",
    ];
    FIELD_ALIASES
        .iter()
        .find(|alias| alias.alias.eq_ignore_ascii_case(key))
        .map(|alias| alias.name)
        .or_else(|| {
            NAMES
                .iter()
                .copied()
                .find(|name| name.eq_ignore_ascii_case(key))
        })
        .unwrap_or(key)
}

static NAMED: &[&str] = &[
    "MERGEFIELD",
    "SEQ",
    "REF",
    "PAGEREF",
    "NOTEREF",
    "DOCPROPERTY",
    "STYLEREF",
    "HYPERLINK",
];

pub(in crate::format) fn keyword(code: &str) -> &str {
    words(code).next().map_or("", |(_, word)| word)
}

pub(in crate::format) fn operand(code: &str, key: &str) -> Option<String> {
    if key == "format" {
        if !code.contains('\\') {
            return None;
        }
        let mut tokens = words(code);
        tokens.find(|(_, token)| matches!(*token, "\\@" | "\\#"))?;
        return value(tokens.next()?.1);
    }
    let mut tokens = words(code);
    let kind = tokens.next()?.1;
    if kind.eq_ignore_ascii_case("SEQ") {
        if key != "id" {
            return None;
        }
    } else if key != "name" || !NAMED.iter().any(|k| k.eq_ignore_ascii_case(kind)) {
        return None;
    }
    value(tokens.next()?.1)
}

fn value(token: &str) -> Option<String> {
    (!token.starts_with('\\')).then(|| decoded(token).into_owned())
}

fn spelling<'a>(props: &'a Props<'_>, name: &'a str) -> &'a str {
    props
        .iter()
        .map(|(k, _)| k.as_str())
        .find(|s| canonical(s).eq_ignore_ascii_case(name))
        .unwrap_or(name)
}

pub(in crate::format) fn unsupported(props: &Props<'_>, name: &str) -> Error {
    error(
        Code::UnsupportedProperty,
        "this property cannot be changed on this field",
    )
    .with_property_wire(spelling(props, name))
}

pub(in crate::format) fn instruction_key<'a>(props: &'a Props<'_>) -> Option<&'a str> {
    props.iter().map(|(k, _)| k.as_str()).find(|key| {
        !matches!(
            canonical(key),
            "text" | "vertAlign" | "superscript" | "subscript" | "fldLock"
        )
    })
}

fn reference(word: &str) -> bool {
    matches!(word, "REF" | "PAGEREF" | "NOTEREF")
}

impl FieldValues {
    fn operands(&self) -> Operands<'_> {
        Operands {
            name: self.id.as_deref().or(self.field_name.as_deref()),
            format: self.format.as_deref(),
            hyperlink: self.hyperlink == Some(true),
            expression: self.expression.as_deref(),
            true_text: self.true_text.as_deref(),
            false_text: self.false_text.as_deref(),
        }
    }

    pub(in crate::format) fn code(
        &self,
        props: &Props<'_>,
        old: Option<&str>,
        shortcut: Option<&str>,
    ) -> Result<(String, Option<String>)> {
        let kind = self.field_type.as_deref().or(shortcut);
        let existing = old.unwrap_or_default().trim();
        let prior = keyword(existing);
        let target = kind.unwrap_or(prior).trim();
        let word = field_word(target).unwrap_or(target);
        if let Some(code) = &self.instruction {
            if code.trim().is_empty() {
                return Err(
                    error(Code::InvalidValue, "a field instruction cannot be blank")
                        .with_property_wire(instruction_key(props).unwrap_or("instruction")),
                );
            }
            // On add the raw code takes precedence over the shortcut and
            // all typed arguments. On set reject competing assignments.
            if old.is_some() {
                for (key, _) in props.iter() {
                    match canonical(key.as_str()) {
                        "instruction" | "text" => {},
                        "fieldType" if word.eq_ignore_ascii_case(keyword(code)) => {},
                        _ => return Err(unsupported(props, key.as_str())),
                    }
                }
            }
            return Ok((spaced(code), None));
        }
        if self.id.is_some() && (word != "SEQ" || self.field_name.is_some()) {
            return Err(unsupported(
                props,
                if word == "SEQ" { "name" } else { "id" },
            ));
        }
        if old.is_some() {
            for (property, invalid) in [
                ("name", self.field_name.is_some() && !NAMED.contains(&word)),
                ("hyperlink", self.hyperlink.is_some() && !reference(word)),
                ("expression", self.expression.is_some() && word != "IF"),
                ("trueText", self.true_text.is_some() && word != "IF"),
                ("falseText", self.false_text.is_some() && word != "IF"),
            ] {
                if invalid {
                    return Err(unsupported(props, property));
                }
            }
        }
        if old.is_some()
            && self
                .field_name
                .as_ref()
                .is_some_and(|s| s.trim().is_empty())
        {
            return Err(error(Code::InvalidValue, "empty field name")
                .with_property_wire(spelling(props, "name")));
        }
        if word == "IF"
            && prior.eq_ignore_ascii_case("IF")
            && self
                .expression
                .as_ref()
                .is_some_and(|v| v.trim().is_empty())
        {
            return Err(error(Code::InvalidValue, "empty IF expression")
                .with_property_wire(spelling(props, "expression")));
        }
        let previous = field_word(prior).unwrap_or(prior);
        if old.is_some()
            && (word.eq_ignore_ascii_case(prior)
                || date(previous) && date(word)
                || reference(previous) && reference(word))
        {
            return Ok((self.patch(props, existing, word)?, None));
        }
        let (mut code, cached) = typed(target, &self.operands()).map_err(|err| {
            // A change of type may require operands that the caller did
            // not supply, or an instruction outside the typed shortcuts.
            if old.is_some()
                && (err.code() == Code::MissingProperty
                    || (err.property_wire() == Some("fieldType")
                        && target.chars().all(char::is_alphabetic)))
            {
                unsupported(props, "fieldType")
            } else if err.property_wire() == Some("fieldType") {
                err.with_property_wire(spelling(props, "fieldType"))
            } else {
                err
            }
        })?;
        // General formatting switches apply across field types.
        let mut tokens = words(existing);
        while let Some((_, t)) = tokens.next() {
            if t == "\\*"
                && let Some((_, arg)) = tokens.next()
                && !arg.starts_with('\\')
            {
                code.push_str(&format!("\\* {arg} "));
            }
        }
        Ok((code, cached))
    }

    fn patch(&self, props: &Props<'_>, existing: &str, word: &str) -> Result<String> {
        let tokens: Vec<_> = words(existing).collect();
        let switch = tokens
            .iter()
            .position(|(_, t)| t.starts_with('\\'))
            .unwrap_or(tokens.len());
        let mut edits = Edits::default();
        if !word.eq_ignore_ascii_case(keyword(existing))
            && let Some(&head) = tokens.first()
        {
            edits.replace(head, word.to_owned());
        }
        if let Some(name) = self.id.as_ref().or(self.field_name.as_ref()) {
            let label = if self.id.is_some() { "id" } else { "name" };
            let raw = tokens
                .get(1)
                .filter(|_| switch >= 2)
                .ok_or_else(|| unsupported(props, label))?;
            if decoded(raw.1) != name.as_str() {
                if switch != 2 && !(word == "SEQ" && switch == 3) || raw.1.starts_with('{') {
                    return Err(unsupported(props, label));
                }
                edits.replace(*raw, named(&decoded(name), raw.1.starts_with(['"', '“'])));
            }
        }
        if word == "IF"
            && (self.expression.is_some() || self.true_text.is_some() || self.false_text.is_some())
        {
            self.patch_if(props, existing, &tokens[..switch], &mut edits)?;
        }
        if let Some(enabled) = self.hyperlink {
            let mut found = false;
            for &token in &tokens[switch..] {
                if token.1.eq_ignore_ascii_case("\\h") {
                    found = true;
                    if !enabled {
                        edits.replace(token, String::new());
                    }
                }
            }
            if !found && enabled {
                if unclosed(&tokens) {
                    return Err(unsupported(props, "hyperlink"));
                }
                edits.suffix.push_str(" \\h");
            }
        }
        if let Some(format) = &self.format {
            let mut found = false;
            for (i, &token) in tokens.iter().enumerate() {
                if matches!(token.1, "\\@" | "\\#") {
                    let arg = tokens
                        .get(i + 1)
                        .filter(|arg| !arg.1.starts_with('\\'))
                        .ok_or_else(|| unsupported(props, "format"))?;
                    if found || arg.1.starts_with('{') {
                        return Err(unsupported(props, "format"));
                    }
                    found = true;
                    if format.is_empty() {
                        edits.replace(token, String::new());
                        edits.replace(*arg, String::new());
                    } else if decoded(arg.1) != format.as_str() {
                        edits.replace(*arg, quoted(format));
                    }
                }
            }
            if !found && !format.is_empty() {
                if unclosed(&tokens) {
                    return Err(unsupported(props, "format"));
                }
                edits.suffix.push_str(&format!(
                    " \\{} {}",
                    if date(word) { '@' } else { '#' },
                    quoted(format)
                ));
            }
        }
        Ok(edits.apply(existing))
    }

    fn patch_if(
        &self,
        props: &Props<'_>,
        code: &str,
        args: &[Token<'_>],
        edits: &mut Edits,
    ) -> Result<()> {
        // IF has three comparison tokens and up to two optional texts.
        // Count from the front so omitting the false text cannot move the comparison.
        if !(4..=6).contains(&args.len())
            || !matches!(args[2].1, "=" | "<>" | "<" | ">" | "<=" | ">=")
        {
            return Err(unsupported(
                props,
                if self.expression.is_some() {
                    "expression"
                } else if self.true_text.is_some() {
                    "trueText"
                } else {
                    "falseText"
                },
            ));
        }
        let end = args[3].0 + args[3].1.len();
        if let Some(expr) = &self.expression {
            let start = args[1].0;
            edits.replace((start, &code[start..end]), expr.clone());
        }
        let mut extra = String::new();
        for (i, text) in [(4, &self.true_text), (5, &self.false_text)] {
            if let Some(text) = text {
                if let Some(&token) = args.get(i) {
                    if decoded(token.1) != text.as_str() {
                        edits.replace(token, quoted(text));
                    }
                } else {
                    if unclosed(args) {
                        return Err(unsupported(
                            props,
                            if i == 4 { "trueText" } else { "falseText" },
                        ));
                    }
                    extra.push(' ');
                    extra.push_str(&quoted(text));
                }
            } else if i == 4 && args.len() == 4 {
                extra.push_str(" \"\"");
            }
        }
        if !extra.is_empty() && (self.true_text.is_some() || self.false_text.is_some()) {
            let at = args.last().map_or(end, |(at, raw)| at + raw.len());
            edits.replace((at, ""), extra);
        }
        Ok(())
    }
}

#[derive(Default)]
struct Edits {
    changes: Vec<(std::ops::Range<usize>, String)>,
    suffix: String,
}
impl Edits {
    fn replace(&mut self, (start, token): Token<'_>, new: String) {
        // Operands arrive in source order. Only the format switch can
        // precede a previously visited hyperlink switch.
        let pos = self
            .changes
            .partition_point(|(range, _)| range.start <= start);
        self.changes.insert(pos, (start..start + token.len(), new));
    }

    fn apply(self, existing: &str) -> String {
        let mut code = String::with_capacity(existing.len());
        let mut from = 0;
        for (range, text) in self.changes {
            code.push_str(&existing[from..range.start]);
            code.push_str(&text);
            from = range.end;
        }
        code.push_str(&existing[from..]);
        code.push_str(&self.suffix);
        spaced(code.trim())
    }
}
