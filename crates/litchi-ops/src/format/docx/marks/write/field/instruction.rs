//! Rewrite only the addressed operands and switches. Word's SEQ numbering
//! switches, for instance, must survive renaming the sequence.

use super::{
    Code, Error, MarkValues, Props, Result, canonical, error, field_word, spaced, typed_field,
};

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

/// Byte offsets and quoted or bare operands, keeping whitespace between them.
fn words(code: &str) -> impl Iterator<Item = (usize, &str)> {
    let mut rest = code;
    std::iter::from_fn(move || {
        rest = rest.trim_start();
        if rest.is_empty() {
            return None;
        }
        let at = code.len() - rest.len();
        let n = if let Some(body) = rest.strip_prefix('"') {
            let mut chars = body.char_indices();
            loop {
                match chars.next() {
                    Some((i, '"')) => break i + 2,
                    Some((_, '\\')) if chars.as_str().starts_with('"') => {
                        chars.next();
                    },
                    None => break rest.len(),
                    _ => {},
                }
            }
        } else {
            rest.find(char::is_whitespace).unwrap_or(rest.len())
        };
        let (token, tail) = rest.split_at(n);
        rest = tail;
        Some((at, token))
    })
}

fn decoded(word: &str) -> String {
    word.strip_prefix('"')
        .and_then(|s| s.strip_suffix('"'))
        .unwrap_or(word)
        .replace("\\\"", "\"")
}

pub(in crate::format::docx) fn operand(code: &str, key: &str) -> Option<String> {
    let mut tokens = words(code);
    let kind = tokens.next()?.1;
    if key == "format" {
        tokens.find(|(_, token)| matches!(*token, "\\@" | "\\#"))?;
    } else if (key == "id") != kind.eq_ignore_ascii_case("SEQ")
        || !NAMED.iter().any(|k| k.eq_ignore_ascii_case(kind))
    {
        return None;
    }
    let (_, value) = tokens.next()?;
    (!value.starts_with('\\')).then(|| decoded(value))
}

pub(super) fn quoted(text: &str) -> String {
    format!("\"{}\"", text.replace('"', "\\\""))
}

pub(super) fn named(name: &str, quote: bool) -> String {
    if quote || name.contains(['"', '\\']) || name.contains(char::is_whitespace) {
        quoted(name)
    } else {
        name.to_owned()
    }
}

fn check(code: &str, key: &str) -> Result<()> {
    let command = code
        .trim_start_matches(|c: char| {
            c.is_whitespace() || matches!(c, '"' | '{' | '=' | '\u{feff}')
        })
        .split(|c: char| !c.is_ascii_alphabetic())
        .next()
        .unwrap_or("");
    if [
        "INCLUDETEXT",
        "INCLUDEPICTURE",
        "DDE",
        "DDEAUTO",
        "IMPORT",
        "LINK",
        "DATABASE",
        "MACROBUTTON",
    ]
    .iter()
    .any(|k| k.eq_ignore_ascii_case(command))
    {
        return Err(error(
            Code::UnsupportedProperty,
            "external and command fields cannot be authored",
        )
        .with_property_wire(key));
    }
    if code.trim().is_empty() {
        return Err(
            error(Code::InvalidValue, "a field instruction cannot be blank")
                .with_property_wire(key),
        );
    }
    Ok(())
}

pub(in crate::format::docx) fn unsupported(props: &Props<'_>, name: &str) -> Error {
    let key = props
        .iter()
        .map(|(k, _)| k.as_str())
        .find(|s| canonical(s).eq_ignore_ascii_case(name))
        .unwrap_or(name);
    error(
        Code::UnsupportedProperty,
        "this property cannot be changed on this field",
    )
    .with_property_wire(key)
}

pub(super) fn instruction_key<'a>(props: &'a Props<'_>) -> Option<&'a str> {
    props.iter().map(|(k, _)| k.as_str()).find(|key| {
        !matches!(
            canonical(key),
            "text" | "vertAlign" | "superscript" | "subscript" | "fldLock"
        )
    })
}

impl MarkValues {
    pub(super) fn code(
        &self,
        props: &Props<'_>,
        old: Option<&str>,
        shortcut: Option<&str>,
    ) -> Result<(String, Option<String>)> {
        let kind = self.field_type.as_deref().or(shortcut);
        let key = instruction_key(props).unwrap_or("fieldType");
        let bad =
            || error(Code::InvalidValue, "conflicting field properties").with_property_wire(key);
        let existing = old.unwrap_or_default().trim();
        let prior = existing.split_whitespace().next().unwrap_or_default();
        if let Some(code) = &self.instruction {
            if kind.is_some()
                || self.field_name.is_some()
                || self.id.is_some()
                || self.expression.is_some()
                || self.true_text.is_some()
                || self.false_text.is_some()
                || self.hyperlink.is_some()
                || self.format.is_some()
            {
                return Err(bad());
            }
            check(code, key)?;
            return Ok((spaced(code), None));
        }
        if shortcut.is_some() && self.field_type.is_some()
            || self.id.is_some() && self.field_name.is_some()
        {
            return Err(bad());
        }
        let target = kind.unwrap_or(prior).trim();
        check(target, key)?;
        let word = field_word(target).unwrap_or(target);
        for (property, unsupported_here) in [
            ("id", self.id.is_some() && word != "SEQ"),
            ("name", self.field_name.is_some() && !NAMED.contains(&word)),
            (
                "hyperlink",
                self.hyperlink.is_some() && !matches!(word, "REF" | "PAGEREF" | "NOTEREF"),
            ),
            ("expression", self.expression.is_some() && word != "IF"),
            ("trueText", self.true_text.is_some() && word != "IF"),
            ("falseText", self.false_text.is_some() && word != "IF"),
        ] {
            if unsupported_here {
                return Err(unsupported(props, property));
            }
        }
        if self
            .expression
            .as_ref()
            .is_some_and(|v| v.trim().is_empty())
        {
            return Err(
                error(Code::InvalidValue, "empty IF expression").with_property_wire("expression")
            );
        }
        if old.is_some() && word.eq_ignore_ascii_case(prior) {
            return Ok((self.patch(props, existing, word)?, None));
        }
        let (mut code, cached) = typed_field(self, target)?;
        if let Some(format) = &self.format
            && !format.is_empty()
            && !date(word)
        {
            code.push_str(&format!("\\# {} ", quoted(format)));
        }
        Ok((code, cached))
    }

    fn patch(&self, props: &Props<'_>, existing: &str, word: &str) -> Result<String> {
        let tokens: Vec<_> = words(existing).collect();
        let switch = tokens
            .iter()
            .position(|(_, t)| t.starts_with('\\'))
            .unwrap_or(tokens.len());
        let mut changes = Vec::new();
        let mut suffix = String::new();
        let mut replace = |(start, token): (usize, &str), new: String| {
            changes.push((start..start + token.len(), new));
        };
        if let Some(name) = self.id.as_ref().or(self.field_name.as_ref()) {
            let label = if self.id.is_some() { "id" } else { "name" };
            if switch != 2 {
                return Err(unsupported(props, label));
            }
            if decoded(tokens[1].1) != *name {
                replace(tokens[1], named(name, tokens[1].1.starts_with('"')));
            }
        }
        if word == "IF"
            && (self.expression.is_some() || self.true_text.is_some() || self.false_text.is_some())
        {
            if switch < 4 {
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
            if let Some(expr) = &self.expression {
                let start = tokens[1].0;
                replace(
                    (start, existing[start..tokens[switch - 2].0].trim_end()),
                    expr.clone(),
                );
            }
            for (i, text) in [(2, &self.true_text), (1, &self.false_text)] {
                if let Some(text) = text {
                    replace(tokens[switch - i], quoted(text));
                }
            }
        }
        if let Some(enabled) = self.hyperlink {
            let mut found = false;
            for &token in &tokens[switch..] {
                if token.1.eq_ignore_ascii_case("\\h") {
                    found = true;
                    if !enabled {
                        replace(token, String::new());
                    }
                }
            }
            if !found && enabled {
                suffix.push_str(" \\h");
            }
        }
        if let Some(format) = &self.format
            && operand(existing, "format").as_deref().unwrap_or("") != format
        {
            let mut found = false;
            for (i, &token) in tokens.iter().enumerate() {
                if matches!(token.1, "\\@" | "\\#") {
                    let arg = tokens
                        .get(i + 1)
                        .filter(|arg| !arg.1.starts_with('\\'))
                        .ok_or_else(|| unsupported(props, "format"))?;
                    if found {
                        return Err(unsupported(props, "format"));
                    }
                    found = true;
                    if format.is_empty() {
                        replace(token, String::new());
                        replace(*arg, String::new());
                    } else {
                        replace(*arg, quoted(format));
                    }
                }
            }
            if !found {
                suffix.push_str(&format!(
                    " \\{} {}",
                    if date(word) { '@' } else { '#' },
                    quoted(format)
                ));
            }
        }
        changes.sort_unstable_by_key(|(r, _)| r.start);
        let mut code = String::with_capacity(existing.len());
        let mut from = 0;
        for (range, text) in changes {
            code.push_str(&existing[from..range.start]);
            code.push_str(&text);
            from = range.end;
        }
        code.push_str(&existing[from..]);
        code.push_str(&suffix);
        Ok(spaced(code.trim()))
    }
}

fn date(word: &str) -> bool {
    matches!(
        word,
        "DATE" | "TIME" | "CREATEDATE" | "PRINTDATE" | "SAVEDATE"
    )
}
