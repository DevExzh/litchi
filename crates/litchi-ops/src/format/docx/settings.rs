//! Document preferences on the DOCX root. Only the root format view reads settings.

use super::{
    Docx, DocxOwner,
    spec::{DOCUMENT_PROPS, DOCUMENT_ROOT_PROPS},
};
use crate::error::{Code, Error, Result};
use crate::node::Value;
use crate::node::spec::PropSpec;
use crate::props::Props;
use crate::registry::PropAlias;
use crate::transaction::SemanticLimits;
use crate::value::{Scalar, Tokens, ValueType};
use litchi_docx::document::{Preferences, Setting};
use std::sync::OnceLock;

static SPACING: Tokens = Tokens::new(
    "character spacing",
    &[
        "compressPunctuation",
        "compressPunctuationAndJapaneseKana",
        "doNotCompress",
    ],
    &[("all", 1), ("none", 2), ("punctuation", 0)],
);
static PROTECTION: Tokens = Tokens::new(
    "protection",
    &["none", "readOnly", "comments", "trackedChanges", "forms"],
    &[],
);
static RECALC: Tokens = Tokens::new("fields to recalculate", &["seq"], &[]);

const fn setting(name: &'static str, ty: ValueType, get: bool) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = get;
    spec.access.set = true;
    spec
}

pub(super) const PROPS: &[PropSpec] = &[
    PropSpec::new("protection", ValueType::Token(&PROTECTION)),
    PropSpec::new("protectionEnforced", ValueType::Bool),
    setting("charSpacingControl", ValueType::Token(&SPACING), true),
    setting("compatibility.mode", ValueType::Text, true),
    setting("autoSpaceDE", ValueType::Bool, false),
    setting("autoSpaceDN", ValueType::Bool, false),
    setting("kinsoku", ValueType::Bool, false),
    setting("overflowPunct", ValueType::Bool, false),
    setting("embedFonts", ValueType::Bool, false),
    setting("embedSystemFonts", ValueType::Bool, false),
    setting("saveSubsetFonts", ValueType::Bool, false),
    setting("mirrorMargins", ValueType::Bool, false),
    setting("gutterAtTop", ValueType::Bool, false),
    setting("bookFoldPrinting", ValueType::Bool, false),
    setting("evenAndOddHeaders", ValueType::Bool, true),
    setting("updateFields", ValueType::Bool, true),
    setting("recalcFields", ValueType::Token(&RECALC), false),
    setting("autoHyphenation", ValueType::Bool, true),
    setting("trackRevisions", ValueType::Bool, true),
    setting("defaultTabStop", ValueType::Text, false),
    setting("displayBackgroundShape", ValueType::Bool, false),
    setting("removePersonalInformation", ValueType::Bool, false),
    setting("removeDateAndTime", ValueType::Bool, false),
    setting("printFormsData", ValueType::Bool, false),
    PropSpec::new("bookFoldPrintingSheets", ValueType::Int),
    PropSpec::new("bookFoldReversePrinting", ValueType::Bool),
    PropSpec::new("doNotDisplayPageBoundaries", ValueType::Bool),
];
pub(crate) const ALIASES: &[PropAlias] = &[
    PropAlias {
        alias: "trackChanges",
        name: "trackRevisions",
    },
    PropAlias {
        alias: "updateFieldsOnOpen",
        name: "updateFields",
    },
];

// The document registry already stores the types and access flags. These
// settings need only scalar coercion, with no add or clear operations.
pub(super) fn lookup(key: &str) -> Option<&'static PropSpec> {
    let name = ALIASES
        .iter()
        .find(|a| a.alias.eq_ignore_ascii_case(key))
        .map_or(key, |a| a.name);
    DOCUMENT_ROOT_PROPS[DOCUMENT_PROPS.len()..][..PROPS.len()]
        .iter()
        .find(|p| p.name.eq_ignore_ascii_case(name))
}

pub(super) type Cache = OnceLock<Option<Box<Preferences>>>;

pub(super) fn cache(file: &Docx) -> Result<Cache> {
    let owner = file.owner();
    // A public format iterator cannot return a source error once it has
    // escaped the view. Capture its settings while the read is fallible.
    // A query checks the source after all its property predicates instead.
    if matches!(owner, DocxOwner::Source(_)) && !crate::path::fence::is_active(owner.fence_key()) {
        owner.finish(Ok(Cache::from(preferences(file))))
    } else {
        Ok(Cache::new())
    }
}

fn preferences(file: &Docx) -> Option<Box<Preferences>> {
    let result = match file.owner() {
        DocxOwner::Eager(p) => p.preferences(),
        DocxOwner::Source(p) => p.preferences(),
    };
    // As for extended properties, an unreadable optional part does not hide metadata.
    result.ok().map(Box::new)
}

pub(super) fn value(file: &Docx, cache: &Cache, index: usize) -> Option<Value<'static>> {
    let spec = PROPS.get(index.checked_sub(DOCUMENT_PROPS.len())?)?;
    if !spec.access.get {
        return None;
    }
    let p = cache.get_or_init(|| preferences(file)).as_deref()?;
    Some(match spec.name {
        "protection" => Value::Token(p.protection.map_or("none", |mode| mode.to_xml())),
        "protectionEnforced" => Value::Bool(p.protection_enforced),
        "compatibility.mode" => Value::Text(p.compatibility_mode.clone()?.into()),
        "charSpacingControl" => Value::Token(SPACING.parse(p.character_spacing.as_deref()?).ok()?),
        "bookFoldPrintingSheets" => Value::Int(p.book_fold_printing_sheets?),
        "bookFoldReversePrinting" => Value::Bool(p.flag("bookFoldRevPrinting")?),
        key => Value::Bool(p.flag(key)?),
    })
}

pub(super) fn stage(
    edit: &mut litchi_docx::document::Edit,
    props: &Props<'_>,
    defaults: Option<litchi_docx::styles::Defaults>,
    limits: &SemanticLimits,
) -> Result<()> {
    let mut changes = Vec::new();
    let mut recalc = false;
    for (key, value) in props.iter() {
        let spec = lookup(key.as_str()).ok_or_else(|| {
            Error::new(Code::UnsupportedProperty, "unknown document preference")
                .with_property_wire(key.as_str())
        })?;
        let name = spec.name;
        if !spec.access.set {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "the document preference is read-only",
            )
            .with_property_wire(name));
        }
        value
            .with_coerced(spec.ty, |value| {
                let change = match (name, value) {
                    ("recalcFields", Some(Scalar::Token("seq"))) => {
                        recalc = true;
                        return Ok(());
                    },
                    ("compatibility.mode", Some(Scalar::Text(s))) => Setting::compatibility_mode(s)
                        .map_err(|error| match error.refusal() {
                            Some(refusal) => Error::new(Code::InvalidValue, refusal.reason()),
                            None => error.into(),
                        })?,
                    ("defaultTabStop", Some(Scalar::Text(s))) => Setting::DefaultTabStop(
                        super::nested::twips_length(s.trim())
                            .filter(|&v| v <= 32767)
                            .ok_or_else(|| {
                                Error::new(
                                    Code::InvalidValue,
                                    "expected a tab interval from 0 to 32767 twips",
                                )
                            })? as u16,
                    ),
                    ("charSpacingControl", Some(Scalar::Token(s))) => Setting::CharacterSpacing(s),
                    ("embedFonts", Some(Scalar::Bool(on))) => {
                        Setting::Toggle("embedTrueTypeFonts", on)
                    },
                    (_, Some(Scalar::Bool(on))) => Setting::Toggle(name, on),
                    _ => {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "invalid document preference",
                        ));
                    },
                };
                changes.push(change);
                Ok(())
            })
            .map_err(|error| error.with_property_wire(name))?;
    }
    if recalc {
        recalculate(edit, limits)?;
    }
    edit.set_preferences_with_defaults(&changes, defaults)?;
    Ok(())
}

// ECMA-376 §17.16.5.56. Only SEQ caches change, leaving pagination to Word.
fn recalculate(edit: &mut litchi_docx::document::Edit, limits: &SemanticLimits) -> Result<()> {
    let index = edit.fields()?;
    let (updates, _) = super::refresh::plan(
        &index,
        &Default::default(),
        &Default::default(),
        &Default::default(),
        limits,
        true,
    )?;
    if !updates.is_empty() {
        edit.refresh_fields(&index, &updates)?;
    }
    Ok(())
}
