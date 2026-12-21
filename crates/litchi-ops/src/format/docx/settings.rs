//! Document preferences on the DOCX root. Only the root format view reads settings.

use super::{
    Docx, DocxOwner,
    spec::{DOCUMENT_PROPS, DOCUMENT_REGISTRY},
    write::{Commit, WorkEdit},
};
use crate::error::{Code, Error, Result};
use crate::node::Value;
use crate::props::Props;
use crate::registry::{Entry, Operation, PropAlias};
use crate::transaction::SemanticLimits;
use crate::value::{Scalar, Tokens};
use litchi_docx::document::{Preferences, Setting};

pub(super) static SPACING: Tokens = Tokens::new(
    "character spacing",
    &[
        "compressPunctuation",
        "compressPunctuationAndJapaneseKana",
        "doNotCompress",
    ],
    &[("all", 1), ("none", 2), ("punctuation", 0)],
);
pub(super) static PROTECTION: Tokens = Tokens::new(
    "protection",
    &["none", "readOnly", "comments", "trackedChanges", "forms"],
    &[],
);
pub(super) static RECALC: Tokens = Tokens::new("fields to recalculate", &["seq"], &[]);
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

pub(super) fn read(file: &Docx) -> Result<Option<Box<Preferences>>> {
    let result = match file.owner() {
        DocxOwner::Eager(p) => p.preferences(),
        DocxOwner::Source(p) => p.preferences(),
    };
    // As for extended properties, an unreadable optional part does not hide metadata.
    file.owner().finish(Ok(result.ok().map(Box::new)))
}

pub(super) fn value(p: &Preferences, index: usize) -> Option<Value<'static>> {
    let spec = DOCUMENT_PROPS.get(index)?;
    if !spec.access.get {
        return None;
    }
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

fn setting(key: &str) -> Option<Entry<()>> {
    let key = ALIASES
        .iter()
        .find(|a| a.alias.eq_ignore_ascii_case(key))
        .map_or(key, |a| a.name);
    let (index, entry) = DOCUMENT_REGISTRY.lookup(key)?;
    const FIRST: usize = super::spec::index_of(DOCUMENT_PROPS, "protection");
    const LAST: usize = super::spec::index_of(DOCUMENT_PROPS, "doNotDisplayPageBoundaries");
    (FIRST..=LAST).contains(&index).then_some(*entry)
}

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(key, _)| setting(key.as_str()).is_some())
}

pub(super) fn set(file: &Docx, props: &Props<'_>, limits: &SemanticLimits) -> Result<Commit> {
    file.edit_policy()?;
    let mut metadata = Props::new();
    let mut changes = Vec::new();
    let mut recalc = false;
    for (key, value) in props.iter() {
        let Some(entry) = setting(key.as_str()) else {
            metadata.push(key.clone(), value.clone());
            continue;
        };
        entry.prepare(Operation::Set, value, |(), value| {
            let name = entry.spec.name;
            let change = match (name, value) {
                ("recalcFields", Some(Scalar::Token("seq"))) => {
                    recalc = true;
                    return Ok(());
                },
                ("compatibility.mode", Some(Scalar::Text(s))) => {
                    Setting::CompatibilityMode(s.trim().parse().map_err(|_| {
                        Error::new(Code::InvalidValue, "compatibility mode must be an integer")
                    })?)
                },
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
                ("embedFonts", Some(Scalar::Bool(on))) => Setting::Toggle("embedTrueTypeFonts", on),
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
        })?;
    }
    let source = if metadata.is_empty() {
        file.clone()
    } else {
        file.set_metadata_file(&metadata)?
    };
    let options = litchi_docx::document::EditOptions::default()
        .max_snapshot_bytes(limits.max_snapshot_bytes());
    let editor = super::merge::owning_editor(&source, options)?;
    let WorkEdit::Eager(mut edit) = WorkEdit::from(editor)? else {
        return Err(Error::new(
            Code::InternalError,
            "document preferences require an owning editor",
        ));
    };
    if recalc {
        recalculate(&mut edit, limits)?;
    }
    edit.set_preferences(&changes)?;
    WorkEdit::Eager(edit).commit(&source)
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
