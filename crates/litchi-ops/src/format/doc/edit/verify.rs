//! Verify the complete private commit after both direct and semantic
//! assignments, before any write step becomes visible to the caller.
use super::{
    Assignment, CharacterValue, Code, Doc, Error, FileFormat, Format, Result, Target, scope_error,
};
use litchi_doc::formatting::{CharacterSetting as Setting, FormattingRange};
use litchi_doc::package::{Error as PackageError, UnsupportedStructure, edit::Error as EditError};

fn refusal(property: &'static str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        format!("the staged DOC edit cannot preserve the requested formatting for {property}"),
    )
    .with_property_wire(property)
    .with_format(FileFormat::Doc)
}

pub(super) fn package_error(error: PackageError) -> Error {
    if let PackageError::UnsupportedStructure(kind @ UnsupportedStructure::GeneratedField { .. }) =
        &error
    {
        return Error::new(Code::UnsupportedCapability, kind.to_string())
            .with_format(FileFormat::Doc);
    }
    if let PackageError::UnsupportedStructure(UnsupportedStructure::CharacterFormatting {
        property,
    }) = error
    {
        refusal(property)
    } else {
        error.into()
    }
}

pub(super) fn edit_error(error: EditError) -> Error {
    match error {
        EditError::Body(litchi_doc::body_text::Error::Invalid(
            error @ PackageError::UnsupportedStructure(_),
        ))
        | EditError::Package(error @ PackageError::UnsupportedStructure(_)) => package_error(error),
        _ => error.into(),
    }
}

pub(super) fn staged(
    before: &Doc,
    after: &Doc,
    targets: &[Target],
    assignment: &Assignment,
    paragraph_style: Option<u16>,
) -> Result<()> {
    let mut settings = Vec::new();
    if let Some(index) = paragraph_style {
        settings.push(Setting::ParagraphStyle(index));
    }
    for format in &assignment.formats {
        settings.push(match format {
            Format::Bold(v) => Setting::Bold(*v),
            Format::Italic(v) => Setting::Italic(*v),
            Format::Size(v) => Setting::Value(CharacterValue::Size(*v)),
            Format::Color(v) => Setting::Value(CharacterValue::Color(*v)),
            Format::Font(v) => Setting::Value(CharacterValue::Font(v)),
            Format::Style(v) => Setting::Value(CharacterValue::Style(*v)),
        });
    }
    settings.extend(assignment.run_values.iter().copied().map(Setting::Run));
    let source = before.reader()?;
    let staged = after.reader()?;
    let mut ranges = Vec::with_capacity(targets.len());
    for target in targets.iter().rev() {
        let (original, edited) = match target {
            Target::Paragraph { position, .. } => {
                let content = |d: &litchi_doc::Document| -> Result<_> {
                    d.body_paragraph(*position)?
                        .and_then(|p| p.content_cp_range())
                        .ok_or_else(scope_error)
                };
                (content(source)?, content(staged)?)
            },
            Target::Run {
                run,
                paragraph,
                ordinal,
                ..
            } => {
                let original = run.cp_range().ok_or_else(scope_error)?;
                // Formatting alone can join runs in the compatibility
                // projection. Check exactly the original CPs in that case.
                let edited = if assignment.text.is_none() {
                    original
                } else {
                    staged
                        .body_paragraph(*paragraph)?
                        .and_then(|p| p.iter_runs().nth(ordinal.get()).and_then(|r| r.cp_range()))
                        .ok_or_else(scope_error)?
                };
                (original, edited)
            },
        };
        ranges.push(FormattingRange {
            before: original,
            after: edited,
            settings: settings.clone(),
        });
    }
    source
        .verify_character_formatting(staged, &ranges)
        .map_err(package_error)
}
