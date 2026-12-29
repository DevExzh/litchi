//! Edit stylesheet entries by name.

use super::{
    Code, Commit, Error, FileFormat, LimitKind, Position, Props, RUN_PATCH_BYTES, Resources,
    Result, Rtf, RunFormatPatch, RunTables, SemanticLimits, bound, native_edit, publish_format,
    run_property, scripts,
};

pub(super) fn set(
    file: &Rtf,
    style: &litchi_rtf::style::Style<'_>,
    props: Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    bound(
        LimitKind::StagedBytes,
        RUN_PATCH_BYTES,
        limits.max_staged_bytes(),
    )?;
    let mut matches = file
        .0
        .package
        .styles()
        .iter()
        .enumerate()
        .filter(|(_, s)| s.name.eq_ignore_ascii_case(&style.name));
    let ambiguous = || {
        Error::new(Code::UnsupportedCapability, "ambiguous RTF style name")
            .with_format(FileFormat::Rtf)
    };
    let (index, _) = matches.next().ok_or_else(ambiguous)?;
    // An inherited match still needs an explicit local declaration.
    let package = &file.0.package;
    let local = |property| {
        package
            .style_property_source(Position::new(index), property)
            .filter(|s| std::ptr::eq(*s, style))
            .map(|s| package.body().style_format(s))
    };
    let active = style
        .formatting
        .character_type
        .unwrap_or(litchi_rtf::text::CharacterType::LowAnsi);
    scripts::validate(&props, 1 << active as u8)?;
    let fonts = super::super::scripts::FONTS.map(|key| {
        package
            .style_property_source(Position::new(index), key)
            .and_then(|style| package.body().style_format(style).script_font(key))
    });
    let current = Resources {
        scripts: fonts.map(|font| font.map(|f| f.name())),
        themes: fonts.map(|font| font.and_then(|f| f.theme())),
        font: local(litchi_rtf::style::Property::Font)
            .and_then(|f| f.font())
            .map(|f| f.name()),
        color: local(litchi_rtf::style::Property::Color).and_then(|f| f.foreground()),
        ..Resources::default()
    };
    let mut tables = RunTables::existing(package);
    let mut patch = RunFormatPatch::new();
    for (key, value) in props.iter() {
        let name = key.as_str();
        if !super::super::spec::STYLE_PROPS
            .iter()
            .any(|p| p.access.set && p.name.eq_ignore_ascii_case(name))
        {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "the requested RTF style property is not writable",
            )
            .with_property_wire(name.to_owned())
            .with_format(FileFormat::Rtf));
        }
        patch = run_property(file, patch, current, name, value, &mut tables)?;
    }
    // Conditional definitions can share a name. Never change an
    // ambiguous style, and check every matching role before a no-op.
    for (other, _) in matches {
        if !patch.is_empty() || !scripts::same_themes(package, Position::new(other), &props) {
            return Err(scripts::refusal(&props, ambiguous()));
        }
    }
    if patch.is_empty() && !props.is_empty() {
        return publish_format(file, native_edit(file, limits)?.commit()?, limits);
    }
    let native = file
        .0
        .package
        .set_style_format(Position::new(index), patch)
        .map_err(|error| match &error {
            litchi_rtf::edit::Error::Refused(reason)
                if reason.operation() == "set style font"
                    && props
                        .iter()
                        .any(|(k, _)| k.as_str().eq_ignore_ascii_case("font")) =>
            {
                Error::from(error)
                    .with_property_wire("font")
                    .with_suggestion(
                        "choose a non-symbol font whose character set preserves the RTF style name",
                    )
            },
            _ => scripts::refusal(&props, Error::from(error)),
        })?;
    publish_format(file, native, limits)
}
