//! Edit stylesheet entries by name.

use super::super::spec;
use super::{
    Code, Commit, Error, FileFormat, LimitKind, Position, Props, RUN_PATCH_BYTES, Resources,
    Result, Rtf, RunFormatPatch, RunTables, SemanticLimits, bound, native_edit, publish_format,
    run_property, scripts,
};
use super::{NewNode, Path, PathArg, Step, appearance, paragraph_properties};
use crate::Key;
use litchi_rtf::edit::ParagraphAppearance;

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
    let mut tables = RunTables::new(package);
    let (name, layout, patch) = parse(
        file,
        &props,
        style.is_character_style(),
        Some(super::super::Props::Style {
            doc: file,
            style,
            position: Position::new(index),
        }),
        current,
        &mut tables,
    )?;
    let name = name.filter(|n| *n != style.name);
    if let Some(name) = name {
        check_name(file, &props, name, Some(index))?;
    }
    // Conditional definitions can share a name. Never change an
    // ambiguous style, and check every matching role before a no-op.
    for (other, _) in matches {
        if name.is_some()
            || layout.is_some()
            || !patch.is_empty()
            || !scripts::same_themes(package, Position::new(other), &props)
        {
            return Err(scripts::refusal(&props, ambiguous()));
        }
    }
    if patch.is_empty() && name.is_none() && layout.is_none() && !props.is_empty() {
        return publish_format(file, native_edit(file, limits)?.commit()?, limits);
    }
    let key = props.iter().next().map(|(k, _)| k.as_str());
    bound(
        LimitKind::StagedBytes,
        tables.staged_bytes().saturating_add(RUN_PATCH_BYTES),
        limits.max_staged_bytes(),
    )?;
    let native = tables
        .commit(native_edit(file, limits)?, |edit| {
            edit.update_style(
                Position::new(index),
                name,
                &layout.unwrap_or_default(),
                patch,
            )
        })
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
            _ => scripts::named_refusal(scripts::key(&props, 0).or(key), Error::from(error)),
        })?;
    publish_format(file, native, limits)
}

pub(super) fn collection(path: &PathArg<'_>, name: &str) -> bool {
    path.is_absolute()
        && matches!(path.path().steps(), [s] if s.name().eq_ignore_ascii_case(name) && s.predicates().is_empty())
}

pub(crate) fn valid_name(name: &str) -> bool {
    !name.is_empty()
        && name.trim() == name
        && name.len() <= 253
        && name.parse::<u16>().is_err()
        && !name.contains([';', '/', '[', ']', ',', '>', '*', ':', '(', ')'])
        && !name.chars().any(char::is_control)
}

fn check_name(file: &Rtf, props: &Props<'_>, name: &str, except: Option<usize>) -> Result<()> {
    let key = props
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case("name"))
        .map_or("name", |(k, _)| k.as_str());
    if !valid_name(name) {
        return Err(Error::new(
            Code::InvalidValue,
            "choose a nonnumeric RTF style name without path separators or semicolons",
        )
        .with_property_wire(key));
    }
    if file
        .package()
        .styles()
        .iter()
        .enumerate()
        .any(|(i, s)| Some(i) != except && s.name.eq_ignore_ascii_case(name))
    {
        return Err(appearance::unsupported(
            key,
            "choose a unique RTF style name",
        ));
    }
    Ok(())
}

fn parse<'a>(
    file: &Rtf,
    props: &'a Props<'_>,
    character: bool,
    existing: Option<super::super::Props<'_>>,
    current: Resources<'_>,
    tables: &mut RunTables,
) -> Result<(Option<&'a str>, Option<ParagraphAppearance>, RunFormatPatch)> {
    let mut paragraph = Props::new();
    let mut run = RunFormatPatch::new();
    let mut name = None;
    let mut seen = 0u128;
    let mut unchanged = existing.is_some();
    for (key, value) in props.iter() {
        let wire = key.as_str();
        let Some((i, field)) = spec::STYLE_PROPS
            .iter()
            .enumerate()
            .find(|(_, s)| s.name.eq_ignore_ascii_case(wire))
        else {
            return Err(appearance::unsupported(wire, "unknown RTF style property"));
        };
        if seen & (1 << i) != 0 {
            return Err(appearance::unsupported(
                wire,
                "assign each RTF style property once",
            ));
        }
        seen |= 1 << i;
        if !(if existing.is_none() {
            field.access.add
        } else {
            field.access.set
        }) {
            return Err(appearance::unsupported(
                wire,
                "choose a writable RTF style property",
            ));
        }
        // Compare the whole request against the same original declarations.
        // Writing an inherited value locally would freeze it in the child.
        if unchanged {
            unchanged = existing
                .as_ref()
                .and_then(|s| s.get(i))
                .is_some_and(|before| {
                    matches!(
                        value.with_coerced(field.ty, |v| Ok(
                            v.is_some_and(|v| crate::node::Value::from(v) == before)
                        )),
                        Ok(true)
                    )
                });
            if unchanged && props.len() == 1 {
                continue;
            }
        }
        if i == 0 {
            name = Some(value.as_text().ok_or_else(|| {
                Error::new(Code::InvalidValue, "expected an RTF style name")
                    .with_property_wire(wire)
            })?);
        } else if i == 1 {
            continue;
        } else if let Some((_, p)) = appearance::field(wire)
            && p.access.set
            && !(character && field.name == "fill")
        {
            if character {
                return Err(appearance::unsupported(
                    wire,
                    "choose a paragraph style for paragraph formatting",
                ));
            }
            paragraph.push(key.reborrow(), value.reborrow());
        } else {
            run = run_property(file, run, current, wire, value, tables)?;
        }
    }
    let layout = if paragraph.is_empty() {
        None
    } else {
        let fields = paragraph_properties(&paragraph)?;
        let mut p = appearance::parse(file, &fields, tables)?;
        if super::lists::requested(&fields) {
            super::lists::Planner::default().plan(file, tables, &fields, None, None, &mut p)?;
        }
        Some(p)
    };
    if unchanged {
        return Ok((None, None, RunFormatPatch::new()));
    }
    Ok((name, layout, run))
}

pub(super) fn add(
    file: &Rtf,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let props = node.props();
    let character = match props.get(Key::wire("type")) {
        None => false,
        Some(v) => match v.as_text() {
            Some(s) if s.eq_ignore_ascii_case("character") => true,
            Some(s) if s.eq_ignore_ascii_case("paragraph") => false,
            Some(s)
                if ["table", "section"]
                    .iter()
                    .any(|t| t.eq_ignore_ascii_case(s)) =>
            {
                return Err(appearance::unsupported(
                    "type",
                    "choose a paragraph or character style",
                ));
            },
            _ => {
                return Err(Error::new(Code::InvalidValue, "invalid RTF style type")
                    .with_property_wire("type"));
            },
        },
    };
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    scripts::validate(props, 0)?;
    let mut tables = RunTables::new(file.package());
    let (name, layout, run) = parse(
        file,
        props,
        character,
        None,
        Resources::default(),
        &mut tables,
    )?;
    let name = name.ok_or_else(|| {
        Error::new(Code::MissingProperty, "supply an RTF style name").with_property_wire("name")
    })?;
    check_name(file, props, name, None)?;
    bound(
        LimitKind::StagedBytes,
        tables
            .staged_bytes()
            .saturating_add(RUN_PATCH_BYTES + name.len()),
        limits.max_staged_bytes(),
    )?;
    let commit = tables
        .add_style(name, character, &layout.unwrap_or_default(), run)
        .map_err(Error::from)?;
    Ok((
        publish_format(file, commit, limits)?,
        Path::from_steps([Step::new("styles"), Step::new(name.to_owned())]),
    ))
}

pub(super) fn remove(
    file: &Rtf,
    style: &litchi_rtf::style::Style<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let index = file
        .package()
        .styles()
        .iter()
        .position(|s| std::ptr::eq(s, style))
        .ok_or_else(|| Error::new(Code::PathNotFound, "missing RTF style"))?;
    let commit = file.package().remove_style(Position::new(index))?;
    publish_format(file, commit, limits)
}
