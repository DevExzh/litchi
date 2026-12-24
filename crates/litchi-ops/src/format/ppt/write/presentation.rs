//! Presentation settings, theme color assignments and master backgrounds.
use super::super::{elements, metadata, spec};
use super::{
    Code, Error, FileFormat, Kind, LimitKind, Node, Operation, Plan, Props, Result, Scalar,
    SemanticLimits, admit_slide_props, bound, invalid_geometry, master_from_emu,
    unsupported_target,
};

pub(super) fn dimension_plan(
    root: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Plan>> {
    use spec::{DimensionSetter, PRESENTATION_TABLE};
    if props.is_empty() {
        return Ok(Vec::new());
    }
    bound(
        LimitKind::StagedBytes,
        size_of::<litchi_ppt::DocumentDimensions>(),
        limits.max_staged_bytes(),
    )?;
    let mut size = root
        .file()
        .slide_dimensions()?
        .ok_or_else(|| unsupported_target("PPT presentation has no unique slide dimensions"))?;
    let original = size;
    let mut preset = None;
    let mut explicit = false;
    let mut notes = None;
    let mut prefs = litchi_ppt::slide_order::Preferences::default();
    let mut album = litchi_ppt::PhotoAlbumChange::default();
    let mut colors = [None; 8];
    let mut enabled = None;
    let mut assigned = 0u64;
    for (key, value) in props.iter() {
        let name = if root.element() == Kind::Theme {
            let slot = spec::THEME_PROPS
                .iter()
                .position(|p| key.eq_ignore_ascii_case(p.name))
                .filter(|i| *i < 12)
                .ok_or_else(|| unsupported_target("only legacy scheme colors are editable"))?;
            spec::ROOT_THEME[slot].name
        } else {
            key.as_str()
        };
        let (index, entry) = PRESENTATION_TABLE.resolve(name).map_err(|e| {
            e.with_format(FileFormat::Ppt)
                .with_property_wire(key.as_str().to_owned())
        })?;
        if assigned & (1 << index) != 0 {
            return Err(Error::new(
                Code::InvalidArgument,
                "a PPT slide dimension was assigned more than once",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire(entry.spec.name));
        }
        assigned |= 1 << index;
        entry
            .prepare(Operation::Set, value, |setter, value| {
                if let DimensionSetter::Scheme(index) = setter {
                    let Some(Scalar::Color(color)) = value else {
                        return Err(invalid_geometry("expected a color"));
                    };
                    let crate::value::Base::Rgb(rgb) = color.base() else {
                        return Err(invalid_geometry("expected an RGB color"));
                    };
                    if rgb.alpha() != 255 || !color.transforms().is_empty() {
                        return Err(invalid_geometry("expected an opaque RGB color"));
                    }
                    let slot = litchi_ppt::theme::SLIDE_SCHEME_SLOTS[index] as usize;
                    let value = [rgb.red(), rgb.green(), rgb.blue()];
                    // Only legacy decks share slots. On embedded themes the roles
                    // can differ, so compare all requested values before the native
                    // editor refuses any actual change to the theme.
                    if colors[slot].replace(value).is_some_and(|old| old != value)
                        && !has_round_trip_theme(root.file().reader()?)?
                    {
                        return Err(invalid_geometry(
                            "these theme roles share a PPT scheme color",
                        ));
                    }
                    return Ok(());
                }
                if matches!(setter, DimensionSetter::PhotoAlbum) {
                    use spec::{ALBUM_FRAME, ALBUM_LAYOUT};
                    let invalid = || Error::new(Code::InvalidValue, "invalid photo album setting");
                    match (entry.spec.name, value) {
                        ("photoAlbum.enabled", Some(Scalar::Bool(flag))) => enabled = Some(flag),
                        ("photoAlbum.useGrayscale", Some(Scalar::Bool(flag))) => {
                            album.use_grayscale = Some(flag)
                        },
                        ("photoAlbum.hasCaptions", Some(Scalar::Bool(flag))) => {
                            album.has_captions = Some(flag)
                        },
                        ("photoAlbum.layout", Some(Scalar::Token(token))) => {
                            let index = ALBUM_LAYOUT
                                .values()
                                .iter()
                                .position(|&v| v == token)
                                .ok_or_else(invalid)?;
                            album.layout = Some(litchi_ppt::PhotoAlbumLayout::ALL[index]);
                        },
                        ("photoAlbum.frameShape", Some(Scalar::Token(token))) => {
                            let index = ALBUM_FRAME
                                .values()
                                .iter()
                                .position(|&v| v == token)
                                .ok_or_else(invalid)?;
                            album.frame_shape = Some(litchi_ppt::PhotoAlbumFrameShape::ALL[index]);
                        },
                        _ => return Err(invalid()),
                    }
                    return Ok(());
                }
                if matches!(setter, DimensionSetter::Preference) {
                    return metadata::preference(root.file(), &mut prefs, entry.spec.name, value);
                }
                if let (DimensionSetter::SlideSize, Some(Scalar::Token(token))) = (setter, &value) {
                    preset = spec::SLIDE_SIZE
                        .values()
                        .iter()
                        .position(|name| name == token);
                    return Ok(());
                }
                let Some(Scalar::Length(length)) = value else {
                    unreachable!("PPT dimension coercion requires a length")
                };
                let master = master_from_emu(length.emu(), entry.spec.name)?;
                let native = i32::try_from(master)
                    .map_err(|_| invalid_geometry("PPT dimension exceeds the native range"))?;
                match setter {
                    DimensionSetter::NotesWidth | DimensionSetter::NotesHeight => {
                        if notes.is_none() {
                            notes = root.file().reader()?.document_atom()?.map(|a| a.notes_size);
                        }
                        let page = notes
                            .as_mut()
                            .ok_or_else(|| unsupported_target("missing PPT notes dimensions"))?;
                        if matches!(setter, DimensionSetter::NotesWidth) {
                            page.width = native;
                        } else {
                            page.height = native;
                        }
                    },
                    DimensionSetter::Width => {
                        size.width = native;
                        explicit = true;
                    },
                    DimensionSetter::Height => {
                        size.height = native;
                        explicit = true;
                    },
                    _ => return Err(unsupported_target("unexpected document setting")),
                }
                Ok(())
            })
            .map_err(|e| {
                if e.code() == Code::InvalidValue
                    && matches!(entry.spec.name, "notesWidth" | "notesHeight")
                {
                    return invalid_geometry(
                        "PPT notes dimensions must be lengths from 1 to 56 inches",
                    )
                    .with_property_wire(entry.spec.name);
                }
                e.with_format(FileFormat::Ppt)
                    .with_property_wire(entry.spec.name)
            })?;
    }
    if prefs.print.is_some()
        && props
            .iter()
            .filter(|(k, _)| {
                k.as_str()
                    .get(..6)
                    .is_some_and(|prefix| prefix.eq_ignore_ascii_case("print."))
            })
            .count()
            != 5
        && litchi_ppt::PrintOptions::parse(root.file().reader()?.live_document_ref()?)?.is_none()
    {
        return Err(unsupported_target(
            "supply all five print properties to create missing print settings",
        ));
    }
    let mut plans = Vec::new();
    if colors.iter().any(Option::is_some) {
        plans.push(Plan::Scheme(colors));
    }
    if enabled == Some(false) {
        if album != Default::default() {
            return Err(Error::new(
                Code::InvalidArgument,
                "cannot set fields while clearing the photo album",
            )
            .with_format(FileFormat::Ppt));
        }
        plans.push(Plan::PhotoAlbum(None));
    } else if enabled.is_some() || album != Default::default() {
        plans.push(Plan::PhotoAlbum(Some(album)));
    }
    if preset.is_some() && explicit {
        return Err(invalid_geometry(
            "set slideSize separately from slideWidth and slideHeight",
        ));
    }
    let kind = preset.map(|index| {
        let (kind, width, height) = metadata::PRESETS[index];
        if kind != litchi_ppt::SlideSizeType::Custom {
            size = litchi_ppt::DocumentDimensions { width, height };
        }
        kind
    });
    if size != original || kind.is_some() || notes.is_some() {
        plans.push(Plan::Dimensions(size, kind, notes));
    }
    if prefs != Default::default() {
        plans.push(Plan::Preferences(prefs));
    }
    Ok(plans)
}

pub(super) fn master_id(node: &Node<'_>) -> Result<u32> {
    if let Some(elements::Element::Master(m)) = node.element_item()
        && let Some(id) = m.id
    {
        return Ok(id);
    }
    Err(unsupported_target("missing slide master"))
}

pub(super) fn master_plans(
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Plan>> {
    for (k, _) in props.iter() {
        if ![
            "name",
            "background",
            "background.alpha",
            "background.mode",
            "background.scale",
        ]
        .iter()
        .any(|n| k.eq_ignore_ascii_case(n))
        {
            return Err(
                Error::new(Code::UnsupportedProperty, "unsupported PPT master property")
                    .with_property_wire(k.as_str()),
            );
        }
    }
    let values = admit_slide_props(nodes, props, limits)?;
    let mut plans = Vec::new();
    for node in nodes {
        let id = master_id(node)?;
        if let Some(name) = &values.name {
            plans.push(Plan::MasterName(id, name.clone()));
        }
        if let Some(fill) = &values.background {
            plans.push(Plan::MasterBackground(id, fill.clone()));
        }
    }
    Ok(plans)
}

pub(super) fn named_error(error: Error, key: &str) -> Error {
    let error = if error.code() == Code::UnsupportedCapability {
        Error::new(Code::UnsupportedProperty, error.message().to_owned())
            .with_format(FileFormat::Ppt)
    } else {
        error
    };
    error.with_property_wire(key)
}

fn has_round_trip_theme(reader: &litchi_ppt::Presentation) -> Result<bool> {
    let embedded = |record: &litchi_ppt::Record| {
        use litchi_ppt::RecordType::{RoundTripColorMapping12Atom, RoundTripTheme12Atom};
        record.children.iter().any(|child| {
            matches!(
                child.record_type,
                RoundTripTheme12Atom | RoundTripColorMapping12Atom
            )
        })
    };
    let masters = reader.masters()?;
    if masters.main().iter().any(|m| embedded(m.record()))
        || masters.title().iter().any(|m| embedded(m.record()))
    {
        return Ok(true);
    }
    for index in 0..reader.slide_count() {
        if let Some(slide) = reader.slide_at(index)?
            && embedded(slide.record())
        {
            return Ok(true);
        }
    }
    Ok(false)
}
