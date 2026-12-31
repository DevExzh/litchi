//! Keep the legacy animation, the timing tree and its compatibility hash
//! together. Other slide tags, builds and unrelated timing nodes stay intact.
mod sequence;
use super::{Result, unsupported, wire};
use crate::animation::{
    ExtendedTimeNode as Node, Hash10, LegacyAnimationAtom, LegacyAnimationBuild, TimeModifier,
    TimeNodeProperty as Property, TimeNodePropertyList, TimeVisualElement, TimeVisualElementKind,
    write_animation_info_atom, write_extended_time_node,
};
use crate::external_media::{
    Settings,
    playback::{automatic, command, main_sequence, refers},
};
use crate::slide_order::objects::filter;
use crate::{RecordType as T, binary_tag_edit, slide::Slide};

pub(super) fn conflict() -> super::Error {
    super::Error::Refused(super::Refusal::UnsupportedElement {
        element: "media playback",
        reason: "the clip shares an animation sequence. Separate the effects in PowerPoint",
    })
}

/// If the extended tree is absent or stale, PowerPoint plays the legacy
/// effects and ignores the volume. Refreshing the hash alone would
/// suppress every legacy effect that is missing from the tree.
pub(super) fn check_volume(page: &Slide<'_>) -> Result<()> {
    let animations = page.animations()?;
    if animations.is_empty() {
        return Ok(());
    }
    let mut expected = Hash10::from_animations(animations)?.hash();
    for shape in page.shapes()? {
        if shape
            .as_media_frame()
            .and_then(|p| p.external_object_id())
            .is_some()
            && !animations.iter().any(|a| a.shape_id == shape.id())
        {
            expected ^= Hash10::media(shape.id(), None)?;
        }
    }
    if page
        .animation_extension()?
        .and_then(|ext| ext.animation_hash)
        .unwrap_or_default()
        != expected
    {
        return Err(super::Error::Refused(super::Refusal::UnsupportedElement {
            element: "volume",
            reason: "PowerPoint ignores volume on this slide with legacy animations. Resave the slide in PowerPoint first",
        }));
    }
    Ok(())
}

pub(in crate::slide_order) fn legacy(
    slide: &Slide<'_>,
    id: u32,
) -> Result<Option<LegacyAnimationAtom>> {
    Ok(slide
        .animations()?
        .iter()
        .find(|a| a.shape_id == id)
        .and_then(|a| a.animation.legacy_atom.clone()))
}

pub(super) fn update_legacy(
    old: Option<&LegacyAnimationAtom>,
    settings: Settings,
) -> Result<Option<LegacyAnimationAtom>> {
    if settings.auto_play.is_none() && old.is_none_or(|a| !a.play) {
        return Ok(old.cloned());
    }
    let auto = settings
        .auto_play
        .unwrap_or_else(|| old.is_some_and(|a| a.play));
    if !auto
        && old.is_some_and(|a| {
            a.has_sound || a.stop_sound || a.build_type != LegacyAnimationBuild::NoBuild
        })
    {
        return Err(conflict());
    }
    if !auto {
        return Ok(None);
    }
    let mut atom = old.cloned().unwrap_or(LegacyAnimationAtom {
        dim_color: 0x07000000,
        order_id: 2,
        slide_count: 0,
        ..Default::default()
    });
    atom.play = true;
    // Without a new start mode, a clip in the click sequence stays there.
    if settings.auto_play.is_some() {
        atom.automatic = true;
    }
    if let Some(n) = settings.slides {
        atom.slide_count = n
    }
    if let Some(h) = settings.hide {
        atom.hide_while_not_playing = h
    }
    Ok(Some(atom))
}

pub(super) fn animate(
    shape: &[u8],
    old: Option<&LegacyAnimationAtom>,
    new: Option<&LegacyAnimationAtom>,
) -> Result<Vec<u8>> {
    if old == new {
        return Ok(shape.to_vec());
    }
    let atom = new.map(write_animation_info_atom).transpose()?;
    filter(shape, &mut |data| {
        if wire::record_type(data)? != 0xf011 {
            return Ok(None);
        }
        let mut payload = Vec::new();
        let mut found = false;
        for r in wire::children(data)? {
            let r = r?;
            match T::from(wire::record_type(r)?) {
                T::AnimationInfo => {
                    if found || old.is_none() {
                        return Err(conflict());
                    }
                    found = true;
                    if let Some(atom) = &atom {
                        let updated = filter(r, &mut |field| {
                            if wire::record_type(field)? != T::AnimationInfoAtom.as_u16() {
                                return Ok(None);
                            }
                            if field.len() != 36 {
                                return Err(conflict());
                            }
                            let mut copy = field.to_vec();
                            for i in [12, 13, 26, 27] {
                                copy[i] = atom[i]
                            }
                            Ok(Some(copy))
                        })?
                        .ok_or_else(conflict)?;
                        payload.extend(updated);
                    } else if r.len() != 44 {
                        return Err(conflict());
                    }
                },
                T::ExternalObjectRefAtom if old.is_none() => {
                    payload.extend(r);
                    if let Some(atom) = &atom {
                        payload.extend(wire::encode(T::AnimationInfo.as_u16(), 15, 0, atom)?)
                    }
                },
                _ => payload.extend(r),
            }
        }
        if found != old.is_some() {
            return Err(conflict());
        }
        Ok(Some(wire::rebuild(data, &payload)?))
    })?
    .ok_or_else(conflict)
}

fn set_track(track: &mut Node, settings: Settings) {
    let props = &mut track
        .properties
        .get_or_insert_with(|| TimeNodePropertyList { properties: vec![] })
        .properties;
    if let Some(v) = settings.volume {
        props.retain(|p| !matches!(p, Property::MediaVolume(_)));
        props.push(Property::MediaVolume(v as f32 / 100_000.));
    }
    if let Some(n) = settings.slides {
        props.retain(|p| !matches!(p, Property::SlideCount(_)));
        if n > 0 {
            props.push(Property::SlideCount(i32::from(n)))
        }
    }
    if let Some(h) = settings.hide {
        props.retain(|p| !matches!(p, Property::HideWhenStopped(_)));
        if h {
            props.push(Property::HideWhenStopped(true))
        }
    }
    if let Some(l) = settings.loop_playback {
        track
            .modifiers
            .retain(|m| !matches!(m, TimeModifier::RepeatCount(_)));
        if l {
            track
                .modifiers
                .push(TimeModifier::RepeatCount(f32::MAX.to_bits()))
        }
    }
}

pub(in crate::slide_order) fn rewrite(
    page: &[u8],
    id: u32,
    hash_delta: u32,
    change: Option<(bool, Settings)>,
) -> Result<Vec<u8>> {
    let tag = binary_tag_edit::locate(page, T::Slide.as_u16(), "___PPT10", "src")?;
    let mut records = Vec::new();
    let mut hash = 0;
    let mut root = None;
    let mut builds = None;
    for &r in tag.records() {
        match T::from(wire::record_type(r)?) {
            T::HashCode10Atom => hash = Hash10::parse_bytes(r)?.hash(),
            T::ExtTimeNode => {
                if root.replace(r).is_some() {
                    return Err(conflict());
                }
            },
            T::BuildList => {
                if builds.replace(r).is_some() {
                    return Err(conflict());
                }
            },
            _ => records.push(r.to_vec()),
        }
    }
    let empty;
    let root = if let Some(root) = root {
        root
    } else {
        empty = write_extended_time_node(&sequence::root())?;
        &empty
    };
    let (record, _) = crate::Record::parse(root, 0, &Default::default())?;
    let parsed = crate::animation::parse_extended_time_node(&record)
        .map_err(|_|unsupported("the slide's timing tree cannot be read. Resave it in PowerPoint before editing playback"))?;
    let target = |movie| TimeVisualElement::Shape {
        kind: if movie {
            TimeVisualElementKind::Video
        } else {
            TimeVisualElementKind::Audio
        },
        shape_id_ref: id,
        data1: -1,
        data2: -1,
    };
    // Keep all the existing triggers on a level or repeat change.
    // A movie that already starts automatically can also pause on click.
    let mut start = change.and_then(|(movie, s)| {
        let matches = parsed.children.iter().any(|n| match s.auto_play {
            None => command(n, id),
            Some(true) => main_sequence(n) && automatic(n, id),
            Some(false) => !main_sequence(n) && command(n, id),
        });
        (!matches).then(|| sequence::start(target(movie), s.auto_play.unwrap_or(false)))
    });
    let switch = start.is_some();
    let existing_main = parsed.children.iter().any(main_sequence);
    let mut nodes = parsed.children.into_iter();
    let mut track = false;
    let mut data = Vec::new();
    for field in wire::children(root)? {
        let field = field?;
        if wire::record_type(field)? != T::ExtTimeNode.as_u16() {
            data.extend(field);
            continue;
        }
        if !existing_main
            && start.as_ref().is_some_and(main_sequence)
            && let Some(sequence) = start.take()
        {
            data.extend(write_extended_time_node(&sequence)?);
        }
        let mut child = nodes.next().ok_or_else(conflict)?;
        if child.visual_target.as_ref().is_some_and(|t| refers(t, id)) {
            if track {
                return Err(conflict());
            }
            track = true;
            if let Some((_, settings)) = change {
                set_track(&mut child, settings);
                data.extend(write_extended_time_node(&child)?);
            }
            continue;
        }
        let remove = change.is_none_or(|(_, s)| {
            s.auto_play
                .is_some_and(|auto| if auto { switch } else { main_sequence(&child) })
        });
        let updated;
        let field = if remove && command(&child, id) {
            let mut children = child.children.iter();
            let mut kept = 0;
            updated = filter(field, &mut |r| {
                if wire::record_type(r)? != T::ExtTimeNode.as_u16() {
                    return Ok(None);
                }
                let group = children.next().ok_or_else(conflict)?;
                if !command(group, id) {
                    kept += 1;
                    return Ok(None);
                }
                if !sole_command(group, id) {
                    return Err(conflict());
                }
                Ok(Some(Vec::new()))
            })?
            .ok_or_else(conflict)?;
            if kept == 0 && !(main_sequence(&child) && start.as_ref().is_some_and(main_sequence)) {
                continue;
            }
            updated.as_slice()
        } else {
            field
        };
        if main_sequence(&child) && start.as_ref().is_some_and(main_sequence) {
            let mut payload = wire::payload(field)?.to_vec();
            let seq = start.take().ok_or_else(conflict)?;
            payload.extend(write_extended_time_node(&seq.children[0])?);
            data.extend(wire::rebuild(field, &payload)?);
        } else {
            data.extend(field);
        }
    }
    if let Some(seq) = start {
        data.extend(write_extended_time_node(&seq)?)
    }
    if let Some((movie, settings)) = change
        && !track
    {
        let mut media = sequence::track(target(movie));
        set_track(&mut media, settings);
        data.extend(write_extended_time_node(&media)?);
    }
    records.push(Hash10::new(hash ^ hash_delta).to_bytes());
    records.push(wire::rebuild(root, &data)?);
    records.push(builds.map_or_else(
        || wire::encode(T::BuildList.as_u16(), 15, 0, &[]),
        |r| Ok(r.to_vec()),
    )?);
    tag.rebuild(page, &records, &crate::comments::edit::BEFORE_PROG_TAGS)
}

fn sole_command(node: &Node, id: u32) -> bool {
    if !node.sub_effects.is_empty() {
        return false;
    }
    if let [child] = node.children.as_slice() {
        return sole_command(child, id);
    }
    node.children.is_empty() && command(node, id)
}
