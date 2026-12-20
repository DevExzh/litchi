//! On/off settings and embedded sounds of shape click and hover actions.

use litchi_core::Position;
use litchi_opc::PackURI;
use litchi_opc::constants::relationship_type as rt;

use crate::actions::{self, Flag, Kind, Limits, Setting, SoundFile, Trigger};
use crate::hyperlinks::{Link, Target};
use crate::{Package, Result};

const SLIDE: &str = "/ppt/slides/slide1.xml";

fn uri(name: &str) -> PackURI {
    PackURI::new(name).unwrap()
}

fn reopen(package: &Package) -> Package {
    Package::from_bytes(&package.to_bytes().unwrap()).unwrap()
}

fn next() -> Link {
    Link {
        target: Target::Action("ppaction://hlinkshowjump?jump=nextslide".into()),
        tooltip: None,
    }
}

/// A deck of two slides; the first holds a text box whose shape-wide click
/// (on `p:cNvPr` and its run) is the next-slide jump.
fn deck() -> Package {
    let source = Package::new().unwrap();
    let mut edit = source.edit().unwrap();
    for at in 0..2 {
        let slide = edit.insert_slide(Position::new(at), "Blank").unwrap();
        edit.add_text_box(slide.name(), "Docs", (0, 0, 914_400, 914_400))
            .unwrap();
    }
    assert!(
        edit.set_shape_hyperlink(0_usize, 0_usize, Some(&next()))
            .unwrap()
    );
    reopen(&edit.commit().unwrap().into_package())
}

fn slide_xml(package: &Package) -> String {
    String::from_utf8(package.opc.get_part(&uri(SLIDE)).unwrap().blob().to_vec()).unwrap()
}

fn rewrite_slide(package: &mut Package, rewrite: impl FnOnce(String) -> String) {
    let xml = slide_xml(package);
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&uri(SLIDE))
        .unwrap()
        .set_blob(rewrite(xml).into_bytes());
    *package = reopen(package);
}

fn settings(package: &Package, trigger: Trigger) -> Vec<Setting> {
    let part = package.opc.get_part(&uri(SLIDE)).unwrap();
    actions::load_slide_action_settings(&package.opc, 0, part, &mut Limits::default())
        .unwrap()
        .into_iter()
        .filter(|setting| setting.trigger() == trigger)
        .collect()
}

fn audio_rels(package: &Package) -> Vec<String> {
    package
        .opc
        .get_part(&uri(SLIDE))
        .unwrap()
        .rels()
        .iter()
        .filter(|relationship| relationship.reltype() == rt::AUDIO)
        .map(|relationship| relationship.target_ref().to_owned())
        .collect()
}

fn audio_parts(package: &Package) -> Vec<String> {
    package
        .opc
        .iter_parts()
        .map(|part| part.partname().as_str().to_owned())
        .filter(|name| name.starts_with("/ppt/media/audio"))
        .collect()
}

/// A small RIFF WAVE file: 8 kHz mono 8-bit PCM, `samples` long.
fn wave(samples: u8) -> Vec<u8> {
    let data = vec![0x80_u8; usize::from(samples)];
    let mut out = b"RIFF".to_vec();
    out.extend_from_slice(&(36 + u32::from(samples)).to_le_bytes());
    out.extend_from_slice(b"WAVEfmt ");
    out.extend_from_slice(&16_u32.to_le_bytes());
    out.extend_from_slice(&1_u16.to_le_bytes());
    out.extend_from_slice(&1_u16.to_le_bytes());
    out.extend_from_slice(&8_000_u32.to_le_bytes());
    out.extend_from_slice(&8_000_u32.to_le_bytes());
    out.extend_from_slice(&1_u16.to_le_bytes());
    out.extend_from_slice(&8_u16.to_le_bytes());
    out.extend_from_slice(b"data");
    out.extend_from_slice(&u32::from(samples).to_le_bytes());
    out.extend_from_slice(&data);
    out
}

#[test]
fn each_flag_sets_reads_back_and_clears_to_the_original_bytes() -> Result<()> {
    let base = deck();
    let original = slide_xml(&base);
    for (flag, attribute) in [
        (Flag::HighlightClick, r#"highlightClick="1""#),
        (Flag::History, r#"history="0""#),
        (Flag::EndSound, r#"endSnd="1""#),
    ] {
        let value = !flag.default_value();
        let mut edit = base.edit()?;
        assert!(edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, flag, value)?);
        let package = reopen(&edit.commit()?.into_package());
        // Written on the shape's click and on its run's.
        assert_eq!(
            slide_xml(&package).matches(attribute).count(),
            2,
            "{flag:?}"
        );
        let clicks = settings(&package, Trigger::Click);
        assert_eq!(clicks.len(), 2);
        assert!(clicks.iter().all(|setting| setting.flag(flag) == value));
        // The action itself is kept.
        assert!(
            clicks
                .iter()
                .all(|setting| { setting.kind() == Kind::SlideShowJump(actions::Jump::NextSlide) })
        );

        // Equal again: an exact no-op.
        let mut edit = package.edit()?;
        assert!(!edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, flag, value)?);
        // Back to the default: the attribute goes and the bytes return.
        assert!(edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, flag, !value)?);
        let cleared = reopen(&edit.commit()?.into_package());
        assert_eq!(slide_xml(&cleared), original, "{flag:?}");
        assert!(
            settings(&cleared, Trigger::Click)
                .iter()
                .all(|setting| setting.flag(flag) == flag.default_value())
        );
    }
    // The default on a fresh action is a no-op.
    let mut edit = base.edit()?;
    assert!(!edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, Flag::History, true)?);
    Ok(())
}

#[test]
fn a_hover_flag_is_written_on_the_hover_alone() -> Result<()> {
    let mut edit = deck().edit()?;
    // No hover yet.
    assert!(
        edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Hover, Flag::HighlightClick, true)
            .is_err()
    );
    assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, Some(&next()))?);
    assert!(edit.set_shape_action_flag(
        0_usize,
        0_usize,
        Trigger::Hover,
        Flag::HighlightClick,
        true
    )?);
    let package = reopen(&edit.commit()?.into_package());
    let hovers = settings(&package, Trigger::Hover);
    assert_eq!(hovers.len(), 1);
    assert!(hovers[0].flag(Flag::HighlightClick));
    assert!(
        settings(&package, Trigger::Click)
            .iter()
            .all(|setting| !setting.flag(Flag::HighlightClick))
    );
    Ok(())
}

#[test]
fn a_flag_on_a_shape_without_the_action_is_an_error() -> Result<()> {
    let source = Package::new()?;
    let mut edit = source.edit()?;
    let slide = edit.insert_slide(Position::new(0), "Blank")?;
    edit.add_text_box(slide.name(), "Plain", (0, 0, 914_400, 914_400))?;
    assert!(
        edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, Flag::EndSound, true)
            .is_err()
    );
    let sound = wave(4);
    let file = SoundFile {
        data: &sound,
        name: "a.wav",
    };
    assert!(
        edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))
            .is_err()
    );
    Ok(())
}

#[test]
fn action_sound_skips_a_case_equivalent_transition_sound() -> Result<()> {
    let mut base = deck();
    let existing = uri("/ppt/media/Audio1.WAV");
    let opc = std::sync::Arc::make_mut(&mut base.opc);
    opc.add_part(Box::new(litchi_opc::BlobPart::new(
        existing.clone(),
        "audio/wav".into(),
        wave(4),
    )));
    let id = opc
        .get_part_mut(&uri(SLIDE))?
        .relate_to("../media/Audio1.WAV", rt::AUDIO);
    rewrite_slide(&mut base, |xml| {
        xml.replace(
            "</p:sld>",
            &format!(r#"<p:transition><p:sndAc><p:stSnd><p:snd r:embed="{id}" name="intro.wav"/></p:stSnd></p:sndAc></p:transition></p:sld>"#),
        )
    });

    let mut edit = base.edit()?;
    let chime = wave(8);
    let file = SoundFile {
        data: &chime,
        name: "chime.wav",
    };
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))?);
    let package = reopen(&edit.commit()?.into_package());
    let added = uri("/ppt/media/audio2.wav");
    assert_eq!(package.opc.get_part(&existing)?.blob(), wave(4));
    assert_eq!(package.opc.get_part(&added)?.blob(), chime);
    let clicks = settings(&package, Trigger::Click);
    assert_eq!(
        clicks[0]
            .sound()
            .unwrap()
            .target()
            .and_then(actions::Target::part_name),
        Some(&added)
    );
    Ok(())
}

#[test]
fn a_sound_adds_replaces_and_removes_its_part() -> Result<()> {
    let base = deck();
    let original = slide_xml(&base);
    let chime = wave(8);
    let mut edit = base.edit()?;
    let file = SoundFile {
        data: &chime,
        name: "chime & bell.wav",
    };
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(audio_parts(&package), ["/ppt/media/audio1.wav"]);
    assert_eq!(audio_rels(&package), ["../media/audio1.wav"]);
    let part = package.opc.get_part(&uri("/ppt/media/audio1.wav"))?;
    assert_eq!(part.content_type(), "audio/wav");
    assert_eq!(part.blob(), chime.as_slice());
    let clicks = settings(&package, Trigger::Click);
    assert_eq!(clicks.len(), 2);
    for setting in &clicks {
        let sound = setting.sound().unwrap();
        assert_eq!(sound.name(), Some("chime & bell.wav"));
        assert_eq!(
            sound.target().and_then(actions::Target::part_name),
            Some(&uri("/ppt/media/audio1.wav"))
        );
    }

    // Equal bytes and name: an exact no-op.
    let mut edit = package.edit()?;
    assert!(!edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))?);
    // A different file replaces the part.
    let gong = wave(16);
    let replacement = SoundFile {
        data: &gong,
        name: "gong.wav",
    };
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&replacement))?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(audio_parts(&package).len(), 1);
    assert_eq!(audio_rels(&package).len(), 1);
    let clicks = settings(&package, Trigger::Click);
    let name = clicks[0]
        .sound()
        .and_then(actions::Sound::target)
        .and_then(actions::Target::part_name)
        .unwrap()
        .clone();
    assert_eq!(package.opc.get_part(&name)?.blob(), gong.as_slice());
    assert_eq!(clicks[1].sound().unwrap().name(), Some("gong.wav"));

    // Removal leaves the action, without its sound, part or relationship.
    let mut edit = package.edit()?;
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, None)?);
    assert!(!edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, None)?);
    let package = reopen(&edit.commit()?.into_package());
    assert!(audio_parts(&package).is_empty());
    assert!(audio_rels(&package).is_empty());
    assert_eq!(slide_xml(&package), original);
    assert!(
        settings(&package, Trigger::Click)
            .iter()
            .all(|setting| setting.sound().is_none()
                && setting.kind() == Kind::SlideShowJump(actions::Jump::NextSlide))
    );
    Ok(())
}

#[test]
fn a_sound_precedes_an_extension_list_and_follows_the_action() -> Result<()> {
    let mut package = deck();
    rewrite_slide(&mut package, |xml| {
        xml.replacen(
            r#"action="ppaction://hlinkshowjump?jump=nextslide"/></p:cNvPr>"#,
            r#"action="ppaction://hlinkshowjump?jump=nextslide"><a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000000}"/></a:extLst></a:hlinkClick></p:cNvPr>"#,
            1,
        )
    });
    assert!(slide_xml(&package).contains("<a:extLst><a:ext uri="));
    let bell = wave(4);
    let mut edit = package.edit()?;
    let file = SoundFile {
        data: &bell,
        name: "bell.wav",
    };
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))?);
    assert!(edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, Flag::EndSound, true)?);
    let package = reopen(&edit.commit()?.into_package());
    let xml = slide_xml(&package);
    let sound = xml.find("<a:snd ").unwrap();
    let extension = xml.find("<a:extLst><a:ext uri=").unwrap();
    assert!(sound < extension);
    // A new target keeps the sound and the flags; removing the action
    // takes its sound part along.
    let mut edit = package.edit()?;
    let jump = Link {
        target: Target::Slide(Position::new(1)),
        tooltip: None,
    };
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, Some(&jump))?);
    let retargeted = reopen(&edit.commit()?.into_package());
    let clicks = settings(&retargeted, Trigger::Click);
    assert!(
        clicks
            .iter()
            .all(|setting| setting.kind() == Kind::SlideJump && setting.flag(Flag::EndSound))
    );
    assert!(clicks[0].sound().is_some());
    let mut edit = retargeted.edit()?;
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, None).is_err());
    // The extension list is content removing the click would lose; a
    // click without one goes with its sound.
    let mut package = retargeted;
    rewrite_slide(&mut package, |xml| {
        xml.replacen(
            r#"<a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000000}"/></a:extLst>"#,
            "",
            1,
        )
    });
    let mut edit = package.edit()?;
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, None)?);
    let removed = reopen(&edit.commit()?.into_package());
    assert!(audio_parts(&removed).is_empty());
    assert!(audio_rels(&removed).is_empty());
    Ok(())
}

#[test]
fn an_empty_relationship_id_reads_as_none_and_is_kept_by_edits() -> Result<()> {
    let base = deck();
    // The editor writes a relationship-free action with an empty id.
    assert!(slide_xml(&base).contains(r#"r:id="""#));
    for setting in settings(&base, Trigger::Click) {
        assert_eq!(setting.relationship_id(), None);
        assert_eq!(setting.target(), None);
        assert_eq!(
            setting.kind(),
            Kind::SlideShowJump(actions::Jump::NextSlide)
        );
    }
    let mut edit = base.edit()?;
    assert!(edit.set_shape_action_flag(
        0_usize,
        0_usize,
        Trigger::Click,
        Flag::HighlightClick,
        true
    )?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(
        slide_xml(&package).matches(r#"r:id="""#).count(),
        slide_xml(&base).matches(r#"r:id="""#).count()
    );
    Ok(())
}

#[test]
fn a_sound_must_be_a_wave_file() -> Result<()> {
    let mut edit = deck().edit()?;
    for data in [&b"ID3\x04\0\0\0\0\0\0"[..], b"RIFF\0\0\0\0AVI ", b""] {
        let file = SoundFile { data, name: "x" };
        assert!(
            edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))
                .is_err()
        );
    }
    let bell = wave(2);
    let file = SoundFile {
        data: &bell,
        name: "bad\u{1}name",
    };
    assert!(
        edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))
            .is_err()
    );
    Ok(())
}

#[test]
fn reading_flags_and_sounds_is_lenient() -> Result<()> {
    let mut package = deck();
    // A flag that is not a boolean reads as its default; a sound whose
    // relationship is missing has no target; `true` spells on.
    rewrite_slide(&mut package, |xml| {
        xml.replacen(
            r#"action="ppaction://hlinkshowjump?jump=nextslide"/></p:cNvPr>"#,
            r#"action="ppaction://hlinkshowjump?jump=nextslide" highlightClick="maybe" endSnd="true"><a:snd r:embed="rIdMissing" name="gone.wav"/></a:hlinkClick></p:cNvPr>"#,
            1,
        )
    });
    let clicks = settings(&package, Trigger::Click);
    assert!(!clicks[0].flag(Flag::HighlightClick));
    assert!(clicks[0].flag(Flag::EndSound));
    let sound = clicks[0].sound().unwrap();
    assert_eq!(sound.relationship_id(), "rIdMissing");
    assert_eq!(sound.target(), None);
    // An edit rewrites the value that is not a boolean.
    let mut edit = package.edit()?;
    assert!(edit.set_shape_action_flag(
        0_usize,
        0_usize,
        Trigger::Click,
        Flag::HighlightClick,
        false
    )?);
    // The shape's click already reads as on; its run's is written.
    assert!(edit.set_shape_action_flag(0_usize, 0_usize, Trigger::Click, Flag::EndSound, true)?);
    let package = reopen(&edit.commit()?.into_package());
    let xml = slide_xml(&package);
    assert!(!xml.contains("maybe"));
    assert_eq!(xml.matches(r#"endSnd="true""#).count(), 1);
    assert_eq!(xml.matches(r#"endSnd="1""#).count(), 1);
    Ok(())
}

#[test]
fn a_hover_sound_with_the_same_bytes_reuses_the_click_sound_part() -> Result<()> {
    let bell = wave(4);
    let file = SoundFile {
        data: &bell,
        name: "bell.wav",
    };
    let mut edit = deck().edit()?;
    assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, Some(&next()))?);
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, Some(&file))?);
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Hover, Some(&file))?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(audio_parts(&package), ["/ppt/media/audio1.wav"]);
    assert_eq!(audio_rels(&package).len(), 1);
    // The shared part stays while the hover still names it.
    let mut edit = package.edit()?;
    assert!(edit.set_shape_action_sound(0_usize, 0_usize, Trigger::Click, None)?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(audio_parts(&package), ["/ppt/media/audio1.wav"]);
    let hovers = settings(&package, Trigger::Hover);
    assert!(hovers[0].sound().and_then(actions::Sound::target).is_some());
    let mut edit = package.edit()?;
    assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, None)?);
    let package = reopen(&edit.commit()?.into_package());
    assert!(audio_parts(&package).is_empty());
    Ok(())
}
