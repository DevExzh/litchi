use super::*;

fn with_cues() -> Vec<u8> {
    let mut button = Shape::new(2, ShapeKind::Shape { text_box: true });
    button.xfrm = audio(2, WAV, None).xfrm;
    button.name = Some("Switch".into());
    button.text = Some(authoring::TextBody::plain("Switch"));
    let original = authored(vec![button, audio(3, WAV, None)]);
    rewrite_slide(&original, |xml| {
        let id = xml
            .split_once("<a:audioFile r:link=\"")
            .unwrap()
            .1
            .split('"')
            .next()
            .unwrap();
        xml.replace("name=\"Switch\"/>",&format!(r#"name="Switch"><a:hlinkClick r:id=""><a:snd r:embed="{id}" name="Click"/></a:hlinkClick><a:hlinkHover r:id=""><a:snd r:embed="{id}" name="Hover"/></a:hlinkHover></p:cNvPr>"#))
           .replace("</p:sld>",&format!(r#"<p:transition><p:fade/><p:sndAc><p:stSnd><p:snd r:embed="{id}" name="Slide"/></p:stSnd></p:sndAc></p:transition></p:sld>"#))
    })
}

#[test]
fn a_frame_click_hover_and_transition_share_one_sound() {
    let ppt = convert_ok(&with_cues(), FileFormat::Ppt, "actions");
    assert_eq!(ppt.report.converted(Category::Media), 4);
    let pres = litchi_ppt::Package::from_bytes(&ppt.output)
        .unwrap()
        .presentation()
        .unwrap();
    assert_eq!(pres.embedded_sounds().unwrap().unwrap().sounds.len(), 1);
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "read actions");
    let xml = slide_xml(&back.output, 1);
    assert!(xml.contains("<a:hlinkClick") && xml.contains("<a:hlinkHover"));
    assert_eq!(xml.matches("<a:snd ").count(), 2);
    assert!(xml.contains("<p:sndAc>"));
    assert_eq!(wave_parts(&back.output), [WAV, WAV]);
}

#[test]
fn no_action_does_not_cancel_a_sound_or_create_a_second_loss() {
    let src = rewrite_slide(&with_cues(), |xml| {
        xml.replace(
            "<a:hlinkHover ",
            r#"<a:hlinkHover action="ppaction://noaction" "#,
        )
    });
    let ppt = convert_ok(&src, FileFormat::Ppt, "inert sound action");
    assert_eq!(ppt.report.converted(Category::Media), 4);
    assert_eq!(ppt.report.findings_in(Category::Hyperlinks).count(), 0);
    assert!(
        !ppt.report
            .findings_in(Category::Media)
            .any(|f| f.to_string().contains("noaction"))
    );
}

#[test]
fn unsupported_animation_sound_has_its_own_finding() {
    let source = rewrite_slide(&authored(vec![audio(2, WAV, None)]), |xml| {
        xml.replace("</p:sld>",r#"<p:timing><p:tnLst><p:audio><p:cMediaNode><p:tgtEl><p:sndTgt name="Chime" r:embed="rId2"/></p:tgtEl></p:cMediaNode></p:audio></p:tnLst></p:timing></p:sld>"#)
    });
    let ppt = convert_ok(&source, FileFormat::Ppt, "animation");
    assert!(
        ppt.report
            .findings_in(Category::Media)
            .any(|loss| loss.to_string().contains("Chime"))
    );
}

#[test]
fn unsupported_text_click_sound_reports_its_name() {
    use litchi_ppt::{
        Interaction, InteractionAction, InteractionLinkTarget, InteractionTrigger, TextInteraction,
        TextRange,
    };
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 100, 40, "Alert").unwrap();
    let sound = writer.add_embedded_sound("Bell", WAV.to_vec()).unwrap();
    let action = Interaction::new(
        InteractionTrigger::Click,
        InteractionAction::NoAction,
        InteractionLinkTarget::Nil,
    )
    .with_sound_reference(sound);
    writer
        .set_last_shape_text_interaction(
            slide,
            TextInteraction::new(TextRange::new(0, 5).unwrap(), action).unwrap(),
        )
        .unwrap();
    let ppt = writer.build().unwrap().to_bytes().unwrap();
    let back = convert_ok(&ppt, FileFormat::Pptx, "text action");
    assert!(
        back.report
            .findings_in(Category::Media)
            .any(|f| f.to_string().contains("Bell"))
    );
}

fn grouped_button() -> Vec<u8> {
    rewrite_slide(&with_cues(), |xml| {
        xml.replacen("<p:sp>",r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="7" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="3000000"/><a:chOff x="0" y="0"/><a:chExt cx="3000000" cy="3000000"/></a:xfrm></p:grpSpPr><p:sp>"#,1)
            .replacen("</p:sp>","</p:sp></p:grpSp>",1)
    })
}

#[test]
fn grouped_button_retains_its_click_and_hover_sounds() {
    let ppt = convert_ok(&grouped_button(), FileFormat::Ppt, "grouped button");
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "read button");
    assert_eq!(slide_xml(&back.output, 1).matches("<a:snd ").count(), 2);
    assert_eq!(wave_parts(&back.output), [WAV, WAV]);
}

#[test]
fn a_sound_used_by_both_office_roles_has_distinct_internal_targets() {
    let ppt = convert_ok(&with_cues(), FileFormat::Ppt, "actions");
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "office roles");
    let package = litchi_opc::OpcPackage::from_bytes(&back.output, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    let slide = package.get_part(&uri).unwrap();
    let xml = slide_xml(&back.output, 1);
    let target = |tag: &str| {
        let id = xml.split_once(tag).unwrap().1.split('"').next().unwrap();
        slide.rels().get(id).unwrap().target_partname().unwrap()
    };
    let cue = target("<a:snd r:embed=\"");
    assert_eq!(cue, target("<p:snd r:embed=\""));
    assert_ne!(cue, target("<a:audioFile r:link=\""));
}

#[test]
fn default_namespace_cues_keep_all_three_triggers() {
    let src = rewrite_slide(&with_cues(), |xml| {
        xml.replace(
            "<a:snd ",
            r#"<snd xmlns="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        )
        .replace(
            "<p:sndAc>",
            r#"<sndAc xmlns="http://schemas.openxmlformats.org/presentationml/2006/main">"#,
        )
        .replace("</p:sndAc>", "</sndAc>")
        .replace("<p:snd ", "<snd ")
    });
    let ppt = convert_ok(&src, FileFormat::Ppt, "unprefixed sounds");
    assert_eq!(ppt.report.converted(Category::Media), 4);
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "unprefixed sounds");
    let xml = slide_xml(&back.output, 1);
    assert_eq!(xml.matches("<a:snd ").count(), 2);
    assert!(xml.contains("<p:snd "));
}

#[test]
fn playback_and_poster_survive_both_directions() {
    for (label, src, slide, cues, looping) in [
        ("click and hover", with_cues(), 1, true, false),
        (
            "group and loop",
            rewrite_slide(&grouped_button(), |s| {
                s.replace("<p:stSnd>", r#"<p:stSnd loop="1">"#)
            }),
            1,
            true,
            true,
        ),
        (
            "poster",
            fixture("powerpoint-media-objects.pptx"),
            3,
            false,
            false,
        ),
    ] {
        let ppt = convert_ok(&src, FileFormat::Ppt, label);
        let pres = litchi_ppt::Package::from_bytes(&ppt.output)
            .unwrap()
            .presentation()
            .unwrap();
        let original = &wave_parts(&src)[0];
        assert_eq!(
            pres.embedded_sounds()
                .unwrap()
                .unwrap()
                .get(1)
                .unwrap()
                .data,
            original.as_slice()
        );
        if cues {
            assert_eq!(ppt.report.converted(Category::Media), 4);
            let transition = pres.slides().unwrap()[0].transition().unwrap().unwrap();
            assert_eq!(transition.loop_sound, looping, "{label}");
        }
        let back = convert_ok(&ppt.output, FileFormat::Pptx, label);
        let xml = slide_xml(&back.output, slide);
        let sounds = wave_parts(&back.output);
        assert_eq!(sounds.len(), if cues { 2 } else { 1 });
        assert!(sounds.iter().all(|part| part == original));
        assert!(xml.contains("ppaction://media") && xml.contains("<a:audioFile "));
        if cues {
            for tag in ["<a:hlinkClick", "<a:hlinkHover", "<p:stSnd"] {
                let action = xml.split_once(tag).unwrap().1.split_once("</").unwrap().0;
                assert!(action.contains(":snd r:embed="), "{label} {tag}");
            }
            assert_eq!(xml.contains(r#"<p:stSnd loop="1">"#), looping);
        } else {
            assert!(xml.contains("<a:blip r:embed="));
        }
    }
}

#[test]
fn each_bad_reference_has_a_name_even_if_the_wave_is_shared() {
    let mut frame = audio(2, b"bad", None);
    frame.name = Some("Alert".into());
    let src = rewrite_slide(&authored(vec![frame]), |xml| {
        let pic = &xml[xml.find("<p:pic>").unwrap()..xml.find("</p:pic>").unwrap() + 8];
        let id = pic
            .split_once("<a:audioFile r:link=\"")
            .unwrap()
            .1
            .split('"')
            .next()
            .unwrap();
        let mut shapes = pic.to_string();
        for (shape, name) in [(3, "Second"), (4, "")] {
            shapes.push_str(
                &pic.replacen("id=\"2\"", &format!("id=\"{shape}\""), 1)
                    .replace("Alert", name),
            );
        }
        for (shape, name) in [(5, "Note1"), (6, "Note2")] {
            shapes.push_str(&format!(r#"<p:sp><p:nvSpPr><p:cNvPr id="{shape}" name="Button"><a:hlinkClick r:id=""><a:snd r:embed="{id}" name="{name}"/></a:hlinkClick></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr></p:sp>"#));
        }
        xml.replace(pic, &shapes)
    });
    let ppt = convert_ok(&src, FileFormat::Ppt, "shared invalid sound");
    let losses: Vec<_> = ppt
        .report
        .findings_in(Category::Media)
        .map(ToString::to_string)
        .collect();
    for name in ["Alert", "Second", ".wav", "Note1", "Note2"] {
        assert!(
            losses
                .iter()
                .any(|loss| loss.contains(name) && loss.contains("invalid WAV")),
            "{losses:?}"
        );
    }
    assert_eq!(losses.len(), 5);
}

#[test]
fn omitted_pictures_with_the_same_sound_have_distinct_findings() {
    let src = rewrite_slide(&with_cues(), |xml| {
        let id = xml
            .split_once("<a:audioFile r:link=\"")
            .unwrap()
            .1
            .split('"')
            .next()
            .unwrap();
        let pic = format!(
            r#"<p:pic><p:nvPicPr><p:cNvPr id="8" name="Poster"><a:hlinkClick r:id=""><a:snd r:embed="{id}" name="ClipSound"/></a:hlinkClick></p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:link="rId99"/></p:blipFill><p:spPr/></p:pic>"#
        );
        let second = pic
            .replace("id=\"8\"", "id=\"9\"")
            .replace("Poster", "Twin");
        xml.replace("</p:spTree>", &format!("{pic}{second}</p:spTree>"))
    });
    let ppt = convert_ok(&src, FileFormat::Ppt, "missing picture");
    assert_eq!(ppt.report.converted(Category::Media), 4);
    let losses: Vec<_> = ppt
        .report
        .findings_in(Category::Media)
        .map(ToString::to_string)
        .collect();
    assert_eq!(losses.len(), 2);
    for (loss, id) in losses.iter().zip([8, 9]) {
        assert!(
            loss.contains("ClipSound")
                && loss.contains("slide: 0")
                && loss.contains(&format!("shape {id}")),
            "{loss}"
        );
    }
}

#[test]
fn hidden_frame_keeps_its_visibility() {
    let mut frame = audio(2, WAV, None);
    frame.hidden = true;
    let ppt = convert_ok(&authored(vec![frame]), FileFormat::Ppt, "hidden");
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "hidden");
    let xml = slide_xml(&back.output, 1);
    assert!(
        xml.split_once("<p:pic>")
            .unwrap()
            .1
            .contains(r#"hidden="1""#)
    );
    assert_eq!(wave_parts(&back.output), [WAV]);
}

#[test]
fn displaced_actions_and_playback_flags_are_named() {
    let mut frame = audio(2, WAV, None);
    frame.name = Some("Bell".into());
    frame.click = Some(authoring::Link::NextSlide);
    let button = with_cues();
    for (src, name, action) in [
        (authored(vec![frame]), "Bell", "click"),
        (
            rewrite_slide(&button, |xml| {
                xml.replace(
                    "<a:hlinkHover ",
                    r#"<a:hlinkHover action="ppaction://hlinkshowjump?jump=nextslide" "#,
                )
            }),
            "Hover",
            "nextslide",
        ),
        (
            rewrite_slide(&button, |xml| {
                xml.replacen("<a:hlinkClick ", r#"<a:hlinkClick endSnd="1" "#, 1)
            }),
            "Click",
            "endSnd",
        ),
    ] {
        let ppt = convert_ok(&src, FileFormat::Ppt, action);
        assert!(
            ppt.report.findings_in(Category::Media).any(|loss| {
                let description = loss.to_string();
                description.contains(name) && description.contains(action)
            }),
            "{name} {action}"
        );
        assert!(matches!(
            convert(&src, FileFormat::Ppt, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
        let back = convert_ok(&ppt.output, FileFormat::Pptx, action);
        assert!(wave_parts(&back.output).iter().any(|part| part == WAV));
    }
}

#[test]
fn unrepresented_binary_playback_flags_are_named() {
    use litchi_ppt::external_media::{EmbeddedWav, Media, Object};
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    let sound = writer.add_embedded_sound("Bell", WAV.to_vec()).unwrap();
    writer
        .add_external_media(
            slide,
            12,
            12,
            48,
            48,
            Object::EmbeddedWav(EmbeddedWav {
                media: Media {
                    id: 1,
                    loop_playback: true,
                    rewind_after_playing: true,
                    narration: false,
                    unused: [0, 0],
                },
                sound_id: Some(sound.get()),
                duration_ms: 1,
            }),
        )
        .unwrap();
    let ppt = writer.build().unwrap().to_bytes().unwrap();
    let back = convert_ok(&ppt, FileFormat::Pptx, "playback");
    assert_eq!(wave_parts(&back.output), [WAV]);
    assert!(back.report.findings_in(Category::Media).any(|loss| {
        let description = loss.to_string();
        description.contains("Bell")
            && description.contains("loop=true")
            && description.contains("rewind=true")
    }));
}
