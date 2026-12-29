//! Navigation actions in presentations with nonsequential slide part names.

use super::*;
use litchi_convert::Category;

fn deck(name: &str) -> Vec<u8> {
    // The conversion corpus includes intentionally unreadable slide parts.
    let inputs = include_bytes!("../../../../test-data/ooxml/pptx/clicks/navigation.zip");
    litchi_opc::phys_pkg::PhysPkgReader::new(inputs, Default::default())
        .unwrap()
        .read_member(&format!("{name}.pptx"))
        .unwrap()
}

fn binary(name: &str) -> litchi_convert::Converted<Vec<u8>> {
    convert(&deck(name), FileFormat::Ppt, &Options::new()).unwrap()
}

fn reopen(bytes: &[u8]) -> (Deck, authoring::DrawingActions) {
    let back = convert(bytes, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&back.output).unwrap();
    let mut actions = authoring::DrawingActions::default();
    let deck = authoring::read_for_conversion(
        &package,
        &mut authoring::MediaAssets::default(),
        &mut actions,
    )
    .unwrap();
    (deck, actions)
}

#[test]
fn skipped_slide_never_redirects_clicks_or_tips() {
    let result = binary("skip");
    let (deck, media) = reopen(&result.output);
    assert_eq!(deck.slides.len(), 3);
    let shape = &deck.slides[0].shapes[0];
    assert_eq!(shape.click, Some(Link::Slide(1)));
    check_text(shape.text.as_ref().unwrap(), "GO 2", Link::Slide(1));
    for (slide, tip) in [(1, "two"), (2, "four")] {
        let site = authoring::ClickSite::shape(slide, 0);
        assert_eq!(media.screen_tips[&site], tip);
    }
    let losses: Vec<_> = result.report.findings_in(Category::Hyperlinks).collect();
    assert_eq!(losses.len(), 1);
    assert!(losses[0].to_string().contains("slide3.xml"));
}

#[test]
fn wrong_relationships_and_script_targets_are_not_links() {
    let result = binary("no-meta-unsafe");
    let (deck, _) = reopen(&result.output);
    let shape = &deck.slides[0].shapes[0];
    assert!(shape.click.is_none());
    assert!(
        shape.text.as_ref().unwrap().paragraphs[0]
            .runs
            .iter()
            .all(|r| r.props.link.is_none())
    );
    assert_eq!(result.report.findings_in(Category::Hyperlinks).count(), 3);
    assert_eq!(result.report.converted(Category::Hyperlinks), 0);
    assert!(
        convert(
            &navigation::deck("no-meta-unsafe"),
            FileFormat::Ppt,
            &Options::new().on_loss(litchi_convert::OnLoss::Fail)
        )
        .is_err()
    );
}

#[test]
fn last_viewed_is_distinct_from_last() {
    let result = binary("no-meta-lastviewed");
    let back = convert(&result.output, FileFormat::Pptx, &Options::new()).unwrap();
    let package = litchi_pptx::Package::from_bytes(&back.output).unwrap();
    let uri = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    let xml = std::str::from_utf8(package.opc().unwrap().get_part(&uri).unwrap().blob()).unwrap();
    assert_eq!(xml.matches("jump=lastslideviewed").count(), 2);
}

#[test]
fn numeric_jumps_and_custom_shows_keep_their_destinations() {
    let (deck, _) = reopen(&binary("number").output);
    let shape = &deck.slides[0].shapes[0];
    assert_eq!(shape.click, Some(Link::Slide(2)));
    assert_eq!(
        shape.text.as_ref().unwrap().paragraphs[0].runs[0]
            .props
            .link,
        shape.click
    );
    let (deck, _) = reopen(&binary("no-meta-custom").output);
    assert_eq!(deck.custom_shows[0].name, "Demo");
    assert_eq!(deck.custom_shows[0].slides, [2, 3]);
    let shape = &deck.slides[0].shapes[0];
    assert_eq!(shape.click, Some(Link::CustomShow(0)));
    assert_eq!(
        shape.text.as_ref().unwrap().paragraphs[0].runs[0]
            .props
            .link,
        shape.click
    );
}

#[test]
fn count_only_faithful_clicks_once() {
    for (name, count) in [
        ("one", 1),
        ("one_shape", 1),
        ("matrix", 36),
        ("frames", 0),
        ("skip", 6),
    ] {
        let result = binary(name);
        assert_eq!(
            result.report.converted(Category::Hyperlinks),
            count,
            "{name}"
        );
        let back = convert(&result.output, FileFormat::Pptx, &Options::new()).unwrap();
        let expected = if name == "frames" { 2 } else { count };
        assert_eq!(
            back.report.converted(Category::Hyperlinks),
            expected,
            "{name}"
        );
    }
}

#[test]
fn repeated_shape_ids_do_not_exchange_tips() {
    let (deck, media) = reopen(&binary("no-meta-dup").output);
    assert_eq!(deck.slides[0].shapes.len(), 2);
    for (index, (frame, run)) in [("A", "First"), ("B", "Second")].into_iter().enumerate() {
        let site = authoring::ClickSite::shape(0, index as u32);
        assert_eq!(media.screen_tips[&site], frame);
        assert_eq!(
            media.screen_tips[&authoring::ClickSite {
                run: Some((0, 0)),
                ..site
            }],
            run
        );
    }
}

#[test]
fn relationship_prefix_is_not_part_of_the_target() {
    for name in ["no-meta-renamed", "no-meta-renamed-run"] {
        let result = binary(name);
        let (deck, _) = reopen(&result.output);
        let s = &deck.slides[0].shapes[0];
        assert_eq!(
            s.click
                .as_ref()
                .or(s.text.as_ref().unwrap().paragraphs[0].runs[0]
                    .props
                    .link
                    .as_ref()),
            Some(&Link::Url("https://example.org/a?x=1&b=2".into()))
        );
    }
}

#[test]
fn document_summary_lists_live_destinations() {
    let ppt = binary("matrix");
    let package = litchi_ppt::Package::from_bytes(&ppt.output).unwrap();
    use litchi_ole_common::property_set::{
        Binding, SharedPropertySetReader, USER_DEFINED_PROPERTIES_FMTID, user_defined,
    };
    let stream = package
        .shared_ole_file()
        .property_set(Binding::DocumentSummaryInformation)
        .unwrap();
    let section = stream.section(USER_DEFINED_PROPERTIES_FMTID).unwrap();
    let cache = user_defined::Properties::new(section, Default::default())
        .unwrap()
        .hyperlinks()
        .unwrap()
        .unwrap();
    let live = package.presentation().unwrap().hyperlinks().unwrap();
    // Two bare end-show actions have no hyperlink definition in PowerPoint.
    assert_eq!(cache.len(), 34);
    assert_eq!(live.hyperlinks.len(), cache.len());
    assert_eq!(reopen(&ppt.output).1.screen_tips.len(), 18);
    for (entry, definition) in cache.iter().zip(&live.hyperlinks) {
        assert_eq!((entry.app(), entry.office_art(), entry.info()), (6, 0, 7));
        assert_eq!(
            definition.target.as_deref().unwrap_or_default(),
            entry.target()
        );
        assert_eq!(
            definition.location.as_deref().unwrap_or_default(),
            entry.location()
        );
    }
    assert!(cache.iter().any(|link| link.location() == "258,3,Slide 3"));
    assert!(cache.iter().any(|link| link.location() == "-1,-1,FIRST"));
}

#[test]
fn plain_text_box_retains_main_geometry() {
    let (deck, _) = reopen(&binary("fraction").output);
    let x = deck.slides[0].shapes[0].xfrm.unwrap();
    assert_eq!(
        (x.x, x.y, x.cx, x.cy),
        (16 * 12700, 28 * 12700, 630 * 12700, 26 * 12700)
    );
}

#[test]
fn link_free_box_keeps_its_name_description_visibility_and_transform() {
    let mut box_shape = Shape::new(2, ShapeKind::Shape { text_box: true });
    box_shape.text = Some(TextBody::plain("Unlinked"));
    box_shape.name = Some("Card".to_owned());
    box_shape.description = Some("Card description".to_owned());
    box_shape.hidden = true;
    box_shape.xfrm = Some(Xfrm {
        cx: 1270000,
        cy: 635000,
        flip_v: true,
        rotation: 180 * 60000,
        ..Default::default()
    });
    let shapes = round_trip(&source(vec![box_shape]));
    assert_eq!(shapes[0].name.as_deref(), Some("Card"));
    assert_eq!(shapes[0].description.as_deref(), Some("Card description"));
    assert!(shapes[0].hidden);
    let bounds = shapes[0].xfrm.unwrap();
    assert!(bounds.flip_v);
    assert_eq!(bounds.rotation, 180 * 60000);
}

#[test]
fn each_loss_names_one_owner_and_target() {
    use litchi_convert::{Location, ShapeContainer};
    let hover = binary("hover");
    let losses: Vec<_> = hover.report.findings_in(Category::Hyperlinks).collect();
    assert_eq!(losses.len(), 2);
    for f in &losses {
        assert_eq!(
            f.location,
            Location::Shape {
                container: ShapeContainer::Slide(0),
                index: 0
            }
        );
        assert!(f.to_string().contains("hover"));
    }
    assert!(
        losses
            .iter()
            .any(|f| f.to_string().contains("mailto:demo@example.org"))
    );
    assert!(
        losses
            .iter()
            .any(|f| f.to_string().contains("https://example.org"))
    );
    let nested = binary("nested");
    let losses: Vec<_> = nested.report.findings_in(Category::Hyperlinks).collect();
    assert_eq!(losses.len(), 3);
    assert_ne!(losses[0].location, losses[1].location);
}

#[test]
fn relative_jump_tips_are_visible_to_public_click_readers() {
    let ppt = binary("jumps");
    let package = litchi_ppt::Package::from_bytes(&ppt.output).unwrap();
    let presentation = package.presentation().unwrap();
    let id = presentation.slide_at(0).unwrap().unwrap().shapes().unwrap()[0].id();
    assert_eq!(
        presentation
            .shape_click(0, id)
            .unwrap()
            .unwrap()
            .tooltip
            .as_deref(),
        Some("First")
    );
}

#[test]
fn media_assets_keep_the_three_field_literal() {
    let assets = authoring::MediaAssets {
        parts: Default::default(),
        cues: Default::default(),
        playback_losses: Vec::new(),
    };
    assert!(assets.parts.is_empty());
}

#[test]
fn binary_script_targets_are_not_published_as_urls() {
    use litchi_ppt::writer::{Builder, Hyperlink};
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    let id = builder.add_hyperlink(Hyperlink::url("JaVaScRiPt:void(0)"));
    builder
        .add_textbox(slide, 10, 10, 100, 40, "Do not follow")
        .unwrap();
    builder.set_last_shape_hyperlink(slide, id).unwrap();
    builder
        .set_last_shape_text_hyperlink(slide, litchi_ppt::TextRange::new(0, 2).unwrap(), id)
        .unwrap();
    let ppt = builder.build().unwrap().to_bytes().unwrap();
    let back = convert(&ppt, FileFormat::Pptx, &Options::new()).unwrap();
    assert_eq!(back.report.converted(Category::Hyperlinks), 0);
    let warnings: Vec<_> = back.report.findings_in(Category::Hyperlinks).collect();
    assert_eq!(warnings.len(), 2);
    assert!(
        warnings
            .iter()
            .all(|f| f.to_string().contains("JaVaScRiPt:void(0)"))
    );
    let package = litchi_pptx::Package::from_bytes(&back.output).unwrap();
    let deck = authoring::read(&package).unwrap();
    assert!(deck.slides[0].shapes[0].click.is_none());
}

#[test]
fn an_empty_show_after_skipping_a_slide_is_not_a_live_destination() {
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&deck("skip"), Default::default()).unwrap();
    let presentation = litchi_opc::PackURI::new("/ppt/presentation.xml").unwrap();
    let slide = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    let read = |part: &litchi_opc::PackURI| {
        String::from_utf8(package.get_part(part).unwrap().blob().to_vec()).unwrap()
    };
    let shows = read(&presentation).replace(
        "<p:defaultTextStyle>",
        concat!(
            r#"<p:custShowLst><p:custShow name="Demo" id="7">"#,
            r#"<p:sldLst><p:sld r:id="s3"/></p:sldLst>"#,
            "</p:custShow></p:custShowLst><p:defaultTextStyle>"
        ),
    );
    let shape = read(&slide).replacen(
        r#"r:id="to2" action="ppaction://hlinksldjump""#,
        r#"r:id="" action="ppaction://customshow?id=7""#,
        1,
    );
    package
        .replace_part_payloads(vec![
            (presentation, shows.into_bytes()),
            (slide, shape.into_bytes()),
        ])
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    let ppt = convert(&bytes, FileFormat::Ppt, &Options::new()).unwrap();
    let (deck, _) = reopen(&ppt.output);
    assert!(deck.custom_shows[0].slides.is_empty());
    assert!(deck.slides[0].shapes[0].click.is_none());
    assert!(
        ppt.report
            .findings_in(Category::SlideShows)
            .any(|f| f.to_string().contains("Demo"))
    );
    assert!(
        ppt.report
            .findings_in(Category::Hyperlinks)
            .any(|f| f.to_string().contains("CustomShow"))
    );
}

#[test]
fn office_show_locations_resolve_by_name_even_after_resave() {
    let original = binary("no-meta-custom").output;
    let utf16 = |s: &str| {
        s.encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    let location = utf16("-1,-1,Demo");
    for stored in ["-1,-1,Demo", "258,3,Demo"] {
        let mut data = original.clone();
        let positions: Vec<_> = data
            .windows(location.len())
            .enumerate()
            .filter_map(|(i, b)| (b == location).then_some(i))
            .collect();
        assert!(positions.len() >= 2);
        for at in positions {
            data[at..at + location.len()].copy_from_slice(&utf16(stored));
        }
        let (deck, _) = reopen(&data);
        assert_eq!(deck.slides[0].shapes[0].click, Some(Link::CustomShow(0)));
        let ppt = litchi_ppt::Package::from_bytes(&data).unwrap();
        let view = ppt.presentation().unwrap();
        let id = view.slide_at(0).unwrap().unwrap().shapes().unwrap()[0].id();
        assert_eq!(
            view.shape_click(0, id).unwrap().unwrap().target,
            litchi_ppt::hyperlink::Target::CustomShow("Demo".into())
        );
    }
}
#[test]
fn history_jumps_without_tips_have_no_external_definition() {
    let ppt = binary("no-meta-lastviewed");
    let package = litchi_ppt::Package::from_bytes(&ppt.output).unwrap();
    assert!(
        package
            .presentation()
            .unwrap()
            .hyperlinks()
            .unwrap()
            .hyperlinks
            .is_empty()
    );
}

#[test]
fn aliased_picture_relationships_keep_both_pictures_and_clicks() {
    let result = binary("photos-alias");
    let (deck, actions) = reopen(&result.output);
    assert_eq!(
        deck.slides[0]
            .shapes
            .iter()
            .filter(|s| matches!(s.kind, ShapeKind::Picture { .. }))
            .count(),
        2
    );
    assert_eq!(actions.screen_tips.len(), 5);
    assert_eq!(result.report.converted(Category::Hyperlinks), 5);
    assert_eq!(result.report.findings_in(Category::Hyperlinks).count(), 0);
}

#[test]
fn a_foreign_root_cannot_be_a_slide_destination() {
    for name in ["num-invalid-part", "wrong-part-namespace"] {
        let result = binary(name);
        let (out, actions) = reopen(&result.output);
        assert_eq!(out.slides.len(), 3, "{name}");
        assert!(out.slides[0].shapes[0].click.is_none());
        assert_eq!(actions.screen_tips.len(), 2);
        assert_eq!(result.report.converted(Category::Hyperlinks), 3);
        assert_eq!(result.report.findings_in(Category::Hyperlinks).count(), 2);
        assert!(
            convert(
                &deck(name),
                FileFormat::Ppt,
                &Options::new().on_loss(litchi_convert::OnLoss::Fail)
            )
            .is_err()
        );
    }
}

#[test]
fn a_show_reports_each_missing_member_and_keeps_survivors() {
    for (name, missing, kept) in [
        ("show-missing", &["gone"][..], 1),
        ("show-wrong-type", &["rId1"][..], 1),
        ("show-notlisted", &["s2"][..], 1),
        ("show-all-missing", &["gone", "gone2"][..], 0),
    ] {
        let ppt = binary(name);
        let (out, _) = reopen(&ppt.output);
        let show = &out.custom_shows[0];
        let losses: Vec<_> = ppt
            .report
            .findings_in(Category::SlideShows)
            .map(ToString::to_string)
            .collect();
        assert_eq!(losses.len(), missing.len(), "{name}");
        for (loss, id) in losses.iter().zip(missing) {
            assert!(loss.contains(&show.name) && loss.contains(id), "{loss}");
        }
        assert_eq!(show.slides.len(), kept);
        if kept == 1 {
            assert_eq!(show.slides[0], out.slides.len() - 1);
        }
        assert_eq!(out.slides[0].shapes[0].click.is_some(), kept == 1);
        assert!(
            convert(
                &deck(name),
                FileFormat::Ppt,
                &Options::new().on_loss(litchi_convert::OnLoss::Fail)
            )
            .is_err()
        );
    }
}

#[test]
fn inert_clicks_and_hovers_are_lossless_but_a_tip_is_content() {
    for (name, count) in [("noop", 0), ("noop-hover", 0), ("noop-text", 1)] {
        let ppt = convert(
            &deck(name),
            FileFormat::Ppt,
            &Options::new().on_loss(litchi_convert::OnLoss::Fail),
        )
        .unwrap();
        assert_eq!(ppt.report.converted(Category::Hyperlinks), count);
    }
    for (name, tip) in [("tip-only", "Informational"), ("noop-tip", "No target")] {
        let ppt = binary(name);
        let losses: Vec<_> = ppt.report.findings_in(Category::Hyperlinks).collect();
        assert_eq!(losses.len(), 1);
        let message = losses[0].to_string();
        assert!(
            message.contains("tip") && message.contains(tip),
            "{message}"
        );
    }
}

#[test]
fn implicit_merge_continuations_have_no_published_action() {
    for name in ["merged", "vertical-merged", "merged-both-flags"] {
        let ppt = binary(name);
        let parsed = litchi_ppt::Package::from_bytes(&ppt.output).unwrap();
        let live = parsed.presentation().unwrap().hyperlinks().unwrap();
        assert_eq!(live.hyperlinks.len(), 1, "{name}");
        assert_eq!(
            live.hyperlinks[0].target.as_deref(),
            Some("mailto:demo@example.org")
        );
        assert_eq!(ppt.report.converted(Category::Hyperlinks), 1);
        let losses: Vec<_> = ppt.report.findings_in(Category::Hyperlinks).collect();
        assert_eq!(losses.len(), 1);
        assert!(losses[0].to_string().contains("https://example.org"));
        assert!(
            convert(
                &deck(name),
                FileFormat::Ppt,
                &Options::new().on_loss(litchi_convert::OnLoss::Fail)
            )
            .is_err()
        );
    }
}

#[test]
fn omitted_picture_does_not_move_warnings_or_tips() {
    use litchi_convert::{Location, ShapeContainer};
    let ppt = binary("photos-bad");
    let losses: Vec<_> = ppt.report.findings_in(Category::Hyperlinks).collect();
    assert_eq!(losses.len(), 2);
    for (index, loss) in losses.iter().enumerate() {
        assert_eq!(
            loss.location,
            Location::Shape {
                container: ShapeContainer::Slide(0),
                index
            }
        );
    }
    let (_, actions) = reopen(&ppt.output);
    for (i, tip) in [(0, "photo"), (1, "jump")] {
        assert_eq!(actions.screen_tips[&authoring::ClickSite::shape(0, i)], tip);
    }
}

#[test]
fn empty_group_and_table_frames_keep_the_original_encoding() {
    // Whole-file FNV-1a digests for unnamed frames without actions or flags.
    for (name, expected) in [
        ("plain-group", 0x5e63_e179_e9f7_0e74),
        ("plain-grid", 0xe146_258f_3271_8d42),
    ] {
        let hash = binary(name)
            .output
            .iter()
            .fold(0xcbf2_9ce4_8422_2325_u64, |h, b| {
                (h ^ u64::from(*b)).wrapping_mul(0x0100_0000_01b3)
            });
        assert_eq!(hash, expected, "{name}");
    }
}

#[test]
fn a_second_click_is_lost_independently_of_the_first() {
    let ppt = binary("duplicate-click");
    let (out, actions) = reopen(&ppt.output);
    assert!(matches!(out.slides[0].shapes[0].click, Some(Link::Url(_))));
    assert_eq!(
        actions.screen_tips[&authoring::ClickSite::shape(0, 0)],
        "first"
    );
    assert_eq!(ppt.report.converted(Category::Hyperlinks), 3);
    let losses: Vec<_> = ppt.report.findings_in(Category::Hyperlinks).collect();
    assert_eq!(losses.len(), 1);
    assert!(losses[0].to_string().contains("slide2.xml"));
}

// Exchange prefixes in every XML part of these fixtures. Temporary names
// allow "p", "a" and "r" themselves to trade places without a collision.
fn with_prefixes(input: &[u8], prefixes: [&str; 3]) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(input, Default::default()).unwrap();
    let mut replacements = Vec::new();
    for part in package.try_iter_parts().map(Result::unwrap) {
        if !part.partname().as_str().ends_with(".xml") {
            continue;
        }
        let mut xml = String::from_utf8(part.blob().to_vec()).unwrap();
        for (old, temporary) in [
            ("p", "slides"),
            ("a", "drawing"),
            ("r", "rels"),
            ("alias", "rels"),
        ] {
            xml = xml.replace(&format!("xmlns:{old}="), &format!("xmlns:{temporary}="));
            for start in ["<", "</", " "] {
                xml = xml.replace(&format!("{start}{old}:"), &format!("{start}{temporary}:"));
            }
        }
        for (temporary, new) in ["slides", "drawing", "rels"].into_iter().zip(prefixes) {
            xml = xml
                .replace(&format!("xmlns:{temporary}="), &format!("xmlns:{new}="))
                .replace(&format!("{temporary}:"), &format!("{new}:"));
        }
        replacements.push((part.partname().clone(), xml.into_bytes()));
    }
    package.replace_part_payloads(replacements).unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    bytes
}

#[test]
fn whole_deck_prefixes_preserve_slides_text_and_links() {
    let strict = Options::new().on_loss(litchi_convert::OnLoss::Fail);
    for (name, slides, links) in [
        ("photos-alias", 4, 5),
        ("plain-grid", 1, 0),
        ("plain-group", 1, 0),
    ] {
        let input = deck(name);
        let normal = convert(
            &with_prefixes(&input, ["p", "a", "r"]),
            FileFormat::Ppt,
            &strict,
        )
        .unwrap();
        assert_eq!(reopen(&normal.output).0.slides.len(), slides);
        assert_eq!(normal.report.converted(Category::Hyperlinks), links);
        for names in [
            ["link", "embed", "id"],
            ["embed", "id", "link"],
            ["id", "link", "embed"],
            ["r", "p", "a"],
            ["a", "r", "p"],
            ["link", "r", "p"],
            ["id", "a", "r"],
        ] {
            let renamed = convert(&with_prefixes(&input, names), FileFormat::Ppt, &strict)
                .unwrap_or_else(|e| panic!("{name} {names:?}: {e}"));
            assert_eq!(renamed.report.converted(Category::Hyperlinks), links);
            assert!(renamed.output == normal.output, "{name} {names:?}");
        }
    }
}
