//! Ownership and rendering of equation pictures in alternate content.

use super::*;

const SLIDE: &str = "/ppt/slides/slide2.xml";
const LOCKS: &str = r#"<a:spLocks noTextEdit="1" noMove="1" noResize="1"/>"#;

fn neighbor(locks: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="42" name="Label"/><p:cNvSpPr>{locks}</p:cNvSpPr><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="4200000" y="0"/><a:ext cx="1600000" cy="620000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Keep me</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

fn beside(xml: &str, label: &str, before: bool) -> String {
    let mut xml = xml.to_owned();
    for tag in if before {
        [r#"Requires="a14">"#, "<mc:Fallback>"]
    } else {
        ["</mc:Choice>", "</mc:Fallback>"]
    } {
        xml = xml.replace(
            tag,
            &if before {
                format!("{tag}{label}")
            } else {
                format!("{label}{tag}")
            },
        );
    }
    xml
}

#[test]
fn another_shapes_locks_cannot_authorize_replacing_a_background() -> Result<()> {
    let label = neighbor(LOCKS);
    let body = block(&format!("<a:p>{MATH}</a:p>"))
        .replace(LOCKS, "")
        .replace("<a:p/>", "<a:p><a:r><a:t>x</a:t></a:r></a:p>");
    for before in [true, false] {
        let pkg = with_slide(HANDOUT, SLIDE, &mixed_slide(&beside(&body, &label, before)));
        for remove in [false, true] {
            let mut edit = pkg.edit()?;
            if remove {
                edit.remove_equation(1usize, 0)?;
            } else {
                edit.set_equation(1usize, 0, EquationSource::Latex("yz"))?;
            }
            let after = edit.commit()?.into_package();
            let xml = slide2(&after);
            assert_eq!(xml.matches(&label).count(), 2);
            assert_eq!(image_targets(&after, SLIDE), image_targets(&pkg, SLIDE));
            assert!(fallback(&xml).contains(r#"r:embed="rId2""#));
            assert_eq!(fallback(&xml).contains(">yz<"), !remove);
            assert!(!fallback(&xml).contains(">x<"));
        }
    }
    Ok(())
}

#[test]
fn true_preview_locks_have_the_same_effect_as_numeric_locks() -> Result<()> {
    let body = block(&format!("<a:p>{MATH}</a:p>"));
    for lock in ["noTextEdit", "noMove", "noResize"] {
        let xml = mixed_slide(&body.replace(&format!("{lock}=\"1\""), &format!("{lock}=\"true\"")));
        let pkg = with_slide(HANDOUT, SLIDE, &xml);
        let mut edit = pkg.edit()?;
        edit.set_equation(1usize, 0, EquationSource::Latex("yz"))?;
        let changed = edit.commit()?.into_package();
        assert!(!has_part(&changed, "/ppt/media/image1.png"), "{lock}");
        assert_eq!(image_targets(&changed, SLIDE).len(), 1);
        let mut edit = pkg.edit()?;
        edit.remove_equation(1usize, 0)?;
        assert!(image_targets(&edit.commit()?.into_package(), SLIDE).is_empty());
    }
    Ok(())
}

#[test]
fn shared_previews_are_updated_independently_of_sibling_locks() -> Result<()> {
    let label = neighbor(r#"<a:spLocks noGrp="1"/>"#);
    let body = block(&format!("<a:p>{MATH}</a:p>"));
    for before in [true, false] {
        let pkg = with_slide(HANDOUT, SLIDE, &mixed_slide(&beside(&body, &label, before)));
        let mut edit = pkg.edit()?;
        edit.set_equation(1usize, 0, EquationSource::Latex("yz"))?;
        let after = edit.commit()?.into_package();
        assert_eq!(slide2(&after).matches(&label).count(), 2);
        assert!(!has_part(&after, "/ppt/media/image1.png"));
        assert_eq!(image_targets(&after, SLIDE).len(), 1);
        let mut edit = after.edit()?;
        edit.remove_equation(1usize, 0)?;
        let removed = edit.commit()?.into_package();
        assert_eq!(slide2(&removed).matches(&label).count(), 2);
        assert!(image_targets(&removed, SLIDE).is_empty());
    }
    Ok(())
}

#[test]
fn replacing_mixed_sizes_matches_a_new_frame_at_the_requested_size() -> Result<()> {
    let make = |source| -> Result<Package> {
        let mut edit = Package::from_bytes(HANDOUT)?.edit()?;
        edit.add_equation(0usize, source, (0, 0), Some(44.0))?;
        Ok(edit.commit()?.into_package())
    };
    let frame = |pkg: &Package| {
        let slide = "/ppt/slides/slide1.xml";
        let xml = blob(pkg, slide);
        let (_, blocks) = crate::shape::math::sites::scan(&xml).unwrap();
        let extent = blocks[0].choice_shapes[0].extent.clone().unwrap();
        (
            xml[extent].to_vec(),
            blob(pkg, &image_targets(pkg, slide)[0].1),
        )
    };
    for mixed in [
        r#"<m:oMath><m:r><a:rPr sz="1200"/><m:t>y</m:t></m:r><m:r><m:t>x</m:t></m:r></m:oMath>"#,
        r#"<m:oMath><m:r><m:t>x</m:t></m:r><m:r><a:rPr sz="1200"/><m:t>y</m:t></m:r></m:oMath>"#,
    ] {
        let package = make(EquationSource::Omml(mixed))?;
        for next in [
            EquationSource::Omml("<m:oMath><m:r><m:t>b</m:t></m:r></m:oMath>"),
            EquationSource::Latex("b"),
        ] {
            let mut edit = package.edit()?;
            edit.set_equation(0usize, 0, next)?;
            let replaced = edit.commit()?.into_package();
            let (size, png) = frame(&replaced);
            let (expected_size, expected_png) = frame(&make(next)?);
            assert_eq!(size, expected_size);
            assert!(png == expected_png);
            let xml = blob(&replaced, "/ppt/slides/slide1.xml");
            assert!(equations(&xml)?[0].omml().contains(r#"sz="4400""#));
        }
    }
    Ok(())
}

#[test]
fn placing_an_equation_leaves_an_unrelated_choice_shape_alone() -> Result<()> {
    let label = neighbor("");
    let geometry = r#"<a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="1800000"/></a:xfrm>"#;
    let body = block(&format!("<a:p>{MATH}</a:p>"))
        .replace("<p:spPr/>", &format!("<p:spPr>{geometry}</p:spPr>"))
        .replace(
            "<p:spPr><a:blipFill>",
            &format!("<p:spPr>{geometry}<a:blipFill>"),
        );
    for before in [true, false] {
        let shared = if before {
            body.replace(r#"Requires="a14">"#, &format!(r#"Requires="a14">{label}"#))
        } else {
            body.replace("</mc:Choice>", &format!("{label}</mc:Choice>"))
        };
        let package = with_slide(HANDOUT, SLIDE, &mixed_slide(&shared));
        let mut edit = package.edit()?;
        edit.place_drawing(1, 5, [Some(1440000), None, None, None])?;
        let xml = slide2(&edit.commit()?.into_package());
        assert!(xml.contains(&label));
        assert_eq!(xml.matches(r#"x="1440000""#).count(), 2);
    }
    Ok(())
}
