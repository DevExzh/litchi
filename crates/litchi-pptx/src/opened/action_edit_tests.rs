//! Hover actions and relationship clean-up of click and hover edits.

use litchi_core::Position;
use litchi_opc::PackURI;
use litchi_opc::constants::relationship_type as rt;

use crate::actions::{self, Kind, Limits, Setting, Target as ActionTarget, Trigger};
use crate::hyperlinks::{Click, Link, Target};
use crate::{Package, Result};

const SLIDE: &str = "/ppt/slides/slide1.xml";

fn uri(name: &str) -> PackURI {
    PackURI::new(name).unwrap()
}

/// A deck of three slides, each holding one two-run text box.
fn deck() -> Package {
    let source = Package::new().unwrap();
    let mut edit = source.edit().unwrap();
    for at in 0..3 {
        let slide = edit.insert_slide(Position::new(at), "Blank").unwrap();
        edit.add_text_box(slide.name(), "Docs", (0, 0, 914_400, 914_400))
            .unwrap();
    }
    let package = edit.commit().unwrap().into_package();
    reopen(&package)
}

fn reopen(package: &Package) -> Package {
    Package::from_bytes(&package.to_bytes().unwrap()).unwrap()
}

fn slide_xml(package: &Package) -> String {
    String::from_utf8(package.opc.get_part(&uri(SLIDE)).unwrap().blob().to_vec()).unwrap()
}

/// The relationship ids of the first slide of type `reltype`.
fn rels_of(package: &Package, reltype: &str) -> Vec<String> {
    package
        .opc
        .get_part(&uri(SLIDE))
        .unwrap()
        .rels()
        .iter()
        .filter(|relationship| relationship.reltype() == reltype)
        .map(|relationship| relationship.r_id().to_owned())
        .collect()
}

fn settings(package: &Package) -> Vec<Setting> {
    let part = package.opc.get_part(&uri(SLIDE)).unwrap();
    actions::load_slide_action_settings(&package.opc, 0, part, &mut Limits::default()).unwrap()
}

fn hovers(package: &Package) -> Vec<Setting> {
    settings(package)
        .into_iter()
        .filter(|setting| setting.trigger() == Trigger::Hover)
        .collect()
}

fn url(target: &str) -> Link {
    Link {
        target: Target::Url(target.into()),
        tooltip: None,
    }
}

/// The first shape's click action on the first slide.
fn shape_click(package: &Package) -> Option<Link> {
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide(0).unwrap().unwrap();
    let scene = slide.scene().unwrap();
    let handle = scene.shape(0_usize).unwrap().unwrap();
    let click = Click::of_shape(handle.view()).unwrap()?;
    slide.hyperlink(&click).unwrap()
}

#[test]
fn a_shape_hover_sets_reads_back_replaces_and_clears() -> Result<()> {
    let jump = Link {
        target: Target::Slide(Position::new(2)),
        tooltip: Some("Last".into()),
    };
    let mut edit = deck().edit()?;
    assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, Some(&jump))?);
    let package = reopen(&edit.commit()?.into_package());
    let found = hovers(&package);
    assert_eq!(found.len(), 1);
    assert_eq!(found[0].kind(), Kind::SlideJump);
    assert_eq!(found[0].tooltip(), Some("Last"));
    assert_eq!(
        found[0].target().and_then(ActionTarget::part_name),
        Some(&uri("/ppt/slides/slide3.xml"))
    );
    // The hover lives on the non-visual properties alone; no click appears.
    let xml = slide_xml(&package);
    assert_eq!(xml.matches("hlinkHover").count(), 1);
    assert!(!xml.contains("hlinkClick") && !xml.contains("hlinkMouseOver"));
    assert_eq!(shape_click(&package), None);

    // Equal again: an exact no-op.
    let mut edit = package.edit()?;
    assert!(!edit.set_shape_hover_hyperlink(0_usize, 0_usize, Some(&jump))?);
    // A URL replaces it and the slide relationship goes with the jump.
    assert!(edit.set_shape_hover_hyperlink(
        0_usize,
        0_usize,
        Some(&url("https://example.com/"))
    )?);
    let package = reopen(&edit.commit()?.into_package());
    assert!(rels_of(&package, rt::SLIDE).is_empty());
    assert_eq!(rels_of(&package, rt::HYPERLINK).len(), 1);
    let found = hovers(&package);
    assert_eq!(found.len(), 1);
    assert_eq!(found[0].kind(), Kind::Hyperlink);
    assert_eq!(
        found[0].target().and_then(ActionTarget::external_target),
        Some("https://example.com/")
    );

    // A removal drops the hover and its relationship.
    let mut edit = package.edit()?;
    assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, None)?);
    assert!(!edit.set_shape_hover_hyperlink(0_usize, 0_usize, None)?);
    let package = reopen(&edit.commit()?.into_package());
    assert!(hovers(&package).is_empty());
    assert!(rels_of(&package, rt::HYPERLINK).is_empty());
    assert!(!slide_xml(&package).contains("hlinkHover"));
    Ok(())
}

#[test]
fn hover_and_click_keep_schema_order_and_their_own_relationships() -> Result<()> {
    let next = Link {
        target: Target::Action("ppaction://hlinkshowjump?jump=nextslide".into()),
        tooltip: None,
    };
    // Hover first, then click: the click goes before the hover.
    let mut edit = deck().edit()?;
    assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, Some(&url("https://a.example/")))?);
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, Some(&url("https://b.example/")))?);
    assert!(edit.set_text_run_hover_hyperlink(
        0_usize,
        0_usize,
        Position::new(0),
        Position::new(0),
        Some(&next),
    )?);
    let package = reopen(&edit.commit()?.into_package());
    let xml = slide_xml(&package);
    let non_visual = &xml[xml.find("<p:cNvPr").unwrap()..xml.find("</p:cNvPr>").unwrap()];
    assert!(non_visual.find("hlinkClick").unwrap() < non_visual.find("hlinkHover").unwrap());
    let properties = &xml[xml.find("<a:rPr").unwrap()..xml.find("</a:rPr>").unwrap()];
    assert!(properties.find("hlinkClick").unwrap() < properties.find("hlinkMouseOver").unwrap());
    assert_eq!(rels_of(&package, rt::HYPERLINK).len(), 2);
    let found = hovers(&package);
    assert_eq!(found.len(), 2);
    assert!(
        found
            .iter()
            .any(|setting| setting.action() == Some("ppaction://hlinkshowjump?jump=nextslide"))
    );

    // Clearing the click keeps the hover's relationship and drops the
    // click's; the hover is untouched byte for byte.
    let mut edit = package.edit()?;
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, None)?);
    let after = reopen(&edit.commit()?.into_package());
    let hover_of = |xml: &str| {
        let start = xml.find("<a:hlinkHover").unwrap();
        xml[start..start + xml[start..].find("/>").unwrap()].to_owned()
    };
    assert_eq!(hover_of(&slide_xml(&after)), hover_of(&xml));
    let kept = rels_of(&after, rt::HYPERLINK);
    assert_eq!(kept.len(), 1);
    assert_eq!(hovers(&after)[0].relationship_id(), Some(kept[0].as_str()));
    Ok(())
}

#[test]
fn a_shared_click_relationship_stays_while_any_run_uses_it() -> Result<()> {
    let link = url("https://example.com/shared");
    let mut edit = deck().edit()?;
    // The shape-wide click writes p:cNvPr and the run with one relationship.
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, Some(&link))?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(rels_of(&package, rt::HYPERLINK).len(), 1);
    let mut edit = package.edit()?;
    assert!(edit.set_text_run_hyperlink(
        0_usize,
        0_usize,
        Position::new(0),
        Position::new(0),
        None,
    )?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(rels_of(&package, rt::HYPERLINK).len(), 1);
    assert_eq!(shape_click(&package), Some(link));
    // A replacement by another URL drops the relationship it no longer uses.
    let mut edit = package.edit()?;
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, Some(&url("https://example.com/new")))?);
    let package = reopen(&edit.commit()?.into_package());
    let ids = rels_of(&package, rt::HYPERLINK);
    assert_eq!(ids.len(), 1);
    assert_eq!(shape_click(&package), Some(url("https://example.com/new")));
    Ok(())
}

#[test]
fn a_slide_jump_follows_its_slide_through_a_reorder() -> Result<()> {
    let jump = Link {
        target: Target::Slide(Position::new(1)),
        tooltip: None,
    };
    let mut edit = deck().edit()?;
    assert!(edit.set_shape_hyperlink(0_usize, 0_usize, Some(&jump))?);
    // The jump's slide moves to the end; the linking slide stays first.
    assert!(edit.move_slide(1_usize, Position::new(2))?);
    let package = reopen(&edit.commit()?.into_package());
    assert_eq!(
        shape_click(&package),
        Some(Link {
            target: Target::Slide(Position::new(2)),
            tooltip: None,
        })
    );
    Ok(())
}

#[test]
fn an_action_edit_leaves_every_other_part_byte_identical() -> Result<()> {
    let before = deck();
    let mut edit = before.edit()?;
    assert!(edit.set_shape_hover_hyperlink(
        0_usize,
        0_usize,
        Some(&url("https://example.com/"))
    )?);
    assert!(edit.set_shape_hover_hyperlink(0_usize, 0_usize, None)?);
    let after = reopen(&edit.commit()?.into_package());
    for part in before.opc.try_iter_parts() {
        let part = part?;
        let name = part.partname().as_str();
        let other = after.opc.get_part(part.partname())?;
        if name != SLIDE {
            assert_eq!(part.blob(), other.blob(), "{name} changed");
        }
        assert_eq!(
            part.rels().to_xml(),
            other.rels().to_xml(),
            "{name} relationships changed"
        );
    }
    // The set-then-clear leaves no relationship behind.
    assert!(rels_of(&after, rt::HYPERLINK).is_empty());
    Ok(())
}
