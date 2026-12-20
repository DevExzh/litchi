//! Picture geometry, image replacement and descriptions.

use litchi_core::Position;

use super::ShapePropertiesReplacement;
use crate::{Package, Result};

const PNG_A: &[u8] = b"\x89PNG\r\n\x1a\nfirst-image";
const PNG_B: &[u8] = b"\x89PNG\r\n\x1a\nsecond-image";

fn resource(data: &[u8]) -> crate::media_parts::Resource {
    crate::media_parts::Resource::new("/ppt/media/image1.png", "image/png", data.to_vec())
}

fn deck() -> Result<Package> {
    deck_with_picture(&resource(PNG_A))
}

fn deck_with_picture(image: &crate::media_parts::Resource) -> Result<Package> {
    let source = Package::new()?;
    let mut edit = source.edit()?;
    edit.insert_slide(Position::new(0), "Blank")?;
    edit.add_picture(0usize, "Logo", image, (0, 0, 914_400, 914_400))?;
    Ok(edit.commit()?.into_package())
}

fn slide_xml(package: &Package) -> Result<Vec<u8>> {
    let mut edit = package.edit()?;
    let part = edit.slides()?[0].part_name().clone();
    Ok(package.opc()?.get_part(&part)?.blob().to_vec())
}

fn media(package: &Package) -> Result<Vec<(String, Vec<u8>)>> {
    let opc = package.opc()?;
    let names: Vec<_> = opc
        .iter_parts()
        .map(|part| part.partname().clone())
        .filter(|name| name.as_str().starts_with("/ppt/media/"))
        .collect();
    names
        .into_iter()
        .map(|name| Ok((name.to_string(), opc.get_part(&name)?.blob().to_vec())))
        .collect()
}

fn uppercase_picture_deck() -> Result<Package> {
    let picture =
        crate::media_parts::Resource::new("/ppt/media/IMAGE1.PNG", "image/png", PNG_B.to_vec());
    let package = deck_with_picture(&picture)?;
    Package::from_bytes(&package.to_bytes()?)
}

fn check_picture_parts(package: Package, expected: &str) -> Result<()> {
    let reopened = Package::from_bytes(&package.to_bytes()?)?;
    let parts = media(&reopened)?;
    assert_eq!(parts.len(), 2);
    assert!(parts.contains(&("/ppt/media/IMAGE1.PNG".into(), PNG_B.to_vec())));
    assert!(parts.contains(&(expected.into(), PNG_A.to_vec())));
    let snapshot = reopened.opened_presentation()?;
    let slide = reopened.opc()?.get_part(snapshot.slides()[0].part_name())?;
    assert!(slide.rels().iter().any(|rel| {
        rel.target_partname()
            .is_ok_and(|name| name.as_str() == expected)
    }));
    Ok(())
}

#[test]
fn add_picture_skips_case_equivalent_names() -> Result<()> {
    let mut edit = uppercase_picture_deck()?.edit()?;
    edit.add_picture(0usize, "New", &resource(PNG_A), (0, 0, 914_400, 914_400))?;
    check_picture_parts(
        edit.commit()?.into_package(),
        "/ppt/media/image1-transfer1.png",
    )
}

#[test]
fn replace_picture_skips_case_equivalent_transfer_suffixes() -> Result<()> {
    let mut edit = uppercase_picture_deck()?.edit()?;
    let other = crate::media_parts::Resource::new(
        "/ppt/media/Image1-TRANSFER1.png",
        "image/png",
        PNG_B.to_vec(),
    );
    edit.add_picture(0usize, "Other", &other, (0, 0, 914_400, 914_400))?;
    assert!(edit.set_picture_image(0usize, 1usize, &resource(PNG_A))?);
    check_picture_parts(
        edit.commit()?.into_package(),
        "/ppt/media/image1-transfer2.png",
    )
}

#[test]
fn picture_transfer_between_slides_skips_case_equivalent_names() -> Result<()> {
    let source = deck()?.opened_presentation()?;
    let mut edit = uppercase_picture_deck()?.edit()?;
    edit.transfer_shape(&source, 0usize, 0usize, 0usize)?;
    check_picture_parts(
        edit.commit()?.into_package(),
        "/ppt/media/image1-transfer1.png",
    )
}

#[test]
fn whole_slide_copy_preserves_a_case_equivalent_destination_image() -> Result<()> {
    let mut edit = deck()?.edit()?;
    edit.set_slide_name(0usize, "Source")?;
    let source = Package::from_reader(std::io::Cursor::new(
        edit.commit()?.into_package().to_bytes()?,
    ))?;
    let occupied = "/ppt/media/IMAGE1-COPY1.PNG";
    let picture = crate::media_parts::Resource::new(occupied, "image/png", PNG_B.to_vec());
    let mut destination = Package::from_reader(std::io::Cursor::new(
        deck_with_picture(&picture)?.to_bytes()?,
    ))?;
    let plan = destination.opened_presentation()?.plan_cross_slide_copy(
        &source.opened_presentation()?,
        0,
        0,
        1,
    )?;
    destination.apply_cross_slide_copy_plan(&source, &plan)?;
    let reopened = Package::from_bytes(&destination.to_bytes()?)?;
    let parts = media(&reopened)?;
    assert!(parts.contains(&(occupied.into(), PNG_B.to_vec())));
    assert!(parts.contains(&("/ppt/media/image1-copy2.png".into(), PNG_A.to_vec())));
    Ok(())
}

#[test]
fn slide_copy_skips_case_equivalent_pending_reservations() -> Result<()> {
    let package = deck()?;
    let source = litchi_opc::PackURI::new("/ppt/media/image1.png").unwrap();
    let pending = litchi_opc::PackURI::new("/PPT/Media/IMAGE1-COPY1.PNG").unwrap();
    let target = super::copy_plan::available_copy_name_avoiding(
        package.opc()?,
        &source,
        10,
        &std::collections::HashSet::from([crate::parts::PartNameKey::from(&pending)]),
    )?;
    assert_eq!(target.as_str(), "/ppt/media/image1-copy2.png");
    Ok(())
}

#[test]
fn picture_bounds_are_set_lexically() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    let changed = edit.set_shape_properties(
        0usize,
        &[ShapePropertiesReplacement::new(Position::new(0))
            .with_bounds((100, 200, 300_000, 400_000))],
    )?;
    assert_eq!(changed, 1);
    let after = edit.commit()?.into_package();
    let xml = slide_xml(&after)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    let bounds = scene.at(0)?.common().bounds().expect("bounds");
    assert_eq!(
        (bounds.x(), bounds.y(), bounds.width(), bounds.height()),
        (100, 200, 300_000, 400_000)
    );
    Ok(())
}

#[test]
fn picture_images_are_replaced_and_the_old_part_dropped() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    assert!(!edit.set_picture_image(0usize, 0usize, &resource(PNG_A))?);
    assert!(edit.set_picture_image(0usize, 0usize, &resource(PNG_B))?);
    let after = edit.commit()?.into_package();
    let parts = media(&after)?;
    assert_eq!(parts.len(), 1, "{parts:?}");
    assert_eq!(parts[0].1, PNG_B);
    // The picture reads its new image back.
    let reopened = Package::from_bytes(&after.to_bytes()?)?;
    assert_eq!(media(&reopened)?[0].1, PNG_B);
    Ok(())
}

#[test]
fn an_image_shared_with_another_picture_is_kept() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    edit.add_picture(0usize, "Copy", &resource(PNG_A), (0, 0, 914_400, 914_400))?;
    let two = edit.commit()?.into_package();
    let before = media(&two)?.len();
    let mut edit = two.edit()?;
    edit.set_picture_image(0usize, 1usize, &resource(PNG_B))?;
    let after = edit.commit()?.into_package();
    assert_eq!(media(&after)?.len(), before);
    Ok(())
}

#[test]
fn descriptions_are_set_and_removed() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    assert!(edit.set_shape_description(0usize, 0usize, Some("A \"logo\" & mark"))?);
    let described = edit.commit()?.into_package();
    let xml = slide_xml(&described)?;
    let scene = crate::shape::Scene::read(&xml, crate::shape::Limits::DEFAULT)?;
    assert_eq!(
        scene.at(0)?.description()?.as_deref(),
        Some("A \"logo\" & mark")
    );
    let mut edit = described.edit()?;
    assert!(!edit.set_shape_description(0usize, 0usize, Some("A \"logo\" & mark"))?);
    assert!(edit.set_shape_description(0usize, 0usize, None)?);
    let cleared = edit.commit()?.into_package();
    assert_eq!(slide_xml(&cleared)?, slide_xml(&package)?);
    Ok(())
}

#[test]
fn shapes_are_renamed() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    assert!(edit.set_shape_name(0usize, 0usize, "Logo & mark")?);
    assert!(!edit.set_shape_name(0usize, 0usize, "Logo & mark")?);
    assert!(edit.set_shape_name(0usize, 0usize, "").is_err());
    let renamed = edit.commit()?.into_package();
    let xml = slide_xml(&renamed)?;
    assert!(
        xml.windows(b"name=\"Logo &amp; mark\"".len())
            .any(|window| window == b"name=\"Logo &amp; mark\"")
    );
    Ok(())
}

/// An edit of one shape keeps the space-only text run of another: the
/// commit's compaction drops formatting between elements, never the text of
/// a run.
#[test]
fn an_edit_keeps_space_only_runs_of_other_shapes() -> Result<()> {
    let package = deck()?;
    let mut edit = package.edit()?;
    edit.add_text_box(0usize, "ab", (0, 0, 914_400, 914_400))?;
    let mut package = edit.commit()?.into_package();
    let part = {
        let mut edit = package.edit()?;
        edit.slides()?[0].part_name().clone()
    };
    let xml = String::from_utf8(package.opc()?.get_part(&part)?.blob().to_vec()).unwrap();
    let spaced = xml.replacen(
        "<a:r><a:t>ab</a:t></a:r>",
        "<a:r><a:t>a</a:t></a:r><a:r><a:t> </a:t></a:r><a:r><a:t>b</a:t></a:r>",
        1,
    );
    assert_ne!(spaced, xml);
    std::sync::Arc::make_mut(&mut package.opc)
        .get_part_mut(&part)?
        .set_blob(spaced.into_bytes());
    let package = Package::from_bytes(&package.to_bytes()?)?;
    let mut edit = package.edit()?;
    assert!(edit.set_shape_description(0usize, 0usize, Some("Logo"))?);
    let after = edit.commit()?.into_package();
    let xml = slide_xml(&after)?;
    let text = std::str::from_utf8(&xml).unwrap();
    assert!(
        text.contains("<a:r><a:t>a</a:t></a:r><a:r><a:t> </a:t></a:r><a:r><a:t>b</a:t></a:r>"),
        "{text}"
    );
    Ok(())
}
