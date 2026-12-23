use super::{Package, TestResult, nested_table_fixture};
use litchi_keynote::{DrawableSelector, SlideSelector, slide::drawable::Kind};

#[test]
fn nested_shape_replacement_keeps_the_other_group_children() -> TestResult {
    let data = nested_table_fixture()?;
    let file = Package::from_bytes(&data)?;
    let group = file
        .slide_drawable_list(0)?
        .iter()
        .position(|d| d.kind() == Kind::Group)
        .unwrap();
    let mut edit = file.edit_slide_drawables();
    edit.replace_text_matches::<litchi_keynote::slide::drawable::Error>(
        SlideSelector::index(0),
        DrawableSelector::index(group),
        &mut |text| {
            assert!(
                !text.contains("13.5"),
                "a cached formula result was searched"
            );
            Ok((text == "Inside").then(|| ("New".into(), std::iter::once(0..6).collect())))
        },
    )?;
    let edited = edit.commit()?;
    assert_eq!(
        edited.package().text()?,
        file.text()?.replace("Inside", "New")
    );
    Ok(())
}
