//! The `PowerPoint` 2007 theme of a legacy presentation.

use litchi_ppt::Package;
use std::path::PathBuf;

fn package(path: &str) -> Package {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(path);
    Package::open(path).expect("PPT fixture")
}

#[test]
fn round_trip_theme_reads_colors_and_fonts() {
    let theme = package("poi/test-data/slideshow/headers_footers_2007.ppt")
        .presentation()
        .unwrap()
        .theme()
        .unwrap()
        .expect("theme atom");
    assert_eq!(theme.name.as_deref(), Some("Office"));
    assert!(theme.colors.iter().all(Option::is_some));
    assert_eq!(theme.color("dk2"), Some([0x1F, 0x49, 0x7D]));
    assert_eq!(theme.color("folHlink"), Some([0x80, 0x00, 0x80]));
    assert_eq!(theme.major.latin.as_deref(), Some("Calibri"));
    assert_eq!(theme.minor.latin.as_deref(), Some("Calibri"));
}

#[test]
fn a_presentation_without_a_theme_atom_reads_none() {
    assert!(
        package("poi/test-data/slideshow/basic_test_ppt_file.ppt")
            .presentation()
            .unwrap()
            .theme()
            .unwrap()
            .is_none()
    );
}

#[test]
fn palette_choices_cannot_replace_the_active_colors_or_fonts() {
    let xml = br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:themeElements>
            <a:clrScheme name="Active"><a:lt1><a:srgbClr val="FFFF00"/></a:lt1></a:clrScheme>
            <a:fontScheme name="Main"><a:majorFont><a:latin typeface="Heading"/></a:majorFont></a:fontScheme>
        </a:themeElements>
        <a:extraClrSchemeLst><a:extraClrScheme>
            <a:clrScheme name="Unused">
                <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
                <a:accent1><a:srgbClr val="FF0000"/></a:accent1>
            </a:clrScheme>
        </a:extraClrScheme></a:extraClrSchemeLst>
    </a:theme>"#;
    let theme = litchi_ppt::theme::parse(xml).unwrap();
    assert_eq!(theme.name.as_deref(), Some("Active"));
    assert_eq!(theme.color("lt1"), Some([255, 255, 0]));
    assert_eq!(theme.color("accent1"), None);
    assert_eq!(theme.major.latin.as_deref(), Some("Heading"));
}

#[test]
fn pending_slide_insertion_has_a_specific_scheme_refusal() {
    use litchi_ppt::slide_order::Position;
    let p = package("poi/test-data/slideshow/basic_test_ppt_file.ppt");
    let mut edit = p.edit().unwrap();
    edit.insert_slide(Position::new(0)).unwrap();
    let err = edit.set_scheme_colors([Some([0, 1, 2]); 8]).unwrap_err();
    assert!(
        err.to_string().contains("pending slide insertions"),
        "{err}"
    );
}
