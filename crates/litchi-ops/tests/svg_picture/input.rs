//! All picture sources use the same bounded XML check.
use super::{Key, image, props, sample, src};

#[test]
fn long_path_and_data_attributes_are_regular_svg_sources() {
    for (sample_name, path) in [
        (
            "microsoft-office/excel/excel-chart-families.xlsx",
            super::SHEET,
        ),
        (
            "microsoft-office/excel/excel-chart-families.xlsb",
            super::SHEET,
        ),
        (
            "microsoft-office/powerpoint/powerpoint-modern-media.pptx",
            "/slide[5]/picture[1]",
        ),
        (
            "microsoft-office/word/word-vector-diagram.docx",
            "/body/p[3]/picture[1]",
        ),
    ] {
        let file = sample(sample_name);
        for body in [
            format!(r#"<path d="M0 0{}"/>"#, " L1 1".repeat(16_384)),
            format!(
                r#"<image href="data:image/png;base64,{}"/>"#,
                "A".repeat(82_000)
            ),
        ] {
            let svg = format!(r#"<svg xmlns="http://www.w3.org/2000/svg">{body}</svg>"#);
            let changed = file
                .set(path, props! {Key::wire("src") => src(svg.as_bytes())})
                .unwrap();
            let reopened = super::open_bytes(changed.to_bytes().unwrap()).unwrap();
            assert!(image(&reopened, path) == svg.as_bytes(), "{sample_name}");
        }
    }
}
