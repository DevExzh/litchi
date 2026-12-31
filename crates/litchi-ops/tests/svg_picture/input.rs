//! All picture sources use the same bounded XML check.
use super::{FileFormat, Key, PNG, SVG, image, props, sample, src};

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

#[test]
fn invalid_svg_reports_the_supplied_key() {
    for (format, parent) in [
        (FileFormat::Xlsx, "/sheet[1]"),
        (FileFormat::Xlsb, "/sheet[1]"),
        (FileFormat::Pptx, "/slide[1]"),
        (FileFormat::Docx, "/body/p[1]"),
    ] {
        let blank = super::create(format).unwrap();
        let file = match format {
            FileFormat::Pptx => blank
                .add("/", super::NewNode::wire("slide"))
                .unwrap()
                .into_file(),
            FileFormat::Docx => blank
                .add(
                    "/body",
                    super::NewNode::wire("paragraph").prop(Key::wire("text"), "Example"),
                )
                .unwrap()
                .into_file(),
            _ => blank,
        };
        let picture = |source: &str| {
            super::NewNode::wire("picture").prop(Key::wire("SrC"), source.to_owned())
        };
        let added = file.add(parent, picture(&src(PNG))).unwrap().into_file();
        for (data, message) in [
            (
                src(&[b"<!DOCTYPE svg>".as_slice(), SVG].concat()),
                "SVG images with a DTD are not accepted",
            ),
            (
                src(br#"<svg xmlns="http://www.w3.org/2000/svg"><text>&unknown;</text></svg>"#),
                "the picture source is neither a recognized image nor well-formed SVG without a DTD",
            ),
        ] {
            for err in [
                file.add(parent, picture(&data)).unwrap_err(),
                added
                    .set(
                        &format!("{parent}/picture[1]"),
                        props! {Key::wire("SrC")=>data, Key::wire("alt")=>"new"},
                    )
                    .unwrap_err(),
            ] {
                assert_eq!(err.code(), litchi_ops::Code::InvalidValue, "{format:?}");
                assert_eq!(err.message(), message, "{format:?} {err}");
                assert_eq!(err.property_wire(), Some("SrC"), "{format:?}");
            }
        }
    }
}

#[test]
fn wrapped_worksheet_payloads_keep_their_base64_and_padding() {
    let file = super::create(FileFormat::Xlsx).unwrap();
    let picture = |data: &[u8]| {
        let mut value = src(data);
        let start = value.find(',').unwrap() + 5;
        value.insert_str(start, " \r\n\t");
        value.push(' ');
        value
    };
    let file = file
        .add(
            "/sheet[1]",
            super::NewNode::wire("picture").prop(Key::wire("src"), picture(SVG)),
        )
        .unwrap()
        .into_file();
    let path = "/sheet[1]/picture[1]";
    assert_eq!(image(&file, path), SVG);
    let replaced = file
        .set(path, props! {Key::wire("src") => picture(PNG)})
        .unwrap();
    assert_eq!(image(&replaced, path), PNG);
    let err = file
        .set(
            path,
            props! {Key::wire("src") => "data:image/png;base64,YQ== Zg=="},
        )
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::InvalidValue);
}
