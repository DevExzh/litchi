//! Inherited DrawingML text on direct PPTX object reads.
use super::{Code, File, files, presentation, property, view_json};
use litchi_ops::{
    BatchItem, Props,
    batch::{BatchMode, ItemResult, Options, Unsupported},
};

const SHAPE: &str = "/slide[1]/shape[2]";
const RUN: &str = "/slide[1]/shape[2]/run[1]";
const SLIDE: &str = "/ppt/slides/slide1.xml";
const MASTER: &str = "/ppt/slideMasters/slideMaster1.xml";
const LAYOUT: &str = "/ppt/slideLayouts/slideLayout1.xml";

fn change(bytes: &[u8], name: &str, from: &str, to: &str) -> Vec<u8> {
    // Keep broken optional parts intact without publishing through the OPC writer.
    use std::io::{Cursor, Read, Write};
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).unwrap();
        if entry.name().unwrap() == name.trim_start_matches('/') {
            let mut xml = String::new();
            entry.read_to_string(&mut xml).unwrap();
            assert!(xml.contains(from), "{name} {from}");
            out.start_file(
                entry.name().unwrap(),
                zip::write::SimpleFileOptions::default(),
            )
            .unwrap();
            out.write_all(xml.replacen(from, to, 1).as_bytes()).unwrap();
        } else {
            out.raw_copy_file(entry).unwrap();
        }
    }
    out.finish().unwrap().into_inner()
}

fn expect(file: &File, path: &str, expected: &[(&str, &str)]) {
    let node = file.get(path).unwrap();
    let json = view_json(&node, 1);
    for &(key, value) in expected {
        assert_eq!(
            property(&node, key).as_deref(),
            Some(value),
            "{path} {key} {json}"
        );
    }
}

fn fixture(path: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(path),
    )
    .unwrap()
}

#[test]
fn layout_selection_and_native_powerpoint_theme_fonts() {
    for (path, size, font, color) in [
        (
            "poi/test-data/slideshow/placeholder-layout-color.pptx",
            "35pt",
            "Arial Black",
            "#00FFFF",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-text-table.pptx",
            "60pt",
            "Aptos Display",
            "#000000",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-master-motion.pptx",
            "42pt",
            "Century Gothic",
            "#EBEBEB",
        ),
    ] {
        for file in files(fixture(path)) {
            for target in ["/slide[1]/shape[1]", "/slide[1]/shape[1]/run[1]"] {
                expect(
                    &file,
                    target,
                    &[
                        ("effective.size", size),
                        ("effective.font", font),
                        ("effective.color", color),
                    ],
                );
            }
        }
    }
    let bytes = change(
        &fixture("ooxml/pptx/shapes.pptx"),
        "/docProps/app.xml",
        "<Paragraphs>",
        "<Lines>73</Lines><Paragraphs>",
    );
    for file in files(bytes) {
        expect(
            &file,
            "/",
            &[
                ("theme.name", "Office Theme"),
                ("theme.colorScheme", "Office"),
                ("theme.fontScheme", "Office"),
                ("theme.formatScheme", "Office"),
                ("extended.applicationVersion", "14.0000"),
                ("extended.lines", "73"),
                ("extended.paragraphs", "31"),
            ],
        );
        expect(
            &file,
            SHAPE,
            &[
                ("effective.color", "#FFFFFF"),
                ("effective.color.src", "/shape/style/fontRef"),
            ],
        );
    }
}

fn styled() -> Vec<u8> {
    let ph = |idx, props: &str| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="7" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="{idx}"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle><a:lvl2pPr><a:defRPr {props}/></a:lvl2pPr></a:lstStyle><a:p/></p:txBody></p:sp></p:spTree>"#
        )
    };
    let b = change(
        &presentation::bytes(),
        LAYOUT,
        "</p:spTree>",
        &ph(1, r#"sz="2600" i="1""#),
    );
    let b = change(
        &b,
        MASTER,
        "</p:spTree>",
        &ph(9, r#"sz="2400" strike="dblStrike""#),
    );
    let b = change(
        &b,
        MASTER,
        "</p:sldMaster>",
        r#"<p:txStyles><p:bodyStyle><a:lvl2pPr algn="r" rtl="1"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:spcBef><a:spcPts val="500"/></a:spcBef><a:defRPr sz="2100" u="dbl"><a:latin typeface="Main"/></a:defRPr></a:lvl2pPr></p:bodyStyle></p:txStyles></p:sldMaster>"#,
    );
    let b = change(
        &b,
        "/ppt/presentation.xml",
        "</p:presentation>",
        r#"<p:defaultTextStyle><a:defPPr><a:spcAft><a:spcPts val="650"/></a:spcAft><a:defRPr sz="1500"><a:ea typeface="East"/><a:cs typeface="Complex"/></a:defRPr></a:defPPr></p:defaultTextStyle></p:presentation>"#,
    );
    change(
        &b,
        SLIDE,
        r#"<a:bodyPr/><a:lstStyle/><a:p><a:pPr lvl="1"/>"#,
        r#"<a:bodyPr><a:normAutofit fontScale="80000"/></a:bodyPr><a:lstStyle><a:lvl1pPr><a:defRPr sz="4200"/></a:lvl1pPr><a:lvl2pPr><a:defRPr sz="3000" b="1"/></a:lvl2pPr></a:lstStyle><a:p><a:pPr lvl="1"><a:defRPr b="0"/></a:pPr>"#,
    )
}

#[test]
fn each_property_uses_its_nearest_level_and_explicit_false_wins() {
    for file in files(styled()) {
        for target in [SHAPE, RUN, "/slide[1]/placeholder[2]"] {
            expect(
                &file,
                target,
                &[
                    ("effective.size", "30pt"),
                    ("effective.size.src", "/shape/txBody/lstStyle"),
                    ("effective.bold", "false"),
                    ("effective.bold.src", "/paragraph/pPr"),
                    ("effective.italic", "true"),
                    ("effective.italic.src", "/slideLayout/placeholder"),
                    ("effective.strike", "double"),
                    ("effective.strike.src", "/slideMaster/placeholder"),
                    ("effective.underline", "double"),
                    ("effective.font.latin", "Main"),
                    ("effective.font.src", "/slideMaster/txStyles/bodyStyle"),
                    ("effective.font.ea", "East"),
                    ("effective.font.cs", "Complex"),
                    ("effective.font.cs.src", "/presentation/defaultTextStyle"),
                    ("effective.direction", "rtl"),
                    ("effective.align", "right"),
                    ("effective.lineSpacing", "1.5x"),
                    ("effective.spaceBefore", "5pt"),
                    ("effective.spaceAfter", "6.5pt"),
                ],
            );
        }
        expect(
            &file,
            SHAPE,
            &[("phIndex", "1"), ("inheritedFrom", "layout")],
        );
        expect(
            &file,
            "/slide[1]/shape[2]/run[2]",
            &[("effective.size", "42pt")],
        );
        assert!(property(&file.get("/slide[1]/shape[1]").unwrap(), "phIndex").is_none());
        assert!(!view_json(&file.get(SHAPE).unwrap(), 0).contains("effective."));
        assert!(
            file.query("shape")
                .unwrap()
                .all(|n| !view_json(&n.unwrap(), 1).contains("effective."))
        );
    }
}

#[test]
fn grouped_shapes_and_table_cell_runs_have_independent_defaults() {
    let b = change(
        &styled(),
        SLIDE,
        "<a:lstStyle/><a:p><a:r><a:t>Region",
        r#"<a:lstStyle><a:defPPr><a:defRPr sz="1300"/></a:defPPr></a:lstStyle><a:p><a:r><a:t>Region"#,
    );
    for file in files(b) {
        expect(
            &file,
            "/slide[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]",
            &[("effective.size", "13pt")],
        );
        expect(
            &file,
            "/slide[1]/group[1]/group[1]/shape[1]",
            &[("effective.size", "15pt")],
        );
        let n = file.get("/slide[1]/shape[3]/run[1]").unwrap();
        assert_eq!(property(&n, "size").as_deref(), Some("24pt"));
        assert!(property(&n, "effective.size").is_none());
    }
}

#[test]
fn optional_layout_faults_do_not_hide_the_local_style() {
    for bad in [
        "<broken",
        r#"<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#,
    ] {
        let b = change(&styled(), LAYOUT, "<p:sldLayout ", bad);
        for file in files(b) {
            expect(&file, RUN, &[("effective.size", "30pt")]);
        }
    }
}

#[test]
fn unsupported_names_preserve_the_callers_spelling_and_allow_valid_edits() {
    let file = litchi_ops::open_bytes(fixture("ooxml/pptx/shapes.pptx")).unwrap();
    for (path, key, good) in [
        (SHAPE, "Effective.size.src", "name"),
        ("/", "theme.formatScheme", "title"),
        ("/", "extended.lines", "title"),
        ("/slide[1]/shape[1]/run[1]", "effective.font", "text"),
    ] {
        for fields in [
            [(key, "ignored"), (good, "Changed")],
            [(good, "Changed"), (key, "ignored")],
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(fields));
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(key));
            let check = |after: &File| {
                let n = after.get(path).unwrap();
                let got = if good == "text" {
                    super::text(&n)
                } else {
                    property(&n, good)
                };
                assert_eq!(got.as_deref(), Some("Changed"));
            };
            let warn = Options::new().unsupported(Unsupported::Warn);
            let one = file.apply_with(&item, &warn).unwrap();
            assert_eq!(one.value().warnings[0].property_wire(), Some(key));
            check(one.file());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch_with([&item], &warn.mode(mode)).unwrap();
                let ItemResult::Applied(a) = &batch.value()[0] else {
                    panic!("valid key lost")
                };
                assert_eq!(a.warnings[0].property_wire(), Some(key));
                check(batch.file());
            }
        }
    }
}

#[test]
fn color_mapping_precedes_brightness_and_font_reference_resolution() {
    let map = |slot: &str| {
        format!(
            r#"<a:overrideClrMapping bg1="lt1" tx1="{slot}" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>"#
        )
    };
    let orig = fixture("ooxml/pptx/shapes.pptx");
    let b = change(&orig, MASTER, r#"tx1="dk1""#, r#"tx1="accent1""#);
    let layout = change(
        &b,
        "/ppt/slideLayouts/slideLayout7.xml",
        "<a:masterClrMapping/>",
        &map("accent2"),
    );
    let slide = change(&layout, SLIDE, "<a:masterClrMapping/>", &map("accent3"));
    let run = change(
        &slide,
        SLIDE,
        r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
        r#"<a:rPr><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="0"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill><a:latin typeface="+mj-lt"/></a:rPr>"#,
    );
    for (bytes, color) in [
        (b, "#4F81BD"),
        (layout, "#C0504D"),
        (slide, "#9BBB59"),
        (run, "#666666"),
    ] {
        for file in files(bytes) {
            expect(
                &file,
                "/slide[1]/shape[1]/run[1]",
                &[("effective.color", color), ("effective.font", "Calibri")],
            );
        }
    }
}

#[test]
fn missing_and_circular_layout_relationships_have_a_finite_fallback() {
    for cycle in [false, true] {
        let mut pkg = litchi_opc::OpcPackage::from_bytes(&styled(), Default::default()).unwrap();
        let part = pkg
            .get_part_mut(&litchi_opc::PackURI::new(SLIDE).unwrap())
            .unwrap();
        if cycle {
            part.rels_mut()
                .retarget("rId1", "slide1.xml".into())
                .unwrap();
        } else {
            part.rels_mut().remove("rId1").unwrap();
        }
        let mut bytes = Vec::new();
        pkg.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
        for file in files(bytes) {
            expect(
                &file,
                RUN,
                &[("effective.size", "30pt"), ("effective.font.cs", "Complex")],
            );
            assert!(property(&file.get(SHAPE).unwrap(), "inheritedFrom").is_none());
        }
    }
}

#[test]
fn inherited_keys_do_not_replace_writable_keys_or_reach_dump() {
    use litchi_ops::keys;
    assert_eq!(keys::run::LATIN.name(), "font.latin");
    assert_eq!(keys::placeholder::EA.name(), "font.ea");
    for file in files(fixture("ooxml/pptx/shapes.pptx")) {
        let run = file.get("/slide[1]/shape[1]/run[1]").unwrap();
        assert_eq!(run.get(keys::run::LATIN).unwrap(), None);
        assert_eq!(
            run.get(keys::run::EFFECTIVE_LATIN).unwrap().as_deref(),
            Some("Calibri")
        );
        let dump = serde_json::to_string(&file.dump().unwrap()).unwrap();
        for name in [
            "effective.",
            "phIndex",
            "inheritedFrom",
            "theme.name",
            "extended.lines",
        ] {
            assert!(!dump.contains(name), "{name}");
        }
    }
}

#[test]
fn plain_shapes_use_presentation_defaults_before_master_other_style() {
    for file in files(fixture("poi/test-data/slideshow/prProps.pptx")) {
        expect(
            &file,
            "/slide[1]/shape[1]",
            &[
                ("effective.align", "center"),
                ("effective.align.src", "/presentation/defaultTextStyle"),
            ],
        );
    }
    for file in files(fixture("poi/test-data/slideshow/45545_Comment.pptx")) {
        expect(
            &file,
            "/slide[1]/shape[3]",
            &[("effective.size", "24pt"), ("effective.align", "center")],
        );
        expect(
            &file,
            "/slide[1]/shape[1]",
            &[
                ("effective.font", "Times New Roman"),
                ("effective.color", "#FFFF00"),
            ],
        );
    }
}

#[test]
fn mixed_shape_values_are_visible_and_placeholder_filters_agree_with_get() {
    for file in files(fixture("poi/test-data/slideshow/bug62513.pptx")) {
        expect(
            &file,
            "/slide[3]/shape[2]",
            &[("effective.size", "32pt"), ("effective.size.src", "/run")],
        );
    }
    for file in files(styled()) {
        for query in [
            "placeholder[phIndex=1]",
            "placeholder[phIndex]",
            "placeholder[phIndex=1][inheritedFrom=layout]",
            "placeholder[inheritedFrom=layout]",
        ] {
            let paths = super::query_paths(&file, query);
            assert!(paths.iter().any(|p| p == SHAPE), "{query}: {paths:?}");
        }
        assert!(
            super::query_paths(&file, "run[effective.size=30pt]")
                .iter()
                .any(|p| p == "/slide[1]/shape[2]/paragraph[1]/run[1]")
        );
    }
}

#[test]
fn placeholder_families_and_percent_spacing() {
    let bytes = change(
        &styled(),
        LAYOUT,
        r#"<p:ph type="body" idx="1"/>"#,
        r#"<p:ph type="title"/>"#,
    );
    let bytes = change(
        &bytes,
        SLIDE,
        r#"<p:ph idx="1"/>"#,
        r#"<p:ph type="body"/>"#,
    );
    let bytes = change(
        &bytes,
        SLIDE,
        r#"<a:pPr lvl="1">"#,
        r#"<a:pPr lvl="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef>"#,
    );
    for kind in ["body", "pic", "tbl", "dgm", "chart", "media", "clipArt"] {
        let variant = change(
            &bytes,
            SLIDE,
            r#"<p:ph type="body"/>"#,
            &format!(r#"<p:ph type="{kind}"/>"#),
        );
        let file = litchi_ops::open_bytes(variant).unwrap();
        expect(
            &file,
            SHAPE,
            &[
                ("effective.font", "Main"),
                ("effective.spaceBefore", "6pt"),
                ("effective.spaceBefore.src", "/paragraph/pPr"),
            ],
        );
        assert!(property(&file.get(SHAPE).unwrap(), "inheritedFrom").is_none());
    }
}

#[test]
fn transforms_apply_to_resolved_colour_or_hide_the_key() {
    let original = fixture("ooxml/pptx/shapes.pptx");
    for (change_xml, expected) in [
        (r#"<a:shade val="50000"/>"#, Some("#2F528F")),
        (r#"<a:tint val="50000"/>"#, Some("#C0C9E4")),
        (r#"<a:hueOff val="5400000"/>"#, Some("#C444B2")),
        (r#"<a:lum val="0"/>"#, Some("#000000")),
        ("<a:inv/>", None),
        ("<a:unsupported/>", None),
    ] {
        let xml = format!(
            r#"<a:rPr><a:solidFill><a:srgbClr val="4472C4">{change_xml}</a:srgbClr></a:solidFill><a:latin typeface="+zz-qq"/></a:rPr>"#
        );
        let bytes = change(
            &original,
            SLIDE,
            r#"<a:rPr lang="en-US" dirty="0" smtClean="0"/>"#,
            &xml,
        );
        let file = litchi_ops::open_bytes(bytes).unwrap();
        let node = file.get("/slide[1]/shape[1]/run[1]").unwrap();
        assert_eq!(
            property(&node, "effective.color").as_deref(),
            expected,
            "{change_xml}"
        );
        assert!(property(&node, "effective.font").is_none());
    }
}

#[test]
fn text_in_a_table_follows_its_active_regions() {
    const TABLE: &str = "/ppt/tableStyles.xml";
    let original = fixture("microsoft-office/powerpoint/powerpoint-text-table.pptx");
    let cell = |row, col| format!("/slide[3]/table[1]/tr[{row}]/tc[{col}]/paragraph[1]/run[1]");
    for file in files(original.clone()) {
        for path in ["/slideMaster[1]/shape[2]", "/slideLayout[1]/shape[2]"] {
            expect(&file, path, &[("phIndex", "1")]);
        }
        expect(
            &file,
            &cell(1, 1),
            &[
                ("effective.color", "#FFFFFF"),
                ("effective.bold", "true"),
                ("effective.color.src", "/tableStyle/firstRow"),
            ],
        );
        expect(
            &file,
            &cell(2, 2),
            &[
                ("effective.color", "#000000"),
                ("effective.color.src", "/tableStyle/wholeTbl"),
            ],
        );
    }
    let id = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
    let b = change(
        &original,
        "/ppt/slides/slide3.xml",
        r#"firstRow="1" bandRow="1""#,
        r#"firstRow="1" lastRow="1" firstCol="1" lastCol="1" bandRow="1""#,
    );
    let b = change(
        &b,
        TABLE,
        "<a:wholeTbl>",
        r#"<a:band1H><a:tcTxStyle b="off"><a:srgbClr val="123456"/></a:tcTxStyle></a:band1H><a:band2H><a:tcTxStyle i="on"><a:srgbClr val="ABCDEF"/></a:tcTxStyle></a:band2H><a:wholeTbl>"#,
    );
    let file = litchi_ops::open_bytes(b).unwrap();
    for (r, c, region) in [
        (2, 1, "firstCol"),
        (2, 3, "lastCol"),
        (4, 2, "lastRow"),
        (2, 2, "band1H"),
        (3, 2, "band2H"),
    ] {
        expect(
            &file,
            &cell(r, c),
            &[("effective.color.src", &format!("/tableStyle/{region}"))],
        );
    }
    expect(&file, &cell(2, 2), &[("effective.bold", "false")]);
    expect(&file, &cell(3, 2), &[("effective.italic", "true")]);

    let unknown = change(
        &original,
        "/ppt/slides/slide3.xml",
        id,
        "{12345678-1111-2222-3333-444444444444}",
    );
    let file = litchi_ops::open_bytes(unknown).unwrap();
    let n = file.get(cell(1, 1).as_str()).unwrap();
    for key in [
        "effective.color",
        "effective.font",
        "effective.bold",
        "effective.color.src",
    ] {
        assert!(property(&n, key).is_none(), "{key}");
    }
    assert!(property(&n, "effective.size").is_some());
}

#[test]
fn slide_and_layout_theme_overrides_are_composed_by_scheme() {
    use std::io::{Cursor, Write};
    let mut bytes = fixture("ooxml/pptx/shapes.pptx");
    let relation = r#"<Relationship Id="rIdOverride" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride" Target="../theme/override"#;
    for (i, rels) in [
        "ppt/slideLayouts/_rels/slideLayout7.xml.rels",
        "ppt/slides/_rels/slide1.xml.rels",
    ]
    .iter()
    .enumerate()
    {
        bytes = change(
            &bytes,
            rels,
            "</Relationships>",
            &format!(r#"{relation}{i}.xml"/></Relationships>"#),
        );
        bytes = change(
            &bytes,
            "[Content_Types].xml",
            "</Types>",
            &format!(
                r#"<Override PartName="/ppt/theme/override{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.themeOverride+xml"/></Types>"#
            ),
        );
    }
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        out.raw_copy_file(input.by_index(i).unwrap()).unwrap();
    }
    let base = std::io::read_to_string(input.by_name("ppt/theme/theme1.xml").unwrap()).unwrap();
    let section = |tag: &str| {
        let start = base.find(&format!("<a:{tag} ")).unwrap();
        let close = format!("</a:{tag}>");
        &base[start..base.find(&close).unwrap() + close.len()]
    };
    let colors = section("clrScheme").replace("000000", "AA00AA");
    let fonts = section("fontScheme").replace("Calibri", "Fixture");
    for (i, body) in [fonts, colors].iter().enumerate() {
        out.start_file(
            format!("ppt/theme/override{i}.xml"),
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        write!(out,r#"<a:themeOverride xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{body}</a:themeOverride>"#).unwrap();
    }
    for file in files(out.finish().unwrap().into_inner()) {
        expect(
            &file,
            "/slide[1]/shape[1]",
            &[
                ("effective.font", "Fixture"),
                ("effective.color", "#AA00AA"),
            ],
        );
    }
}

#[test]
fn unresolved_table_styles_do_not_mask_the_cells_own_defaults() {
    let bytes = change(
        &fixture("ooxml/pptx/shapes.pptx"),
        SLIDE,
        "<a:tableStyleId>",
        "<a:tableStyleId>missing",
    );
    let bytes = change(
        &bytes,
        SLIDE,
        "<a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" dirty=\"0\" smtClean=\"0\"/><a:t>Column1",
        r#"<a:lstStyle><a:defPPr><a:defRPr b="1"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:defRPr></a:defPPr></a:lstStyle><a:p><a:r><a:rPr lang="en-US"/><a:t>Column1"#,
    );
    for file in files(bytes) {
        expect(
            &file,
            "/slide[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]",
            &[
                ("effective.color", "#112233"),
                ("effective.color.src", "/tc/txBody/lstStyle"),
                ("effective.bold", "true"),
            ],
        );
    }
}

#[test]
fn link_colours_are_not_borrowed_from_the_body_style() {
    let bytes = fixture("microsoft-office/powerpoint/powerpoint-navigation-review.pptx");
    for file in files(bytes) {
        let marker = file.get("/slide[6]/shape[2]").unwrap();
        assert!(property(&marker, "effective.color").is_none());
        let next = file.get("/slide[6]/shape[2]/run[2]").unwrap();
        assert_eq!(
            property(&next, "effective.color").as_deref(),
            Some("#000000")
        );
    }
}
