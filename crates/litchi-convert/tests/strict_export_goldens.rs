//! Byte compatibility of ordinary and strict routes. Each successful entry
//! records the length and FNV-1a digest of the entire output package, using
//! the same convention as the native route goldens.
#![cfg(all(feature = "ods", feature = "odt"))]

use litchi_convert::{Error, FileFormat, OnLoss, Options, convert};
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::phys_pkg::{PhysPkgReader, PhysPkgWriter};
use litchi_opc::{BlobPart, OpcPackage, PackURI, PackageWriter};

fn part(package: &mut OpcPackage, path: &str, content_type: &str, xml: String) {
    let name = PackURI::new(path).unwrap();
    package
        .try_add_part(Box::new(BlobPart::new(
            name,
            content_type.to_owned(),
            xml.into_bytes(),
        )))
        .unwrap();
}

fn properties(pkg: &mut OpcPackage, language: Option<&str>) {
    let tag = language
        .map(|value| format!("<dc:language>{value}</dc:language>"))
        .unwrap_or_default();
    part(
        pkg,
        "/docProps/core.xml",
        ct::OPC_CORE_PROPERTIES,
        format!(
            r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">{tag}</cp:coreProperties>"#
        ),
    );
    pkg.relate_to("docProps/core.xml", rt::CORE_PROPERTIES);
}

fn document(language: &str) -> Vec<u8> {
    let mut pkg = OpcPackage::new();
    part(&mut pkg, "/word/document.xml", ct::WML_DOCUMENT_MAIN, r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Example</w:t></w:r></w:p></w:body></w:document>"#.into());
    pkg.relate_to("word/document.xml", rt::OFFICE_DOCUMENT);
    properties(&mut pkg, Some(language));
    PackageWriter::to_bytes(&pkg).unwrap()
}

fn workbook(case: &str, value: &str, parameter: &str) -> Vec<u8> {
    let mut pkg = OpcPackage::new();
    let tab = if case == "tab" { parameter } else { "April" };
    let before = if case == "protection" { parameter } else { "" };
    let name = if case == "column_name" {
        format!(r#"<definedNames><definedName name="AB">{parameter}</definedName></definedNames>"#)
    } else if matches!(case, "name" | "local_name") {
        let scope = if case == "local_name" {
            r#" localSheetId="0""#
        } else {
            ""
        };
        format!(
            r#"<definedNames><definedName name="MyRange"{scope}>{parameter}</definedName></definedNames>"#
        )
    } else if case == "calculation" {
        parameter.to_owned()
    } else {
        String::new()
    };
    part(
        &mut pkg,
        "/xl/workbook.xml",
        ct::SML_SHEET_MAIN,
        format!(
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{before}<sheets><sheet name="{tab}" sheetId="1" r:id="rId1"/></sheets>{name}</workbook>"#
        ),
    );
    pkg.relate_to("xl/workbook.xml", rt::OFFICE_DOCUMENT);
    let formatted = matches!(case, "format" | "identifier" | "simple");
    let mut number = String::new();
    let mut local = String::new();
    if formatted {
        let code = parameter
            .replace('&', "&amp;")
            .replace('"', "&quot;")
            .replace('<', "&lt;");
        number =
            format!(r#"<numFmts count="1"><numFmt numFmtId="164" formatCode="{code}"/></numFmts>"#);
        local=r#"<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#.into();
    }
    let count = 1 + usize::from(formatted);
    let size = if case == "size" { parameter } else { "11" };
    let face = if case == "face" { parameter } else { "Calibri" };
    part(
        &mut pkg,
        "/xl/styles.xml",
        ct::SML_STYLES,
        format!(
            concat!(
                r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{}"#,
                r#"<fonts count="1"><font><sz val="{}"/><name val="{}"/></font></fonts>"#,
                r#"<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>"#,
                r#"<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"#,
                r#"<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>"#,
                r#"<cellXfs count="{}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>{}</cellXfs>"#,
                r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
            ),
            number, size, face, count, local
        ),
    );
    let prefix = match case {
        "identifier" | "format" => {
            r#"<cols><col min="1" max="1" width="36" customWidth="1"/></cols>"#
        },
        "hidden" => r#"<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>"#,
        "default_height" => parameter,
        _ => "",
    };
    let rows = if matches!(case, "hidden" | "string") {
        parameter.to_owned()
    } else {
        let style = if formatted { r#" s="1""# } else { "" };
        let kind = if case == "error" { "e" } else { "n" };
        let formula = if matches!(case, "error" | "zero") && !parameter.is_empty() {
            format!("<f>{parameter}</f>")
        } else {
            String::new()
        };
        format!(r#"<row r="1"><c r="A1" t="{kind}"{style}>{formula}<v>{value}</v></c></row>"#)
    };
    part(
        &mut pkg,
        "/xl/worksheets/sheet1.xml",
        ct::SML_WORKSHEET,
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{prefix}<sheetData>{rows}</sheetData></worksheet>"#
        ),
    );
    let book = pkg
        .get_part_mut(&PackURI::new("/xl/workbook.xml").unwrap())
        .unwrap();
    book.relate_to("worksheets/sheet1.xml", rt::WORKSHEET);
    book.relate_to("styles.xml", rt::STYLES);
    properties(&mut pkg, (case == "language").then_some(parameter));
    PackageWriter::to_bytes(&pkg).unwrap()
}

#[test]
fn supplemental_metadata_does_not_reject_readable_workbooks() {
    let options = Options::new();
    let plain = workbook("number", "12.25", "");
    let reference = convert(&plain, FileFormat::Ods, &options).unwrap().output;
    for (case, xml) in [
        ("calculation", r#"<calcPr calcId="+12345"/>"#),
        ("calculation", r#"<calcPr concurrentManualCount="+1"/>"#),
        ("calculation", r#"<calcPr iterateCount=" &#x9;+100&#xA;"/>"#),
        ("calculation", r#"<calcPr fullCalcOnLoad="on"/>"#),
        ("calculation", r#"<calcPr calcId="4294967296"/>"#),
        (
            "protection",
            r#"<workbookProtection lockStructure="0" workbookAlgorithmName="SHA-512"/>"#,
        ),
    ] {
        let input = workbook(case, "12.25", xml);
        let converted = convert(&input, FileFormat::Ods, &options).unwrap();
        assert_eq!(converted.output, reference, "{xml}");
        for verify in [true, false] {
            assert_eq!(
                outcome(&input, FileFormat::Ods, verify),
                "unverified",
                "{xml}"
            );
        }
    }
}

fn fingerprint(output: &[u8]) -> String {
    let hash = output.iter().fold(0xcbf29ce484222325u64, |h, b| {
        (h ^ u64::from(*b)).wrapping_mul(0x100000001b3)
    });
    format!("{}:{hash:016x}", output.len())
}

fn assert_unverified(input: &[u8], category: litchi_convert::Category) {
    convert(input, FileFormat::Ods, &Options::new()).expect("ordinary export");
    for verify in [true, false] {
        let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
        let result = convert(input, FileFormat::Ods, &options);
        let Err(Error::LossRefused { finding }) = result else {
            panic!("expected a loss refusal, verify={verify}");
        };
        assert_eq!(finding.category, category);
        assert!(matches!(
            finding.reason,
            litchi_convert::Reason::UnmappedSourceItem { .. }
        ));
    }
}

#[test]
fn strict_ods_reports_ambiguous_values_before_unverified_font_metrics() {
    let input = workbook("size", "\n1e9", "32");
    assert_unverified(&input, litchi_convert::Category::Cells);
}

#[test]
fn strict_general_numbers_require_verified_print_widths() {
    use litchi_convert::Category;
    for size in ["7", "12", "16", "18", "22", "24", "30", "32", "44"] {
        assert_unverified(&workbook("size", "9271.25", size), Category::Fonts);
    }
    for name in ["Courier New", "Liberation Sans", "Arial"] {
        assert_unverified(&workbook("face", "1234", name), Category::Fonts);
    }
    for value in ["123456789", "125678.45", "-1234.56", "0.123456789012345"] {
        assert_unverified(&workbook("number", value, ""), Category::Dimensions);
    }
    for layout in [
        r#"<sheetFormatPr defaultColWidth="3" defaultRowHeight="15"/>"#,
        r#"<sheetFormatPr baseColWidth="2" defaultRowHeight="15"/>"#,
        r#"<cols><col min="1" max="1" width="4.5" customWidth="1"/></cols>"#,
    ] {
        let input = workbook("default_height", "9271.25", layout);
        for verify in [true, false] {
            let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
            assert!(matches!(
                convert(&input, FileFormat::Ods, &options),
                Err(Error::LossRefused { .. })
            ));
        }
    }
    for value in ["0", "1234567", "9271.25", "-231.55"] {
        let input = workbook("number", value, "");
        convert(
            &input,
            FileFormat::Ods,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
    }
}

#[test]
fn strict_ods_refuses_unresolved_excel_sheet_name_escapes() {
    for tab in [
        "_x0041_",
        "t_x0020_t",
        "_x005F_x0021_",
        "1_x0024_23",
        "Jane_x0027_s",
        "_x0030_",
        "_x5F15_",
        "fee_x0021_",
        "_xD83D__xDE00_",
        "_x0042_!",
        "_x00af_",
    ] {
        assert_unverified(
            &workbook("tab", "37.5", tab),
            litchi_convert::Category::Other,
        );
    }
    for tab in ["ordinary_name", "帳本", "_x12Q4_", "_x0041"] {
        let input = workbook("tab", "37.5", tab);
        convert(
            &input,
            FileFormat::Ods,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
    }
}

#[test]
fn strict_ods_checks_numeric_text_before_trimming_or_resolving_references() {
    for raw in [
        "\n1e9",
        "\n-231.55",
        "\r\n4.25",
        "\n\t 0.875",
        " 24.75 ",
        "9.2\t",
        "&#xA;236.50",
        "&#13;236.50",
        "&#x20;236.50",
        "1&#x32;3.5",
        "12&#46;5",
        "2<!--test-->36.50",
    ] {
        assert_unverified(
            &workbook("number", raw, ""),
            litchi_convert::Category::Cells,
        );
    }
    let input = workbook("number", "-231.55", "");
    convert(
        &input,
        FileFormat::Ods,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
}

fn assert_only_master_page_changes(ordinary: &[u8], strict: &[u8]) {
    let original = PhysPkgReader::new(ordinary, Default::default()).unwrap();
    let printed = PhysPkgReader::new(strict, Default::default()).unwrap();
    let names = original.member_names().unwrap();
    assert_eq!(names, printed.member_names().unwrap());
    for name in names {
        let before = original.read_member(&name).unwrap();
        let after = printed.read_member(&name).unwrap();
        if name == "styles.xml" {
            let expected = String::from_utf8(before).unwrap()
                .replace("<office:automatic-styles/>",
                    r#"<office:automatic-styles><style:page-layout style:name="pm1"/></office:automatic-styles>"#)
                .replace("<office:master-styles/>", concat!(
                    r#"<office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm1">"#,
                    r#"<style:header style:display="false"/><style:footer style:display="false"/>"#,
                    "</style:master-page></office:master-styles>"
                ));
            assert!(expected.contains("<style:master-page "));
            assert_eq!(expected, String::from_utf8(after).unwrap());
        } else {
            assert_eq!(before, after, "{name}");
        }
    }
}

fn outcome(bytes: &[u8], target: FileFormat, verify: bool) -> String {
    let opts = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
    match convert(bytes, target, &opts) {
        Ok(c) if target == FileFormat::Ods => {
            let ordinary = convert(bytes, target, &Options::new()).unwrap();
            assert_only_master_page_changes(&ordinary.output, &c.output);
            fingerprint(&ordinary.output)
        },
        Ok(c) => fingerprint(&c.output),
        Err(Error::LossRefused { finding })
            if matches!(
                finding.reason,
                litchi_convert::Reason::UnmappedSourceItem { .. }
            ) =>
        {
            "unverified".into()
        },
        Err(Error::LossRefused { finding }) => format!("loss:{:?}", finding.category),
        Err(Error::Write {
            format: FileFormat::Xlsb,
            source:
                litchi_convert::LeafError::Xlsb(litchi_xlsb::package::error::Error::Refused(refusal)),
        }) if refusal.kind() == litchi_core::edit::RefusalKind::UnsupportedContent => {
            "UnsupportedContent".into()
        },
        Err(e) => panic!("unexpected strict failure: {e:?}"),
    }
}

#[test]
fn strict_exports_use_the_original_bytes_or_refuse_unverified_displays() {
    let mut failures = Vec::new();
    let mut count = 0;
    for (i, line) in include_str!("goldens/strict_export_hashes.tsv")
        .lines()
        .enumerate()
        .skip(1)
    {
        let values: Vec<_> = line.split('\t').collect();
        let [case, value, parameter, odf, xls, xlsb] = values[..] else {
            panic!("bad case on line {}", i + 1)
        };
        let word = case == "document";
        let input = if word {
            document(parameter)
        } else {
            workbook(case, value, parameter)
        };
        let odf_target = if word {
            FileFormat::Odt
        } else {
            FileFormat::Ods
        };
        for (target, expected) in [
            (odf_target, odf),
            (FileFormat::Xls, xls),
            (FileFormat::Xlsb, xlsb),
        ] {
            if word && target != FileFormat::Odt {
                continue;
            }
            for verify in [true, false] {
                let actual = outcome(&input, target, verify);
                if expected != actual
                    && !(target == FileFormat::Ods
                        && actual == "unverified"
                        && !expected.starts_with("loss:"))
                {
                    failures.push(format!("line {} {case} {parameter:?} to {target:?}, verify={verify}, expected {expected}, got {actual}",i+1));
                }
                count += 1;
            }
        }
    }
    assert_eq!(count, 1130);
    assert!(
        failures.is_empty(),
        "{} mismatches:\n{}",
        failures.len(),
        failures.join("\n")
    );
}

#[test]
fn native_strings_and_formula_caches_keep_their_excel_spelling() {
    fn stored(bytes: &[u8]) -> litchi_xlsx::Cell {
        let package = litchi_xlsx::Package::from_bytes(bytes).unwrap();
        let sheet = package.workbook().sheet(0usize).unwrap().unwrap();
        sheet.cell("A1").unwrap().stored().unwrap().clone()
    }

    let recording = std::env::var("LITCHI_BLESS").as_deref() == Ok("1");
    let mut hashes = String::from("kind\tvalue\txls\txlsb\n");
    let mut count = 0;
    for line in include_str!("goldens/native_string_hashes.tsv")
        .lines()
        .skip(1)
    {
        let fields: Vec<_> = line.split('\t').collect();
        let [kind, literal, xls, xlsb] = fields[..] else {
            panic!("invalid row {line:?}")
        };
        // XML parsers normalize a raw CR to LF. Use a character reference
        // here so the native formats still exercise a literal CR.
        let value = literal.replace("\\r", "&#13;").replace("\\t", "\t");
        let row = match kind {
            "plain" => format!(
                r#"<row r="1"><c r="A1" t="inlineStr"><is><t>{}</t></is></c></row>"#,
                value.replace("_x", "_x005F_x")
            ),
            "cache" => {
                format!(r#"<row r="1"><c r="A1" t="str"><f>"{value}"</f><v>{value}</v></c></row>"#)
            },
            _ => panic!("unknown control type {kind}"),
        };
        let source = workbook("string", "", &row);
        let original = stored(&source);
        hashes.push_str(kind);
        hashes.push('\t');
        hashes.push_str(literal);
        for (format, expected) in [(FileFormat::Xls, xls), (FileFormat::Xlsb, xlsb)] {
            let native = convert(&source, format, &Options::new()).unwrap().output;
            let export = |verify| {
                let opts = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
                convert(&native, FileFormat::Xlsx, &opts).unwrap().output
            };
            let output = export(true);
            assert_eq!(stored(&output), original, "{format:?} {kind} {literal}");
            let actual = fingerprint(&output);
            assert_eq!(fingerprint(&export(false)), actual);
            if !recording {
                assert_eq!(actual, expected, "{format:?} {kind} {literal}");
            }
            hashes.push('\t');
            hashes.push_str(&actual);
            count += 2;
        }
        hashes.push('\n');
    }
    assert_eq!(count, 64);
    if recording {
        let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
        std::fs::write(dir.join("tests/goldens/native_string_hashes.tsv"), hashes).unwrap();
    }
}

#[test]
fn native_strings_follow_xml_line_end_normalization() {
    let input = |end: &str| {
        let row = format!(
            r#"<row r="1">
                <c r="A1" t="inlineStr"><is><t>Line{end}Break</t></is></c>
                <c r="B1" t="str"><f>A1</f><v>Line{end}Break</v></c>
                <c r="C1" t="inlineStr"><is><r><rPr><b/></rPr><t>Line{end}Break</t></r><r><t>tail</t></r></is></c>
            </row>"#
        );
        workbook("string", "", &row)
    };
    for target in [FileFormat::Xls, FileFormat::Xlsb, FileFormat::Ods] {
        let native = |end| {
            convert(&input(end), target, &Options::new())
                .unwrap()
                .output
        };
        let lf = native("\n");
        assert_eq!(fingerprint(&native("\r")), fingerprint(&lf));
        assert_eq!(fingerprint(&native("\r\n")), fingerprint(&lf));
        assert_eq!(fingerprint(&native("<![CDATA[\r\n]]>")), fingerprint(&lf));
        assert_ne!(fingerprint(&native("&#13;")), fingerprint(&lf));
    }
}

#[test]
fn strict_ods_never_repositions_separators_or_interprets_encoded_literals() {
    for (code, expected) in [
        (r#"000"-"00.00"#, "2587:8849f7949151d148"),
        (r#"0.0"+"00"#, "2585:d190a9e95f12dfe5"),
        (r#"00"-"00.00%"#, "2600:698b6ed2319b354d"),
        (r#####"####"_x0041_"##00-00"#####, "2593:4c5666614c17cc33"),
        (r#"00"_x005F_x0041_"00"#, "2589:2506a8ed96d96bee"),
        (r#"00"_x0022_"00"#, "2585:df5a19360d1da896"),
        ("[ss].00", "2625:fc52fab1d12736ba"),
    ] {
        let input = workbook("format", "12.25", code);
        let ordinary = convert(&input, FileFormat::Ods, &Options::new()).unwrap();
        assert_eq!(fingerprint(&ordinary.output), expected, "{code}");
        for verify in [true, false] {
            let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
            let result = convert(&input, FileFormat::Ods, &options);
            assert!(matches!(result, Err(Error::LossRefused { .. })), "{code}");
        }
    }
}

#[test]
fn a_column_label_matching_the_defined_name_is_a_range_not_a_cycle() {
    let input = workbook("column_name", "12.25", "$AB$2");
    let ordinary = convert(&input, FileFormat::Ods, &Options::new()).unwrap();
    let strict = convert(
        &input,
        FileFormat::Ods,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    assert_eq!(fingerprint(&ordinary.output), "2486:5a5d78c6dc3e6bd2");
    assert_only_master_page_changes(&ordinary.output, &strict.output);
}

fn replace_xml(path: &str, original: &str, replacement: &str) -> Vec<u8> {
    // The OPC authoring writer validates authored XML itself. Use physical
    // members here so malformed input reaches the conversion boundary.
    let bytes = workbook("number", "9876543", "");
    let source = PhysPkgReader::new(&bytes, Default::default()).unwrap();
    let mut writer = PhysPkgWriter::new();
    for member in source.member_names().unwrap() {
        let uri = PackURI::new(format!("/{member}")).unwrap();
        let mut blob = source.read_member(&member).unwrap();
        if uri.as_str() == path {
            let xml = std::str::from_utf8(&blob).unwrap();
            assert!(xml.contains(original));
            blob = xml.replacen(original, replacement, 1).into_bytes();
        }
        writer.write(&uri, &blob).unwrap();
    }
    writer.finish().unwrap()
}

fn require_item(input: &[u8], name: &str) {
    for verify in [true, false] {
        let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
        let Err(Error::LossRefused { finding }) = convert(input, FileFormat::Ods, &options) else {
            panic!("expected refusal for {name}");
        };
        assert!(
            matches!(&finding.reason,litchi_convert::Reason::UnmappedSourceItem{name:item} if item.contains(name)),
            "{name}: {finding:?}"
        );
    }
}

#[test]
fn strict_print_admission_names_the_unverified_source_item() {
    const TAB: &str = "/xl/worksheets/sheet1.xml";
    const STYLES: &str = "/xl/styles.xml";
    const BOOK: &str = "/xl/workbook.xml";
    for (name, path, before, after) in [
        (
            "_xlnm.Print_Area",
            BOOK,
            "</workbook>",
            r#"<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">April!A2:B2</definedName></definedNames></workbook>"#,
        ),
        (
            "_xlnm.Print_Titles",
            BOOK,
            "</workbook>",
            r#"<definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">April!$1:$2</definedName></definedNames></workbook>"#,
        ),
        (
            "printOptions",
            TAB,
            "</worksheet>",
            r#"<printOptions headings="1"/></worksheet>"#,
        ),
        (
            "pageMargins",
            TAB,
            "</worksheet>",
            r#"<pageMargins left="0" right="0" top="0" bottom="0" header="0" footer="0"/></worksheet>"#,
        ),
        (
            "pageSetup",
            TAB,
            "</worksheet>",
            r#"<pageSetup orientation="landscape"/></worksheet>"#,
        ),
        (
            "@r=17",
            TAB,
            r#"<row r="1"><c r="A1""#,
            r#"<row r="17"><c r="A17""#,
        ),
        ("@r=D1", TAB, r#"<c r="A1""#, r#"<c r="D1""#),
        (
            "@spans",
            TAB,
            r#"<row r="1">"#,
            r#"<row r="1" spans="1:3">"#,
        ),
        (
            "cellStyleXfs",
            STYLES,
            r#"borderId="0"/></cellStyleXfs>"#,
            r#"borderId="0"><alignment horizontal="right" indent="2"/></xf></cellStyleXfs>"#,
        ),
        (
            "@applyAlignment",
            STYLES,
            r#"borderId="0"/></cellStyleXfs>"#,
            r#"borderId="0" applyAlignment="1"><alignment horizontal="right" indent="2"/></xf></cellStyleXfs>"#,
        ),
        (
            "@applyFill",
            STYLES,
            r#"xfId="0"/></cellXfs>"#,
            r#"xfId="0" applyFill="0"/></cellXfs>"#,
        ),
        (
            "patternFill",
            STYLES,
            r#"<patternFill patternType="none"/>"#,
            r#"<patternFill patternType="solid"><fgColor rgb="FF00DD11"/></patternFill>"#,
        ),
        (
            "@borderId",
            STYLES,
            r#"borderId="0" xfId="0""#,
            r#"borderId="1" xfId="0""#,
        ),
        (
            "@customFormat",
            TAB,
            r#"<row r="1">"#,
            r#"<row r="1" customFormat="1">"#,
        ),
    ] {
        let input = replace_xml(path, before, after);
        if matches!(name, "_xlnm.Print_Titles" | "pageMargins" | "pageSetup") {
            for verify in [true, false] {
                let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
                let Err(Error::LossRefused { finding }) =
                    convert(&input, FileFormat::Ods, &options)
                else {
                    panic!("expected a print refusal for {name}");
                };
                assert_eq!(finding.category, litchi_convert::Category::PrintSettings);
                assert!(matches!(
                    finding.reason,
                    litchi_convert::Reason::NotYetSupported
                ));
            }
        } else {
            require_item(&input, name);
        }
    }
}

#[test]
fn strict_print_admission_checks_parts_outside_the_workbook_relationships() {
    let mut pkg = OpcPackage::from_bytes(&workbook("number", "7", ""), Default::default()).unwrap();
    part(
        &mut pkg,
        "/xl/unsupported.xml",
        "application/xml",
        "<unknown/>".into(),
    );
    require_item(&PackageWriter::to_bytes(&pkg).unwrap(), "unsupported.xml");
}

#[test]
fn a_reader_refusal_keeps_its_original_reason_and_cell_location() {
    let bytes = include_bytes!("../../../test-data/biff8/workbook-builtins.xlsx");
    for verify in [true, false] {
        let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
        let Err(Error::LossRefused { finding }) = convert(bytes, FileFormat::Ods, &options) else {
            panic!("the workbook must be refused");
        };
        assert_eq!(
            finding.location,
            litchi_convert::Location::Cell {
                sheet: 0,
                row: 0,
                column: 5
            }
        );
        assert!(matches!(
            finding.reason,
            litchi_convert::Reason::CachedValueOnly
        ));
    }
}

#[test]
fn explicit_width_keeps_the_writer_refusal_even_for_unverified_xml() {
    let cols = r#"<cols><col min="1" max="3" width="12" customWidth="1"/></cols>"#;
    for value in ["42", " 42"] {
        let input = workbook("default_height", value, cols);
        for verify in [true, false] {
            let opts = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
            let Err(Error::LossRefused { finding }) = convert(&input, FileFormat::Ods, &opts)
            else {
                panic!("an explicit column width must be refused");
            };
            assert_eq!(finding.category, litchi_convert::Category::Dimensions);
            assert_eq!(
                finding.location,
                litchi_convert::Location::Sheet { sheet: 0 }
            );
            assert!(matches!(
                finding.reason,
                litchi_convert::Reason::Approximated
            ));
        }
    }
}

#[test]
fn malformed_xml_is_refused_even_without_explicit_dimensions() {
    for decl in [
        r#"<?xml version="1.0" unknown="1"?>"#,
        r#"<?xml version="1.0" standalone="1"?>"#,
    ] {
        for (path, root) in [
            ("/xl/worksheets/sheet1.xml", "<worksheet "),
            ("/xl/styles.xml", "<styleSheet "),
        ] {
            require_item(
                &replace_xml(path, root, &format!("{decl}{root}")),
                "invalid XML",
            );
        }
    }
    for separator in ["", "\x0c"] {
        require_item(
            &replace_xml(
                "/xl/styles.xml",
                r#"numFmtId="0" fontId"#,
                &format!(r#"numFmtId="0"{separator}fontId"#),
            ),
            "styles.xml",
        );
    }
}

#[test]
fn relationship_members_must_have_canonical_owners_and_names() {
    let bytes = workbook("number", "42", "");
    let original = PhysPkgReader::new(&bytes, Default::default()).unwrap();
    for extra in [
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/worksheets/_rels/sheet1.xml.RELS",
        "xl/worksheets/_rels/sheet2.xml.rels",
        "xl/worksheets/_rels/Sheet1.xml.rels",
    ] {
        let mut writer = PhysPkgWriter::new();
        for member in original.member_names().unwrap() {
            writer
                .write(
                    &PackURI::new(format!("/{member}")).unwrap(),
                    &original.read_member(&member).unwrap(),
                )
                .unwrap();
        }
        let uri = PackURI::new(format!("/{extra}")).unwrap();
        writer.write(&uri, br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#).unwrap();
        require_item(&writer.finish().unwrap(), extra);
    }
}

#[test]
fn strict_ods_checks_alternate_names_in_each_zip_header() {
    use soapberry_zip::{Header, ZipArchiveWriter, extra_fields::ExtraFieldId};
    use std::io::{Cursor, Write};

    const REL: &str = "xl/_rels/workbook.xml.rels";
    const PATH: ExtraFieldId = ExtraFieldId::INFO_ZIP_UNICODE_PATH;
    let bytes = workbook("number", "42", "");
    let original = PhysPkgReader::new(&bytes, Default::default()).unwrap();
    let package = |fields: &[(Header, ExtraFieldId, &[u8])]| {
        let mut out = Cursor::new(Vec::new());
        let mut zip = ZipArchiveWriter::new(&mut out);
        for name in original.member_names().unwrap() {
            let mut file = zip.new_file(&name);
            if name == REL {
                for &(header, id, data) in fields {
                    file = file.extra_field(id, data, header).unwrap();
                }
            }
            let (mut entry, config) = file.start().unwrap();
            let mut writer = config.wrap(&mut entry);
            writer
                .write_all(&original.read_member(&name).unwrap())
                .unwrap();
            let (_, descriptor) = writer.finish().unwrap();
            entry.finish(descriptor).unwrap();
        }
        zip.finish().unwrap();
        out.into_inner()
    };
    let path = |name: &str| {
        let mut field = vec![1];
        field.extend(soapberry_zip::crc32(REL.as_bytes()).to_le_bytes());
        field.extend(name.as_bytes());
        field
    };
    let canonical = path(REL);
    let alias = path("xl/worksheets/_rels/sheet1.xml.rels");
    let ordinary = convert(&bytes, FileFormat::Ods, &Options::new()).unwrap();
    for header in [Header::CENTRAL, Header::LOCAL, Header::default()] {
        let matching = package(&[(header, PATH, &canonical)]);
        for verify in [true, false] {
            let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
            let exported = convert(&matching, FileFormat::Ods, &options).unwrap();
            assert_only_master_page_changes(&ordinary.output, &exported.output);
        }
        for alternate in [
            &alias,
            &path("XL/_rels/workbook.xml.rels"),
            &path(&format!("./{REL}")),
        ] {
            let input = package(&[(header, PATH, alternate)]);
            require_item(&input, "0x7075");
            let exported = convert(&input, FileFormat::Ods, &Options::new()).unwrap();
            assert_eq!(exported.output, ordinary.output);
        }
    }
    let mut version = canonical.clone();
    version[0] = 2;
    let mut crc = canonical.clone();
    crc[1] ^= 1;
    for invalid in [version.as_slice(), &crc, &canonical[..4], &canonical[..5]] {
        require_item(&package(&[(Header::CENTRAL, PATH, invalid)]), "0x7075");
    }
    require_item(
        &package(&[
            (Header::LOCAL, PATH, &canonical),
            (Header::CENTRAL, PATH, &alias),
        ]),
        REL,
    );
    require_item(
        &package(&[
            (Header::LOCAL, PATH, &canonical),
            (Header::LOCAL, PATH, &canonical),
        ]),
        "0x7075",
    );
    require_item(
        &package(&[(
            Header::CENTRAL,
            ExtraFieldId::EXTENDED_LANGUAGE_ENCODING,
            b"UTF-8",
        )]),
        "0x0008",
    );
}
