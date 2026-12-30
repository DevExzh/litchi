//! End-to-end tests of the `litchi` binary.
//!
//! Each test runs the built binary over repository fixtures or files it
//! creates, and checks two things: the `--json` output is exactly what the
//! in-process `litchi-ops` call serializes, and the exit status is the one
//! `src/exit.rs` documents for the error code.

use std::path::{Path, PathBuf};
use std::process::{Command, Output, Stdio};

use litchi_ops::node::ViewOptions;
use litchi_ops::view::Mode;
use serde_json::{Value, json};

#[path = "cli/batch_reads.rs"]
mod batch_reads;
#[path = "cli/cell_values.rs"]
mod cell_values;
#[path = "cli/docx_shapes.rs"]
mod docx_shapes;
#[path = "cli/merge_onto_template.rs"]
mod merge_onto_template;
#[path = "cli/metadata.rs"]
mod metadata;
#[path = "cli/odp.rs"]
mod odp;
#[path = "cli/ppt_chart.rs"]
mod ppt_chart;
#[path = "cli/ppt_navigation.rs"]
mod ppt_navigation;
#[path = "cli/templates.rs"]
mod templates;
#[path = "cli/xls_cell_runs.rs"]
mod xls_cell_runs;
#[path = "cli/xls_picture.rs"]
mod xls_picture;
#[path = "cli/xls_pivots.rs"]
mod xls_pivots;
#[path = "cli/xls_string_index.rs"]
mod xls_string_index;
#[path = "cli/xlsb_conversion.rs"]
mod xlsb_conversion;
#[path = "cli/xlsb_formula.rs"]
mod xlsb_formula;
#[path = "cli/xlsx_overrides.rs"]
mod xlsx_overrides;

const BIN: &str = env!("CARGO_BIN_EXE_litchi");

fn fixture(relative: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

struct Run {
    status: i32,
    stdout: String,
    stderr: String,
}

impl Run {
    fn json(&self) -> Value {
        serde_json::from_str(&self.stdout)
            .unwrap_or_else(|error| panic!("stdout is not JSON ({error}): {}", self.stdout))
    }
}

fn finish(output: Output) -> Run {
    Run {
        status: output.status.code().expect("the binary exits normally"),
        stdout: String::from_utf8(output.stdout).expect("stdout is UTF-8"),
        stderr: String::from_utf8(output.stderr).expect("stderr is UTF-8"),
    }
}

fn litchi<I, S>(args: I) -> Run
where
    I: IntoIterator<Item = S>,
    S: AsRef<std::ffi::OsStr>,
{
    finish(
        Command::new(BIN)
            .args(args)
            .stdin(Stdio::null())
            .output()
            .expect("run litchi"),
    )
}

/// Runs and asserts the exit status, reporting stderr on a mismatch.
fn expect<I, S>(status: i32, args: I) -> Run
where
    I: IntoIterator<Item = S>,
    S: AsRef<std::ffi::OsStr>,
{
    let run = litchi(args);
    assert_eq!(
        run.status, status,
        "unexpected status; stdout: {}\nstderr: {}",
        run.stdout, run.stderr
    );
    run
}

fn arg(path: &Path) -> &str {
    path.to_str().expect("UTF-8 path")
}

#[test]
fn markdown_writes_the_selected_break_style_to_stdout() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("breaks.rtf");
    std::fs::write(&path, br"{\rtf1 A\line B\par C}").unwrap();
    assert_eq!(expect(0, ["markdown", arg(&path)]).stdout, "A\nB\n\nC\n\n");
    assert_eq!(
        expect(0, ["markdown", arg(&path), "--hard-breaks"]).stdout,
        "A\\\nB\n\nC\n\n"
    );
}

fn markdown_docx(dir: &Path, body: &str, ext: &str, bytes: &[u8]) -> PathBuf {
    let file = dir.join("source.docx");
    let mut zip = soapberry_zip::ZipArchiveWriter::new(std::fs::File::create(&file).unwrap());
    let types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="{ext}" ContentType="image/x-{ext}"/>
    <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#
    );
    let rels = |kind: &str, target: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/></Relationships>"#
        )
    };
    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xmlns:v="urn:schemas-microsoft-com:vml"><w:body>{body}</w:body></w:document>"#
    );
    let media = format!("media/picture.{ext}");
    for (name, text) in [
        ("[Content_Types].xml", types),
        ("_rels/.rels", rels("officeDocument", "word/document.xml")),
        ("word/styles.xml", r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#.to_owned()),
        ("word/_rels/document.xml.rels", rels("image", &media).replace("</Relationships>", r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#)),
        ("word/document.xml", document),
    ] {
        zip.write_stored_file(name, text.as_bytes()).unwrap();
    }
    zip.write_stored_file(&format!("word/{media}"), bytes)
        .unwrap();
    zip.finish().unwrap();
    file
}

const PICTURE: &str = r#"<w:p><w:r><w:pict><v:shape alt="logo"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:r></w:p>"#;

#[test]
fn markdown_selects_the_extension_and_refuses_existing_destinations() {
    let dir = tempfile::tempdir().unwrap();
    let plain = fixture("ooxml/docx/documentProperties.docx");
    let md = dir.path().join("out.md");
    let zip = md.with_extension("zip");
    let args = ["markdown", arg(&plain), "-o", arg(&zip), "--json"];
    assert_eq!(
        expect(0, args).json(),
        json!({"path":md,"format":"md","assets":0})
    );
    expect(6, args);
    expect(0, ["markdown", arg(&plain), "-o", arg(&zip), "--force"]);
    assert_eq!(std::fs::read_to_string(&md).unwrap(), "Hello World\\!\n\n");
    let image = fixture("ole/doc/PngPicture.doc");
    let args = ["markdown", arg(&image), "--output", arg(&md), "--json"];
    assert_eq!(
        expect(0, args).json(),
        json!({"path":zip,"format":"zip","assets":1})
    );
    let first = std::fs::read(&zip).unwrap();
    expect(6, args);
    std::fs::remove_file(&zip).unwrap();
    expect(0, args);
    assert_eq!(first, std::fs::read(&zip).unwrap());
    let archive = soapberry_zip::ZipArchive::from_slice(first).unwrap();
    let mut entries = archive.entries();
    for name in ["out.md", "assets/image1.png"] {
        let header = entries.next_entry().unwrap().unwrap();
        assert_eq!(header.file_path().as_ref(), name.as_bytes());
        let date = header.last_modified();
        assert_eq!((date.year(), date.month(), date.day()), (1980, 1, 1));
        if name.ends_with(".md") {
            assert_eq!(
                header.compression_method(),
                soapberry_zip::CompressionMethod::Deflate
            );
            let mut text = String::new();
            let entry = archive.get_entry(header.wayfinder()).unwrap();
            std::io::Read::read_to_string(
                &mut flate2::read::DeflateDecoder::new(entry.data()),
                &mut text,
            )
            .unwrap();
            assert!(text.contains("(<assets/image1.png>"));
        } else {
            assert_eq!(
                header.compression_method(),
                soapberry_zip::CompressionMethod::Store
            );
            assert!(
                archive
                    .get_entry(header.wayfinder())
                    .unwrap()
                    .data()
                    .starts_with(b"\x89PNG")
            );
        }
    }
    assert!(entries.next_entry().unwrap().is_none());
}

#[test]
fn markdown_equation_previews_are_optional_on_stdout_and_disk() {
    let doc = fixture("ole/doc/trigonometric_ratios.doc");
    let kept = expect(0, ["markdown", arg(&doc), "--keep-equation-previews"]).stdout;
    let text = expect(0, ["markdown", arg(&doc)]).stdout;
    assert_eq!(kept.matches("$![").count(), 671);
    assert_eq!(kept.matches("![").count() - text.matches("![").count(), 671);
    assert_eq!(text.matches('$').count(), kept.matches('$').count());

    let docx = fixture("libreoffice-core/sw/qa/extras/ooxmlexport/data/mathtype.docx");
    let text = expect(0, ["markdown", arg(&docx)]).stdout;
    assert!(text.contains('$') && !text.contains("!["), "{text}");
    let kept = expect(0, ["markdown", arg(&docx), "--keep-equation-previews"]).stdout;
    assert!(kept.contains("$![") && kept.contains("data:image/"));
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("notes.md");
    expect(0, ["markdown", arg(&docx), "-o", arg(&out)]);
    assert_eq!(std::fs::read_to_string(&out).unwrap(), text);
    assert!(!out.with_extension("zip").exists());
}

#[test]
fn markdown_doc_wmf_keeps_the_picture_frame() {
    for (file, index, width, height, label) in [
        (
            "ole/doc/trigonometric_ratios.doc",
            7,
            960_i16,
            448_i16,
            "kZ",
        ),
        (
            "govdocs1/doc/530491.doc",
            1,
            271,
            137,
            "MEAN Of WEIGHTED RATINGS",
        ),
    ] {
        let dir = tempfile::tempdir().unwrap();
        let input = fixture(file);
        let out = dir.path().join("drawing.md");
        expect(
            0,
            [
                "markdown",
                arg(&input),
                "-o",
                arg(&out),
                "--no-pack",
                "--keep-equation-previews",
            ],
        );
        let svg =
            std::fs::read_to_string(dir.path().join(format!("assets/image{index}.svg"))).unwrap();
        let frame = svg
            .split_once("viewBox=\"0 0 ")
            .unwrap()
            .1
            .split_once('"')
            .unwrap()
            .0;
        let (w, h) = frame.split_once(' ').unwrap();
        let ratio = w.parse::<f64>().unwrap() / h.parse::<f64>().unwrap();
        assert!(
            (ratio - f64::from(width) / f64::from(height)).abs() < 0.001,
            "{file} {frame}"
        );
        assert!(svg.contains(label), "{file}");
        if label == "kZ" {
            assert!(svg.contains("∈") && svg.contains(r#"x="46.4 507.2""#));
        } else {
            let legend = svg
                .split_once(">WORKLOAD</text>")
                .unwrap()
                .0
                .rsplit_once("<text ")
                .unwrap()
                .1;
            assert!(
                legend.contains(r#"x="592.3""#) && legend.contains(r#"font-size="24.94""#),
                "{legend}"
            );
        }
        let raw = dir.path().join("raw");
        std::fs::create_dir(&raw).unwrap();
        expect(
            0,
            [
                "markdown",
                arg(&input),
                "-o",
                arg(&raw.join("drawing.md")),
                "--keep-equation-previews",
                "--no-pack",
                "--no-convert-images",
            ],
        );
        let wmf = std::fs::read(raw.join(format!("assets/image{index}.wmf"))).unwrap();
        assert_eq!(&wmf[..4], &0x9ac6_cdd7_u32.to_le_bytes());
        assert_eq!(&wmf[10..12], &width.to_le_bytes());
        assert_eq!(&wmf[12..14], &height.to_le_bytes());
        litchi_imgconv::wmf::WmfParser::new(&wmf, &Default::default()).unwrap();
    }
}

#[test]
fn markdown_converts_metafiles_and_deduplicates_loose_images() {
    for (source, extension) in [
        ("images/wmf/santa.wmf", "svg"),
        ("images/emf/vector_image.emf", "svg"),
        ("metafiles/emf/govdocs1-664223-ppt-ae7ff4da1e.emf", "png"),
        ("metafiles/emf/govdocs1-367803-ppt-d10e285e8d.emf", "png"),
        (
            "libreoffice-core/emfio/qa/cppunit/emf/data/TestDrawImagePointsTypeBitmap.emf",
            "svg",
        ),
        ("metafiles/pict/govdocs1-002680-doc-b2e139a62a.pict", "svg"),
        (
            "libreoffice-core/emfio/qa/cppunit/emf/data/TestEmfPlusDrawBeziers.emf",
            "svg",
        ),
        ("metafiles/pict/govdocs1-850704-ppt-47badcdfca.pict", "png"),
    ] {
        let dir = tempfile::tempdir().unwrap();
        let bytes = std::fs::read(fixture(source)).unwrap();
        let ext = source.rsplit_once('.').unwrap().1;
        let path = markdown_docx(dir.path(), &PICTURE.repeat(2), ext, &bytes);
        let media = if extension == "png" {
            "image/png"
        } else {
            "image/svg+xml"
        };
        let stdout = expect(0, ["markdown", arg(&path)]).stdout;
        assert!(
            stdout.contains(&format!("data:{media};base64,")),
            "{source} {:?}",
            stdout.get(..80)
        );
        assert!(
            expect(0, ["markdown", arg(&path), "--no-convert-images"])
                .stdout
                .contains(&format!("data:image/x-{ext};base64,"))
        );
        let out = dir.path().join("report.zip");
        let args = ["markdown", arg(&path), "--no-pack", "-o", arg(&out)];
        let md = out.with_extension("md");
        assert!(expect(0, args).stdout.contains(arg(&md)));
        let link = format!("assets/image1.{extension}");
        assert_eq!(
            std::fs::read_to_string(&md).unwrap().matches(&link).count(),
            2
        );
        assert_eq!(
            std::fs::read_dir(dir.path().join("assets"))
                .unwrap()
                .count(),
            1
        );
        std::fs::remove_file(&md).unwrap();
        expect(6, args);
        assert!(!md.exists());
        let data = std::fs::read(dir.path().join(link)).unwrap();
        if extension == "png" {
            assert!(data.starts_with(b"\x89PNG"));
        } else {
            assert!(std::str::from_utf8(&data).unwrap().contains("<svg"));
        }
    }
}

#[test]
fn markdown_force_replaces_only_its_own_files() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("ole/doc/PngPicture.doc");
    let out = dir.path().join("out.md");
    let assets = dir.path().join("assets");
    let image = assets.join("image1.png");
    let args = ["markdown", arg(&source), "-o", arg(&out), "--no-pack"];
    expect(2, ["markdown", arg(&source), "--no-pack"]);
    let directory = format!("{}/", dir.path().display());
    assert!(
        expect(4, ["markdown", arg(&source), "-o", &directory])
            .stderr
            .contains(&directory)
    );
    expect(0, args);
    let png = std::fs::read(&image).unwrap();
    let other = assets.join("other.png");
    std::fs::write(&image, b"old").unwrap();
    std::fs::write(&other, b"untouched").unwrap();
    assert!(expect(6, args).stderr.contains(arg(&assets)));
    let force = || args.into_iter().chain(["--force"]);
    expect(0, force());
    assert_eq!(std::fs::read(&image).unwrap(), png);
    assert_eq!(std::fs::read(&other).unwrap(), b"untouched");
    #[cfg(unix)]
    {
        std::fs::remove_file(&image).unwrap();
        std::os::unix::fs::symlink(&other, &image).unwrap();
        assert!(expect(6, force()).stderr.contains(arg(&image)));
        assert_eq!(std::fs::read(&other).unwrap(), b"untouched");
        let moved = dir.path().join("moved");
        std::fs::rename(&assets, &moved).unwrap();
        std::os::unix::fs::symlink(&moved, &assets).unwrap();
        assert!(expect(6, force()).stderr.contains(arg(&assets)));
    }
}

#[test]
fn markdown_keeps_failed_conversions_and_omits_empty_content() {
    let dir = tempfile::tempdir().unwrap();
    let path = markdown_docx(dir.path(), PICTURE, "wmf", b"broken");
    let out = dir.path().join("result");
    expect(0, ["markdown", arg(&path), "-o", arg(&out), "--no-pack"]);
    assert_eq!(
        std::fs::read(dir.path().join("assets/image1.wmf")).unwrap(),
        b"broken"
    );
    let empty = PICTURE.replace("logo", "");
    let body = format!(
        r#"<w:p><w:hyperlink><w:r><w:t>label</w:t></w:r></w:hyperlink></w:p>{PICTURE}{empty}<w:p><w:hyperlink w:anchor="unused"><w:r/></w:hyperlink></w:p><w:p><w:hyperlink w:anchor="before"/><w:r><w:t>end</w:t></w:r><w:hyperlink w:anchor="after"/></w:p>"#
    );
    let path = markdown_docx(dir.path(), &body, "wmf", b"");
    assert_eq!(
        expect(0, ["markdown", arg(&path)]).stdout,
        "label\n\n![logo]\n\nend\n\n"
    );
    let kept = expect(0, ["markdown", arg(&path), "--keep-empty"]).stdout;
    assert!(
        kept.contains("[label](<>)")
            && kept.contains("![]")
            && kept.contains("[](<#unused>)")
            && kept.contains("[](<#before>)end[](<#after>)"),
        "{kept}"
    );
}

#[test]
fn markdown_keeps_runless_links_between_cell_runs_on_request() {
    let dir = tempfile::tempdir().unwrap();
    let body = r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>left</w:t></w:r><w:hyperlink w:anchor="one"/><w:hyperlink w:anchor="two"></w:hyperlink><w:r><w:t>right</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let path = markdown_docx(dir.path(), body, "png", b"");
    assert!(
        expect(0, ["markdown", arg(&path)])
            .stdout
            .contains("leftright")
    );
    let kept = expect(0, ["markdown", arg(&path), "--keep-empty"]).stdout;
    assert!(kept.contains("left[](<#one>)[](<#two>)right"), "{kept}");
}

#[test]
fn markdown_keeps_charts_and_resolves_sheet_pictures() {
    let chart = fixture("microsoft-office/excel/excel-values-formulas-chart.xlsx");
    assert!(
        expect(0, ["markdown", arg(&chart)])
            .stdout
            .contains("![Chart]")
    );
    let book = fixture("iwork/numbers/table-relocation-native-resaved.numbers");
    let text = expect(0, ["markdown", arg(&book), "--json"]).json();
    let kept = expect(0, ["markdown", arg(&book), "--keep-empty"]).stdout;
    assert!(kept.contains("data:image/jpeg;base64,"));
    assert_eq!(text, kept);
}

#[test]
fn markdown_exports_pictures_with_their_owning_content() {
    use litchi_ops::markdown::{MarkdownExport, MarkdownOptions, ToMarkdown};
    let options = MarkdownOptions::new();
    let mut export = MarkdownExport::new();
    export.external_images = true;
    export.omit_empty = true;
    for path in [
        "ooxml/pptx/shapes.pptx",
        "ole/ppt/ppt_with_png.ppt",
        "microsoft-office/excel/excel-conditional-drawings.xlsx",
        "microsoft-office/excel/excel-conditional-drawings.xlsb",
        "microsoft-office/excel/excel-conditional-drawings.xls",
        "odf/corpus/writer-images-frames.odt",
        "odf/odp/text-in-image.odp",
        "iwork/pages/image-adjustments-native.pages",
        "iwork/keynote/image-adjustments-native.key",
        "iwork/numbers/image-adjustments-native.numbers",
    ] {
        let file = fixture(path);
        let input = litchi_ops::open(&file).unwrap();
        let default = input.to_markdown().ok();
        assert!(
            !default
                .as_deref()
                .is_some_and(|md| md.contains("data:image/")),
            "{path}"
        );
        let output = input.export_markdown(&options, &export).unwrap();
        assert!(!output.assets.is_empty(), "{path}: {}", output.text);
        for (name, data) in &output.assets {
            assert!(
                !data.is_empty() && output.text.contains(&format!("(<{name}>")),
                "{path}"
            );
        }
        assert_eq!(default, input.to_markdown().ok(), "{path}");
        let memory = litchi_ops::open_bytes(std::fs::read(file).unwrap()).unwrap();
        let other = memory.export_markdown(&options, &export).unwrap();
        assert_eq!(output.text, other.text, "{path}");
        assert!(output.assets == other.assets, "{path}");
    }
}

#[test]
fn markdown_keeps_live_writer_pictures_at_their_source_blocks() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("anchors.fodt");
    let frame = |bytes: &str, title: &str| {
        format!(
            r#"<draw:frame><draw:image><office:binary-data>{bytes}</office:binary-data></draw:image><svg:title>{title}</svg:title></draw:frame>"#
        )
    };
    let deleted = frame("iVBORwA=", "deleted");
    let red = frame("iVBORwE=", "red");
    let green = frame("iVBORwI=", "green");
    let write_document = |previous: &str| {
        std::fs::write(&file, format!(r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text>
            {previous}<text:p>para1</text:p><text:p>para2{red}</text:p><text:p>para3</text:p>
            <text:section text:name="s"><text:p>para4</text:p><text:p>para5{green}</text:p><text:p>para6</text:p></text:section>
            </office:text></office:body></office:document>"#)).unwrap();
    };
    for previous in [
        r#"<text:tracked-changes><text:changed-region text:id="c1"><text:deletion><text:p>del A</text:p><text:p>del B</text:p><text:p>del C</text:p></text:deletion></text:changed-region></text:tracked-changes>"#,
        &format!(
            r#"<text:tracked-changes><text:changed-region text:id="c1"><text:deletion><text:p>{deleted}</text:p></text:deletion></text:changed-region></text:tracked-changes>"#
        ),
        "<text:p><draw:frame><draw:text-box><text:p>A</text:p><text:p>B</text:p><text:p>C</text:p></draw:text-box></draw:frame></text:p>",
        r#"<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><table:table-row><table:table-cell><text:p>cell</text:p></table:table-cell></table:table-row></table:table>"#,
        "<text:list><text:list-item><text:p>list</text:p></text:list-item></text:list>",
    ] {
        write_document(previous);
        let md = expect(0, ["markdown", arg(&file)]).stdout;
        assert!(
            !md.contains("del") && md.matches("data:").count() == 2,
            "{md}"
        );
        assert!(
            md.contains("para2\n\n![red](<data:image/png;base64,iVBORwE=>)\n\npara3"),
            "{md}"
        );
        assert!(
            md.contains("para5\n\n![green](<data:image/png;base64,iVBORwI=>)\n\npara6"),
            "{md}"
        );
    }
    write_document(&red);
    let refused = expect(5, ["markdown", arg(&file)]);
    assert!(refused.stdout.is_empty() && refused.stderr.contains("unsupported_element"));
}

#[test]
fn markdown_places_rtf_pictures_in_outer_and_nested_cells() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("cells.rtf");
    let picture = r"{\pict\pngblip 89504e4701}";
    for group in [
        picture.to_owned(),
        format!(r"{{\*\shppict{picture}}}{{\nonshppict{{\pict\jpegblip ffd8ffe0}}}}"),
    ] {
        std::fs::write(&file, format!(r"{{\rtf1 before\par\trowd\cellx1440\cellx2880{{\intbl A{group}B\cell C{{\intbl\itap2 X{group}Y\nestcell}}{{\*\nesttableprops\itap2\trowd\cellx720\nestrow}}D\cell}}\row\pard after\par}}")).unwrap();
        let md = expect(0, ["markdown", arg(&file)]).stdout;
        let image = "![](<data:image/png;base64,iVBORwE=>)";
        assert_eq!(md.matches(image).count(), 2, "{md}");
        assert!(md.contains(&format!("| A{image}B | CX{image}YD |")), "{md}");
    }
    std::fs::write(&file, format!(r"{{\rtf1 before\par\trowd\clmgf\cellx1440\clmrg\cellx2880\intbl A\cell B{picture}\cell\row\pard after\par}}")).unwrap();
    let md = expect(0, ["markdown", arg(&file)]).stdout;
    let (body, trailing) = md.split_once("|----------|----------|").unwrap();
    assert!(!body.contains("!["), "{md}");
    assert_eq!(
        trailing.trim(),
        "![](<data:image/png;base64,iVBORwE=>)\n\nafter"
    );
}

#[test]
fn markdown_exports_flat_slide_pictures_and_keeps_alt_text_on_one_line() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("image.fodp");
    std::fs::write(&file,br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation"><office:body><office:presentation>
       <draw:page draw:name="first"><draw:frame><draw:image><office:binary-data>iVBORwE=</office:binary-data></draw:image><svg:title>A&#10;&#10;[B]</svg:title></draw:frame></draw:page>
       <draw:page draw:name="second"><draw:frame><draw:image><office:binary-data>iVBORwI=</office:binary-data></draw:image></draw:frame></draw:page>
       </office:presentation></office:body></office:document>"#).unwrap();
    let md = expect(0, ["markdown", arg(&file)]).stdout;
    let (first, second) = md.split_once("# Slide 2").unwrap();
    assert!(
        first.contains(r"![A \[B\]](<data:image/png;base64,iVBORwE=>)"),
        "{md}"
    );
    assert!(
        second.contains("![](<data:image/png;base64,iVBORwI=>)"),
        "{md}"
    );
}

#[test]
fn markdown_keeps_existing_cell_text_for_a_chart_without_pictures() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("chart.fods");
    std::fs::write(&file, br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">
    <office:body><office:spreadsheet><table:table table:name="A"><table:table-row><table:table-cell office:value-type="string">
    <text:p>x</text:p><draw:frame><draw:object/><svg:title>ctitle</svg:title><svg:desc>cdesc</svg:desc></draw:frame>
    </table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document>"#).unwrap();
    let md = expect(0, ["markdown", arg(&file)]).stdout;
    // Calc keeps the title and description of an object apart from the cell
    // text. The description names the object, as it does a picture.
    assert!(md.contains("| x |"), "{md}");
    assert!(md.contains("![cdesc]"), "{md}");
    assert!(!md.contains("xctitle"), "{md}");
}

#[test]
fn markdown_exports_sheet_images_and_skips_unresolved_links() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("picture.fods");
    std::fs::write(&file, br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet><table:table table:name="First"><table:table-row><table:table-cell office:value-type="string"><text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">caption</text:p>
    <draw:frame><draw:image><office:binary-data>iVBORw0KGgo=</office:binary-data></draw:image><svg:desc xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">Logo</svg:desc></draw:frame>
    <draw:frame><draw:image xlink:href="https://example.org/logo.png"/></draw:frame>
    </table:table-cell></table:table-row></table:table><table:table table:name="Second"/></office:spreadsheet></office:body></office:document>"#).unwrap();
    let shown = expect(0, ["markdown", arg(&file)]).stdout;
    assert!(
        shown.contains("data:image/png;base64,iVBORw0KGgo="),
        "{shown}"
    );
    assert!(shown.find("data:").unwrap() < shown.find("Second").unwrap());
    assert!(
        shown.contains("| caption")
            && shown.matches("Logo").count() == 1
            && shown.contains("![Logo]")
            && shown.matches("iVBOR").count() == 1,
        "{shown}"
    );
    assert!(!shown.contains("![Image]"));
    assert!(
        expect(0, ["markdown", arg(&file), "--keep-empty"])
            .stdout
            .contains("![Image]")
    );
}

#[test]
fn markdown_exports_rtf_metafiles_inline_and_packed() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("picture.rtf");
    let wmf = std::fs::read(fixture("images/wmf/santa.wmf")).unwrap();
    let hex = wmf.iter().fold(String::new(), |mut text, byte| {
        use std::fmt::Write;
        write!(text, "{byte:02x}").unwrap();
        text
    });
    std::fs::write(
        &file,
        format!(r"{{\rtf1 A{{\pict\wmetafile8 {hex}}}B{{\*\shppict{{\pict\wmetafile8 {hex}}}}}{{\nonshppict{{\pict\pngblip 89504e470d0a1a0a}}}}C}}"),
    )
    .unwrap();
    let raw = expect(0, ["markdown", arg(&file), "--no-convert-images"]).stdout;
    assert!(raw.starts_with("A![](<data:image/x-wmf;base64,") && raw.ends_with(">)C\n\n"));
    let out = dir.path().join("report.zip");
    let result = expect(0, ["markdown", arg(&file), "-o", arg(&out), "--json"]).json();
    assert_eq!(result["assets"], 1);
    let zip = soapberry_zip::ZipArchive::from_slice(std::fs::read(out).unwrap()).unwrap();
    let mut entries = zip.entries();
    let header = entries.next_entry().unwrap().unwrap();
    let entry = zip.get_entry(header.wayfinder()).unwrap();
    let mut text = String::new();
    std::io::Read::read_to_string(
        &mut flate2::read::DeflateDecoder::new(entry.data()),
        &mut text,
    )
    .unwrap();
    assert_eq!(
        text,
        "A![](<assets/image1.svg>)B![](<assets/image1.svg>)C\n\n"
    );
}

#[test]
fn markdown_math_preserves_literal_dollars_and_separates_display_blocks() {
    let dir = tempfile::tempdir().unwrap();
    let math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>";
    let body = format!(
        "<w:p><w:r><w:t>$5</w:t></w:r>{math}</w:p><w:p><w:r><w:t>$6</w:t></w:r><m:oMathPara>{math}</m:oMathPara></w:p>"
    );
    let path = markdown_docx(dir.path(), &body, "wmf", b"");
    let dollar = expect(0, ["markdown", arg(&path)]).stdout;
    assert_eq!(dollar, "\\$5$x$\n\n\\$6\n\n$$\nx\n$$\n\n");
    assert_eq!(
        expect(0, ["markdown", arg(&path), "--math", "dollar"]).stdout,
        dollar
    );
    let latex = expect(0, ["markdown", arg(&path), "--math", "latex"]).stdout;
    assert!(latex.contains(r"\(x\)") && latex.contains(r"\[x\]"));
}

#[test]
fn convert_publishes_a_reported_target() {
    let directory = tempfile::tempdir().expect("temporary directory");
    let output = directory.path().join("converted.doc");
    let run = expect(
        0,
        [
            "convert",
            arg(&fixture("ooxml/docx/comment.docx")),
            arg(&output),
            "--json",
        ],
    );
    let json = run.json();
    assert_eq!(json["target"], "doc");
    assert!(json["findings_retained"].is_number());
    assert!(json["findings_omitted"].is_number());
    assert_eq!(json["path"], output.display().to_string());
    let verified = std::fs::read(&output).unwrap();
    let unchecked = expect(
        0,
        [
            "convert",
            arg(&fixture("ooxml/docx/comment.docx")),
            arg(&output),
            "--no-verify-output",
            "--json",
        ],
    );
    assert_eq!(std::fs::read(&output).unwrap(), verified);
    assert!(
        unchecked.json()["findings_retained"].as_u64().unwrap()
            < json["findings_retained"].as_u64().unwrap()
    );
}

#[test]
fn convert_excel_to_ods_publishes_findings_and_preserves_strict_destinations() {
    let directory = tempfile::tempdir().unwrap();
    let output = directory.path().join("converted.ods");
    let source = fixture("microsoft-office/excel/excel-values-formulas-chart.xlsx");
    let run = expect(0, ["convert", arg(&source), arg(&output), "--json"]);
    let json = run.json();
    assert_eq!(json["target"], "ods");
    assert!(json["findings_retained"].as_u64().unwrap() > 0);
    let cell = expect(0, ["get", arg(&output), "/sheet[2]/A1", "--json"]);
    assert_eq!(cell.json()["text"], "Item");
    let before = std::fs::read(&output).unwrap();
    expect(
        5,
        [
            "convert",
            arg(&source),
            arg(&output),
            "--fail-on-loss",
            "--json",
        ],
    );
    assert_eq!(std::fs::read(&output).unwrap(), before);
}

/// An edit of a read-only legacy file suggests the `convert` command, not
/// the Rust methods the library names.
#[test]
fn read_only_refusals_suggest_the_convert_command() {
    let dir = tempfile::tempdir().expect("temporary directory");
    for (relative, path, target) in [
        ("ole/doc/word6-no-table-stream.doc", "/body/p[1]", "docx"),
        ("govdocs1/xls/600796.xls", "/Sheet1/A1", "xlsx"),
        ("govdocs1/ppt/312138.ppt", "/slide[1]", "pptx"),
    ] {
        let copy = dir
            .path()
            .join(Path::new(relative).file_name().expect("name"));
        std::fs::copy(fixture(relative), &copy).expect("copy");
        let expected = if target == "xlsx" {
            "use `litchi convert INPUT OUTPUT.xls --upgrade-biff8` for a new BIFF8 copy or `litchi convert INPUT OUTPUT.xlsx` for XLSX".to_owned()
        } else {
            format!(
                "convert it with `litchi convert INPUT OUTPUT.{target}` and edit the {} copy",
                target.to_ascii_uppercase()
            )
        };
        let args = ["set", arg(&copy), path, "--prop", "text=changed"];
        let run = expect(5, args);
        assert!(
            run.stderr.contains(&format!("suggestion: {expected}\n")),
            "{relative}: {}",
            run.stderr
        );
        let run = expect(5, args.into_iter().chain(["--json"]));
        let error: Value = serde_json::from_str(&run.stderr).expect("JSON error");
        assert_eq!(error["code"], "unsupported_capability", "{relative}");
        assert_eq!(error["suggestion"], expected.as_str(), "{relative}");
    }
}

/// One fixture per format with a read adapter: paths to `get` and a
/// selector to `query`.
const READS: &[(&str, &[&str], &str)] = &[
    (
        "ooxml/docx/drawing.docx",
        &["/", "/body", "/body/p[2]"],
        "p",
    ),
    (
        "ooxml/xlsx/SimpleMultiCell.xlsx",
        &["/", "/Sheet1", "/sheet[1]/row[1]", "/Sheet1/A1"],
        "cell",
    ),
    (
        "ooxml/pptx/sample.pptx",
        &["/", "/slide[1]", "/slide[1]/shape[1]"],
        "shape",
    ),
    ("ooxml/xlsb/Simple.xlsb", &["/", "/sheet[1]"], "cell"),
    ("ole/doc/Lists.doc", &["/", "/body", "/body/p[3]"], "p"),
    ("ole/xls/Simple.xls", &["/", "/sheet[1]"], "cell"),
    (
        "ole/ppt/SampleShow.ppt",
        &["/", "/slide[1]", "/slide[2]"],
        "slide",
    ),
    ("rtf/column-break.rtf", &["/", "/body/p[1]"], "p"),
    (
        "odf/corpus/calc-two-sheets.ods",
        &["/", "/sheet1", "/sheet[1]/row[1]", "/sheet1/A1"],
        "cell",
    ),
    (
        "odf/corpus/impress-basic.odp",
        &["/", "/slide[1]", "/slide[1]/shape[1]"],
        "shape",
    ),
    // The remaining ODF formats.
    (
        "libreoffice-core/vcl/qa/cppunit/pdfexport/data/master.odm",
        &["/", "/body", "/body/p[1]"],
        "p",
    ),
    (
        "libreoffice-core/desktop/qa/data/3page.odg",
        &["/", "/page[1]", "/page[1]/shape[1]"],
        "shape",
    ),
    (
        "odf/odc-producer-evidence/odfdom-created.odc",
        &["/", "/axis[1]", "/series[1]"],
        "axis",
    ),
    (
        "libreoffice-core/dbaccess/qa/unit/data/tdf132924.odb",
        &["/", "/table[1]", "/table[1]/column[1]"],
        "column",
    ),
    (
        "odf/native-resave/source/font-styles.odf",
        &["/", "/element[1]"],
        "element",
    ),
];

#[test]
fn get_json_is_the_node_view() {
    for &(relative, paths, _) in READS {
        let path = fixture(relative);
        let file = litchi_ops::open(&path).expect("open in process");
        for &node_path in paths {
            for depth in [0_u32, 1, 3] {
                let node = file.get(node_path).expect("get in process");
                let expected =
                    serde_json::to_value(node.view_with(ViewOptions::default().depth(depth)))
                        .expect("serialize in process");
                let depth = depth.to_string();
                let run = expect(
                    0,
                    ["get", arg(&path), node_path, "--depth", &depth, "--json"],
                );
                assert_eq!(run.json(), expected, "{relative} {node_path} depth {depth}");
            }
        }
        // The default depth is the view's default, one level.
        let expected = serde_json::to_value(file.root().expect("root").view()).expect("root view");
        assert_eq!(expect(0, ["get", arg(&path), "--json"]).json(), expected);
    }
}

#[test]
fn get_json_keeps_officecli_member_order() {
    let run = expect(
        0,
        [
            "get",
            arg(&fixture("ole/doc/Lists.doc")),
            "/body/p[1]",
            "--json",
        ],
    );
    let order: Vec<usize> = [
        "\"path\"",
        "\"type\"",
        "\"text\"",
        "\"childCount\"",
        "\"format\"",
    ]
    .iter()
    .map(|member| run.stdout.find(member).expect("member present"))
    .collect();
    assert!(
        order.windows(2).all(|pair| pair[0] < pair[1]),
        "{}",
        run.stdout
    );
}

#[test]
fn query_json_is_officecli_nodes_result_of_node_views() {
    for &(relative, _, selector) in READS {
        let path = fixture(relative);
        let file = litchi_ops::open(&path).expect("open in process");
        let views: Vec<Value> = file
            .query(selector)
            .expect("query in process")
            .map(|node| serde_json::to_value(node.expect("match").view()).expect("view"))
            .collect();
        let run = expect(0, ["query", arg(&path), selector, "--json"]);
        assert_eq!(
            run.json(),
            json!({ "matches": views.len(), "results": views }),
            "{relative} {selector}"
        );
        let limited = expect(0, ["query", arg(&path), selector, "--limit", "1", "--json"]);
        assert_eq!(
            limited.json(),
            json!({ "matches": views.len().min(1), "results": views.iter().take(1).collect::<Vec<_>>() })
        );
    }
}

#[test]
fn view_output_is_the_rendered_view() {
    for &(relative, _, _) in READS {
        let path = fixture(relative);
        let file = litchi_ops::open(&path).expect("open in process");
        for mode in [Mode::Text, Mode::Annotated, Mode::Outline, Mode::Stats] {
            let expected = serde_json::to_value(file.view_json(mode).expect("view_json"))
                .expect("serialize view");
            let run = expect(0, ["view", arg(&path), "--mode", mode.name(), "--json"]);
            assert_eq!(run.json(), expected, "{relative} {}", mode.name());
            let text = file.view(mode).expect("view");
            let run = expect(0, ["view", arg(&path), mode.name()]);
            assert_eq!(
                run.stdout.trim_end_matches('\n'),
                text.trim_end_matches('\n')
            );
        }
        let run = expect(5, ["view", arg(&path), "html"]);
        assert!(
            run.stderr.contains("error[unsupported_capability]"),
            "{}",
            run.stderr
        );
    }
}

#[test]
fn capabilities_json_is_the_capability_report() {
    for &(relative, _, _) in READS {
        let path = fixture(relative);
        let file = litchi_ops::open(&path).expect("open in process");
        let expected = serde_json::to_value(file.capabilities()).expect("serialize");
        assert_eq!(
            expect(0, ["capabilities", arg(&path), "--json"]).json(),
            expected
        );
    }
    for format in [
        "docx", "xlsx", "pptx", "xlsb", "doc", "xls", "ppt", "rtf", "odt", "pages",
    ] {
        let parsed = match format {
            "docx" => litchi_core::FileFormat::Docx,
            "xlsx" => litchi_core::FileFormat::Xlsx,
            "pptx" => litchi_core::FileFormat::Pptx,
            "xlsb" => litchi_core::FileFormat::Xlsb,
            "doc" => litchi_core::FileFormat::Doc,
            "xls" => litchi_core::FileFormat::Xls,
            "ppt" => litchi_core::FileFormat::Ppt,
            "rtf" => litchi_core::FileFormat::Rtf,
            "odt" => litchi_core::FileFormat::Odt,
            _ => litchi_core::FileFormat::Pages,
        };
        let expected = serde_json::to_value(litchi_ops::capabilities::Capabilities::of(parsed))
            .expect("serialize");
        assert_eq!(
            expect(0, ["capabilities", "--format", format, "--json"]).json(),
            expected,
            "{format}"
        );
        let text = expect(0, ["capabilities", "--format", format]);
        assert!(
            text.stdout.starts_with(&format!("format: {format}\n")),
            "{}",
            text.stdout
        );
    }
    expect(2, ["capabilities"]);
    expect(4, ["capabilities", "--format", "txt"]);
}

#[test]
fn schema_json_is_the_registry_export() {
    for (format, parsed) in [
        ("docx", litchi_core::FileFormat::Docx),
        ("xlsx", litchi_core::FileFormat::Xlsx),
        ("doc", litchi_core::FileFormat::Doc),
        ("rtf", litchi_core::FileFormat::Rtf),
        ("pages", litchi_core::FileFormat::Pages),
    ] {
        let expected = serde_json::to_value(litchi_ops::schema(parsed)).expect("serialize");
        assert_eq!(
            expect(0, ["schema", format, "--json"]).json(),
            expected,
            "{format}"
        );
        let text = expect(0, ["schema", format]);
        assert!(
            text.stdout.starts_with(&format!("format: {format}\n")),
            "{}",
            text.stdout
        );
    }
    let xlsx = expect(0, ["schema", "xlsx"]);
    assert!(
        xlsx.stdout
            .contains("  outline int -s- aliases=group,outlinelevel\n"),
        "{}",
        xlsx.stdout
    );
    expect(2, ["schema"]);
    expect(4, ["schema", "txt"]);
}

#[test]
fn exit_statuses_follow_the_code_families() {
    let docx = fixture("ooxml/docx/drawing.docx");
    let docx = arg(&docx);
    let dir = tempfile::tempdir().expect("tempdir");

    // 2: usage.
    expect(2, ["get"]);
    expect(2, ["frobnicate"]);
    expect(
        2,
        [
            "add",
            docx,
            "/body",
            "--type",
            "paragraph",
            "--index",
            "0",
            "--after",
            "/body/p[1]",
        ],
    );
    // 3: path.
    let run = expect(3, ["get", docx, "/body/p[100000]"]);
    assert!(
        run.stderr.starts_with("error[path_not_found]: "),
        "{}",
        run.stderr
    );
    let run = expect(3, ["get", docx, "/body/p[", "--json"]);
    let error: Value = serde_json::from_str(&run.stderr).expect("JSON error on stderr");
    assert_eq!(error["code"], "invalid_path");
    assert!(
        error["error"]
            .as_str()
            .is_some_and(|message| !message.is_empty())
    );
    assert!(run.stdout.is_empty());
    expect(3, ["query", docx, "p[[["]);
    // 4: property or argument.
    let copy = dir.path().join("copy.docx");
    std::fs::copy(docx, &copy).expect("copy");
    let before = std::fs::read(&copy).expect("read");
    let run = expect(
        4,
        [
            "set",
            arg(&copy),
            "/body/p[1]",
            "--prop",
            "bolld=true",
            "--json",
        ],
    );
    let error: Value = serde_json::from_str(&run.stderr).expect("JSON error");
    assert_eq!(error["code"], "unsupported_property");
    assert_eq!(error["property"], "bolld");
    assert_eq!(error["suggestion"], "did you mean 'bold'?");
    assert_eq!(
        std::fs::read(&copy).expect("read"),
        before,
        "a failed set never writes"
    );
    expect(4, ["view", docx, "--mode", "nonsense"]);
    expect(4, ["create", arg(&dir.path().join("x")), "--type", "txt"]);
    // 5: unsupported.
    expect(5, ["view", docx, "pdf"]);
    let text = dir.path().join("plain.txt");
    std::fs::write(&text, "hello").expect("write");
    expect(5, ["get", arg(&text)]);
    // Every iWork format creates: `x.key` is now
    // exit 0 (keynote_structure_from_the_command_line).
    // 6: I/O.
    expect(6, ["get", arg(&dir.path().join("missing.docx"))]);
    expect(6, ["create", arg(&copy)]);
    expect(
        6,
        [
            "batch",
            arg(&copy),
            "--input",
            arg(&dir.path().join("missing.json")),
        ],
    );
    // 7: corrupt input.
    let corrupt = dir.path().join("corrupt.docx");
    std::fs::write(&corrupt, b"PK\x03\x04garbage").expect("write");
    let run = expect(7, ["get", arg(&corrupt)]);
    assert!(
        run.stderr.starts_with("error[corrupt_file]: "),
        "{}",
        run.stderr
    );
    // 8: protected.
    expect(8, ["get", arg(&fixture("ole/doc/PasswordProtected.doc"))]);
    let signed = dir.path().join("signed.docx");
    std::fs::copy(
        fixture("poi/test-data/xmldsign/hello-world-signed.docx"),
        &signed,
    )
    .expect("copy");
    let run = expect(8, ["set", arg(&signed), "/body/p[1]", "--prop", "text=x"]);
    assert!(run.stderr.contains("suggestion: "), "{}", run.stderr);
}

/// Copies a fixture or creates a blank file of `name`'s type in `dir`.
fn copy_tree(from: &Path, to: &Path) {
    std::fs::create_dir_all(to).expect("mkdir");
    for entry in std::fs::read_dir(from).expect("read dir") {
        let entry = entry.expect("entry");
        let target = to.join(entry.file_name());
        if entry.file_type().expect("type").is_dir() {
            copy_tree(&entry.path(), &target);
        } else {
            std::fs::copy(entry.path(), target).expect("copy");
        }
    }
}

fn scratch(dir: &Path, name: &str, source: Option<&str>) -> PathBuf {
    let path = dir.join(name);
    match source {
        Some(relative) => {
            std::fs::copy(fixture(relative), &path).expect("copy fixture");
        },
        None => {
            let run = expect(0, ["create", arg(&path), "--json"]);
            assert_eq!(run.json()["path"], json!(path.display().to_string()));
        },
    }
    path
}

/// The node's `text`, or its `preview` when it has no text (sheets).
fn text_of(path: &Path, node: &str) -> Value {
    let view = expect(0, ["get", arg(path), node, "--json"]).json();
    match view.get("text") {
        Some(text) => text.clone(),
        None => view["preview"].clone(),
    }
}

/// The single-item batch rendering of a successful write.
fn applied(run: &Run) -> Value {
    let report = run.json();
    assert_eq!(report["summary"]["total"], 1);
    assert_eq!(report["summary"]["succeeded"], 1);
    assert_eq!(report["results"][0]["success"], true);
    report
}

#[test]
fn create_writes_every_creatable_format_and_refuses_overwrite() {
    let dir = tempfile::tempdir().expect("tempdir");
    for format in [
        "docx", "xlsx", "pptx", "xlsb", "doc", "xls", "ppt", "rtf", "ods", "odt", "odp", "oth",
        "odm", "odg", "odc", "odi", "odb", "odf",
        // Numbers builds a blank workbook.
        "numbers",
    ] {
        let path = scratch(dir.path(), &format!("blank.{format}"), None);
        let file = litchi_ops::open(&path).expect("reopen in process");
        assert_eq!(
            file.format()
                .map(|format| format!("{format:?}").to_ascii_lowercase()),
            Some(format.to_owned())
        );
        expect(6, ["create", arg(&path)]);
        expect(0, ["create", arg(&path), "--force"]);
    }
    // A path without an extension gains the type's, as OfficeCLI does.
    expect(
        0,
        ["create", arg(&dir.path().join("noext")), "--type", "docx"],
    );
    assert!(dir.path().join("noext.docx").is_file());
    expect(4, ["create", arg(&dir.path().join("noext2"))]);
}

#[test]
fn docx_writes_save_in_place() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "w.docx", None);
    let file = arg(&path);
    let run = expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=First",
            "--json",
        ],
    );
    let report = applied(&run);
    assert_eq!(report["results"][0]["path"], "/body/p[1]");
    assert_eq!(report["summary"]["changed"], true);
    assert_eq!(
        report["summary"]["saved"],
        json!(path.display().to_string())
    );
    expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=Second",
        ],
    );
    expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=Zeroth",
            "--at",
            "0",
        ],
    );
    expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=Between",
            "--after",
            "/body/p[2]",
        ],
    );
    assert_eq!(text_of(&path, "/body/p[1]"), "Zeroth");
    assert_eq!(text_of(&path, "/body/p[3]"), "Between");
    expect(0, ["set", file, "/body/p[2]/r[1]", "--prop", "bold=true"]);
    let bold = expect(0, ["get", file, "/body/p[2]/r[1]", "--json"]).json();
    assert_eq!(bold["format"]["bold"], true);
    // An exact no-op reports no change and leaves the file untouched.
    let before = std::fs::read(&path).expect("read");
    let run = expect(
        0,
        [
            "set",
            file,
            "/body/p[2]/r[1]",
            "--prop",
            "bold=true",
            "--json",
        ],
    );
    assert_eq!(run.json()["results"][0]["changed"], false);
    assert_eq!(run.json()["summary"].get("saved"), None);
    assert_eq!(std::fs::read(&path).expect("read"), before);
    expect(0, ["swap", file, "/body/p[1]", "/body/p[2]"]);
    assert_eq!(text_of(&path, "/body/p[1]"), "First");
    expect(0, ["move", file, "/body/p[2]", "--index", "0"]);
    assert_eq!(text_of(&path, "/body/p[1]"), "Zeroth");
    expect(0, ["remove", file, "/body/p[1]"]);
    assert_eq!(text_of(&path, "/body/p[1]"), "First");
    // `--out` publishes elsewhere and leaves the input as it was.
    let before = std::fs::read(&path).expect("read");
    let out = dir.path().join("out.docx");
    let run = expect(
        0,
        ["remove", file, "/body/p[1]", "--out", arg(&out), "--json"],
    );
    assert_eq!(
        run.json()["summary"]["saved"],
        json!(out.display().to_string())
    );
    assert_eq!(std::fs::read(&path).expect("read"), before);
    assert_eq!(text_of(&out, "/body/p[1]"), "Between");
}

#[test]
fn xls_add_namedrange_appends_and_saves_in_place() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "names.xls", None);
    let report = expect(
        0,
        [
            "add",
            arg(&path),
            "/",
            "--type",
            "namedrange",
            "--prop",
            "name=X",
            "--prop",
            "ref=Sheet1!$A$1",
            "--json",
        ],
    );
    assert_eq!(applied(&report)["results"][0]["path"], "/namedrange[1]");
    let added = expect(0, ["get", arg(&path), "/namedrange[@name=X]", "--json"]).json();
    assert_eq!(added["path"], "/namedrange[1]");
}

#[test]
fn spreadsheet_writes_save_in_place() {
    let dir = tempfile::tempdir().expect("tempdir");
    for format in ["xlsx", "xlsb"] {
        let path = scratch(dir.path(), &format!("w.{format}"), None);
        let file = arg(&path);
        expect(0, ["set", file, "/Sheet1/A1", "--prop", "value=42"]);
        assert_eq!(text_of(&path, "/Sheet1/A1"), "42", "{format}");
        let run = expect(
            0,
            [
                "add",
                file,
                "/",
                "--type",
                "sheet",
                "--prop",
                "name=Data",
                "--json",
            ],
        );
        assert_eq!(applied(&run)["results"][0]["path"], "/sheet[2]", "{format}");
        expect(0, ["swap", file, "/sheet[1]", "/sheet[2]"]);
        expect(0, ["move", file, "/Sheet1", "--index", "0"]);
        assert_eq!(text_of(&path, "/sheet[1]"), "Sheet1", "{format}");
        expect(0, ["remove", file, "/Data"]);
        expect(3, ["get", file, "/Data"]);
    }
    let path = scratch(dir.path(), "w.xls", None);
    let file = arg(&path);
    expect(0, ["set", file, "/Sheet1/A1", "--prop", "value=3"]);
    assert_eq!(text_of(&path, "/Sheet1/A1"), "3");
    expect(0, ["remove", file, "/Sheet1/A1"]);

    // ODS: a created workbook, and a LibreOffice one edited in
    // place.
    let path = scratch(dir.path(), "w.ods", None);
    let file = arg(&path);
    expect(0, ["set", file, "/Sheet1/A1", "--prop", "value=42"]);
    assert_eq!(text_of(&path, "/Sheet1/A1"), "42");
    let run = expect(
        0,
        [
            "add",
            file,
            "/",
            "--type",
            "sheet",
            "--prop",
            "name=Data",
            "--json",
        ],
    );
    assert_eq!(applied(&run)["results"][0]["path"], "/sheet[2]");
    expect(0, ["swap", file, "/sheet[1]", "/sheet[2]"]);
    expect(0, ["move", file, "/Sheet1", "--index", "0"]);
    assert_eq!(text_of(&path, "/sheet[1]"), "Sheet1");
    expect(0, ["remove", file, "/Data"]);
    expect(3, ["get", file, "/Data"]);
    let path = scratch(
        dir.path(),
        "producer.ods",
        Some("odf/corpus/calc-two-sheets.ods"),
    );
    expect(0, ["set", arg(&path), "/sheet1/B2", "--prop", "value=7"]);
    assert_eq!(text_of(&path, "/sheet1/B2"), "7");
    assert_eq!(text_of(&path, "/sheet2/D4"), "another");
}

#[test]
fn presentation_writes_save_in_place() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "w.pptx", None);
    let file = arg(&path);
    expect(
        0,
        [
            "add",
            file,
            "/",
            "--type",
            "slide",
            "--prop",
            "layout=Title Slide",
        ],
    );
    expect(
        0,
        [
            "add",
            file,
            "/",
            "--type",
            "slide",
            "--prop",
            "layout=Title and Content",
        ],
    );
    let run = expect(
        0,
        [
            "add",
            file,
            "/slide[1]",
            "--type",
            "textbox",
            "--prop",
            "text=Hello",
            "--prop",
            "x=1cm",
            "--prop",
            "y=1cm",
            "--prop",
            "width=4cm",
            "--prop",
            "height=2cm",
            "--json",
        ],
    );
    let added = applied(&run)["results"][0]["path"]
        .as_str()
        .expect("path")
        .to_owned();
    expect(0, ["set", file, &added, "--prop", "text=Changed"]);
    assert_eq!(text_of(&path, &added), "Changed");
    expect(0, ["swap", file, "/slide[1]", "/slide[2]"]);
    expect(0, ["move", file, "/slide[2]", "--index", "0"]);
    expect(0, ["remove", file, "/slide[2]"]);
    assert_eq!(
        expect(0, ["get", file, "/", "--json"]).json()["children"]
            .as_array()
            .map(|c| c.iter().filter(|n| n["type"] == "slide").count()),
        Some(1)
    );

    let path = scratch(dir.path(), "w.ppt", Some("ole/ppt/SampleShow.ppt"));
    let file = arg(&path);
    let first = text_of(&path, "/slide[1]");
    expect(0, ["swap", file, "/slide[1]", "/slide[2]"]);
    expect(0, ["move", file, "/slide[2]", "--index", "0"]);
    assert_eq!(text_of(&path, "/slide[1]"), first);
    expect(0, ["remove", file, "/slide[2]"]);
    expect(3, ["get", file, "/slide[2]"]);

    // ODP: a text box, a text set, a slide swap and move,
    // each saved in place through the leaf's atomic publication.
    let path = scratch(dir.path(), "w.odp", Some("odf/odp/tdf169979.odp"));
    let file = arg(&path);
    let run = expect(
        0,
        [
            "add",
            file,
            "/slide[1]",
            "--type",
            "textbox",
            "--prop",
            "text=Hello",
            "--prop",
            "width=4cm",
            "--prop",
            "height=2cm",
            "--json",
        ],
    );
    let added = applied(&run)["results"][0]["path"]
        .as_str()
        .expect("path")
        .to_owned();
    expect(0, ["set", file, &added, "--prop", "text=Changed"]);
    assert_eq!(text_of(&path, &added), "Changed");
    let first = text_of(&path, "/slide[1]/shape[1]");
    expect(0, ["swap", file, "/slide[1]", "/slide[2]"]);
    expect(0, ["move", file, "/slide[2]", "--index", "0"]);
    assert_eq!(text_of(&path, "/slide[1]/shape[1]"), first);
    expect(0, ["remove", file, "/slide[3]"]);
    expect(3, ["get", file, "/slide[3]"]);

    // ODG: on a fresh drawing, a page and a shape added, the
    // shape's text changed and the shape removed, each saved in place.
    let path = dir.path().join("w.odg");
    let file = arg(&path);
    expect(0, ["create", file]);
    expect(0, ["add", file, "/", "--type", "page", "--prop", "name=P"]);
    let run = expect(
        0,
        [
            "add",
            file,
            "/page[1]",
            "--type",
            "shape",
            "--prop",
            "x=1cm",
            "--prop",
            "y=1cm",
            "--prop",
            "width=3cm",
            "--prop",
            "height=2cm",
            "--prop",
            "text=Box",
            "--json",
        ],
    );
    let added = applied(&run)["results"][0]["path"]
        .as_str()
        .expect("path")
        .to_owned();
    assert_eq!(text_of(&path, &added), "Box");
    expect(0, ["set", file, &added, "--prop", "text=Changed"]);
    assert_eq!(text_of(&path, &added), "Changed");
    expect(0, ["remove", file, &added]);
    expect(3, ["get", file, &added]);

    // ODG on a LibreOffice drawing: structural writes are
    // exact-source splices; pages are inserted, moved and removed, and
    // `/metadata` is set through the metadata family.
    let path = scratch(
        dir.path(),
        "p.odg",
        Some("libreoffice-core/desktop/qa/data/3page.odg"),
    );
    let file = arg(&path);
    expect(
        0,
        [
            "add",
            file,
            "/",
            "--type",
            "page",
            "--prop",
            "name=Front",
            "--index",
            "0",
        ],
    );
    let name =
        |node: &str| expect(0, ["get", file, node, "--json"]).json()["format"]["name"].clone();
    assert_eq!(name("/page[1]"), "Front");
    expect(0, ["move", file, "/page[1]", "--index", "3"]);
    assert_eq!(name("/page[4]"), "Front");
    expect(0, ["swap", file, "/page[1]", "/page[2]"]);
    assert_eq!(name("/page[1]"), "page2");
    expect(0, ["remove", file, "/page[4]"]);
    expect(3, ["get", file, "/page[4]"]);
    expect(0, ["set", file, "/metadata", "--prop", "title=CLI drawing"]);
    let reopened = litchi_ops::open(&path).expect("reopen in process");
    assert_eq!(
        reopened
            .metadata()
            .expect("metadata")
            .and_then(|metadata| metadata.title)
            .as_deref(),
        Some("CLI drawing")
    );
}

#[test]
fn document_writes_save_in_place() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "w.rtf", None);
    let file = arg(&path);
    expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=One",
        ],
    );
    expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=Two",
        ],
    );
    expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=Three",
        ],
    );
    expect(0, ["swap", file, "/body/p[1]", "/body/p[2]"]);
    expect(0, ["move", file, "/body/p[2]", "--index", "0"]);
    assert_eq!(text_of(&path, "/body/p[1]"), "One");
    expect(0, ["remove", file, "/body/p[3]"]);
    expect(0, ["set", file, "/body/p[1]/r[1]", "--prop", "bold=true"]);
    assert_eq!(
        expect(0, ["get", file, "/body/p[1]/r[1]", "--json"]).json()["format"]["bold"],
        true
    );

    let path = scratch(dir.path(), "w.doc", None);
    expect(0, ["set", arg(&path), "/body/p[1]", "--prop", "text=Hello"]);
    assert_eq!(text_of(&path, "/body/p[1]"), "Hello");
}

#[test]
fn odt_writes_save_in_place() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "w.odt", Some("odf/corpus/writer-table.odt"));
    let file = arg(&path);
    let run = expect(
        0,
        [
            "add",
            file,
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=Added",
            "--json",
        ],
    );
    applied(&run);
    expect(
        0,
        [
            "set",
            file,
            "/body/tbl[1]/tr[1]/tc[1]",
            "--prop",
            "text=cell",
        ],
    );
    assert_eq!(text_of(&path, "/body/tbl[1]/tr[1]/tc[1]"), "cell");
    expect(0, ["set", file, "/metadata", "--prop", "title=CLI"]);
    assert_eq!(
        expect(0, ["get", file, "/metadata", "--json"]).json()["format"]["title"],
        "CLI"
    );
    let reopened = litchi_ops::open(&path).expect("reopen in process");
    assert_eq!(reopened.format(), Some(litchi_core::FileFormat::Odt));
    assert!(reopened.text().expect("text").contains("Added"));
}

/// The iWork formats: reads and the leaves' focused writes,
/// saved in place, from the command line.
#[test]
fn iwork_writes_save_in_place() {
    let dir = tempfile::tempdir().expect("tempdir");

    let pages = scratch(
        dir.path(),
        "d.pages",
        Some("iwork/pages/body-sections-unicode.pages"),
    );
    expect(
        0,
        [
            "set",
            arg(&pages),
            "/body/p[2]",
            "--prop",
            "text=From the CLI",
        ],
    );
    assert_eq!(text_of(&pages, "/body/p[2]"), "From the CLI");
    assert_eq!(
        text_of(&pages, "/body/p[3]"),
        "Second section marker — end."
    );

    let keynote = scratch(dir.path(), "k.key", Some("iwork/keynote/basic.key"));
    expect(
        0,
        [
            "set",
            arg(&keynote),
            "/slide[1]/placeholder[title]",
            "--prop",
            "text=CLI title",
        ],
    );
    assert_eq!(
        text_of(&keynote, "/slide[1]/placeholder[title]"),
        "CLI title"
    );

    let numbers = scratch(dir.path(), "n.numbers", Some("iwork/numbers/basic.numbers"));
    expect(
        0,
        [
            "set",
            arg(&numbers),
            "/sheet[1]/table[1]/B2",
            "--prop",
            "value=CLI cell",
        ],
    );
    assert_eq!(text_of(&numbers, "/sheet[1]/table[1]/B2"), "CLI cell");
    let query = expect(0, ["query", arg(&numbers), "cell", "--json"]).json();
    assert!(query.to_string().contains("CLI cell"), "{query}");

    // A Keynote package directory edits in place and stays a
    // directory.
    let bundle = dir.path().join("bundle.key");
    copy_tree(&fixture("iwork/directory/keynote/basic.key"), &bundle);
    expect(
        0,
        [
            "set",
            arg(&bundle),
            "/slide[1]/placeholder[title]",
            "--prop",
            "text=Bundle title",
        ],
    );
    assert!(bundle.join("Index.zip").is_file());
    assert_eq!(
        text_of(&bundle, "/slide[1]/placeholder[title]"),
        "Bundle title"
    );

    // A created workbook takes renames, values and merges.
    let blank = scratch(dir.path(), "blank.numbers", None);
    let file = arg(&blank);
    expect(0, ["set", file, "/sheet[1]", "--prop", "name=Budget"]);
    expect(
        0,
        ["set", file, "/sheet[1]/table[1]/A1", "--prop", "value=2"],
    );
    expect(
        0,
        [
            "add",
            file,
            "/sheet[1]/table[1]",
            "--type",
            "mergeCell",
            "--prop",
            "ref=A2:B3",
        ],
    );
    let sheet = expect(0, ["get", file, "/sheet[1]", "--json"]).json();
    assert!(sheet.to_string().contains("Budget"), "{sheet}");
    let merges = expect(0, ["query", file, "mergeCell", "--json"]).json();
    assert!(merges.to_string().contains("A2:B3"), "{merges}");

    // Sheets and tables are added and removed.
    expect(
        0,
        ["add", file, "/", "--type", "sheet", "--prop", "name=Extra"],
    );
    expect(
        0,
        [
            "add",
            file,
            "/sheet[2]",
            "--type",
            "table",
            "--prop",
            "name=Data",
            "--prop",
            "rowCount=3",
            "--prop",
            "columnCount=2",
        ],
    );
    let table = expect(0, ["get", file, "/sheet[2]/table[1]", "--json"]).json();
    assert!(table.to_string().contains("Data"), "{table}");
    expect(0, ["remove", file, "/sheet[2]"]);
    let sheets = expect(0, ["query", file, "sheet", "--json"]).json();
    assert!(!sheets.to_string().contains("Extra"), "{sheets}");

    // Rows and columns are inserted and removed; cell text
    // takes character properties; Pages table cells take values.
    let table = "/sheet[1]/table[1]";
    let rows = |file: &Path| {
        expect(0, ["get", arg(file), table, "--json"]).json()["format"]["rowCount"].clone()
    };
    let before = rows(&blank);
    // A table with merged cells refuses, typed; unmerge first.
    let refused = expect(5, ["add", file, table, "--type", "row"]);
    assert!(
        refused.stderr.contains("merged cells"),
        "{}",
        refused.stderr
    );
    expect(0, ["remove", file, "/sheet[1]/table[1]/mergeCell[1]"]);
    expect(0, ["add", file, table, "--type", "row", "--index", "0"]);
    assert_ne!(rows(&blank), before);
    assert_eq!(text_of(&blank, "/sheet[1]/table[1]/A2"), "2");
    expect(0, ["remove", file, "/sheet[1]/table[1]/row[1]"]);
    assert_eq!(rows(&blank), before);
    expect(0, ["add", file, table, "--type", "col"]);
    expect(
        0,
        [
            "set",
            file,
            "/sheet[1]/table[1]/A1",
            "--prop",
            "font.bold=true",
        ],
    );
    assert_eq!(text_of(&blank, "/sheet[1]/table[1]/A1"), "2");
    let pages = scratch(
        dir.path(),
        "t.pages",
        Some("iwork/pages/body-table-catalog-native.pages"),
    );
    expect(
        0,
        [
            "set",
            arg(&pages),
            "/body/tbl[1]/tr[1]/tc[1]",
            "--prop",
            "text=CLI cell",
        ],
    );
    assert_eq!(text_of(&pages, "/body/tbl[1]/tr[1]/tc[1]"), "CLI cell");

    // Pages creates its minimal document.
    let blank = dir.path().join("blank.pages");
    expect(0, ["create", arg(&blank)]);
    expect(
        0,
        [
            "set",
            arg(&blank),
            "/body/p[1]",
            "--prop",
            "text=Created by the CLI",
        ],
    );
    assert_eq!(text_of(&blank, "/body/p[1]"), "Created by the CLI");
}

/// Keynote structure from the command line: slides are
/// created, added (from a layout and as a copy), moved, swapped and removed;
/// text boxes and paragraphs are added; a fresh presentation is created.
#[test]
fn keynote_structure_from_the_command_line() {
    let dir = tempfile::tempdir().expect("tempdir");
    let deck = scratch(dir.path(), "m.key", Some("iwork/keynote/multi-slide.key"));
    let file = arg(&deck);
    expect(
        0,
        [
            "add",
            file,
            "/",
            "--type",
            "slide",
            "--prop",
            "from=/slide[2]",
            "--index",
            "0",
        ],
    );
    assert_eq!(text_of(&deck, "/slide[1]/placeholder[title]"), "Agenda");
    expect(0, ["remove", file, "/slide[1]"]);
    assert_eq!(
        text_of(&deck, "/slide[1]/placeholder[title]"),
        "Litchi multi-slide fixture"
    );
    expect(0, ["swap", file, "/slide[1]", "/slide[2]"]);
    assert_eq!(text_of(&deck, "/slide[1]/placeholder[title]"), "Agenda");
    expect(0, ["move", file, "/slide[2]", "--index", "0"]);
    assert_eq!(
        text_of(&deck, "/slide[1]/placeholder[title]"),
        "Litchi multi-slide fixture"
    );
    expect(
        0,
        [
            "add",
            file,
            "/slide[1]",
            "--type",
            "textbox",
            "--prop",
            "text=From the CLI",
        ],
    );
    assert_eq!(text_of(&deck, "/slide[1]/shape[2]"), "From the CLI");
    expect(
        0,
        [
            "add",
            file,
            "/slide[2]/placeholder[body]",
            "--type",
            "paragraph",
            "--prop",
            "text=Fourth topic",
        ],
    );
    assert_eq!(
        text_of(&deck, "/slide[2]/placeholder[body]/paragraph[4]"),
        "Fourth topic"
    );
    expect(
        0,
        [
            "set",
            file,
            "/slide[1]/notes",
            "--prop",
            "text=Notes from the CLI",
        ],
    );
    assert_eq!(text_of(&deck, "/slide[1]/notes"), "Notes from the CLI");
    // A run of a text box takes character properties; a
    // removed title placeholder is hidden and `hidden=false` shows it.
    expect(
        0,
        [
            "set",
            file,
            "/slide[1]/shape[2]/p[1]/run[1]",
            "--prop",
            "bold=true",
            "--prop",
            "size=24pt",
        ],
    );
    let run = expect(0, ["get", file, "/slide[1]/shape[2]/p[1]/run[1]", "--json"]).json();
    assert_eq!(run["format"]["bold"], json!(true), "{run}");
    expect(0, ["remove", file, "/slide[1]/placeholder[title]"]);
    expect(
        0,
        [
            "set",
            file,
            "/slide[1]/placeholder[title]",
            "--prop",
            "hidden=false",
        ],
    );

    let blank = dir.path().join("blank.key");
    expect(0, ["create", arg(&blank)]);
    expect(0, ["add", arg(&blank), "/", "--type", "slide"]);
    let query = expect(0, ["query", arg(&blank), "slide", "--json"]).json();
    assert!(query.to_string().contains("/slide[2]"), "{query}");
}

const ITEMS: &str = r#"[
  {"command":"add","parent":"/body","type":"paragraph","props":{"text":"B1"}},
  {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
  {"command":"set","path":"/body/p[99]","props":{"bold":true}},
  {"command":"set","path":"/body/p[1]","props":{"bolld":true}}
]"#;

#[test]
fn batch_is_atomic_by_default_and_best_effort_on_request() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "b.docx", None);
    let file = arg(&path);
    let input = dir.path().join("items.json");
    std::fs::write(&input, ITEMS).expect("write items");
    let before = std::fs::read(&path).expect("read");

    for flags in [&[][..], &["--atomic"][..]] {
        let mut args = vec!["batch", file, "--input", arg(&input), "--json"];
        args.extend_from_slice(flags);
        let run = expect(3, args);
        let report = run.json();
        assert_eq!(report["results"][0]["index"], 2);
        assert_eq!(report["results"][0]["code"], "path_not_found");
        assert_eq!(report["results"][0]["item"]["path"], "/body/p[99]");
        assert_eq!(report["summary"]["atomicRolledBack"], true);
        assert_eq!(report["summary"]["skipped"], 1);
        assert_eq!(
            std::fs::read(&path).expect("read"),
            before,
            "atomic failure never writes"
        );
    }

    let run = expect(
        9,
        [
            "batch",
            file,
            "--input",
            arg(&input),
            "--best-effort",
            "--json",
        ],
    );
    let report = run.json();
    let results = report["results"].as_array().expect("results");
    assert_eq!(results.len(), 4);
    assert_eq!(results[0]["path"], "/body/p[1]");
    assert_eq!(results[1]["success"], true);
    assert_eq!(results[2]["code"], "path_not_found");
    assert_eq!(results[3]["code"], "unsupported_property");
    assert_eq!(results[3]["property"], "bolld");
    assert_eq!(report["summary"]["failed"], 2);
    assert_eq!(report["summary"]["changed"], true);
    assert_eq!(text_of(&path, "/body/p[1]"), "B1");

    // Inline and stdin payloads; a clean batch exits 0.
    let run = expect(
        0,
        [
            "batch",
            file,
            "--commands",
            r#"[{"op":"add","parent":"/body","type":"paragraph","props":{"text":"B2"}}]"#,
        ],
    );
    assert!(
        run.stdout.starts_with("batch /body/p[2]: ok\n"),
        "{}",
        run.stdout
    );
    let mut child = Command::new(BIN)
        .args(["batch", file, "--input", "-", "--json"])
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("spawn");
    {
        use std::io::Write as _;
        let mut stdin = child.stdin.take().expect("stdin");
        stdin
            .write_all(br#"[{"command":"remove","path":"/body/p[2]"}]"#)
            .expect("write stdin");
    }
    let run = finish(child.wait_with_output().expect("wait"));
    assert_eq!(run.status, 0, "{}", run.stderr);
    assert_eq!(run.json()["summary"]["succeeded"], 1);

    // Malformed payloads are refused before the document is touched.
    expect(4, ["batch", file, "--commands", "[{\"command\":"]);
    expect(2, ["batch", file]);
    expect(
        2,
        [
            "batch",
            file,
            "--atomic",
            "--best-effort",
            "--commands",
            "[]",
        ],
    );
}

#[test]
fn officecli_smoke_script_replays() {
    let script = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/officecli_smoke.sh");
    let dir = tempfile::tempdir().expect("tempdir");
    let output = Command::new("bash")
        .arg(&script)
        .arg(BIN)
        .arg(dir.path())
        .output();
    let Ok(output) = output else {
        eprintln!("bash is unavailable; skipping the OfficeCLI smoke script");
        return;
    };
    let run = finish(output);
    assert_eq!(
        run.status, 0,
        "stdout: {}\nstderr: {}",
        run.stdout, run.stderr
    );
}

/// OfficeCLI's `add --from`, `set --find/--replace` and `remove --prop`
/// reach the command channel for validation and tracked removal.
#[test]
fn officecli_option_spellings_reach_the_command_channel() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "o.docx", None);
    expect(
        0,
        [
            "add",
            arg(&path),
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=fox",
        ],
    );
    let before = std::fs::read(&path).expect("read");
    let copy = dir.path().join("copy.docx");
    let run = expect(
        0,
        [
            "add",
            arg(&path),
            "/body",
            "--from",
            "/body/p[1]",
            "--out",
            arg(&copy),
            "--json",
        ],
    );
    assert_eq!(applied(&run)["results"][0]["path"], "/body/p[2]");
    assert_eq!(text_of(&copy, "/body/p[2]"), "fox");
    assert_eq!(std::fs::read(&path).unwrap(), before);
    // Exactly one of --type and --from.
    expect(2, ["add", arg(&path), "/body"]);
    expect(
        2,
        [
            "add",
            arg(&path),
            "/body",
            "--type",
            "paragraph",
            "--from",
            "/body/p[1]",
        ],
    );

    // `--find T` is `--prop find=T`; a find needs `replace` (or a format
    // property), as OfficeCLI's does.
    let run = expect(
        4,
        ["set", arg(&path), "/body/p[1]", "--find", "fox", "--json"],
    );
    let error: Value = serde_json::from_str(&run.stderr).expect("JSON error");
    assert_eq!(error["code"], "missing_property");
    assert_eq!(error["property"], "replace");
    let run = expect(
        4,
        [
            "set",
            arg(&path),
            "/body/p[1]",
            "--replace",
            "cat",
            "--json",
        ],
    );
    let error: Value = serde_json::from_str(&run.stderr).expect("JSON error");
    assert_eq!(error["property"], "replace");
    // `set` still needs something to set.
    expect(2, ["set", arg(&path), "/body/p[1]"]);
    assert_eq!(
        std::fs::read(&path).unwrap(),
        before,
        "refusals write nothing"
    );

    let run = expect(
        0,
        [
            "remove",
            arg(&path),
            "/body/p[1]",
            "--prop",
            "revision.author=Bob",
            "--json",
        ],
    );
    assert_eq!(applied(&run)["results"][0]["changed"], true);
    assert_eq!(text_of(&path, "/revision[@author=Bob][@type=del]"), "fox");
}

/// `set --find T --replace R` rewrites the matches and reports their count
/// as OfficeCLI's `matched`; zero matches write nothing.
#[test]
fn find_and_replace_report_the_match_count() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "f.docx", None);
    expect(
        0,
        [
            "add",
            arg(&path),
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=the fox and the fox",
        ],
    );
    let run = expect(
        0,
        [
            "set",
            arg(&path),
            "/",
            "--find",
            "fox",
            "--replace",
            "cat",
            "--json",
        ],
    );
    let report = applied(&run);
    assert_eq!(report["results"][0]["matched"], 2);
    assert_eq!(report["results"][0]["changed"], true);
    assert_eq!(text_of(&path, "/body/p[1]"), json!("the cat and the cat"));
    let run = expect(
        0,
        ["set", arg(&path), "/", "--find", "fox", "--replace", "cat"],
    );
    assert!(run.stdout.contains("(0 matched)"), "{}", run.stdout);
    let before = std::fs::read(&path).expect("read");
    let run = expect(
        0,
        [
            "set",
            arg(&path),
            "/",
            "--prop",
            "find=absent",
            "--prop",
            "replace=x",
            "--json",
        ],
    );
    assert_eq!(applied(&run)["results"][0]["matched"], 0);
    assert_eq!(std::fs::read(&path).expect("read"), before);
}

#[test]
fn inline_ppt_titles_preserve_the_unknown_property_policy() {
    let dir = tempfile::tempdir().unwrap();
    let source = scratch(
        dir.path(),
        "inline.ppt",
        Some("microsoft-office/powerpoint/powerpoint-text-table.ppt"),
    );
    let original = std::fs::read(&source).unwrap();
    let diagnostic = json!({
        "error": "the element has no such property",
        "code": "unsupported_property",
        "property": "title",
        "item": 0,
    });
    let replacement = "title=Reviewer replacement";
    for (i, (title, warn, hide)) in [
        (replacement, false, false),
        (replacement, true, false),
        (replacement, true, true),
        ("title=Native PowerPoint feature fixture", false, false),
    ]
    .into_iter()
    .enumerate()
    {
        let out = dir.path().join(format!("out-{i}.ppt"));
        let mut args = vec!["set", arg(&source), "/slide[1]", "--prop", title];
        if hide {
            args.extend(["--prop", "hidden=true"]);
        }
        if warn {
            args.extend(["--unsupported", "warn"]);
        }
        args.extend(["--out", arg(&out), "--json"]);
        let run = expect(if warn { 9 } else { 4 }, args);
        if warn {
            let result = run.json();
            assert_eq!(result["results"][0]["warnings"], json!([diagnostic]));
            assert_eq!(result["summary"]["changed"], hide);
            if hide {
                let slide = expect(0, ["get", arg(&out), "/slide[1]", "--json"]).json();
                assert_eq!(slide["format"]["hidden"], true);
                assert_eq!(slide["preview"], "Native PowerPoint feature fixture");
            } else {
                assert!(std::fs::read(&out).unwrap() == original);
            }
        } else {
            assert!(run.stdout.is_empty());
            let error: Value = serde_json::from_str(&run.stderr).expect("JSON error");
            assert_eq!(error, diagnostic);
            assert!(!out.exists());
        }
        assert!(std::fs::read(&source).unwrap() == original);
    }
}

#[path = "cli/equation_inputs.rs"]
mod equation_inputs;
#[path = "cli/xlsx_effects.rs"]
mod xlsx_effects;

#[test]
fn unsupported_warn_applies_the_rest_and_exits_partial() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "w.xlsx", None);
    let before = std::fs::read(&path).expect("read");
    // The default refuses the whole command and writes nothing.
    let run = expect(
        4,
        [
            "set",
            arg(&path),
            "/Sheet1/A1",
            "--prop",
            "value=Total",
            "--prop",
            "sparkle=yes",
        ],
    );
    assert!(run.stderr.contains("property: sparkle"), "{}", run.stderr);
    assert_eq!(std::fs::read(&path).expect("read"), before);

    // `--unsupported warn` applies the value, warns and exits 9.
    let run = expect(
        9,
        [
            "set",
            arg(&path),
            "/Sheet1/A1",
            "--prop",
            "value=Total",
            "--prop",
            "sparkle=yes",
            "--unsupported",
            "warn",
            "--json",
        ],
    );
    let report = run.json();
    assert_eq!(report["results"][0]["success"], true);
    assert_eq!(report["results"][0]["changed"], true);
    let warnings = report["results"][0]["warnings"]
        .as_array()
        .expect("warnings");
    assert_eq!(warnings.len(), 1);
    assert_eq!(warnings[0]["code"], "unsupported_property");
    assert_eq!(warnings[0]["property"], "sparkle");
    assert_eq!(text_of(&path, "/Sheet1/A1"), json!("Total"));

    // Text output names the skipped property on stderr and the report line.
    let run = expect(
        9,
        [
            "set",
            arg(&path),
            "/Sheet1/A2",
            "--prop",
            "value=More",
            "--prop",
            "sparkle=yes",
            "--unsupported",
            "warn",
        ],
    );
    assert!(
        run.stderr.starts_with("warning[unsupported_property]:"),
        "{}",
        run.stderr
    );
    assert!(run.stderr.contains("  property: sparkle"), "{}", run.stderr);
    assert!(run.stdout.contains("(skipped: sparkle)"), "{}", run.stdout);

    // A clean call under warn exits 0; an invalid value still fails.
    expect(
        0,
        [
            "set",
            arg(&path),
            "/Sheet1/A3",
            "--prop",
            "value=3",
            "--unsupported",
            "warn",
        ],
    );
    let after = std::fs::read(&path).expect("read");
    expect(
        4,
        [
            "set",
            arg(&path),
            "/Sheet1/A3",
            "--prop",
            "font.bold=maybe",
            "--prop",
            "sparkle=yes",
            "--unsupported",
            "warn",
        ],
    );
    assert_eq!(std::fs::read(&path).expect("read"), after);

    // Batches take the policy per item and exit 9 when any item warned.
    let run = expect(
        9,
        [
            "batch",
            arg(&path),
            "--unsupported",
            "warn",
            "--json",
            "--commands",
            r#"[{"command":"set","path":"/Sheet1/B1","props":{"value":"x","sparkle":"y"}},
                {"command":"set","path":"/Sheet1/B2","props":{"value":"z"}}]"#,
        ],
    );
    let report = run.json();
    assert_eq!(report["summary"]["succeeded"], 2);
    assert_eq!(report["results"][0]["warnings"][0]["item"], 0);
    assert!(report["results"][1].get("warnings").is_none());
    assert_eq!(text_of(&path, "/Sheet1/B2"), json!("z"));
}

/// A `--unsupported warn` command that still fails after skipping prints the
/// skipped properties with its error, never the bare reduced failure.
#[test]
fn unsupported_warn_failures_name_the_skipped_properties() {
    let dir = tempfile::tempdir().expect("tempdir");
    let path = scratch(dir.path(), "w.pptx", None);
    expect(
        0,
        [
            "add",
            arg(&path),
            "/",
            "--type",
            "slide",
            "--prop",
            "layout=Blank",
        ],
    );
    let before = std::fs::read(&path).expect("read");
    let base = vec![
        "add",
        arg(&path),
        "/slide[1]",
        "--type",
        "chart",
        "--prop",
        "chartType=line",
        "--prop",
        "series1.trendline=linear",
        "--prop",
        "series1.categories=Sheet1!A2:A3",
        "--unsupported",
        "warn",
    ];
    let add = |extra: &[&'static str]| {
        let mut args = base.clone();
        args.extend_from_slice(extra);
        args
    };
    // Text: each skipped property as a warning, then the error with its own
    // property; the exit status is the failure's (4, property family).
    let run = expect(4, add(&[]));
    let error = run.stderr.find("error[missing_property]").expect("error");
    let warnings = &run.stderr[..error];
    assert!(
        warnings.starts_with("warning[unsupported_property]:"),
        "{}",
        run.stderr
    );
    assert!(warnings.contains("  property: series1.trendline"));
    assert!(warnings.contains("  property: series1.categories"));
    assert!(
        run.stderr[error..].contains("  property: data"),
        "{}",
        run.stderr
    );
    assert_eq!(std::fs::read(&path).expect("read"), before);

    // JSON: OfficeCLI's ErrorResult with the skipped properties as warnings.
    let run = expect(4, add(&["--json"]));
    let error: Value = serde_json::from_str(run.stderr.trim()).expect("ErrorResult");
    assert_eq!(error["code"], "missing_property");
    assert_eq!(error["property"], "data");
    let warnings = error["warnings"].as_array().expect("warnings");
    assert_eq!(warnings.len(), 2);
    assert_eq!(warnings[0]["code"], "unsupported_property");
    assert_eq!(warnings[0]["property"], "series1.trendline");
    assert_eq!(warnings[1]["property"], "series1.categories");

    // A failure with nothing skipped carries no warnings.
    let run = expect(
        4,
        [
            "add",
            arg(&path),
            "/slide[1]",
            "--type",
            "chart",
            "--prop",
            "chartType=line",
            "--unsupported",
            "warn",
            "--json",
        ],
    );
    let error: Value = serde_json::from_str(run.stderr.trim()).expect("ErrorResult");
    assert!(error.get("warnings").is_none(), "{error}");

    // The corpus form of the call now applies (exit 0, no warnings).
    expect(
        0,
        [
            "add",
            arg(&path),
            "/slide[1]",
            "--type",
            "chart",
            "--prop",
            "chartType=area",
            "--prop",
            "series1.name=Web",
            "--prop",
            "series1.values=50,60,70",
            "--prop",
            "series1.color=4472C4",
            "--unsupported",
            "warn",
        ],
    );

    // An atomic batch item that fails after skipping reports them too.
    let run = expect(
        4,
        [
            "batch",
            arg(&path),
            "--unsupported",
            "warn",
            "--json",
            "--commands",
            r#"[{"command":"add","parent":"/slide[1]","type":"chart",
                 "props":{"chartType":"line","series1.trendline":"linear"}}]"#,
        ],
    );
    let report = run.json();
    assert_eq!(report["results"][0]["code"], "missing_property");
    assert_eq!(
        report["results"][0]["warnings"][0]["property"],
        "series1.trendline"
    );
}

#[test]
fn recalculate_uses_the_full_tab_catalog_when_a_chart_precedes_the_worksheets() {
    for extension in ["xls", "xlsb", "xlsx"] {
        let file = fixture(&format!(
            "microsoft-office/excel/excel-values-formulas-chart.{extension}"
        ));
        let report = expect(0, ["recalculate", arg(&file), "--all", "--json"]).json();
        let cells = report["cells"].as_array().unwrap();
        assert_eq!(cells.len(), 16);
        assert_eq!(cells[0]["path"], "/Sheet1/D2", "{extension}");
        assert_eq!(cells[14]["path"], "/Sheet2/B3", "{extension}");
        assert_eq!(cells[15]["path"], "/Sheet2/B4", "{extension}");
        let text = expect(0, ["recalculate", arg(&file), "--all"]).stdout;
        assert!(text.contains(" /Sheet1/D2 ="), "{extension}");
        assert!(text.contains(" /Sheet2/B4 ="), "{extension}");
    }
}

/// `import`, `evaluate` and `recalculate`.
#[test]
fn import_evaluate_and_recalculate() {
    let dir = tempfile::tempdir().expect("tempdir");
    let workbook = dir.path().join("book.xlsx");
    expect(0, ["create", arg(&workbook)]);
    let source = dir.path().join("data.tsv");
    std::fs::write(&source, "name\tscore\nAda\t36\n").expect("write source");
    let run = expect(
        0,
        [
            "--json",
            "import",
            arg(&workbook),
            "/Sheet1",
            arg(&source),
            "--header",
            "--start-cell",
            "B2",
        ],
    );
    let summary = run.json();
    assert_eq!(summary["origin"], "B2");
    assert_eq!(summary["rows"], 2);
    assert_eq!(summary["numbers"], 1);
    assert_eq!(summary["changed"], true);
    let file = litchi_ops::open(&workbook).expect("reopen");
    let cell = file.get("/Sheet1/C3").expect("imported cell");
    assert_eq!(cell.view().text().expect("text").as_deref(), Some("36"));

    // Empty input is a no-op that does not rewrite the file.
    let empty = dir.path().join("empty.csv");
    std::fs::write(&empty, "").expect("write empty source");
    let before = std::fs::read(&workbook).expect("read");
    let run = expect(0, ["import", arg(&workbook), "/Sheet1", arg(&empty)]);
    assert_eq!(run.stdout.trim(), "No data to import");
    assert_eq!(std::fs::read(&workbook).expect("read"), before);

    // Formulas are written only on request, and evaluate computes them.
    let formulas = dir.path().join("formulas.csv");
    std::fs::write(&formulas, "2,=A10*21\n").expect("write formulas");
    expect(
        0,
        [
            "import",
            arg(&workbook),
            "/Sheet1/A10",
            arg(&formulas),
            "--formulas",
        ],
    );
    let run = expect(0, ["--json", "evaluate", arg(&workbook), "/Sheet1/B10"]);
    assert_eq!(
        run.json(),
        json!({"path": "/Sheet1/B10", "value": 42.0, "origin": "computed"})
    );
    let run = expect(0, ["--json", "recalculate", arg(&workbook), "--all"]);
    let report = run.json();
    assert_eq!(report["formulas"], 1);
    assert_eq!(report["uncached"], 1);
    assert_eq!(report["cells"][0]["computedValue"], 42.0);

    // Usage and typed refusals.
    expect(
        2,
        ["import", arg(&workbook), "/Sheet1", arg(&source), "--stdin"],
    );
    let run = expect(
        4,
        [
            "import",
            arg(&workbook),
            "/Sheet1",
            arg(&source),
            "--delimiter",
            ";;",
        ],
    );
    assert!(run.stderr.contains("single character"), "{}", run.stderr);
}

#[test]
fn merge_fills_templates_per_record() {
    let dir = tempfile::tempdir().expect("tempdir");
    let template = dir.path().join("letter.docx");
    expect(0, ["create", arg(&template)]);
    expect(
        0,
        [
            "add",
            arg(&template),
            "/body",
            "--type",
            "paragraph",
            "--prop",
            "text=Dear {{name}}, you owe {{ total }}.",
        ],
    );
    let read = |path: &Path| litchi_ops::open(path).expect("open").text().expect("text");

    // OfficeCLI's form: inline JSON, the output second.
    let single = dir.path().join("single.docx");
    let run = expect(
        0,
        [
            "--json",
            "merge",
            arg(&template),
            arg(&single),
            "--data",
            r#"{"name":"Ada","total":5200.00}"#,
        ],
    );
    let report = run.json();
    assert_eq!(report["replacedKeys"], 2);
    assert_eq!(report["replacements"], 2);
    assert_eq!(report["unresolvedPlaceholders"], json!([]));
    assert_eq!(read(&single), "Dear Ada, you owe 5200.00.");
    // An existing output is refused without --force.
    let run = expect(
        6,
        [
            "merge",
            arg(&template),
            arg(&single),
            "--data",
            r#"{"name":"x"}"#,
        ],
    );
    assert!(run.stderr.contains("file_exists"), "{}", run.stderr);
    let run = expect(
        0,
        [
            "merge",
            arg(&template),
            arg(&single),
            "--data",
            r#"{"name":"Grace"}"#,
            "--force",
        ],
    );
    assert!(run.stderr.contains("{{total}}"), "{}", run.stderr);
    assert_eq!(read(&single), "Dear Grace, you owe {{ total }}.");

    // CSV data: one output per record.
    let data = dir.path().join("people.csv");
    std::fs::write(&data, "name,total\nAda,1\nGrace,2\n").expect("write data");
    let pattern = dir.path().join("out-{n}.docx");
    let run = expect(
        0,
        [
            "--json",
            "merge",
            arg(&template),
            arg(&data),
            "--out",
            arg(&pattern),
        ],
    );
    assert_eq!(run.json()["records"], 2);
    assert_eq!(read(&dir.path().join("out-1.docx")), "Dear Ada, you owe 1.");
    assert_eq!(
        read(&dir.path().join("out-2.docx")),
        "Dear Grace, you owe 2."
    );
    // Several records need `{n}`.
    let run = expect(
        4,
        [
            "merge",
            arg(&template),
            arg(&data),
            "--out",
            arg(&single),
            "--force",
        ],
    );
    assert!(run.stderr.contains("invalid_argument"), "{}", run.stderr);
    // Missing keys can be emptied; the template is never changed.
    let emptied = dir.path().join("emptied.docx");
    expect(
        0,
        [
            "merge",
            arg(&template),
            arg(&emptied),
            "--data",
            "{}",
            "--missing",
            "empty",
        ],
    );
    assert_eq!(read(&emptied), "Dear , you owe .");
    assert_eq!(read(&template), "Dear {{name}}, you owe {{ total }}.");
    // Malformed data and unsupported templates have their own statuses.
    let run = expect(
        4,
        [
            "merge",
            arg(&template),
            arg(&emptied),
            "--data",
            "[1]",
            "--force",
        ],
    );
    assert!(run.stderr.contains("invalid_json"), "{}", run.stderr);
    // An XLSB template merges; an ODF drawing has no merge.
    let workbook = dir.path().join("book.xlsb");
    expect(0, ["create", arg(&workbook)]);
    let other = dir.path().join("other.xlsb");
    expect(0, ["merge", arg(&workbook), arg(&other), "--data", "{}"]);
    let drawing = dir.path().join("drawing.odg");
    expect(0, ["create", arg(&drawing)]);
    let copy = dir.path().join("copy.odg");
    expect(5, ["merge", arg(&drawing), arg(&copy), "--data", "{}"]);
}

#[test]
fn refresh_saves_only_changed_documents() {
    let dir = tempfile::tempdir().expect("tempdir");
    let document = dir.path().join("toc.docx");
    std::fs::copy(
        fixture("libreoffice-core/sw/qa/extras/ooxmlexport/data/multi-page-toc.docx"),
        &document,
    )
    .expect("copy");
    let before = std::fs::read(&document).expect("read");
    let report = expect(0, ["--json", "refresh", arg(&document)]).json();
    assert_eq!(report["changed"], false);
    assert_eq!(report["output"], Value::Null);
    assert_eq!(report["fields"][0]["type"], "TOC");
    assert_eq!(report["fields"][0]["status"], "unchanged");
    assert_eq!(std::fs::read(&document).expect("read"), before);
    expect(
        0,
        [
            "set",
            arg(&document),
            // The heading only: a find over `/body` would also change the
            // table's entry, which spans paragraphs.
            "/body/p[3]",
            "--find",
            "Chapter 2",
            "--replace",
            "Chapter Two",
        ],
    );
    let run = expect(0, ["refresh", arg(&document)]);
    assert!(run.stdout.starts_with("Refreshed: "), "{}", run.stdout);
    assert!(run.stdout.contains("refreshed TOC"), "{}", run.stdout);
    let text = litchi_ops::open(&document)
        .expect("open")
        .text()
        .expect("text");
    assert_eq!(text.matches("Chapter Two").count(), 2, "{text}");

    let workbook = dir.path().join("book.xlsx");
    expect(0, ["create", arg(&workbook)]);
    expect(
        0,
        ["set", arg(&workbook), "/Sheet1/A1", "--prop", "value=4"],
    );
    expect(
        0,
        [
            "set",
            arg(&workbook),
            "/Sheet1/A2",
            "--prop",
            "formula=A1*A1",
        ],
    );
    let report = expect(0, ["--json", "refresh", arg(&workbook)]).json();
    assert_eq!(report["fields"][0]["status"], "stale");
    assert_eq!(report["fields"][0]["path"], "Sheet1!A2");
    let report = expect(0, ["--json", "refresh", arg(&workbook), "--write-cache"]).json();
    assert_eq!(report["refreshed"], 1);
    let report = expect(0, ["--json", "refresh", arg(&workbook), "--write-cache"]).json();
    assert_eq!(report["changed"], false);
    let run = expect(4, ["refresh", arg(&workbook), "--clock", "2026-02-30"]);
    assert!(run.stderr.contains("invalid_value"), "{}", run.stderr);
}

/// `dump`, `raw`, `raw-set`, `add-part` and `validate`: the
/// dump replays through `batch`, the raw writes save in place, and the
/// statuses follow the code families.
#[test]
fn dump_and_raw_layer_verbs() {
    let directory = tempfile::tempdir().expect("temporary directory");
    let source = fixture("ooxml/docx/table_footnotes.docx");
    let dump = expect(0, ["dump", arg(&source)]);
    let items: Value = serde_json::from_str(dump.stdout.trim()).expect("a JSON array");
    assert_eq!(items[0], json!({"command": "meta", "dumpVersion": 2}));
    let expected = litchi_ops::open(&source).unwrap().dump().unwrap();
    assert_eq!(items, serde_json::to_value(&expected).unwrap());

    let script = directory.path().join("dump.json");
    let copy = directory.path().join("copy.docx");
    expect(0, ["dump", arg(&source), "--out", arg(&script)]);
    expect(0, ["create", arg(&copy)]);
    expect(0, ["batch", arg(&copy), "--input", arg(&script)]);
    assert_eq!(
        expect(0, ["view", arg(&copy), "text"]).stdout,
        expect(0, ["view", arg(&source), "text"]).stdout
    );

    let parts = expect(0, ["--json", "raw", arg(&copy)]).json();
    assert!(
        parts
            .as_array()
            .unwrap()
            .iter()
            .any(|part| part["name"] == "/word/document.xml")
    );
    assert!(
        expect(0, ["raw", arg(&copy), "/document"])
            .stdout
            .contains("<w:body")
    );
    expect(3, ["raw", arg(&copy), "/nothing"]);

    let added = expect(0, ["add-part", arg(&copy), "/document", "--type", "header"]);
    assert!(
        added.stdout.starts_with("Created header part: relId=rId"),
        "{}",
        added.stdout
    );
    expect(0, ["raw", arg(&copy), "/header[1]"]);
    let set = expect(
        0,
        [
            "raw-set",
            arg(&copy),
            "/document",
            "--xpath",
            "//w:body",
            "--action",
            "prepend",
            "--xml",
            "<w:p><w:r><w:t>Raw first</w:t></w:r></w:p>",
        ],
    );
    assert!(
        set.stdout
            .starts_with("raw-set applied: prepend at //w:body")
    );
    assert!(
        expect(0, ["view", arg(&copy), "text"])
            .stdout
            .contains("Raw first")
    );
    expect(
        3,
        [
            "raw-set",
            arg(&copy),
            "/document",
            "--xpath",
            "//w:tbl[9]",
            "--action",
            "remove",
        ],
    );
    expect(
        4,
        [
            "raw-set",
            arg(&copy),
            "/document",
            "--xpath",
            "//w:body",
            "--action",
            "frob",
        ],
    );

    let valid = expect(0, ["validate", arg(&copy)]);
    assert_eq!(valid.stdout.trim(), "Validation passed: no errors found.");
    let report = expect(0, ["--json", "validate", arg(&copy)]).json();
    assert_eq!(report["valid"], true);
    assert_eq!(report["format"], "docx");
    expect(
        3,
        [
            "dump",
            arg(&fixture("ooxml/pptx/line-chart.pptx")),
            "/slide[1]",
        ],
    );
    let ppt = expect(0, ["dump", arg(&fixture("ole/ppt/SampleShow.ppt"))]);
    assert_eq!(ppt.json()[1]["props"]["title"], "Title of the first slide");
}

#[test]
fn limit_options_raise_the_xls_and_xlsx_bounds() {
    let dir = tempfile::tempdir().expect("tempdir");

    // The XML attribute bound of an XLSX save is a global option; a bound
    // below what the workbook needs refuses the save and names it.
    let path = scratch(dir.path(), "limited.xlsx", None);
    let file = arg(&path);
    let run = litchi([
        "--xml-attribute-limit",
        "1",
        "set",
        file,
        "/Sheet1/A1",
        "--prop",
        "value=edited",
    ]);
    assert_ne!(run.status, 0, "{}", run.stderr);
    assert!(
        run.stderr
            .contains("suggestion: raise --xml-attribute-limit if the output size is acceptable\n"),
        "{}",
        run.stderr
    );
    expect(
        0,
        [
            "--xml-attribute-limit",
            "300000",
            "set",
            file,
            "/Sheet1/A1",
            "--prop",
            "value=edited",
        ],
    );
    assert_eq!(text_of(&path, "/Sheet1/A1"), "edited");

    let run = expect(
        4,
        [
            "--xml-attribute-limit",
            "0",
            "set",
            file,
            "/Sheet1/A1",
            "--prop",
            "value=x",
        ],
    );
    assert!(
        run.stderr
            .contains("--xml-attribute-limit must be between 1 and 1000000"),
        "{}",
        run.stderr
    );

    // A path-opened workbook past an external-link bound is refused at
    // open, so a read fails as an edit or a conversion does, and the error
    // names the option.
    let linked = dir.path().join("linked.xls");
    std::fs::copy(fixture("govdocs1/xls/728515.xls"), &linked).expect("copy fixture");
    let converted = dir.path().join("linked.xlsx");
    for args in [
        vec!["get", arg(&linked), "/"],
        vec!["view", arg(&linked), "text"],
        vec!["set", arg(&linked), "/sheet[1]/A1", "--prop", "value=x"],
        vec!["convert", arg(&linked), arg(&converted)],
    ] {
        let run = litchi(&args);
        assert_ne!(run.status, 0, "{args:?}: {}", run.stdout);
        assert!(
            run.stderr
                .contains("suggestion: raise --xls-max-external-sheets if the input is trusted\n"),
            "{args:?}: {}",
            run.stderr
        );
        let mut raised = vec!["--xls-max-external-sheets", "342"];
        raised.extend(args);
        expect(0, raised);
    }

    // The XLS external-link bounds are checked when the run starts.
    let run = expect(
        4,
        [
            "--xls-max-external-sheets",
            "0",
            "get",
            arg(&fixture("govdocs1/xls/728515.xls")),
            "/",
        ],
    );
    assert!(
        run.stderr
            .contains("--xls-max-external-sheets must be between 1 and 65535"),
        "{}",
        run.stderr
    );
    expect(
        0,
        [
            "--xls-max-external-sheets",
            "342",
            "--xls-max-cached-cells",
            "1048576",
            "get",
            arg(&fixture("govdocs1/xls/728515.xls")),
            "/",
        ],
    );
}

#[test]
fn biff8_upgrade_reports_record_losses_and_protects_the_source_path() {
    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("original.xls");
    let output = dir.path().join("editable.xls");
    let original = std::fs::read(fixture("govdocs1/xls/600796.xls")).unwrap();
    std::fs::write(&input, &original).unwrap();
    assert_ne!(
        litchi(["convert", arg(&input), arg(&input), "--upgrade-biff8"]).status,
        0
    );
    assert_eq!(std::fs::read(&input).unwrap(), original);
    let document = expect(
        0,
        [
            "convert",
            arg(&input),
            arg(&output),
            "--upgrade-biff8",
            "--json",
        ],
    )
    .json();
    let findings = document["findings"].as_array().unwrap();
    let printer = findings
        .iter()
        .find(|f| f["location"]["record_type"] == 0x004d)
        .unwrap();
    assert_eq!(printer["category"], "print_settings");
    assert_eq!(printer["severity"], "dropped");
    assert_eq!(printer["location"]["kind"], "biff_records");
    assert_eq!(printer["location"]["count"], 3);
    assert!(printer["location"]["offset"].is_number());
    assert_eq!(printer["reason"], json!({"kind": "not_yet_supported"}));
    assert!(document["converted"]["text"].as_u64().unwrap() > 0);
    assert!(document["converted"]["cell_styles"].as_u64().unwrap() > 0);
    assert!(
        litchi_ops::open(&output)
            .unwrap()
            .text()
            .unwrap()
            .contains("SPTR S-BAND ANTENNA")
    );
    let retry = dir.path().join("second.xls");
    let result = expect(
        5,
        [
            "convert",
            arg(&output),
            arg(&retry),
            "--upgrade-biff8",
            "--json",
        ],
    );
    let error: Value = serde_json::from_str(&result.stderr).unwrap();
    assert_eq!(error["code"], "unsupported_capability");
    assert_eq!(
        error["error"],
        "a BIFF8 upgrade requires an Excel 4.0 worksheet or Excel 5.0/95 workbook"
    );
    assert!(!retry.exists());
}

#[test]
fn conversion_finding_json_keeps_location_and_reason_fields() {
    use litchi_ops::conversion::{Category, Finding, Location, Reason};
    let finding = Finding::dropped(
        Category::EmbeddedObjects,
        Location::Document,
        Reason::OmittedCompoundEntry {
            name: "ObjectPool".to_owned(),
        },
    );
    assert_eq!(
        serde_json::to_value(&finding).unwrap(),
        json!({
            "category": "embedded_objects", "severity": "dropped", "location": {"kind": "document"},
            "reason": {"kind": "omitted_compound_entry", "name": "ObjectPool"}
        })
    );
    let finding = Finding::degraded(
        Category::Comments,
        Location::Cell {
            sheet: 0,
            row: 2,
            column: 1,
        },
        Reason::CommentAuthorNormalized,
    );
    assert_eq!(
        serde_json::to_value(&finding).unwrap(),
        json!({
            "category": "comments", "severity": "degraded", "location": {"kind": "cell", "sheet": 0, "row": 2, "column": 1},
            "reason": {"kind": "comment_author_normalized"}
        })
    );
}

#[test]
fn excel_binary_links_are_writable_by_set_and_batch() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("book.xlsb");
    std::fs::copy(fixture("microsoft-office/excel/excel-metadata.xlsb"), &path).unwrap();
    let cell = "/sheet[1]/C3";
    expect(
        0,
        [
            "set",
            arg(&path),
            cell,
            "--prop",
            "value=Link text",
            "--prop",
            "link=https://example.org",
        ],
    );
    expect(
        0,
        ["set", arg(&path), cell, "--prop", "screenTip=Read this"],
    );
    let commands = r#"[{"op":"set","path":"/sheet[1]/C3","props":{"value":"Updated","url":"https://example.org/report","tooltip":"Report"}}]"#;
    expect(0, ["batch", arg(&path), "--commands", commands]);
    let book = litchi_ops::open(&path).unwrap();
    let link = book.get(cell).unwrap();
    assert_eq!(link.view().text().unwrap().as_deref(), Some("Updated"));
    let properties = link
        .view()
        .format()
        .unwrap()
        .map(|p| (p.key(), p.to_string()))
        .collect::<std::collections::BTreeMap<_, _>>();
    assert_eq!(properties["link"], "https://example.org/report");
    assert_eq!(properties["tooltip"], "Report");
}

#[test]
fn presentation_text_and_frame_properties_are_writable_by_set_and_batch() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("shapes.pptx");
    std::fs::copy(fixture("ooxml/pptx/shapes.pptx"), &path).unwrap();
    let shape = "/slide[1]/shape[1]";
    expect(
        0,
        [
            "set",
            arg(&path),
            shape,
            "--prop",
            "rotation=15",
            "--prop",
            "autoFit=normal",
            "--prop",
            "fontScale=80%",
            "--prop",
            "margin=1pt,2pt,3pt,4pt",
        ],
    );
    let before = std::fs::read(&path).unwrap();
    let unsupported = r#"[
        {"op":"set","path":"/slide[1]/shape[1]/paragraph[1]","props":{"rotation":"15"}}
    ]"#;
    let run = expect(
        4,
        ["batch", arg(&path), "--commands", unsupported, "--json"],
    );
    assert!(
        run.stderr.contains("unsupported_property"),
        "{}",
        run.stderr
    );
    assert_eq!(std::fs::read(&path).unwrap(), before);

    let commands = r#"[
        {"op":"set","path":"/slide[1]/shape[1]","props":{"lineSpacing":"1.25x","spaceBefore":"6pt"}},
        {"op":"set","path":"/slide[1]/shape[1]/paragraph[1]/run[1]","props":{"highlight":"FFFF00","baseline":"30%"}}
    ]"#;
    expect(0, ["batch", arg(&path), "--commands", commands]);

    // A batch with an out-of-domain value fails before anything is written.
    let before = std::fs::read(&path).unwrap();
    let rejected = r#"[
        {"op":"set","path":"/slide[1]/shape[1]","props":{"flipH":"true"}},
        {"op":"set","path":"/slide[1]/shape[1]","props":{"fontScale":"150%"}}
    ]"#;
    let run = expect(4, ["batch", arg(&path), "--commands", rejected, "--json"]);
    assert!(run.stderr.contains("invalid_value"), "{}", run.stderr);
    assert_eq!(std::fs::read(&path).unwrap(), before);

    let deck = litchi_ops::open(&path).unwrap();
    let format = |path: &str| {
        deck.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .map(|p| (p.key().to_owned(), p.to_string()))
            .collect::<std::collections::BTreeMap<_, _>>()
    };
    let frame = format(shape);
    assert_eq!(frame["rotation"], "15");
    assert_eq!(frame["autoFit"], "normal");
    assert_eq!(frame["fontScale"], "80%");
    assert_eq!(frame["margin"], "1pt,2pt,3pt,4pt");
    assert!(!frame.contains_key("flipH"));
    let paragraph = format("/slide[1]/shape[1]/paragraph[1]");
    assert_eq!(paragraph["lineSpacing"], "1.25x");
    assert_eq!(paragraph["spaceBefore"], "6pt");
    let run = format("/slide[1]/shape[1]/paragraph[1]/run[1]");
    assert_eq!(run["highlight"], "#FFFF00");
    assert_eq!(run["baseline"], "30%");
}

#[test]
fn ppt_shape_add_honors_zorder_without_a_position() {
    let directory = tempfile::tempdir().unwrap();
    let path = scratch(
        directory.path(),
        "order.ppt",
        Some("ole/ppt/SampleShow.ppt"),
    );
    let add = [
        "add",
        arg(&path),
        "/slide[1]",
        "--type",
        "shape",
        "--prop",
        "width=2in",
        "--prop",
        "height=1in",
        "--prop",
        "text=First",
        "--prop",
        "zorder=1",
    ];
    expect(0, add);
    let file = litchi_ops::open(&path).unwrap();
    let first = file.get("/slide[1]/shape[1]").unwrap();
    assert_eq!(first.view().text().unwrap().as_deref(), Some("First"));
    let before = std::fs::read(&path).unwrap();
    for placement in [
        ["--index", "0"],
        ["--before", "/slide[1]/shape[1]"],
        ["--after", "/slide[1]/shape[1]"],
    ] {
        expect(5, add.into_iter().chain(placement));
        assert_eq!(std::fs::read(&path).unwrap(), before);
    }
}

#[test]
fn blank_ppt_slide_refusal_explains_the_drawing_conflict() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("conflict.ppt");
    let mut bytes = std::fs::read(fixture("ole/ppt/SampleShow.ppt")).unwrap();
    // Give the first OfficeArtFDG the ID that the drawing group will
    // allocate to the new slide, without changing the cluster table.
    let header = [0x10, 0, 0x08, 0xf0, 8, 0, 0, 0];
    let pos = bytes
        .windows(header.len())
        .position(|w| w == header)
        .unwrap();
    bytes[pos] = 0x70;
    std::fs::write(&path, &bytes).unwrap();

    let file = litchi_ops::open(&path).unwrap();
    let error = file
        .add("/", litchi_ops::NewNode::wire("slide"))
        .err()
        .unwrap();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    assert!(
        error.message().contains("shape identifier clusters"),
        "{error}"
    );

    let run = expect(5, ["add", arg(&path), "/", "--type", "slide", "--json"]);
    let json: Value = serde_json::from_str(&run.stderr).unwrap();
    assert_eq!(json["code"], "unsupported_capability");
    assert_eq!(json["error"], error.message());
    assert_eq!(std::fs::read(path).unwrap(), bytes);
}

#[cfg(unix)]
#[test]
fn view_refuses_a_fifo_without_waiting_for_a_writer() {
    use std::time::{Duration, Instant};
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("input.pages");
    assert!(
        Command::new("mkfifo")
            .arg(&path)
            .status()
            .unwrap()
            .success()
    );
    let mut child = Command::new(BIN)
        .args(["view", arg(&path), "--json"])
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();
    let start = Instant::now();
    while child.try_wait().unwrap().is_none() {
        if start.elapsed() > Duration::from_secs(3) {
            child.kill().unwrap();
            child.wait().unwrap();
            panic!("view blocked opening a FIFO");
        }
        std::thread::sleep(Duration::from_millis(10));
    }
    let run = finish(child.wait_with_output().unwrap());
    assert_eq!(run.status, 6);
    let error: Value = serde_json::from_str(&run.stderr).unwrap();
    assert_eq!(error["code"], "io_error");
}

#[cfg(target_os = "linux")]
#[test]
fn import_accepts_piped_process_descriptors() {
    use std::io::Write as _;
    let dir = tempfile::tempdir().unwrap();
    let sheet = fixture("ooxml/xlsx/SimpleNormal.xlsx");
    let out = dir.path().join("out.xlsx");
    for input in ["/dev/stdin", "/dev/fd/0", "/proc/self/fd/0"] {
        let mut child = Command::new(BIN)
            .args([
                "import",
                arg(&sheet),
                "/Sheet1",
                input,
                "--out",
                arg(&out),
                "--json",
            ])
            .stdin(Stdio::piped())
            .stderr(Stdio::piped())
            .stdout(Stdio::piped())
            .spawn()
            .unwrap();
        child.stdin.take().unwrap().write_all(b"data,22\n").unwrap();
        let run = finish(child.wait_with_output().unwrap());
        assert_eq!(run.status, 0, "{input}: {}", run.stderr);
        assert_eq!(
            litchi_ops::open(&out)
                .unwrap()
                .get("/Sheet1/A1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("data")
        );
    }
}

#[cfg(unix)]
#[test]
fn secondary_inputs_refuse_writerless_fifos() {
    use std::time::{Duration, Instant};
    let dir = tempfile::tempdir().unwrap();
    let fifo = dir.path().join("pipe.csv");
    assert!(
        Command::new("mkfifo")
            .arg(&fifo)
            .status()
            .unwrap()
            .success()
    );
    let src = format!("src={}", arg(&fifo));
    let sheet = scratch(
        dir.path(),
        "source.xlsx",
        Some("ooxml/xlsx/SimpleNormal.xlsx"),
    );
    let deck = scratch(
        dir.path(),
        "source.pptx",
        Some("unified-ops/acceptance-fixtures/modern-comments.pptx"),
    );
    let out = dir.path().join("out.xlsx");
    let cases: &[&[&str]] = &[
        &["batch", arg(&sheet), "--input", arg(&fifo)],
        &["merge", arg(&sheet), arg(&fifo), "--out", arg(&out)],
        &[
            "add-part",
            arg(&sheet),
            "/",
            "--type",
            "custom",
            "--name",
            "/foo.xml",
            "--content-type",
            "text/xml",
            "--relationship",
            "urn:foo",
            "--data",
            arg(&fifo),
        ],
        &[
            "add",
            arg(&deck),
            "/slide[1]",
            "--type",
            "picture",
            "--prop",
            &src,
        ],
    ];
    let mut failures = Vec::new();
    for args in cases {
        let mut child = Command::new(BIN)
            .args(*args)
            .arg("--json")
            .stderr(Stdio::piped())
            .spawn()
            .unwrap();
        let start = Instant::now();
        while child.try_wait().unwrap().is_none() {
            if start.elapsed() > Duration::from_secs(2) {
                child.kill().unwrap();
                break;
            }
            std::thread::sleep(Duration::from_millis(10));
        }
        let output = child.wait_with_output().unwrap();
        if output.status.code() != Some(6)
            || !String::from_utf8_lossy(&output.stderr).contains("io_error")
        {
            failures.push((args[0], output));
        }
    }
    assert!(failures.is_empty(), "{failures:?}");
}
