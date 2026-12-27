//! Exercise equation writing through the features selected by the CLI.
use super::{arg, expect, json, scratch};

const SLIDE: &str = "/slide[1]";
const EQUATION: &str = "/slide[1]/equation[1]";
const SHAPE_EQUATION: &str = "/slide[1]/shape[1]/equation[1]";
const MCE: &str = "libreoffice-core/oox/qa/unit/data/import-mce.pptx";

#[test]
fn change_a_shape_equation_and_reapply_its_reported_sources() {
    let dir = tempfile::tempdir().unwrap();
    let source = scratch(dir.path(), "equation.pptx", Some(MCE));
    let file = arg(&source);
    let get = || expect(0, ["get", file, SHAPE_EQUATION, "--json"]).json();
    let original = std::fs::read(file).unwrap();
    let value = get();
    for key in ["latex", "Formula", "omml"] {
        let field = if key == "omml" { key } else { "latex" };
        let assignment = format!("{key}={}", value["format"][field].as_str().unwrap());
        expect(0, ["set", file, SHAPE_EQUATION, "--prop", &assignment]);
        assert!(std::fs::read(file).unwrap() == original, "{key}");
    }
    expect(0, ["set", file, SHAPE_EQUATION, "--prop", "Formula=y"]);
    assert_eq!(get()["format"]["latex"], "y");
    let items = json!([
        {"command":"set", "path":SHAPE_EQUATION, "props":{"formula":"x"}},
        {"command":"set", "path":SHAPE_EQUATION, "props":{"latex":"y"}}
    ]);
    expect(0, ["batch", file, "--commands", &items.to_string()]);
    assert_eq!(get()["format"]["latex"], "y");
    for (first, second) in [("formula=x", "latex=y"), ("latex=y", "formula=x")] {
        let before = std::fs::read(file).unwrap();
        expect(
            4,
            [
                "set",
                file,
                SHAPE_EQUATION,
                "--prop",
                first,
                "--prop",
                second,
            ],
        );
        assert!(std::fs::read(file).unwrap() == before);
    }
}

#[test]
fn write_and_remove_a_slide_equation() {
    let dir = tempfile::tempdir().unwrap();
    let source = scratch(dir.path(), "math.pptx", None);
    let file = arg(&source);
    expect(0, ["add", file, "/", "--type", "slide"]);
    expect(
        0,
        [
            "add",
            file,
            SLIDE,
            "--type",
            "equation",
            "--prop",
            "latex=x",
            "--prop",
            "size=20pt",
        ],
    );
    let query = || expect(0, ["query", file, "equation", "--json"]).json();
    assert_eq!(query()["results"][0]["format"]["latex"], "x");
    let omml = "omml=<m:oMath><m:r><m:t>z</m:t></m:r></m:oMath>";
    expect(0, ["set", file, EQUATION, "--prop", omml]);
    assert_eq!(query()["results"][0]["format"]["latex"], "z");
    let dump = expect(0, ["dump", file]);
    assert!(dump.stderr.contains("omitted equations on /slide[1]"));
    expect(0, ["remove", file, EQUATION]);
    assert_eq!(query()["matches"], 0);
}

#[test]
fn shape_geometry_is_skipped_by_name_but_invalid_sizes_fail() {
    let dir = tempfile::tempdir().unwrap();
    let parent = "/slide[1]/shape[2]";
    for (key, value) in [
        ("Size", "12pt"),
        ("X", "1cm"),
        ("y", "2cm"),
        ("Size", "0pt"),
    ] {
        for mode in ["single", "atomic", "best"] {
            let source = scratch(
                dir.path(),
                "sample.pptx",
                Some("microsoft-office/powerpoint/powerpoint-fonts-math-handout.pptx"),
            );
            let file = arg(&source);
            let assignment = format!("{key}={value}");
            let items = json!([{"command":"add","parent":parent,"type":"equation","props":{"formula":"w", (key): value}}]).to_string();
            let mut args = match mode {
                "single" => vec![
                    "add",
                    file,
                    parent,
                    "--type",
                    "equation",
                    "--prop",
                    &assignment,
                    "--prop",
                    "formula=w",
                ],
                "atomic" => vec!["batch", file, "--commands", &items],
                _ => vec!["batch", file, "--commands", &items, "--best-effort"],
            };
            args.extend(["--unsupported", "warn", "--json"]);
            let invalid = value == "0pt";
            let original = std::fs::read(file).unwrap();
            let run = expect(if invalid && mode != "best" { 4 } else { 9 }, args);
            if invalid {
                let error = format!("{}{}", run.stdout, run.stderr);
                assert!(
                    error.contains("invalid_value") && error.contains(key),
                    "{error}"
                );
                assert!(std::fs::read(file).unwrap() == original);
            } else {
                let report = run.json();
                let warning = &report["results"][0]["warnings"][0];
                assert_eq!(warning["code"], "unsupported_property", "{report}");
                assert_eq!(warning["property"], key);
                let equation = expect(0, ["get", file, EQUATION, "--json"]).json();
                assert_eq!(equation["format"]["latex"], "w");
            }
        }
    }
}

#[cfg(not(feature = "equation"))]
#[test]
fn unsupported_mtef_never_masks_a_native_source() {
    const MTEF: &str = "HAAAAAIAbcENAAAAAAAAAAAAAAAAAAAAAAAAAAMBAQMACgECiDIAAAA=";
    let dir = tempfile::tempdir().unwrap();
    for add in [true, false] {
        for key in ["FoRmUlA", "LaTeX", "OmMl"] {
            let value = if key == "OmMl" {
                "<m:oMath><m:r><m:t>z</m:t></m:r></m:oMath>"
            } else {
                "z"
            };
            for first in [true, false] {
                let source = format!("{key}={value}");
                let disabled = format!("MteF={MTEF}");
                let (a, b) = if first {
                    (&source, &disabled)
                } else {
                    (&disabled, &source)
                };
                for mode in ["single", "atomic", "best"] {
                    let path = scratch(dir.path(), "math.pptx", Some(MCE));
                    let file = arg(&path);
                    let mut item = if add {
                        json!({"command":"add","type":"equation","parent":SLIDE})
                    } else {
                        json!({"command":"set","path":EQUATION})
                    };
                    item["props"] = if first {
                        json!({(key):value,"MteF":MTEF})
                    } else {
                        json!({"MteF":MTEF,(key):value})
                    };
                    let commands = json!([item]).to_string();
                    let mut args = match mode {
                        "single" if add => vec![
                            "add", file, SLIDE, "--type", "equation", "--prop", a, "--prop", b,
                        ],
                        "single" => vec!["set", file, EQUATION, "--prop", a, "--prop", b],
                        "best" => vec!["batch", file, "--commands", &commands, "--best-effort"],
                        _ => vec!["batch", file, "--commands", &commands],
                    };
                    args.extend(["--unsupported", "warn", "--json"]);
                    let result = expect(9, args).json();
                    let warnings = result["results"][0]["warnings"].as_array().unwrap();
                    assert_eq!(warnings.len(), 1, "{result}");
                    assert_eq!(warnings[0]["property"], "MteF");
                    let target = if add {
                        "/slide[1]/equation[2]"
                    } else {
                        EQUATION
                    };
                    let value = expect(0, ["get", file, target, "--json"]).json();
                    assert_eq!(value["format"]["latex"], "z", "{value}");
                }
            }
        }
    }
}

#[test]
fn malformed_slide_equations_name_the_input() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "math.pptx", Some(MCE));
    let before = std::fs::read(&path).unwrap();
    for (key, value) in [
        ("OmMl", "<m:oMath>"),
        ("OmMl", "<math><mi>x</mi></math>"),
        ("LaTeX", r"\frac{x}"),
        ("FoRmUlA", r"\frac{x}"),
    ] {
        let prop = format!("{key}={value}");
        for add in [true, false] {
            let file = arg(&path);
            let mut args = if add {
                vec!["add", file, SLIDE, "--type", "equation"]
            } else {
                vec!["set", file, EQUATION]
            };
            args.extend(["--prop", &prop, "--unsupported", "warn", "--json"]);
            let run = expect(4, args);
            let error: serde_json::Value = serde_json::from_str(&run.stderr).unwrap();
            assert_eq!(error["code"], "invalid_value");
            assert_eq!(error["property"], key);
            assert!(std::fs::read(file).unwrap() == before);
        }
    }
}

#[test]
fn text_that_mentions_math_is_not_an_equation() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "notes.pptx", None);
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
            "layout=Blank",
        ],
    );
    expect(
        0,
        [
            "add",
            file,
            SLIDE,
            "--type",
            "shape",
            "--prop",
            "width=8cm",
            "--prop",
            "height=2cm",
            "--prop",
            "text=Write m:oMath and oleObj Equation.DSMT4 here",
        ],
    );
    let dump = expect(0, ["dump", file]);
    assert!(!dump.stderr.contains("equations"), "{}", dump.stderr);
    assert!(dump.stdout.contains("m:oMath"));
}

#[test]
fn whitespace_is_not_an_equation_source() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "math.pptx", Some(MCE));
    let before = std::fs::read(&path).unwrap();
    for prop in ["latex=  ", "FoRmUla=\t "] {
        let run = expect(
            4,
            [
                "set",
                arg(&path),
                EQUATION,
                "--prop",
                prop,
                "--unsupported",
                "warn",
                "--json",
            ],
        );
        assert!(run.stderr.contains("invalid_value"));
        assert!(std::fs::read(&path).unwrap() == before);
    }
    expect(
        0,
        ["set", arg(&path), EQUATION, "--prop", r"latex=\text{a b}"],
    );
}

#[cfg(not(feature = "equation"))]
#[test]
fn disabled_equation_properties_are_not_advertised() {
    for format in ["doc", "ppt", "xls", "xlsx", "pptx", "docx"] {
        for args in [
            vec!["schema", format, "--json"],
            vec!["capabilities", "--format", format, "--json"],
        ] {
            let report = expect(0, args).json();
            let eq = report["elements"]
                .as_array()
                .unwrap()
                .iter()
                .find(|e| e["element"] == "equation")
                .unwrap();
            let native = matches!(format, "pptx" | "docx");
            assert_eq!(eq["operations"]["add"], native, "{format} {eq}");
            assert_eq!(eq["operations"]["set"], native, "{format} {eq}");
            let latex = &eq["properties"]["latex"];
            assert_eq!(latex["set"], native);
            if !native {
                assert!(latex.get("aliases").is_none());
            }
            assert_eq!(
                eq["properties"]["mtef"]["get"],
                matches!(format, "ppt" | "xls"),
                "{format}"
            );
            assert_eq!(
                eq["operations"]["remove"],
                !matches!(format, "ppt" | "xlsx"),
                "{format}"
            );
            assert_eq!(latex["get"], matches!(format, "doc" | "pptx"), "{format}");
        }
    }
}

#[cfg(not(feature = "equation"))]
#[test]
fn unavailable_writers_name_the_source_and_build_option() {
    let dir = tempfile::tempdir().unwrap();
    for (ext, parent) in [
        ("doc", "/body/p[1]"),
        ("ppt", SLIDE),
        ("xls", "/Sheet1"),
        ("xlsx", "/Sheet1"),
    ] {
        let path = scratch(dir.path(), &format!("test.{ext}"), None);
        let file = arg(&path);
        if ext == "ppt" {
            expect(0, ["add", file, "/", "--type", "slide"]);
        }
        if ext == "doc" {
            expect(
                0,
                ["add", file, "/body", "--type", "p", "--prop", "text=Prefix"],
            );
        }
        for key in ["LaTeX", "FoRmUlA", "OMmL"] {
            let source = format!("{key}=x");
            let run = expect(
                4,
                [
                    "add", file, parent, "--type", "equation", "--prop", &source, "--json",
                ],
            );
            let err: serde_json::Value = serde_json::from_str(&run.stderr).unwrap();
            assert_eq!(err["code"], "unsupported_property");
            assert_eq!(err["property"], key);
            assert!(
                err["suggestion"]
                    .as_str()
                    .unwrap()
                    .contains("--features equation")
            );
        }
    }
}

#[test]
fn word_conversion_errors_preserve_the_source_spelling() {
    let dir = tempfile::tempdir().unwrap();
    let source = scratch(
        dir.path(),
        "math.docx",
        Some("microsoft-office/word/word-math-navigation.docx"),
    );
    for (key, text) in [("LaTeX", r"\frac{x}"), ("OmML", "<m:oMath>")] {
        let assignment = format!("{key}={text}");
        let run = expect(
            4,
            [
                "set",
                arg(&source),
                "/body/oMathPara[1]",
                "--prop",
                &assignment,
                "--json",
            ],
        );
        let error: serde_json::Value = serde_json::from_str(&run.stderr).unwrap();
        assert_eq!(error["property"], key);
    }
}

#[cfg(feature = "equation")]
#[test]
fn conflicting_enabled_equation_sources_are_atomic() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "math.pptx", Some(MCE));
    let file = arg(&path);
    let before = std::fs::read(file).unwrap();
    let raw = "MteF=HAAAAAIAbcENAAAAAAAAAAAAAAAAAAAAAAAAAAMBAQMACgECiDIAAAA=";
    for text in ["FoRmUlA=z", "LaTeX=z"] {
        for (a, b) in [(text, raw), (raw, text)] {
            let run = expect(
                4,
                [
                    "add",
                    file,
                    SLIDE,
                    "--type",
                    "equation",
                    "--prop",
                    a,
                    "--prop",
                    b,
                    "--unsupported",
                    "warn",
                    "--json",
                ],
            );
            assert!(run.stderr.contains("invalid_argument"), "{}", run.stderr);
            assert!(std::fs::read(file).unwrap() == before);
        }
    }
}

#[cfg(not(feature = "equation"))]
#[test]
fn existing_ole_equations_name_the_disabled_source_and_build_flag() {
    let dir = tempfile::tempdir().unwrap();
    for (name, fixture, path) in [
        (
            "math.docx",
            "libreoffice-core/sw/qa/core/data/ooxml/pass/fdo78906.docx",
            "/body/p[1]/equation[1]",
        ),
        (
            "math.pptx",
            "libreoffice-core/sd/qa/unit/data/pptx/tdf169088.pptx",
            EQUATION,
        ),
    ] {
        let target = scratch(dir.path(), name, Some(fixture));
        let file = arg(&target);
        let before = std::fs::read(file).unwrap();
        for key in ["FoRmUlA", "LaTeX", "OmMl", "MtEf"] {
            let value = match key {
                "OmMl" => "<m:oMath><m:r><m:t>z</m:t></m:r></m:oMath>",
                "MtEf" => "QQ==",
                _ => "z",
            };
            let source = format!("{key}={value}");
            let result = expect(4, ["set", file, path, "--prop", &source, "--json"]);
            let err: serde_json::Value = serde_json::from_str(&result.stderr).unwrap();
            assert_eq!(err["code"], "unsupported_property", "{err}");
            assert_eq!(err["property"], key);
            assert!(
                err["suggestion"]
                    .as_str()
                    .unwrap()
                    .contains("--features equation")
            );
            assert_eq!(std::fs::read(file).unwrap(), before);
        }
    }
}

#[cfg(not(feature = "equation"))]
#[test]
fn unavailable_ole_replacement_keeps_the_requested_placement() {
    let dir = tempfile::tempdir().unwrap();
    for mode in ["single", "atomic", "best"] {
        let target = scratch(
            dir.path(),
            "math.pptx",
            Some("libreoffice-core/sd/qa/unit/data/pptx/tdf169088.pptx"),
        );
        let file = arg(&target);
        let commands = json!([{"command":"set","path":EQUATION,"props":{"FoRmUlA":"x","X":"4cm"}}])
            .to_string();
        let mut args = match mode {
            "single" => vec![
                "set",
                file,
                EQUATION,
                "--prop",
                "X=4cm",
                "--prop",
                "FoRmUlA=x",
            ],
            "best" => vec!["batch", file, "--commands", &commands, "--best-effort"],
            _ => vec!["batch", file, "--commands", &commands],
        };
        args.extend(["--unsupported", "warn", "--json"]);
        let result = expect(9, args).json();
        assert_eq!(result["results"][0]["warnings"][0]["property"], "FoRmUlA");
        let value = expect(0, ["get", file, EQUATION, "--json"]).json();
        assert_eq!(value["format"]["x"], "4cm");
    }
}
