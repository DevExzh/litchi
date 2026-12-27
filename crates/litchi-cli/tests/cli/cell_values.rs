//! Cell values from command-line assignments and JSON batches.

use super::{applied, arg, expect, scratch};
use serde_json::json;

#[test]
fn cell_values_distinguish_cli_numbers_from_text_and_json() {
    let dir = tempfile::tempdir().unwrap();
    for ext in ["xlsx", "xlsb", "xls", "ods", "numbers"] {
        let path = scratch(dir.path(), &format!("values.{ext}"), None);
        let file = arg(&path);
        let sheet = if ext == "numbers" {
            "/sheet[1]/table[1]"
        } else {
            "/Sheet1"
        };
        let cell = |address| format!("{sheet}/{address}");
        let set = |at, props: &[&str]| {
            let target = cell(at);
            let args = ["set", file, &target, "--json"]
                .into_iter()
                .chain(props.iter().flat_map(|prop| ["--prop", *prop]));
            applied(&expect(0, args))
        };
        let kind = |at| {
            expect(0, ["get", file, &cell(at), "--json"]).json()["format"]["type"]
                .as_str()
                .unwrap()
                .to_ascii_lowercase()
        };

        set("A1", &["value=+3"]);
        assert_eq!(kind("A1"), "number", "{ext}");
        let before = std::fs::read(file).unwrap();
        for pair in [["type=number", "value=3.00"], ["value=3.00", "type=number"]] {
            assert_eq!(set("A1", &pair)["results"][0]["changed"], false, "{ext}");
        }
        let report = set("A1", &["value=3.00"]);
        assert_eq!(report["results"][0]["changed"], false, "{ext}: {report}");
        assert_eq!(before, std::fs::read(file).unwrap(), "{ext}");
        for pair in [["text=abc", "value=3"], ["value=abc", "text=3"]] {
            expect(
                4,
                [
                    "set",
                    file,
                    &cell("A1"),
                    "--prop",
                    pair[0],
                    "--prop",
                    pair[1],
                ],
            );
            assert_eq!(before, std::fs::read(file).unwrap(), "{ext}");
        }
        for pair in [["value=3", "type=string"], ["type=string", "value=3"]] {
            set("A2", &pair);
            assert!(
                matches!(kind("A2").as_str(), "text" | "sharedstring" | "string"),
                "{ext}"
            );
            set("A2", &["value=3"]);
            assert_eq!(kind("A2"), "number", "{ext}");
        }

        let commands = json!([
            {"command":"set", "path":cell("A3"), "props":{"value":"3"}},
            {"command":"set", "path":cell("A4"), "props":{"value":4}},
        ]);
        expect(0, ["batch", file, "--commands", &commands.to_string()]);
        assert_ne!(kind("A3"), "number", "{ext}");
        assert_eq!(kind("A4"), "number", "{ext}");
        if ext != "numbers" {
            set("A5", &["value=seed"]);
            set("A5", &["numberformat=@"]);
            set("A5:A6", &["value=.5"]);
            assert_ne!(kind("A5"), "number", "{ext}");
            assert_eq!(kind("A6"), "number", "{ext}");
            expect(
                0,
                [
                    "add",
                    file,
                    sheet,
                    "--type",
                    "cell",
                    "--prop",
                    "ref=A7",
                    "--prop",
                    "value=1e1",
                ],
            );
            assert_eq!(kind("A7"), "number", "{ext}");
        }
        if matches!(ext, "xlsx" | "xlsb" | "xls") {
            set("B1", &["formula=SUM(A1:A7)"]);
            let result = expect(
                0,
                ["evaluate", file, &cell("B1"), "--recalculate", "--json"],
            );
            assert_eq!(result.json()["value"], 20.5, "{ext}");
        } else {
            set("B1", &["formula=SUM(A1:A4)"]);
            let formula = expect(0, ["get", file, &cell("B1"), "--json"]).json();
            if ext == "numbers" {
                assert_eq!(formula["format"]["cachedValue"], 10);
            } else {
                assert_eq!(formula["format"]["formula"], "of:=SUM([.A1:.A4])");
            }
        }
    }
}

#[test]
fn cell_types_are_order_independent_and_convert_each_stored_value() {
    let dir = tempfile::tempdir().unwrap();
    for ext in ["xls", "ods"] {
        let path = scratch(dir.path(), &format!("types.{ext}"), None);
        let file = arg(&path);
        let set = |cell, first, second| {
            expect(0, ["set", file, cell, "--prop", first, "--prop", second]);
        };
        let get = |at| expect(0, ["get", file, at, "--json"]).json();
        set("/Sheet1/A1", "numberformat=@", "value=003");
        set("/Sheet1/B1", "value=004", "numberformat=@");
        assert_eq!(get("/Sheet1/A1")["text"], "003");
        assert_eq!(get("/Sheet1/B1")["text"], "004");
        expect(0, ["set", file, "/Sheet1/A1:B1", "--prop", "type=number"]);
        for (address, expected) in [("/Sheet1/A1", "3"), ("/Sheet1/B1", "4")] {
            assert_eq!(get(address)["format"]["type"], "Number");
            assert_eq!(get(address)["text"], expected);
        }
        set("/Sheet1/C1", "type=boolean", "value=1");
        assert_eq!(get("/Sheet1/C1")["format"]["type"], "Boolean");
        set("/Sheet1/E1", "value=2024-02-29", "type=date");
        assert_eq!(get("/Sheet1/E1")["format"]["type"], "Date");
        let (kind, value, expected) = match ext {
            "xls" => ("type=error", "value=#N/A", "Error"),
            _ => ("type=date", "value=2026-01-02", "Date"),
        };
        set("/Sheet1/D1", value, kind);
        assert_eq!(get("/Sheet1/D1")["format"]["type"], expected);
        let before = std::fs::read(file).unwrap();
        for (first, second) in [
            ("type=string", "type=number"),
            ("value=no", "type=number"),
            ("type=number", "value=no"),
        ] {
            expect(
                4,
                ["set", file, "/Sheet1/D1", "--prop", first, "--prop", second],
            );
            assert_eq!(std::fs::read(file).unwrap(), before);
        }
    }
}

#[test]
fn numbers_accepts_type_string_but_does_not_write_the_text_format() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(
        dir.path(),
        "text.numbers",
        Some("iwork/numbers/basic.numbers"),
    );
    let cell = "/sheet[1]/table[1]/B2";
    expect(
        0,
        [
            "set",
            arg(&path),
            cell,
            "--prop",
            "type=string",
            "--prop",
            "value=007",
        ],
    );
    let before = std::fs::read(&path).unwrap();
    expect(4, ["set", arg(&path), cell, "--prop", "numberFormat=@"]);
    assert_eq!(std::fs::read(&path).unwrap(), before);
    let view = expect(0, ["get", arg(&path), cell, "--json"]).json();
    assert_eq!(view["format"]["value"], "007");
}

#[test]
fn cli_and_api_assignments_see_staged_types_and_undo_exactly() {
    use litchi_core::FileFormat::{Numbers, Ods, Xls, Xlsb, Xlsx};
    use litchi_ops::Props;

    for format in [Xlsx, Xlsb, Xls, Ods, Numbers] {
        let cell = if format == Numbers {
            "/sheet[1]/table[1]/B2"
        } else {
            "/Sheet1/B2"
        };
        let text = || Props::from_wire([("value", "3")]);
        let numeric = ["value=3".to_string()];
        let file = litchi_ops::create(format)
            .unwrap()
            .set(cell, text())
            .unwrap();
        let before = file.to_bytes().unwrap();
        let commit = file
            .edit(|edit| {
                edit.set(cell, Props::from_cli(&numeric)?)?;
                edit.set(cell, text())?;
                edit.set(cell, Props::from_cli(&numeric)?)?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let view = serde_json::to_value(commit.file().get(cell).unwrap().view()).unwrap();
        assert_eq!(
            view["format"]["type"].as_str().unwrap().to_lowercase(),
            "number",
            "{format:?}"
        );
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), before, "{format:?}");
    }
}
