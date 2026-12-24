//! Run property failures in strict and warning mode.

use super::{Must, json, styled_inputs};
use litchi_ops::{
    BatchItem, BatchMode, Code, Error, File, ItemResult, Props,
    batch::{Options, Unsupported},
    open_bytes,
};

fn book(attrs: &str) -> File {
    let rows = format!(
        r#"<table:table-column/><table:table-row><table:table-cell office:value-type="string"{attrs}><text:p>one<text:span>two</text:span></text:p></table:table-cell></table:table-row>"#
    );
    let [package, _] = styled_inputs("", &rows);
    open_bytes(package).must()
}

fn command(add: bool, props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new(if add { "add" } else { "set" });
    if add {
        item.parent = Some("/S/A1".into());
        item.kind = Some("run".into());
    } else {
        item.path = Some("/S/A1/run[2]".into());
    }
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

const MODES: [Option<BatchMode>; 3] = [None, Some(BatchMode::Atomic), Some(BatchMode::BestEffort)];

fn warn(
    file: &File,
    item: &BatchItem<'_>,
    mode: Option<BatchMode>,
) -> Result<(File, Vec<String>), Error> {
    let options = Options::new().unsupported(Unsupported::Warn);
    let names = |warnings: &[Error]| {
        warnings
            .iter()
            .map(|e| {
                assert_eq!(e.code(), Code::UnsupportedProperty);
                e.property_wire().unwrap().to_owned()
            })
            .collect()
    };
    if let Some(mode) = mode {
        let result = file.batch_with([item], &options.mode(mode))?;
        match &result.value()[0] {
            ItemResult::Applied(applied) => Ok((result.file().clone(), names(&applied.warnings))),
            ItemResult::Failed(error) => Err(error.clone()),
            _ => panic!("missing command result"),
        }
    } else {
        let result = file.apply_with(item, &options)?;
        Ok((result.file().clone(), names(&result.value().warnings)))
    }
}

#[test]
fn warn_names_the_original_run_key_and_applies_the_rest() {
    let file = book("");
    for (key, value) in [
        ("FoNt.CoLoR", "accent1"),
        ("color", "#ff000080"),
        ("font.underline", "singleAccounting"),
        ("underline", "doubleacct"),
        ("superscript", "true"),
        ("subscript", "true"),
    ] {
        for add in [false, true] {
            let mut props = vec![("italic", "true")];
            if key == "superscript" {
                props.push(("subscript", "true"));
            }
            if key == "subscript" {
                props.push(("superscript", "true"));
            }
            props.push((key, value));
            if add {
                props.push(("text", "new"));
            }
            let item = command(add, &props);
            let strict = file.apply(&item).unwrap_err();
            assert_eq!(strict.code(), Code::UnsupportedProperty, "{key}");
            assert_eq!(strict.property_wire(), Some(key));
            for mode in MODES {
                let (after, warnings) = warn(&file, &item, mode).must();
                assert_eq!(warnings, [key]);
                let path = if add { "/S/A1/run[3]" } else { "/S/A1/run[2]" };
                assert_eq!(json(&after, path)["format"]["italic"], true);
            }
        }
    }
}

#[test]
fn blocked_cells_skip_each_key_but_invalid_values_fail() {
    for attrs in [
        r#" table:formula="of:=1""#,
        r#" office:string-value="cached""#,
    ] {
        let file = book(attrs);
        let item = command(false, &[("FoNt.Italic", "true"), ("bold", "true")]);
        for mode in MODES {
            let (after, warnings) = warn(&file, &item, mode).must();
            assert_eq!(warnings, ["FoNt.Italic", "bold"]);
            assert_eq!(after.to_bytes().must(), file.to_bytes().must());
        }
    }
    let file = book("");
    for (key, value) in [
        ("color", "garbage"),
        ("fontsize", "huge"),
        ("size", "410pt"),
        ("bold", "maybe"),
    ] {
        let item = command(false, &[("italic", "true"), (key, value)]);
        for mode in MODES {
            let error = warn(&file, &item, mode).err().unwrap();
            assert_eq!(error.code(), Code::InvalidValue, "{key}");
            assert_eq!(error.property_wire(), Some(key));
        }
    }
}

#[test]
fn unavailable_run_style_does_not_block_a_text_edit() {
    let rows = r#"<table:table-column/><table:table-row><table:table-cell office:value-type="string"><text:p>one<text:span text:style-name="T">two</text:span></text:p></table:table-cell></table:table-row>"#;
    for style in [
        "",
        r#"<style:style style:name="T" style:family="text"><style:map style:condition="x" style:apply-style-name="Other"/></style:style>"#,
    ] {
        for bytes in styled_inputs(style, rows) {
            let file = open_bytes(bytes).must();
            for keys in [
                [("Text", "new"), ("FoNt.Italic", "true")],
                [("FoNt.Italic", "true"), ("Text", "new")],
            ] {
                let item = command(false, &keys);
                for mode in MODES {
                    let (after, warnings) = warn(&file, &item, mode).must();
                    assert_eq!(warnings, ["FoNt.Italic"]);
                    assert_eq!(super::text(&after, "/S/A1"), "onenew");
                }
            }
        }
    }
}

#[test]
fn replacing_opaque_content_names_only_the_text_key() {
    let rows = r#"<table:table-column/><table:table-row><table:table-cell office:value-type="string"><text:p>a<text:span><text:date>old</text:date></text:span></text:p></table:table-cell></table:table-row>"#;
    for bytes in styled_inputs("", rows) {
        let file = open_bytes(bytes).must();
        for keys in [
            [("TeXt", "a\tb"), ("italic", "true")],
            [("italic", "true"), ("TeXt", "a\tb")],
        ] {
            let item = command(false, &keys);
            for mode in MODES {
                let (after, warnings) = warn(&file, &item, mode).must();
                assert_eq!(warnings, ["TeXt"]);
                assert_eq!(json(&after, "/S/A1/run[2]")["format"]["italic"], true);
                assert!(super::content_xml(&after).contains("<text:date>old</text:date>"));
            }
        }
    }
}
