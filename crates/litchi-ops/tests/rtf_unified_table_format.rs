#![cfg(feature = "rtf")]

use litchi_ops::{Code, File, Key, open_bytes, props};

const GRID: &str = r"\trowd\trrh100\trhdr\trql\clvertalt\cellx1440\clvertalc\custom42\clcbpat0\clshdng2000\clbrdrt\brdrs\brdrw15\cellx2880";
const END: &str = r"\row
\trowd\cellx1440\cellx2880\intbl C\cell D\cell\row\pard Tail\par}";
const TABLE: &str = "/body/tbl[1]";
const ROW: &str = "/body/tbl[1]/tr[1]";
const CELL: &str = "/body/tbl[1]/tr[1]/tc[2]";

fn input() -> String {
    format!(r"{{\rtf1\ansi{{\colortbl;\red255\green0\blue0;}}{GRID}\intbl A\cell B\cell{GRID}{END}")
}

fn prop(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn cell_splices_both_definitions_without_moving_the_grid() {
    let source = open_bytes(input().into_bytes()).unwrap();
    let format = props! {
        Key::wire("fill") => "#ff0000",
        Key::wire("width") => "64pt",
        Key::wire("valign") => "bottom",
        Key::wire("padding.left") => 90,
        Key::wire("nowrap") => true,
        Key::wire("fitText") => true,
        Key::wire("textDirection") => "tbRl",
        Key::wire("border.all") => "double;8;FF0000",
        Key::wire("border.tl2br") => "dotted",
        Key::wire("border.tr2bl") => "single",
    };
    let commit = source.edit(|edit| edit.set(CELL, format)).unwrap();
    let out = String::from_utf8(commit.file().to_bytes().unwrap()).unwrap();
    for word in [
        r"\clcbpat1\clshdng0",
        r"\clvertalb",
        r"\clpadt90\clpadft3",
        r"\clftsWidth3\clwWidth1280",
        r"\clNoWrap",
        r"\clFitText",
        r"\cltxtbrl",
        r"\clbrdrt\brdrdb\brdrw20\brdrcf1",
        r"\cldglu\brdrdot",
        r"\cldgll\brdrs",
    ] {
        assert_eq!(out.matches(word).count(), 2, "{word}: {out}");
    }
    let new_grid = out
        .split_once(r"\intbl")
        .unwrap()
        .0
        .split_once(r"\trowd")
        .unwrap()
        .1;
    assert!(new_grid.starts_with(r"\trrh100\trhdr\trql\clvertalt\cellx1440\custom42"));
    assert_eq!(out, input().replace(GRID, &format!("\\trowd{new_grid}")));
    let file = open_bytes(out.into_bytes()).unwrap();
    assert_eq!(prop(&file, CELL, "fill"), "#FF0000");
    assert_eq!(prop(&file, CELL, "fitText"), "true");
    assert_eq!(prop(&file, CELL, "width"), "64pt");
    assert_eq!(prop(&file, CELL, "valign"), "bottom");
    assert_eq!(prop(&file, CELL, "textDirection"), "tbRl");
    assert_eq!(prop(&file, CELL, "padding.left"), "90");
    assert_eq!(prop(&file, CELL, "nowrap"), "true");
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        input().as_bytes()
    );
}

#[test]
fn row_and_table_writes_have_distinct_scopes() {
    let source = open_bytes(input().into_bytes()).unwrap();
    let row = props! {
        Key::wire("header") => false,
        Key::wire("height.exact") => "18pt",
        Key::wire("cantSplit") => true,
    };
    let changed = source.set(ROW, row).unwrap();
    let out = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert!(out.ends_with(END));
    assert_eq!(out.matches(r"\trrh-360").count(), 2);
    assert!(!out.contains(r"\trhdr"));
    let table = props! {
        Key::wire("align") => "center",
        Key::wire("width") => "180pt",
        Key::wire("indent") => 120,
        Key::wire("cellSpacing") => 12,
        Key::wire("padding") => 36,
        Key::wire("colWidths") => "60pt,120pt",
        Key::wire("border.all") => "single",
    };
    let changed = changed.set(TABLE, table).unwrap();
    let out = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    for word in [
        r"\trqc",
        r"\trftsWidth3\trwWidth3600",
        r"\trbrdrh\brdrs",
        r"\trbrdrv\brdrs",
        r"\trpaddl36",
        r"\cellx1200",
        r"\cellx3600",
    ] {
        assert_eq!(out.matches(word).count(), 3, "{word}: {out}");
    }
    let file = open_bytes(out.into_bytes()).unwrap();
    assert_eq!(prop(&file, ROW, "height"), "18pt");
    assert_eq!(prop(&file, ROW, "cantSplit"), "true");
    assert_eq!(prop(&file, TABLE, "cellSpacing"), "12");
    assert_eq!(prop(&file, TABLE, "align"), "center");
    assert_eq!(prop(&file, CELL, "width"), "120pt");
}

#[test]
fn ambiguous_rows_and_invalid_values_are_atomic() {
    for input in [
        r"{\rtf1\trowd\clmgf\cellx1000\clmrg\cellx2000\intbl A\cell B\cell\row}",
        r"{\rtf1\trowd\cellx5000\intbl\itap2 Inner\nestcell{\*\nesttableprops\itap2\trowd\cellx1000\nestrow}\intbl\itap1\cell\row}",
    ] {
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        assert_eq!(
            file.set(ROW, props! {Key::wire("height") => "12pt"})
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
    let file = open_bytes(input().into_bytes()).unwrap();
    for (key, value) in [
        ("fill", "123456"),
        ("padding.top", "-1"),
        ("width", "0pt"),
        ("border.all", "single;99"),
    ] {
        assert!(file.set(CELL, props! {Key::wire(key) => value}).is_err());
    }
    assert!(
        file.set(TABLE, props! {Key::wire("colWidths") => "1pt"})
            .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), input().as_bytes());
}

#[test]
fn cell_query_clears_flags_without_touching_grouped_controls() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    let src = r"{\rtf1\ansi\trowd{\*\unknown\clNoWrap}\clNoWrap\cellx1200\clNoWrap\cellx2400\intbl A\cell B\cell\row}";
    let query = Query::parse("tc")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse("/").unwrap())));
    let file = open_bytes(src.as_bytes().to_vec()).unwrap();
    let changed = file
        .set(query, props! {Key::wire("nowrap") => false})
        .unwrap();
    assert_eq!(
        changed.to_bytes().unwrap(),
        src.replace(r"\clNoWrap\cellx", r"\cellx").as_bytes()
    );
}

#[test]
fn libreoffice_cell_padding_has_word_orientation_and_requires_twips() {
    let bytes = include_bytes!("../../../test-data/rtf/libreoffice/cell-padding.rtf");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    for (key, value) in [
        ("padding.top", 144),
        ("padding.left", 720),
        ("padding.bottom", 432),
        ("padding.right", 288),
    ] {
        assert_eq!(prop(&file, cell, key), value.to_string());
    }
    let changed = file
        .set(
            cell,
            props! {Key::wire("padding.top") => 160, Key::wire("padding.left") => 800},
        )
        .unwrap();
    let output = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert!(output.contains(r"\clpadl160\clpadfl3"));
    assert!(output.contains(r"\clpadt800\clpadft3"));

    let file = open_bytes(br"{\rtf1\trowd\trspdt10\trspdb10\trspdl10\trspdr10\clpadb50\clpadfb0\cellx1200\intbl A\cell\row}".to_vec()).unwrap();
    for (path, key) in [
        (cell, "padding.bottom"),
        (ROW, "cellSpacing"),
        (TABLE, "cellSpacing"),
    ] {
        assert!(
            file.get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .all(|p| p.key() != key)
        );
    }
}
