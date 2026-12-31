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
fn outer_formatting_preserves_merges_and_inner_rows() {
    for input in [
        r"{\rtf1\trowd\clmgf\cellx1000\clmrg\cellx2000\intbl A\cell B\cell\row}",
        r"{\rtf1\trowd\cellx5000\intbl\itap2 Inner\nestcell{\*\nesttableprops\itap2\trowd\cellx1000\nestrow}\intbl\itap1\cell\row}",
    ] {
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let changed = file
            .set(TABLE, props! {Key::wire("align")=>"center"})
            .unwrap();
        assert_eq!(prop(&changed, TABLE, "align"), "center");
        assert_eq!(
            String::from_utf8(changed.to_bytes().unwrap()).unwrap(),
            input.replacen(r"\trowd", r"\trowd\trqc", 1)
        );
        let changed = file
            .set(FIRST, props! {Key::wire("valign")=>"center"})
            .unwrap();
        assert_eq!(prop(&changed, FIRST, "valign"), "center");
        assert_eq!(
            String::from_utf8(changed.to_bytes().unwrap()).unwrap(),
            input.replacen(r"\cellx", r"\clvertalc\cellx", 1)
        );
    }
}

#[test]
fn invalid_values_are_atomic() {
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

const FIRST: &str = "/body/tbl[1]/tr[1]/tc[1]";

#[test]
fn inheritance_stops_at_the_selection_even_across_a_table_break() {
    let colors = r"{\rtf1\ansi{\colortbl;\red255\green0\blue0;}";
    let grid = r"\trowd\cellx2000\cellx5000";
    let gap = r"\pard mid\par";
    let end = r"\intbl E\cell F\cell\row\pard Tail\par}";
    for (path, key, value, between) in [
        (FIRST, "fill", "#ff0000", r"\intbl C\cell D\cell\row"),
        (ROW, "header", "true", r"\intbl C\cell D\cell\row"),
        (TABLE, "align", "right", ""),
    ] {
        let input = format!(r"{colors}{grid}\intbl A\cell B\cell\row{between}{gap}{end}");
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let commit = file
            .edit(|e| e.set(path, props! {Key::wire(key) => value}))
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let text = std::str::from_utf8(&bytes).unwrap();
        assert_eq!(text.matches(r"\trowd").count(), 2);
        if between.is_empty() {
            assert!(text.ends_with(&format!("{gap}{grid}{end}")));
        } else {
            assert!(text.ends_with(&format!("{grid}{between}{gap}{end}")));
        }
        let reopened = open_bytes(bytes).unwrap();
        assert_eq!(prop(&reopened, "/body/tbl[2]/tr[1]", "header"), "false");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            input.as_bytes()
        );
    }
    let src = br"{\rtf1\trowd\custom42\cellx1000\intbl A\cell\row\intbl B\cell\row}";
    let file = open_bytes(src.to_vec()).unwrap();
    assert_eq!(
        file.set(ROW, props! {Key::wire("header") => true})
            .unwrap_err()
            .code(),
        Code::UnsupportedCapability
    );
    assert_eq!(file.to_bytes().unwrap(), src);
}

#[test]
fn updates_the_opening_and_grouped_closing_definitions_in_word_files() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/word");
    for name in [
        "word-rtf-table-grid.rtf",
        "word-tables-layout.rtf",
        "word-layout-extensions.rtf",
    ] {
        let src = std::fs::read_to_string(root.join(name)).unwrap();
        let file = open_bytes(src.as_bytes().to_vec()).unwrap();
        let changed = file
            .set(ROW, props! {Key::wire("height") => "19pt"})
            .unwrap();
        let bytes = changed.to_bytes().unwrap();
        let out = std::str::from_utf8(&bytes).unwrap();
        assert_eq!(out.matches(r"\trrh380").count(), 2, "{name}");
        assert_eq!(out.replace(r"\trrh380", ""), src, "{name}");
        assert_eq!(
            prop(&open_bytes(bytes).unwrap(), ROW, "height.rule"),
            "atLeast"
        );
    }
    for closing in [r"{\trowd\cellx2000}\row", r"{\trowd\cellx2000\row}"] {
        let src = format!(r"{{\rtf1\trowd\cellx2000\intbl A\cell{closing}}}");
        let file = open_bytes(src.as_bytes().to_vec()).unwrap();
        let changed = file
            .set(FIRST, props! {Key::wire("nowrap") => true})
            .unwrap();
        assert_eq!(
            changed.to_bytes().unwrap(),
            src.replace(r"\cellx", r"\clNoWrap\cellx").as_bytes()
        );
    }
}

#[test]
fn equal_values_preserve_exact_height_palette_slots_and_control_order() {
    let grid =
        r"\trowd\trql\trrh-400\trhdr\trgaph108\clpadfl3\clpadl144\clcbpat2\clvertalc\cellx3000";
    let src = format!(
        r"{{\rtf1{{\colortbl;\red255\green0\blue0;\red255\green0\blue0;}}{grid}\intbl A\cell{{{grid}\row}}}}"
    );
    let file = open_bytes(src.as_bytes().to_vec()).unwrap();
    assert_eq!(prop(&file, ROW, "height.rule"), "exact");
    for (path, key) in [
        (TABLE, "align"),
        (ROW, "height"),
        (ROW, "header"),
        (FIRST, "padding.top"),
        (FIRST, "width"),
        (FIRST, "valign"),
        (FIRST, "fill"),
    ] {
        let value = prop(&file, path, key);
        let changed = file.set(path, props! {Key::wire(key) => value}).unwrap();
        assert_eq!(changed.to_bytes().unwrap(), src.as_bytes(), "{key}");
    }
    let changed = file
        .set(ROW, props! {Key::wire("height.exact") => "20pt"})
        .unwrap();
    assert_eq!(changed.to_bytes().unwrap(), src.as_bytes());
    for definition in [r"\clftsWidth3\clwWidth0\cellx2000", r"\cellx50000"] {
        let src = format!(r"{{\rtf1\trowd{definition}\intbl A\cell\row}}");
        let file = open_bytes(src.as_bytes().to_vec()).unwrap();
        let value = prop(&file, FIRST, "width");
        let changed = file
            .set(FIRST, props! {Key::wire("width") => value})
            .unwrap();
        assert_eq!(changed.to_bytes().unwrap(), src.as_bytes());
    }
}

#[test]
fn resizing_moves_boundaries_and_keeps_the_preferred_table_width_consistent() {
    let grid = r"\trowd\trftsWidth3\trwWidth6000\cellx3000\cellx6000";
    let src = format!(r"{{\rtf1{grid}\intbl A\cell B\cell{grid}\row}}");
    let file = open_bytes(src.into_bytes()).unwrap();
    let changed = file
        .set(FIRST, props! {Key::wire("width") => "50pt"})
        .unwrap();
    let out = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(out.matches(r"\cellx1000\cellx4000").count(), 2);
    assert_eq!(out.matches(r"\trwWidth4000").count(), 2);
    assert_eq!(prop(&changed, CELL, "width"), "150pt");
    let changed = changed
        .set(TABLE, props! {Key::wire("colWidths") => "1in,1in"})
        .unwrap();
    assert_eq!(prop(&changed, TABLE, "width"), "144pt");
    assert_eq!(prop(&changed, CELL, "width"), "72pt");
    assert_eq!(prop(&changed, FIRST, "width"), "72pt");
}

#[test]
fn table_borders_follow_outer_and_inner_cell_edges() {
    let file = open_bytes(input().into_bytes()).unwrap();
    let changed = file
        .set(
            TABLE,
            props! {
                Key::wire("border.all") => "thick;30;FF0000",
                Key::wire("border.horizontal") => "double",
                Key::wire("border.vertical") => "dotted",
            },
        )
        .unwrap();
    let out = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(out.matches(r"\trowd\trbrdrt\brdrth").count(), 3);
    for (word, n) in [
        (r"\clbrdrt\brdrs\brdrw75\brdrcf1", 4),
        (r"\clbrdrt\brdrdb", 2),
        (r"\clbrdrb\brdrdb", 4),
        (r"\clbrdrb\brdrs", 2),
        (r"\clbrdrl\brdrdot", 3),
        (r"\clbrdrr\brdrdot", 3),
        (r"\clbrdrl\brdrs", 3),
        (r"\clbrdrr\brdrs", 3),
    ] {
        assert_eq!(out.matches(word).count(), n, "{word}");
    }
}

#[test]
fn replaces_raw_shading_and_preserves_extensions_inside_borders() {
    let src=br"{\rtf1{\colortbl;\red255\green0\blue0;\red0\green0\blue255;}\trowd\clbrdrt\foo\brdrdb\brdrw50\clcbpat2\clcbpatraw2\clcfpat1\clcfpatraw1\clshdng10000\clshdngraw5000\cellx2000\intbl A\cell\row}";
    let file = open_bytes(src.to_vec()).unwrap();
    assert_eq!(prop(&file, FIRST, "fill"), "#FF0000");
    let changed = file
        .set(
            FIRST,
            props! {Key::wire("fill") => "#0000FF",Key::wire("border.top") => "single"},
        )
        .unwrap();
    let out = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert!(out.contains(r"\foo\clbrdrt\brdrs"));
    assert!(!out.contains("raw"));
    assert_eq!(prop(&changed, FIRST, "fill"), "#0000FF");
}

#[test]
fn reset_text_and_merged_cell_formatting_preserve_neighbours() {
    let word = include_bytes!("../../../test-data/rtf/table-cell-vertical-merge.rtf");
    let reset=br"{\rtf1\ansi\trowd\clmgf\cellx1000\clmrg\clvertalt\cellx2000\pard\intbl A\par\pard\intbl B\cell\cell\row}";
    for bytes in [word.as_slice(), reset.as_slice()] {
        let file = open_bytes(bytes).unwrap();
        let first = "/body/tbl[1]/tr[1]/tc[1]";
        let text = |f: &File| {
            f.get(first)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap()
                .into_owned()
        };
        let initial = text(&file);
        assert!(
            file.set(first, props! {Key::wire("text")=>initial.as_str()})
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        let json = format!(
            r#"[
            {{"command":"set","path":"{first}","props":{{"text":"New"}}}},
            {{"command":"set","path":"{first}","props":{{"valign":"bottom"}}}},
            {{"command":"set","path":"{TABLE}","props":{{"align":"right"}}}}
        ]"#
        );
        let items = litchi_ops::batch::from_bytes(
            json.as_bytes(),
            &litchi_ops::batch::SourceLimits::default(),
        )
        .unwrap();
        for mode in [
            litchi_ops::BatchMode::Atomic,
            litchi_ops::BatchMode::BestEffort,
        ] {
            let result = file.batch(&items, mode).unwrap();
            let changed = result.file();
            assert_eq!(text(changed), "New");
            assert_eq!(prop(changed, first, "valign"), "bottom");
            assert_eq!(prop(changed, TABLE, "align"), "right");
            assert_eq!(prop(changed, CELL, "valign"), prop(&file, CELL, "valign"));
            assert!(
                result
                    .patch()
                    .inverse()
                    .apply(changed)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
        }
    }
}
