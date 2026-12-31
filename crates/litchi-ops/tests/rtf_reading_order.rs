#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, create, open_bytes, view::Mode};

fn row(text: &str) -> String {
    format!(r"\trowd\cellx2000\pard\intbl {text}\cell\row")
}

#[test]
fn interleaved_body_keeps_kind_relative_paths() {
    let input = format!(
        r"{{\rtf1\ansi {}\pard caf\'e9\par {}\pard Middle\par {}}}",
        row("First"),
        row("A,B"),
        row("Last")
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    let expected = [
        "/body/tbl[1]",
        "/body/p[1]",
        "/body/tbl[2]",
        "/body/p[2]",
        "/body/tbl[3]",
    ];
    assert_eq!(
        file.get("/body")
            .unwrap()
            .children()
            .map(|child| child.unwrap().path().to_string())
            .collect::<Vec<_>>(),
        expected
    );
    assert_eq!(
        file.query("p,tbl")
            .unwrap()
            .map(|child| child.unwrap().path().to_string())
            .collect::<Vec<_>>(),
        expected
    );
    let text = "First\ncafé\nA,B\nMiddle\nLast\n";
    assert_eq!(file.view(Mode::Text).unwrap(), text);
    let json = serde_json::to_value(file.view_json(Mode::Text).unwrap()).unwrap();
    assert_eq!(json["totalElements"], expected.len());
    for (i, path) in expected.into_iter().enumerate() {
        assert_eq!(json["elements"][i]["path"], path);
    }
    let dump = file.dump().unwrap();
    // A cell assignment between adds would split a large body into one
    // snapshot per table and exhaust the history limit.
    assert_eq!(dump.items().last().unwrap().command.as_str(), "set");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(copy.file().view(Mode::Text).unwrap(), text);
    }
}

#[test]
fn table_does_not_consume_the_following_empty_paragraph() {
    let input = format!(
        r"{{\rtf1 {}\pard\par {}\pard\par End\par}}",
        row("First"),
        row("Next")
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    assert_eq!(file.view(Mode::Text).unwrap(), "First\n\nNext\n\nEnd\n");
    assert_eq!(file.query("p").unwrap().count(), 3);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Rtf)
            .unwrap()
            .batch(file.dump().unwrap().into_items(), mode)
            .unwrap();
        assert_eq!(
            copy.file().view(Mode::Text).unwrap(),
            file.view(Mode::Text).unwrap()
        );
    }
}

#[test]
fn line_before_a_row_stays_before_its_text() {
    let input = format!(
        r"{{\rtf1 {}\pard\line{}\pard End\par}}",
        row("First"),
        row("Next")
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    assert_eq!(file.view(Mode::Text).unwrap(), "First\n\nNext\nEnd\n");
    let input = format!(r"{{\rtf1 Before\line{}}}", row("Next"));
    let file = open_bytes(input.into_bytes()).unwrap();
    assert_eq!(file.view(Mode::Text).unwrap(), "Before\nNext\n");
}

#[test]
fn nested_cells_stay_between_the_surrounding_text() {
    let input = concat!(
        r"{\rtf1\ansi Start\par\trowd\cellx5000\pard\intbl\itap1 Outer\par",
        r"{\pard\intbl\itap2 Inner\nestcell}{\*\nesttableprops\itap2\trowd\cellx800\nestrow}",
        r"{\nonesttables\par}\pard\intbl\itap1 Last\cell\row\pard Finish\par}",
    );
    let file = open_bytes(input.as_bytes()).unwrap();
    let text = file.view(Mode::Text).unwrap();
    assert_eq!(
        text.split_whitespace().collect::<Vec<_>>(),
        ["Start", "Outer", "Inner", "Last", "Finish"]
    );
}

#[test]
fn story_text_stays_with_its_owner() {
    let input = format!(
        concat!(
            r"{{\rtf1\ansi{{\header Top\par {}\pard North\par}}",
            r"{{\footer Bottom\par {}\pard South\par}}",
            r"Start{{\super\chftn{{\footnote\pard\plain\chftn Note\par {}\pard EndNote\par}}}}\par",
            r"{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt Box\par {}\pard BoxEnd\par}}}}}}",
            r"{}\pard Finish\par}}",
        ),
        row("Head"),
        row("Foot"),
        row("NoteCell"),
        row("BoxCell"),
        row("Main")
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    for (path, before, cell, after) in [
        ("/header[1]", "Top", "Head", "North"),
        ("/footer[1]", "Bottom", "Foot", "South"),
        ("/footnote[1]", "Note", "NoteCell", "EndNote"),
        ("/body/textbox[1]", "Box", "BoxCell", "BoxEnd"),
    ] {
        let text = file
            .get(path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned();
        if path.starts_with("/body/") {
            assert!(
                text.find(before).unwrap() < text.find(cell).unwrap()
                    && text.find(cell).unwrap() < text.find(after).unwrap()
            );
            assert_eq!(text.matches(cell).count(), 1);
            continue;
        }
        // Headers and footers retain their flat export text. The editable
        // paragraphs and cells have separate addresses in reading order.
        let flat = if path.starts_with("/footnote") {
            ""
        } else {
            cell
        };
        assert_eq!(text.trim_end(), format!("{before}\n{flat}{after}"));
        let paths: Vec<_> = file
            .get(path)
            .unwrap()
            .children()
            .map(|n| n.unwrap().path().to_string())
            .collect();
        assert_eq!(
            paths,
            [
                format!("{path}/p[1]"),
                format!("{path}/tbl[1]"),
                format!("{path}/p[2]")
            ]
        );
        let target = format!("{path}/tbl[1]/tr[1]/tc[1]");
        assert_eq!(
            file.get(target.as_str())
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            cell
        );
    }
    let text = file.view(Mode::Text).unwrap();
    assert_eq!(
        text.split_whitespace().collect::<Vec<_>>(),
        ["Start", "Main", "Finish"]
    );
}

#[test]
fn a_leading_line_does_not_extend_cell_edits_across_the_row_definition() {
    use litchi_ops::{Key, NewNode, Placement, Props};
    let input = format!(
        r"{{\rtf1 Before\par{}\pard\line{}\pard End\par}}",
        row("First"),
        row("Next")
    );
    let file = open_bytes(input.as_bytes()).unwrap();
    let cell = "/body/tbl[2]/tr[1]/tc[1]";
    let changed = file
        .edit(|edit| edit.set(cell, Props::new().with(Key::wire("text"), "New")))
        .unwrap();
    assert_eq!(
        changed.file().view(Mode::Text).unwrap(),
        "Before\nFirst\nNew\nEnd\n"
    );
    assert_eq!(
        changed
            .patch()
            .inverse()
            .apply(changed.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        input.as_bytes()
    );
    let same = file
        .set(cell, Props::new().with(Key::wire("text"), "\nNext"))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), input.as_bytes());
    let first = file.remove("/body/tbl[1]").unwrap();
    assert_eq!(first.view(Mode::Text).unwrap(), "Before\n\nNext\nEnd\n");
    let second = file.remove("/body/tbl[2]").unwrap();
    assert_eq!(second.view(Mode::Text).unwrap(), "Before\nFirst\nEnd\n");
    let inserted = file
        .add(
            "/body/tbl[2]",
            NewNode::wire("tr").at(Placement::before("/body/tbl[2]/tr[1]").unwrap()),
        )
        .unwrap();
    assert_eq!(
        inserted
            .file
            .get("/body/tbl[2]/tr[2]/tc[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "\nNext"
    );
}

#[test]
#[cfg(feature = "markdown")]
fn deleted_mark_before_a_table_does_not_join_text_across_cells() {
    use litchi_markdown::ToMarkdown;

    let input = format!(
        r"{{\rtf1\ansi Before{{\deleted\par}}{}\pard After\par}}",
        row(r"C{\deleted Gone}ell")
    );
    let file = open_bytes(input.as_bytes()).unwrap();
    assert_eq!(file.view(Mode::Text).unwrap(), "Before\nCell\nAfter\n");
    let md = file.to_markdown().unwrap();
    assert!(md.starts_with("Before\n\n| Cell |"), "{md}");
    assert!(md.trim_end().ends_with("After"));
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            replay.file().view(Mode::Text).unwrap(),
            "Before\nCell\nAfter\n"
        );
    }
}

#[test]
fn an_inserted_then_deleted_mark_still_separates_a_table() {
    for mark in [r"\deleted\revised\par\ltrrow", r"\revised\deleted\par"] {
        let input = format!(r"{{\rtf1 Before{{{mark}}}{}\pard After\par}}", row("Cell"));
        let file = open_bytes(input.as_bytes()).unwrap();
        assert_eq!(file.view(Mode::Text).unwrap(), "Before\nCell\nAfter\n");
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn table_separators_in_a_field_follow_the_visible_result_bytes() {
    let source = concat!(
        r"{\rtf1 Before {\field{\*\fldinst HYPERLINK http://example.org/}{\fldrslt Start\par",
        r"\trowd\cellx1200\cellx2400\pard\intbl R{\deleted Old}ed\cell B{\deleted Removed}lue",
        r"\cell\row\pard End}} after\par Next\par}",
    );
    let file = open_bytes(source.as_bytes()).unwrap();
    assert_eq!(
        file.view(Mode::Text).unwrap(),
        "Before Start\nRed\tBlue\nEnd after\nNext\n"
    );
    assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
}
