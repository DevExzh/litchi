//! Replaying a body preserves the position of each table.
use super::*;

fn replay(input: &[u8]) -> File {
    let source = open_bytes(input.to_vec()).unwrap();
    let dump = source.dump().unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let result = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
    result.into_file()
}

fn offsets(input: &[u8]) -> Vec<usize> {
    let p = litchi_rtf::Package::from_bytes(input).unwrap();
    (0..p.tables().len())
        .map(|i| p.table_body_offset(i).unwrap())
        .collect()
}

#[test]
fn table_positions_survive_a_dump() {
    let row = r"\trowd\cellx1440\pard\intbl a,b\cell\row ";
    for (content, expected) in [
        (format!(r"{row}\pard end\par"), vec![0]),
        (format!(r"{row}\pard\par {row}\pard end\par"), vec![0, 1]),
        (
            format!(r"\pard x\par {row}\pard m\par {row}\pard after\par"),
            vec![2, 4],
        ),
        (
            format!(r"\pard x\par {row}\pard\par\par {row}\pard z\par"),
            vec![2, 4],
        ),
    ] {
        let input = format!(r"{{\rtf1\ansi {content}}}");
        let file = replay(input.as_bytes());
        assert_eq!(offsets(&file.to_bytes().unwrap()), expected, "{input}");
        assert!(cells(&file).iter().all(|c| c == "a,b"));
    }
}

#[test]
fn word_table_precedes_after_table_marker() {
    let input =
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.rtf");
    let file = replay(input);
    let bytes = file.to_bytes().unwrap();
    let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    let offset = doc.table_body_offset(0).unwrap();
    assert!(doc.text()[..offset].contains("TABLE_SECTION_START"));
    assert!(doc.text()[offset..].contains("AFTER_TABLE_MARKER"));
}

#[test]
fn other_stories_are_not_body_tables() {
    for story in ["header", "footer", "footnote", "endnote"] {
        let input = format!(
            r"{{\rtf1\ansi{{\{story} \trowd\cellx2000\pard\intbl other\cell\row\pard\par}}\pard body\par}}"
        );
        let source = open_bytes(input.as_bytes().to_vec()).unwrap();
        let dump = source.dump().unwrap();
        assert!(
            dump.items()
                .iter()
                .all(|i| i.kind.as_deref() != Some("table")),
            "{story}"
        );
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("RTF tables")),
            "{story}"
        );
        assert!(cells(&replay(input.as_bytes())).is_empty());
    }
}

#[test]
fn rich_cells_warn_once() {
    for content in [
        r"{\b bold}",
        r"\qc centered",
        r"{\field{\*\fldinst HYPERLINK url}{\fldrslt link}}",
        r"{\*\bkmkstart q}a{\*\bkmkend q}",
        r"{\pict\pngblip\picw10\pich10 89504e470d0a1a0a}",
        r"a{\footnote\pard f}",
    ] {
        let row = format!(r"\trowd\trgaph108\cellx2000\pard\intbl {content}\cell\row ");
        let input = format!(r"{{\rtf1\ansi {row}\pard\par {row}}}");
        let source = open_bytes(input.as_bytes().to_vec()).unwrap();
        let dump = source.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("RTF tables"))
                .count(),
            1,
            "{content}"
        );
    }
}

#[test]
fn contiguous_rows_from_different_stories_do_not_become_a_body_table() {
    let input=br"{\rtf1\ansi\trowd\trgaph108\cellx1440\pard\intbl body\cell\row {\header\trowd\trgaph108\cellx1440\pard\intbl header\cell\row\pard\par}}";
    let file = open_bytes(input.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    assert!(!dump.warnings().is_empty());
    assert!(cells(&replay(input)).len() <= 1);
}

fn table_warnings(file: &File) -> usize {
    file.dump()
        .unwrap()
        .warnings()
        .iter()
        .filter(|w| w.message().contains("RTF tables"))
        .count()
}

#[test]
fn added_tables_replay_without_a_warning() {
    let blank = create(FileFormat::Rtf).unwrap();
    let plain = || NewNode::wire("table").prop(Key::wire("data"), "a,b,c;d,e,f;g,h,i");
    for table in [
        plain(),
        plain().prop(Key::wire("border.all"), "single;8;"),
        plain()
            .prop(Key::wire("border.top"), "double;12;FF0000")
            .prop(Key::wire("border.bottom"), "single;4;")
            .prop(Key::wire("border.left"), "single;6;")
            .prop(Key::wire("border.right"), "single;8;00FF00")
            .prop(Key::wire("border.horizontal"), "dotted;4;")
            .prop(Key::wire("border.vertical"), "dashed;4;"),
        NewNode::wire("table").prop(Key::wire("data"), "one"),
    ] {
        let file = blank.add("/body", table).unwrap().file;
        assert_eq!(table_warnings(&file), 0);
        let bytes = file.to_bytes().unwrap();
        assert_eq!(table_warnings(&replay(&bytes)), 0);
    }
}

#[test]
fn row_and_cell_settings_missing_from_the_dump_warn() {
    let row = |row: &str, cell: &str| {
        let input = format!(
            r"{{\rtf1\ansi\trowd\trgaph108\trleft0{row}{cell}\cellx2000\pard\intbl a\cell\row\pard\par}}"
        );
        table_warnings(&open_bytes(input.into_bytes()).unwrap())
    };
    assert_eq!(row("", ""), 0);
    for setting in [
        r"\trrh900",
        r"\trrh-900",
        r"\trleft500",
        r"\tblind500\tblindtype3",
        r"\trgaph70",
        r"\tposx400",
        r"\tphmrg",
        r"\trcbpat1",
        r"\trbrdrt\brdrs\brdrw10",
    ] {
        assert_eq!(row(setting, ""), 1, "{setting}");
    }
    for side in [
        "clbrdrt", "clbrdrb", "clbrdrl", "clbrdrr", "cldglu", "cldgll",
    ] {
        assert_eq!(row("", &format!(r"\{side}\brdrs\brdrw10")), 1, "{side}");
    }
}

#[test]
fn settings_made_after_adding_a_table_warn() {
    let file = create(FileFormat::Rtf)
        .unwrap()
        .add("/body", sample())
        .unwrap()
        .file;
    let indented = file
        .set(TABLE, Props::new().with(Key::wire("indent"), "500"))
        .unwrap();
    assert_eq!(table_warnings(&indented), 0);
    let cell = format!("{ROW}/tc[1]");
    for (path, key, value) in [
        (ROW, "height", "40pt"),
        (cell.as_str(), "border.top", "single;12;"),
    ] {
        let changed = file.set(path, Props::new().with(Key::wire(key), value));
        assert_eq!(table_warnings(&changed.unwrap()), 1, "{key}");
    }
}

#[test]
fn text_before_the_first_cell_stays_in_front() {
    for (middle, expected) in [(r"\pard mid\par", 7), (r"\pard\par mid\par", 8)] {
        let input = format!(
            r"{{\rtf1\ansi\pard p1\par\trowd\cellx1440 {middle}\pard\intbl a\cell\row\pard end\par}}"
        );
        assert_eq!(offsets(input.as_bytes()), [expected]);
        let bytes = replay(input.as_bytes()).to_bytes().unwrap();
        let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        let text = package.text();
        assert_eq!(offsets(&bytes), [expected], "{text:?}");
        assert!(text[..expected].contains("mid") && text[expected..].contains("end"));
    }
}

#[test]
fn aligned_and_indented_tables_replay_each_row() {
    let input=br"{\rtf1\ansi\trowd\trqr\tblind180\tblindtype3\cellx1440\pard\intbl one\cell\row\trowd\trqr\tblind180\tblindtype3\cellx1440\pard\intbl two\cell\row}";
    let file = replay(input);
    let bytes = file.to_bytes().unwrap();
    let native = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    for row in native.tables()[0].rows() {
        assert_eq!(
            row.layout().alignment,
            Some(litchi_rtf::TableRowAlignment::Right)
        );
        assert_eq!(row.geometry().indent().unwrap().value(), 180);
    }
}

#[test]
fn table_indent_moves_the_grid_without_resizing_columns() {
    let added = create(FileFormat::Rtf)
        .unwrap()
        .add("/body", sample().prop(Key::wire("indent"), "720"))
        .unwrap()
        .file;
    let props = || Props::new().with(Key::wire("indent"), "-180");
    let set = added.set(TABLE, props()).unwrap();
    assert_eq!(
        set.to_bytes().unwrap(),
        set.set(TABLE, props()).unwrap().to_bytes().unwrap()
    );
    for (source, indent) in [(&added, 720), (&set, -180)] {
        assert_eq!(table_warnings(source), 0);
        let bytes = source.to_bytes().unwrap();
        let restored = replay(&bytes);
        for out in [bytes, restored.to_bytes().unwrap()] {
            let doc = litchi_rtf::Package::from_bytes(&out).unwrap();
            for row in doc.tables()[0].rows() {
                let left = indent - 108;
                assert_eq!(row.geometry().left_edge_twips(), Some(left));
                assert_eq!(row.geometry().indent().unwrap().value(), indent);
                assert_eq!(row.cells()[0].right_boundary(), Some(left + 1440));
                assert_eq!(row.cells()[1].right_boundary(), Some(left + 4320));
            }
        }
    }
}

#[test]
fn a_grid_outside_the_indent_limits_dumps_without_the_indent() {
    let input = br"{\rtf1\ansi\trowd\trgaph108\trleft0\tblind30000\tblindtype3\cellx4320\pard\intbl text\cell\row}";
    assert_eq!(table_warnings(&open_bytes(input.to_vec()).unwrap()), 1);
    let file = replay(input);
    assert_eq!(cells(&file), ["text"]);
    let error = file
        .set(TABLE, Props::new().with(Key::wire("IndeNT"), "-31680"))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn word_table_indents_follow_the_grid_except_for_twips() {
    let indent = |file: &File| {
        file.get(TABLE)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "indent")
            .map(|p| p.to_string())
    };
    for unit in [0, 1, 2, 3, 42] {
        let input = format!(
            r"{{\rtf1\ansi\trowd\trgaph108\trleft612\tblind720\tblindtype{unit}\cellx2052\pard\intbl x\cell\row\pard\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let set = |n| Props::new().with(Key::wire("IndEnt"), n);
        if unit == 42 {
            assert_eq!(indent(&file), None);
            assert_eq!(table_warnings(&file), 1);
            let e = file.set(TABLE, set(108)).unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
            assert_eq!(e.property_wire(), Some("IndEnt"));
            let edited = file
                .set(TABLE, Props::new().with(Key::wire("align"), "center"))
                .unwrap();
            assert!(
                String::from_utf8(edited.to_bytes().unwrap())
                    .unwrap()
                    .contains(r"\tblind720\tblindtype42")
            );
            continue;
        }
        assert_eq!(indent(&file).as_deref(), Some("720"));
        assert_eq!(
            file.set(TABLE, set(720)).unwrap().to_bytes().unwrap(),
            input.as_bytes()
        );
        assert_eq!(indent(&replay(input.as_bytes())), indent(&file));
        let edited = file.set(TABLE, set(-180)).unwrap();
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(indent(&replay(&bytes)).as_deref(), Some("-180"));
        assert_eq!(
            edited.set(TABLE, set(-180)).unwrap().to_bytes().unwrap(),
            bytes
        );
        assert!(
            String::from_utf8(bytes)
                .unwrap()
                .contains(r"\tblind-180\tblindtype3")
        );
    }
}

#[test]
fn cell_line_breaks_warn_once_while_paragraph_breaks_replay_exactly() {
    for (word, expected) in [(r"{\line}", 1), (r"\par ", 0)] {
        let source = format!(
            r"{{\rtf1\ansi\trowd\trgaph108\trleft0\cellx1111\pard\intbl A{word}B{word}C\cell\row\pard After\par}}"
        );
        let file = open_bytes(source.as_bytes().to_vec()).unwrap();
        assert_eq!(table_warnings(&file), expected, "{source}");
        assert_eq!(cells(&replay(source.as_bytes())), ["A\nB\nC"]);
    }
}

#[test]
fn indent_without_a_twip_unit_uses_row_padding_or_the_gap() {
    for (options, expected) in [
        (
            r"\tblindtype1\trpaddl360\trpaddfl3\trpaddr360\trpaddfr3",
            560,
        ),
        ("", 308),
        (
            r"\tblindtype0\trpaddl360\trpaddfl3\trpaddr150\trpaddfr3",
            560,
        ),
        (r"\tblindtype2\trpaddl0\trpaddfl3", 200),
        (r"\trpaddl360", 308),
        (r"\tblindtype1\trpaddr240\trpaddfr3", 200),
        (r"\tblindtype1\trpaddl360\trpaddfl3\clpadl420\clpadfl3", 560),
    ] {
        let source = format!(
            r"{{\rtf1\ansi\trowd\trgaph108\trleft200\tblind-180{options}\cellx3080\pard\intbl abc\cell\row\pard end}}"
        );
        let file = open_bytes(source.as_bytes()).unwrap();
        let set = |n| Props::new().with(Key::wire("indent"), n);
        for f in [&file, &replay(source.as_bytes())] {
            let p = f.get(TABLE).unwrap();
            let value = p
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "indent")
                .unwrap()
                .to_string();
            assert_eq!(value, expected.to_string(), "{options}");
        }
        assert_eq!(
            file.set(TABLE, set(expected)).unwrap().to_bytes().unwrap(),
            source.as_bytes()
        );
        let edited = file.set(TABLE, set(400)).unwrap();
        let bytes = edited.to_bytes().unwrap();
        let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        let row = &doc.tables()[0].rows()[0];
        let left = 400 - (expected - 200);
        assert_eq!(row.geometry().left_edge_twips(), Some(left));
        assert_eq!(row.cells()[0].right_boundary(), Some(left + 2880));
        assert_eq!(row.geometry().indent().unwrap().value(), 400);
        assert_eq!(
            edited.set(TABLE, set(400)).unwrap().to_bytes().unwrap(),
            bytes
        );
    }
}

#[test]
fn padding_and_indent_use_the_new_padding_in_either_order() {
    let source = br"{\rtf1\ansi\trowd\trgaph108\trleft200\tblind-180\cellx3080\pard\intbl abc\cell\row\pard end}";
    for props in [
        Props::new()
            .with(Key::wire("indent"), 308)
            .with(Key::wire("padding"), 360),
        Props::new()
            .with(Key::wire("padding"), 360)
            .with(Key::wire("indent"), 308),
    ] {
        let file = open_bytes(source.as_slice())
            .unwrap()
            .set(TABLE, props)
            .unwrap();
        let bytes = file.to_bytes().unwrap();
        let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        let row = &doc.tables()[0].rows()[0];
        assert_eq!(row.geometry().indent().unwrap().value(), 308);
        assert_eq!(row.geometry().left_edge_twips(), Some(-52));
        assert_eq!(row.cells()[0].right_boundary(), Some(2828));
    }
}

#[test]
fn implicit_zero_indent_keeps_a_consistent_grid() {
    let source = br"{\rtf1\ansi\trowd\trgaph108\trleft-108\tblindtype3\cellx1332\pard\intbl x\cell\row\pard end}";
    let file = open_bytes(source.as_slice()).unwrap();
    let set = || Props::new().with(Key::wire("indent"), 0);
    assert_eq!(file.set(TABLE, set()).unwrap().to_bytes().unwrap(), source);
    let inconsistent = br"{\rtf1\ansi\trowd\trgaph108\trleft200\tblindtype3\cellx1640\pard\intbl x\cell\row\pard end}";
    let edited = open_bytes(inconsistent.as_slice())
        .unwrap()
        .set(TABLE, set())
        .unwrap();
    let bytes = edited.to_bytes().unwrap();
    let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    let row = &doc.tables()[0].rows()[0];
    assert_eq!(row.geometry().left_edge_twips(), Some(-108));
    assert_eq!(row.cells()[0].right_boundary(), Some(1332));
    assert_eq!(edited.set(TABLE, set()).unwrap().to_bytes().unwrap(), bytes);
}

#[test]
fn dump_names_the_unknown_indent_unit_once() {
    let row = r"\trowd\trgaph108\trleft0\tblind720\tblindtype42\cellx1440\pard\intbl x\cell\row";
    let source = format!(r"{{\rtf1\ansi{row}{row}\pard gap\par{row}\pard end}}");
    let file = open_bytes(source.as_bytes()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.property_wire() == Some("indent") && w.message().contains("42"))
            .count(),
        1
    );
    assert_eq!(cells(&replay(source.as_bytes())), ["x", "x", "x"]);
}

#[test]
fn padding_cannot_override_an_explicit_indent_on_a_fixed_grid() {
    for alignment in [r"\trqc", r"\trqr"] {
        for unit in ["", r"\tblindtype0", r"\tblindtype1", r"\tblindtype2"] {
            let raw = format!(
                r"{{\rtf1\ansi\trowd{alignment}\trgaph108\trleft200\tblind-180{unit}\cellx3080\pard\intbl abc\cell\row\pard end}}"
            );
            let file = open_bytes(raw.as_bytes()).unwrap();
            for order in [
                [("indent", 308), ("padding", 360)],
                [("padding", 360), ("indent", 308)],
            ] {
                let props = || {
                    order
                        .into_iter()
                        .map(|(key, n)| (Key::wire(key), n))
                        .collect::<Props<'_>>()
                };
                let edited = file.set(TABLE, props()).unwrap();
                let bytes = edited.to_bytes().unwrap();
                let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
                let row = &doc.tables()[0].rows()[0];
                assert_eq!(row.geometry().indent().unwrap().value(), 308, "{raw}");
                assert_eq!(row.geometry().left_edge_twips(), Some(200));
                assert_eq!(row.cells()[0].right_boundary(), Some(3080));
                assert_eq!(
                    edited.set(TABLE, props()).unwrap().to_bytes().unwrap(),
                    bytes
                );
            }
        }
    }
}

// Word counts a bare paragraph after a table even when our table reader
// treats its first mark as a structural separator.
fn body_marks(input: &[u8]) -> Vec<&str> {
    let mut row = false;
    std::str::from_utf8(input)
        .unwrap()
        .split('\\')
        .filter_map(|s| {
            let word = s.split(|c: char| !c.is_ascii_alphabetic()).next()?;
            match word {
                "trowd" => row = true,
                "row" => row = false,
                "pard" | "par" if !row => return Some(word),
                _ => {},
            }
            None
        })
        .collect()
}

#[test]
fn replay_does_not_insert_visible_paragraphs_after_tables() {
    let row = r"\trowd\trgaph108\trleft0\cellx1440{\pard\plain\intbl a\cell }\row ";
    let paragraph = r"{\pard Text\par}";
    let separator = r"{\pard\par }";
    for content in [
        format!("{row}{paragraph}"),
        format!("{paragraph}{row}{paragraph}{paragraph}{row}{paragraph}"),
        format!("{paragraph}{row}"),
        format!("{row}{separator}{row}{paragraph}"),
        format!("{row}{separator}{row}"),
        format!("{row}{separator}{separator}{paragraph}"),
    ] {
        let source = format!(r"{{\rtf1\ansi {content}}}");
        let original = open_bytes(source.as_bytes()).unwrap();
        let dump = original.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let blank = create(FileFormat::Rtf).unwrap();
            let result = blank.batch(dump.items(), mode).unwrap();
            let bytes = result.file().to_bytes().unwrap();
            assert_eq!(
                body_marks(&bytes),
                body_marks(source.as_bytes()),
                "{mode:?} {source}"
            );
            assert_eq!(result.file().text().unwrap(), original.text().unwrap());
            assert_eq!(cells(result.file()), cells(&original));
        }
    }
}
