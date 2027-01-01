#![cfg(feature = "rtf")]

use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Props,
    batch::{Options, Unsupported},
    open_bytes,
};

const REVIEW: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-review-controls.rtf");
const MOVES: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-tracked-moves.rtf");
const STORIES: &[u8] = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\ftnbj{\header Header {\revised\revauth1\revdttm667323072 HeadNew}\par}{\footer Footer {\deleted\revauthdel1\revdttmdel667323072 FootOld}\par}\pard Before {\revised\revauth1\revdttm667323072 New}{\deleted\revauthdel1\revdttmdel667323072 Old} after{\super\chftn}{\footnote \chftn Note {\revised\revauth1\revdttm667323072 NoteNew}\par}\par\trowd\cellx3000\pard\intbl Cell {\deleted\revauthdel1\revdttmdel667323072 CellOld}\cell\row\pard End\par}";

fn prop(file: &File, path: &str, key: &str) -> String {
    if key == "text" {
        return file
            .get(path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned();
    }
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

fn item(path: &'static str, action: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([("action", action)]));
    item
}

#[test]
fn word_revisions_in_source_order() {
    let file = open_bytes(REVIEW).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 3);
    assert_eq!(prop(&file, "/revision[1]", "type"), "format");
    assert_eq!(prop(&file, "/revision[2]", "type"), "ins");
    assert_eq!(prop(&file, "/revision[3]", "type"), "del");
    assert_eq!(
        prop(&file, "/revision[@type=del]", "text"),
        "REVIEW_DELETE_003"
    );
    assert_eq!(prop(&file, "/revision[2]", "author"), "Ryker Zhu");
    assert_eq!(prop(&file, "/revision[1]", "date"), "2026-10-15T13:49:00");
    assert_eq!(file.to_bytes().unwrap(), REVIEW);

    let moves = open_bytes(MOVES).unwrap();
    assert_eq!(
        prop(&moves, "/revision[@id=move242987239][@type=moveTo]", "type"),
        "moveTo"
    );

    let file = open_bytes(STORIES).unwrap();
    assert_eq!(file.query("revision[@type=del]").unwrap().count(), 3);
    let mut nodes = file.query("revision[@author=Ada]").unwrap();
    for (i, expected) in ["HeadNew", "FootOld", "New", "Old", "NoteNew", "CellOld"]
        .into_iter()
        .enumerate()
    {
        let node = nodes.next().unwrap().unwrap();
        assert_eq!(node.path().to_string(), format!("/revision[{}]", i + 1));
        assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
    }
    assert!(nodes.next().is_none());
}

#[test]
fn single_changes_keep_unknown_bytes_and_unicode() {
    let src=br"{\rtf1\ansi A{\*\vendor abc}{\deleted\revauth0 old}{\b\revised\revauth0 \u945?{\i !}}Z\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    assert_eq!(prop(&file, "/revision[2]", "text"), "α!");
    let result = file
        .set(
            "/revision[2]",
            Props::from_wire([("revision.action", "accept")]),
        )
        .unwrap();
    assert_eq!(
        result.to_bytes().unwrap(),
        br"{\rtf1\ansi A{\*\vendor abc}{\deleted\revauth0 old}{\b\u945?{\i !}}Z\par}"
    );
    assert_eq!(result.query("revision").unwrap().count(), 1);
}

#[test]
fn bulk_review_and_undo() {
    for source in [REVIEW, STORIES, MOVES] {
        for action in ["accept", "reject"] {
            let file = open_bytes(source).unwrap();
            let path = if source == MOVES {
                "/revision[2]"
            } else {
                "/revision"
            };
            let edited = file.apply(item(path, action)).unwrap();
            let bytes = edited.file().to_bytes().unwrap();
            let reopened = open_bytes(bytes.clone()).unwrap();
            assert_eq!(reopened.query("revision").unwrap().count(), 0);
            let text = reopened.text().unwrap();
            if source == REVIEW {
                assert_eq!(text.contains("REVIEW_INSERT_003"), action == "accept");
                assert_eq!(text.contains("REVIEW_DELETE_003"), action == "reject");
            } else if source == MOVES {
                assert_eq!(text.matches("SOURCE_018").count(), 1);
                assert_eq!(
                    text.find("SOURCE_018").unwrap() < text.find("ANCHOR_018").unwrap(),
                    action == "reject"
                );
            } else {
                let raw = std::str::from_utf8(&bytes).unwrap();
                for word in ["HeadNew", "NoteNew", "New"] {
                    assert_eq!(raw.contains(word), action == "accept");
                }
                for word in ["CellOld", "FootOld", "Old"] {
                    assert_eq!(raw.contains(word), action == "reject");
                }
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch([item(path, action)], mode).unwrap();
                assert_eq!(commit.file().to_bytes().unwrap(), bytes);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    source
                );
            }
        }
    }
}

#[test]
fn filters_warnings_and_duplicates() {
    let file = open_bytes(STORIES).unwrap();
    let path = "/revision[@author=ada][@type=del]";
    let options = Options::new().unsupported(Unsupported::Warn);
    for mut kv in [
        [("action", "accept"), ("AUTHOR", "Bob")],
        [("AUTHOR", "Bob"), ("action", "accept")],
    ] {
        let mut cmd = item(path, "accept");
        cmd.props = Some(Props::from_wire(kv));
        let result = file.apply_with(&cmd, &options).unwrap();
        assert_eq!(result.value().warnings[0].property_wire(), Some("AUTHOR"));
        assert_eq!(result.file().query("revision").unwrap().count(), 3);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch_with([cmd.clone()], &options.mode(mode)).unwrap();
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                result.file().to_bytes().unwrap()
            );
        }
        for pair in &mut kv {
            if pair.0 == "AUTHOR" {
                *pair = ("revision.action", "reject")
            }
        }
        assert_eq!(
            file.set(path, Props::from_wire(kv)).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    assert_eq!(
        file.apply_with(item(path, "garbage"), &options)
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
}

#[test]
fn staged_paths_use_the_surviving_revisions() {
    let src=br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\revised\revauth1 one}{\deleted\revauthdel1 two}B\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file
            .batch(
                [
                    item("/revision[1]", "reject"),
                    item("/revision[1]", "reject"),
                ],
                mode,
            )
            .unwrap();
        assert_eq!(commit.file().text().unwrap().trim(), "AtwoB");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            src
        );
    }
    let error = file
        .batch(
            [
                item("/revision[1]", "reject"),
                item("/revision[2]", "accept"),
            ],
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(file.to_bytes().unwrap(), src);
}

#[test]
fn dump_warns_and_replays_visible_text() {
    let file=open_bytes(br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\revised\revauth1 one}{\deleted\revauthdel1 two}B\par}".as_slice()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.to_string().contains("revision"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = litchi_ops::create(litchi_core::FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(copy.file().text().unwrap().contains("AoneB"));
    }
}

#[test]
fn permissions_keep_source_order_and_only_explicit_ids() {
    let bytes = br"{\rtf1 a\ebcstart b{\*\protstart 0300010003000000}c\ebcend d{\*\protend 0300010003000000}e}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    assert_eq!(file.query("permStart").unwrap().count(), 2);
    assert_eq!(prop(&file, "/permStart[1]", "text"), "bc");
    assert_eq!(prop(&file, "/permStart[2]", "id"), "0300010003000000");
    assert_eq!(
        prop(&file, "/permStart[@id=0300010003000000]", "text"),
        "cd"
    );
    assert!(
        file.set("/permStart[1]", Props::from_wire([("id", "01")]))
            .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn word_tracks_through_zero_toggles_to_the_group_end() {
    let bytes=br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\revised\revauth1 ins{\revised0 kept}more}B\par}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    let node = file.get("/revision[@author=Ada]").unwrap();
    assert_eq!(
        node.view()
            .format()
            .unwrap()
            .find(|p| p.key() == "text")
            .unwrap()
            .to_string(),
        "inskeptmore"
    );
    let edit = file.apply(item("/revision", "reject")).unwrap();
    assert_eq!(edit.file().text().unwrap().trim(), "AB");
}

#[test]
fn previous_properties_apply_only_in_their_run() {
    let bytes=br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\b\crauth1\crdate667323072 {\*\oldcprops \b0\crauth1\crdate667323072 }mark} B{\i\crauth1\crdate667323072 unchanged}\par}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 1);
    for (action, expected) in [("accept", r"{\b mark}"), ("reject", r"{\b \b0 mark}")] {
        let result = file.apply(item("/revision", action)).unwrap();
        let data = result.file().to_bytes().unwrap();
        let text = String::from_utf8(data).unwrap();
        assert!(text.contains(expected), "{text}");
        assert!(text.ends_with(r" B{\i\crauth1\crdate667323072 unchanged}\par}"));
    }
}

#[test]
fn endnote_and_story_formatting_changes_keep_their_text() {
    let bytes=br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}{\header H{\i\crauth1\crdate667323072 {\*\oldcprops \i0 }before}\par}\pard A{\footnote\ftnalt \chftn {\deleted\revauthdel1 \u233?nd}}\par}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    assert_eq!(prop(&file, "/revision[1]", "text"), "before");
    assert_eq!(prop(&file, "/revision[2]", "text"), "énd");
    let restored = file.apply(item("/revision", "reject")).unwrap();
    assert_eq!(restored.file().query("revision").unwrap().count(), 0);
    assert!(prop(restored.file(), "/endnote[1]", "text").contains("énd"));
}

#[test]
fn paired_moves_in_cells_and_headers() {
    let moved = r"{\deleted\mvauth1\mvdate-2014675705\mvf\revauthdel1\revdttmdel-2014675705 {\*\mvfmf move242987239 0100077dea87}source}{\*\mvfml move242987239}anchor{\revised\revauth1\revdttm-2014675705\mvauth1\mvdate-2014675705\mvt {\*\mvtof move242987239 0100077dea87}source}{\*\mvtol move242987239}";
    for story in [
        format!(r"{{\header {moved}\par}}"),
        format!(r"\trowd\cellx3000\pard\intbl {moved}\cell\row"),
    ] {
        let src = format!(r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}{story}\pard Body\par}}");
        let file = open_bytes(src.as_bytes()).unwrap();
        assert_eq!(prop(&file, "/revision[1]", "type"), "moveFrom");
        assert_eq!(prop(&file, "/revision[2]", "type"), "moveTo");
        let out = file.apply(item("/revision[1]", "accept")).unwrap();
        let text = String::from_utf8(out.file().to_bytes().unwrap()).unwrap();
        assert!(!text.contains("move242987239"), "{text}");
        assert_eq!(text.matches("source").count(), 1);
        assert!(text.find("anchor").unwrap() < text.find("source").unwrap());
    }
}

#[test]
fn repeated_switches_in_one_group_follow_word_author_boundaries() {
    for (author, count) in [(1, 1), (2, 2)] {
        let source = format!(
            r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}{{Bea;}}}}\pard A{{\revised\revauth1 first\revised0 middle\revised\revauth{author} second}}B\par}}"
        );
        let file = open_bytes(source.as_bytes()).unwrap();
        assert_eq!(file.query("revision").unwrap().count(), count);
        let result = file.apply(item("/revision[1]", "reject")).unwrap();
        assert_eq!(
            result.file().text().unwrap().trim(),
            if author == 1 { "AB" } else { "AsecondB" }
        );
        assert_eq!(result.file().query("revision").unwrap().count(), count - 1);
    }
}

#[test]
fn a_discarded_row_leaves_the_table_as_in_word() {
    let row = |a: &str, mark: &str| {
        format!(
            r"\trowd\cellx2000\cellx4000\pard\intbl {{{mark} {a}1}}{{\cell }}{{{mark} {a}2}}{{\cell }}\pard\intbl {{{mark}\trowd\cellx2000\cellx4000\row }}"
        )
    };
    let (ins, del) = (
        r"\revised\revauth1\revdttm667323072",
        r"\deleted\revauthdel1\revdttmdel667323072",
    );
    let doc = |rows: String| {
        format!(
            r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}\pard Before\par {rows}\pard After\par}}"
        )
    };
    let table = doc(row("a", "") + &row("b", del) + &row("c", ins) + &row("d", ""));
    let file = open_bytes(table.as_bytes()).unwrap();
    for (action, kept, gone) in [("accept", "c", "b"), ("reject", "b", "c")] {
        let edited = file.apply(item("/revision", action)).unwrap();
        let next = edited.file();
        assert_eq!(next.query("revision").unwrap().count(), 0);
        assert_eq!(next.query("tr").unwrap().count(), 3, "{action}");
        assert_eq!(
            prop(next, "/body/tbl[1]/tr[2]/tc[2]", "text"),
            format!("{kept}2")
        );
        let raw = String::from_utf8(next.to_bytes().unwrap()).unwrap();
        assert!(!raw.contains(&format!("{gone}1")) && raw.contains("After"));
        let back = edited.patch().inverse().apply(next).unwrap();
        assert_eq!(back.to_bytes().unwrap(), table.as_bytes());
    }
    // A table that consists of discarded rows disappears.
    let source = doc(row("b", del) + &row("e", del));
    let file = open_bytes(source.as_bytes()).unwrap();
    let edited = file.apply(item("/revision", "accept")).unwrap();
    assert_eq!(edited.file().query("tbl").unwrap().count(), 0);
    let kept = file.apply(item("/revision", "reject")).unwrap();
    assert_eq!(kept.file().query("tr").unwrap().count(), 2);
}

#[test]
fn a_discarded_inner_row_leaves_the_outer_cell() {
    let source = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard\intbl\itap2 x\nestcell{\deleted\revauthdel1 {\*\nesttableprops\trowd\cellx1000\nestrow}}\pard\intbl\itap1 y\cell\trowd\cellx3000\row\pard End\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let edit = file.apply(item("/revision", "accept")).unwrap();
    let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    assert!(!raw.contains("nestrow"));
    assert!(raw.ends_with(r"\pard\intbl\itap1 y\cell\trowd\cellx3000\row\pard End\par}"));
}

#[test]
fn deleted_controls_in_stories_leave_with_their_text() {
    let deleted = r"{\deleted\revauthdel1\revdttmdel667323072 a\tab b\line c\bullet d}";
    let source = format!(
        r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}{{\header H{deleted}Z\par}}\pard Body{{\footnote N{deleted}Z}}\par}}"
    );
    let file = open_bytes(source.as_bytes()).unwrap();
    assert_eq!(prop(&file, "/revision[1]", "text"), "a\tb\nc\u{2022}d");
    let edited = file.apply(item("/revision", "accept")).unwrap();
    let raw = String::from_utf8(edited.file().to_bytes().unwrap()).unwrap();
    assert!(
        raw.contains(r"{\header H{}Z\par}") && raw.contains(r"{\footnote N{}Z}"),
        "{raw}"
    );
}

#[test]
fn a_zero_parameter_does_not_split_a_deletion() {
    let source = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\deleted\revauthdel1 one\deleted0 two}B\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 1);
    assert_eq!(prop(&file, "/revision[1]", "text"), "onetwo");
    let edited = file.apply(item("/revision", "accept")).unwrap();
    assert_eq!(edited.file().text().unwrap().trim(), "AB");
}

#[test]
fn tracked_rows_in_headers_footers_and_notes() {
    for (mark, discard) in [
        (r"\deleted\revauthdel1", "accept"),
        (r"\revised\revauth1", "reject"),
    ] {
        let row =
            format!(r"\trowd\cellx2000\pard\intbl Text\cell{{{mark}\trowd\cellx2000\row}}\pard");
        let source = format!(
            r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}{{\header {row}H\par}}{{\footer {row}F\par}}\pard Body{{\footnote {row}N}}\par}}"
        );
        let file = open_bytes(source.as_bytes()).unwrap();
        assert_eq!(file.query("revision").unwrap().count(), 3);
        for action in ["accept", "reject"] {
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edit = file.batch([item("/revision", action)], mode).unwrap();
                let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
                assert_eq!(
                    raw.matches("Text").count(),
                    if action == discard { 0 } else { 3 }
                );
                assert_eq!(
                    raw.matches(r"\row").count(),
                    if action == discard { 0 } else { 3 }
                );
                assert!(
                    raw.contains("Body")
                        && raw.contains(r"H\par")
                        && raw.contains(r"F\par")
                        && raw.contains("N}")
                );
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(edit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    source.as_bytes()
                );
            }
        }
    }
}

#[test]
fn the_next_vertical_merge_cell_becomes_the_head() {
    let source=br"{\rtf1\ansi\trowd\clvmgf\cellx1000\cellx2000\pard\intbl gone\cell A\cell{\deleted\revauthdel0\row}\trowd\clvmrg\cellx1000\cellx2000\pard\intbl\cell B\cell{\trowd\clvmrg\cellx1000\cellx2000\row}\trowd\clvmrg\cellx1000\cellx2000\pard\intbl\cell C\cell\row\pard End\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let edit = file.apply(item("/revision", "accept")).unwrap();
    let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(raw.matches(r"\clvmgf").count(), 2);
    assert_eq!(raw.matches(r"\clvmrg").count(), 1);
    assert!(!raw.contains("gone") && raw.contains(r"B\cell") && raw.contains(r"C\cell"));
}

#[test]
fn discarded_objects_are_refused_unchanged() {
    let field = r"{\deleted\revauthdel1 a{\field{\*\fldinst PAGE}{\fldrslt 7}}}";
    for (story, reason) in [
        (format!(r"\pard A{field}B\par"), "field"),
        (format!(r"{{\header A{field}B\par}}\pard Body\par"), "field"),
    ] {
        let source = format!(r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}{story}}}");
        let file = open_bytes(source.as_bytes()).unwrap();
        let error = file.apply(item("/revision", "accept")).unwrap_err();
        assert!(error.to_string().contains(reason), "{source}: {error}");
        let kept = file.apply(item("/revision", "reject")).unwrap();
        assert!(
            !String::from_utf8(kept.file().to_bytes().unwrap())
                .unwrap()
                .contains("deleted")
        );
    }
}

/// Accepting or rejecting everything names what it could not review.
#[test]
fn a_bulk_review_warns_once_about_changes_that_stay() {
    const NEW: &str = r"\revised\revauth1\revdttm667323072";
    const OLD: &str = r"\deleted\revauthdel2\revdttmdel667323072";
    let open = |body: &str| {
        let source = format!(
            r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}{{Bob;}}}}\pard A{{{NEW} new}}{body}\par}}"
        );
        open_bytes(source.into_bytes()).unwrap()
    };
    let link = format!(
        r#"{{\field{{\*\fldinst {{{NEW} HYPERLINK "https://example.org"}}}}{{\fldrslt {{{NEW} one}}{{\b{NEW} two}}}}}}"#
    );
    let field = format!(r"{{\field{{\*\fldinst PAGE}}{{\fldrslt {{{OLD} 7}}}}}}");
    let equation = format!(r"{{\mmath{{\*\moMath{{\mr {{{NEW} x}}}}}}}}");
    let text_box = format!(
        r"{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt \pard t{{{NEW} in}}{{{OLD} out}}\par}}}}}}"
    );
    let paragraph = r"\par\pard\qr\prauth1\prdate667323072{\*\oldpprops \pard\ql}Right";
    let row = concat!(
        r"\par\trowd\clins\clinsauth1\cellx900\pard\intbl c\cell",
        r"{\trowd\clins\clinsauth1\cellx900\row}\pard"
    );
    let all = [&link, &field, &equation, &text_box, paragraph, row].concat();

    for (body, path, expected) in [
        (link.as_str(), "/revision", None),
        (&field, "/revision", None),
        (&equation, "/revision", None),
        (&text_box, "/revision", None),
        (paragraph, "/revision", None),
        (
            row,
            "/revision",
            Some("1 tracked change stays in the document: 1 in table formatting."),
        ),
        (
            &all,
            "/revision",
            Some("1 tracked change stays in the document: 1 in table formatting."),
        ),
        (
            &all,
            "/revision[@author=Ada][@type=ins]",
            Some("1 tracked change stays in the document: 1 in table formatting."),
        ),
        // One path reviews what it names, and nothing stays here.
        (&all, "/revision[1]", None),
        (
            r"\par{\listtext\deleted\revauthdel1 1.\tab}Listed",
            "/revision",
            None,
        ),
        (&field, "/revision[@author=Ada]", None),
        (
            r"{\field{\*\fldinst PAGE}{\fldrslt 7}} end",
            "/revision",
            None,
        ),
    ] {
        let file = open(body);
        for action in ["accept", "reject"] {
            let command = item(path, action);
            let single = file.apply(command.clone()).unwrap();
            let check = |warnings: &[litchi_ops::Error]| match expected {
                Some(expected) => {
                    assert_eq!(warnings.len(), 1, "{path} {body}: {warnings:?}");
                    assert_eq!(warnings[0].code(), Code::UnsupportedCapability);
                    assert_eq!(
                        warnings[0].message(),
                        format!("{expected} Review the rest in Word.")
                    );
                },
                None => assert!(warnings.is_empty(), "{path} {body}: {warnings:?}"),
            };
            check(&single.value().warnings);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let mut edit = BatchItem::new("set");
                edit.path = Some("/".into());
                edit.props = Some(Props::from_wire([("title", "Reviewed")]));
                let batch = file.batch([command.clone(), edit], mode).unwrap();
                for (i, result) in batch.value().iter().enumerate() {
                    let ItemResult::Applied(done) = result else {
                        panic!("{path} {body}: failed")
                    };
                    if i == 0 {
                        check(&done.warnings);
                    } else {
                        assert!(done.warnings.is_empty());
                    }
                }
            }
        }
    }

    let source = format!(r"{{\rtf1\ansi\pard A{row}\par}}");
    let file = open_bytes(source.into_bytes()).unwrap();
    let error = file.apply(item("/revision", "accept")).unwrap_err();
    assert_eq!(error.code(), Code::PathNotFound);
    assert!(
        error
            .suggestion()
            .unwrap()
            .contains("1 in table formatting")
    );
}

#[test]
fn review_displayed_runs_without_touching_their_containers() {
    let source = concat!(
        r"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}{Bob;}}\pard A",
        r#"{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt label{\deleted\revauthdel2 old}}}"#,
        r"{\field{\*\fldinst PAGE}{\fldrslt {\revised\revauth1 7}}}",
        r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \pard box{\deleted\revauthdel2 \u945?{\b !}}\par}}}",
        r"{\mmath{\*\moMath{\mr\mscr0\msty2 x}{\revised\revauth1 {\mr\mscr0\msty2 y}}}}",
        r"{\*\vendor saved}Z\par}"
    );
    let file = open_bytes(source.as_bytes()).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 4);
    for (i, text) in ["old", "7", "α!", "y"].iter().enumerate() {
        assert_eq!(prop(&file, &format!("/revision[{}]", i + 1), "text"), *text);
    }
    for (action, accept) in [("accept", true), ("reject", false)] {
        let result = file.apply(item("/revision", action)).unwrap();
        assert!(result.value().warnings.is_empty());
        let bytes = result.file().to_bytes().unwrap();
        let text = std::str::from_utf8(&bytes).unwrap();
        assert!(text.contains(r#"HYPERLINK "https://example.org""#));
        assert!(text.contains(r"\fldinst PAGE") && text.contains(r"{\*\vendor saved}Z"));
        assert_eq!(text.contains("old"), !accept);
        assert_eq!(text.contains('7'), accept);
        assert_eq!(text.contains(r"\u945?"), !accept);
        assert_eq!(text.contains(" y"), accept);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch([item("/revision", action)], mode).unwrap();
            assert_eq!(batch.file().to_bytes().unwrap(), bytes);
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                source.as_bytes()
            );
        }
    }
}

#[test]
fn a_marked_field_instruction_and_its_cache_are_one_change() {
    let source=br#"{\rtf1\ansi A{\field{\*\fldinst {\revised\revauth0 HYPERLINK "https://example.org"}}{\fldrslt {\revised\revauth0 one}{\b\revised\revauth0 two}}}B}"#;
    let file = open_bytes(source.as_slice()).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 1);
    assert_eq!(prop(&file, "/revision[1]", "text"), "onetwo");
    let discard = file.apply(item("/revision[1]", "reject")).unwrap();
    assert_eq!(discard.file().to_bytes().unwrap(), br"{\rtf1\ansi AB}");
    let keep = file.apply(item("/revision[1]", "accept")).unwrap();
    assert_eq!(keep.file().query("revision").unwrap().count(), 0);
    assert_eq!(
        prop(keep.file(), "/body/p[1]/hyperlink[1]", "text"),
        "onetwo"
    );
}

#[test]
fn word_math_runs_are_ordered_with_body_revisions() {
    let source = include_bytes!("../../../test-data/equations/word/tracked.rtf");
    let file = open_bytes(source.as_slice()).unwrap();
    let words: Vec<_> = file
        .query("revision")
        .unwrap()
        .map(|node| node.unwrap().view().text().unwrap().unwrap().into_owned())
        .collect();
    assert_eq!(words, ["new", "insword ", "gone", "delword ", "b", "c"]);
    for action in ["accept", "reject"] {
        let edited = file.apply(item("/revision", action)).unwrap();
        assert!(edited.value().warnings.is_empty());
        assert_eq!(edited.file().query("revision").unwrap().count(), 0);
        let raw = String::from_utf8(edited.file().to_bytes().unwrap()).unwrap();
        assert_eq!(edited.file().query("equation").unwrap().count(), 3);
        assert_eq!(raw.contains("msty2 new"), action == "accept");
        assert_eq!(raw.contains("msty2 gone"), action == "reject");
    }
}

#[test]
fn paragraph_review_restores_saved_properties_without_changing_the_next_paragraph() {
    let source = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard\qr\li720\prauth1\prdate667323072\adjustright{\*\oldpprops \pard\qc\li120}First\par\pard\ql Second\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    assert_eq!(
        file.query("revision[@author=Ada][@type=format]")
            .unwrap()
            .count(),
        1
    );
    assert_eq!(prop(&file, "/revision[1]", "date"), "2024-06-17T11:00:00");
    for (action, align) in [("accept", "right"), ("reject", "center")] {
        let edit = file.apply(item("/revision", action)).unwrap();
        assert_eq!(prop(edit.file(), "/body/p[1]", "align"), align);
        let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
        assert!(raw.ends_with(r"First\par\pard\ql Second\par}"));
        assert!(!raw.contains("oldpprops") && !raw.contains("prauth") && !raw.contains("prdate"));
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
    }
}

#[test]
fn refusal_identifies_the_blocking_change_after_a_staged_edit() {
    let source = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}A{\revised first}{\deleted\revauthdel1 a{\field{\*\fldinst PAGE}{\fldrslt 7}}}B\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let mut command = item("/revision", "accept");
    command.props = Some(Props::from_wire([("AcTion", "accept")]));
    let error = file.apply(command.clone()).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("AcTion"));
    assert!(
        error.message().contains("/revision[2] (del, Ada)"),
        "{error}"
    );
    let options = Options::new().unsupported(Unsupported::Warn);
    let same = file.apply_with(command.clone(), &options).unwrap();
    assert_eq!(same.value().warnings[0].property_wire(), Some("AcTion"));
    assert_eq!(same.file().to_bytes().unwrap(), source);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file
            .batch_with(
                [item("/revision[1]", "reject"), command.clone()],
                &options.mode(mode),
            )
            .unwrap();
        let ItemResult::Applied(result) = &batch.value()[1] else {
            panic!("expected a warning")
        };
        assert!(
            result.warnings[0]
                .message()
                .contains("/revision[1] (del, Ada)")
        );
        assert_eq!(result.warnings[0].property_wire(), Some("AcTion"));
        assert_eq!(batch.file().query("revision").unwrap().count(), 1);
    }
}

#[test]
fn paragraph_changes_need_saved_properties_but_no_author() {
    let source = br"{\rtf1\ansi\pard\qr{\*\oldpprops \pard\ql}First\par\pard\prauth0{\*\oldpprops }Second\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 1);
    let edit = file.apply(item("/revision", "reject")).unwrap();
    assert_eq!(prop(edit.file(), "/body/p[1]", "align"), "left");
    assert!(edit.value().warnings.is_empty());
}

#[test]
fn reviewing_several_stories_keeps_character_formatting_local() {
    let source = br"{\rtf1\ansi{\header \trowd\cellx2000\pard\intbl\b Head\cell{\deleted\revauthdel0\row}\pard\plain H\par}{\footer \trowd\cellx2000\pard\intbl\i Foot\cell{\deleted\revauthdel0\row}\pard F\par}\pard Before\par\trowd\cellx2000\pard\intbl Body\cell{\deleted\revauthdel0\row}\pard After\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let edit = file.apply(item("/revision", "accept")).unwrap();
    let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    assert!(
        !raw.contains(r"\row")
            && !raw.contains("Head")
            && !raw.contains("Foot")
            && !raw.contains("Body"),
        "{raw}"
    );
    assert!(
        raw.contains(r"\pard\plain H\par") && raw.contains(r"\i \pard F\par"),
        "{raw}"
    );
    assert!(raw.ends_with(r"\pard After\par}"), "{raw}");
}

#[test]
fn incomplete_row_does_not_discard_an_adjacent_story() {
    let source = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard Before{\revised good}\par{\header \trowd\cellx2000\pard\intbl H\cell{\deleted\revauthdel1\row keep}\pard End\par}\pard Body\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let error = file.apply(item("/revision", "accept")).unwrap_err();
    assert!(
        error.message().contains("/revision[2] (del, Ada)"),
        "{error}"
    );
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn a_text_box_and_its_fallback_share_one_revision() {
    let src = r"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \pard box{\revised\revauth1 new}\par}}{\shprslt{\*\do\dobxcolumn\dobypara\dodhgt8192\dptxbx\dptxlrtb{\dptxbxtext\pard box{\revised\revauth1 new}\par}\dpx0\dpy0\dpxsize1417\dpysize630}}}B\par}";
    let file = open_bytes(src.as_bytes()).unwrap();
    assert_eq!(file.query("revision").unwrap().count(), 1);
    let edit = file.apply(item("/revision[1]", "reject")).unwrap();
    let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(raw.matches("box{}").count(), 2);
    let different = src.replacen("new", "alt", 1);
    let file = open_bytes(different.as_bytes()).unwrap();
    let error = file.apply(item("/revision", "reject")).unwrap_err();
    assert!(error.message().contains("fallback"), "{error}");
    assert_eq!(file.to_bytes().unwrap(), different.as_bytes());
}

#[test]
fn restoring_a_note_names_the_deleted_reference_that_hid_more_changes() {
    let source = br"{\rtf1\ansi{\*\revtbl {Unknown;}{Ada;}}\pard A{\revised first}{\deleted\super\revauthdel1 \chftn {\footnote \pard N{\deleted\revauthdel1 old}}}B{\revised after}\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    for path in ["/revision", "/revision[2]"] {
        let error = file.apply(item(path, "reject")).unwrap_err();
        assert!(
            error.message().contains("/revision[2] (del, Ada)"),
            "{error}"
        );
        assert!(error.message().contains("note"), "{error}");
    }
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn word_applies_only_the_saved_paragraph_properties() {
    for saved in [r"\ql", r"\pard\ql"] {
        let source = format!(
            r"{{\rtf1\ansi\pard\qr\li720\prauth1{{\*\oldpprops {saved}}}First\par\pard\qr{{\*\oldpprops \pard\qr}}Second\par}}"
        );
        let file = open_bytes(source.as_bytes()).unwrap();
        assert_eq!(file.query("revision").unwrap().count(), 1);
        let edit = file.apply(item("/revision", "reject")).unwrap();
        assert_eq!(prop(edit.file(), "/body/p[1]", "align"), "left");
        assert_eq!(prop(edit.file(), "/body/p[1]", "indent"), "36pt");
        assert!(edit.value().warnings.is_empty());
    }
}

#[test]
fn paragraph_changes_in_text_boxes_use_the_local_alignment() {
    let source = br"{\rtf1\ansi\pard\ql {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \pard\qr\prauth0{\*\oldpprops \pard\ql}Label\par}}}After\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let edit = file.apply(item("/revision[1]", "reject")).unwrap();
    let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    assert!(raw.contains(r"\ql Label\par"), "{raw}");
    assert!(raw.ends_with(r"After\par}"));
}

const TRACKED_ROW: &str = "\\trowd\\cellx900\\pard\\intbl {\\revised\\revauth1 r}{\\revised\\revauth1\\cell}\\pard\\intbl{\\revised\\revauth1\\trowd\\cellx900\\row\\ltrrow\r\n}\r\n";

#[test]
fn word_wraps_controls_between_saved_formats_and_row_ends() {
    let source = format!(
        "{{\\rtf1\\ansi{{\\*\\revtbl {{Unknown;}}{{Ada;}}}}\\pard\\qc\\prauth1\\fs24\r\n\\lang1033{{\\*\\oldpprops \\pard\\qr}}A\\par{TRACKED_ROW}{{\\footer {TRACKED_ROW}\\pard F\\par}}\\pard End\\par}}"
    );
    let file = open_bytes(source.as_bytes()).unwrap();
    assert_eq!(prop(&file, "/revision[1]", "author"), "Ada");
    let edit = file.apply(item("/revision", "reject")).unwrap();
    assert!(edit.value().warnings.is_empty());
    assert_eq!(prop(edit.file(), "/body/p[1]", "align"), "right");
    let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    assert!(!raw.contains(r"\row"), "{raw}");
    assert!(!raw.contains(r"\prauth"), "{raw}");
}

#[test]
fn text_box_copies_can_wrap_at_different_places() {
    let story = |a: &str, b: &str| {
        format!(
            "\\pard box{{\\revised\\revauth1 new{a}}}{b}{{\\deleted\\revauthdel1 old}}\\par {TRACKED_ROW}\\pard tail{{\\revised\\revauth1 last}}\\par"
        )
    };
    let source = format!(
        r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}\pard A{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt {}}}}}{{\shprslt{{\*\do\dobxcolumn\dobypara\dodhgt8192\dptxbx\dptxlrtb{{\dptxbxtext {}}}\dpx0\dpy0\dpxsize1417\dpysize630}}}}}}B\par}}",
        story("\r\n", ""),
        story("", "\r\n")
    );
    let file = open_bytes(source.as_bytes()).unwrap();
    for (action, kept, dropped) in [
        ("accept", ["new", "last"], "old"),
        ("reject", ["old", "tail"], "new"),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file.batch(&[item("/revision", action)], mode).unwrap();
            let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
            for text in kept {
                assert_eq!(raw.matches(text).count(), 2, "{raw}");
            }
            assert!(!raw.contains(dropped), "{raw}");
            assert_eq!(raw.contains(r"\row"), action == "accept", "{raw}");
            assert_eq!(edit.file().query("revision").unwrap().count(), 0);
            let undone = edit.patch().inverse().apply(edit.file()).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), source.as_bytes());
        }
    }
}

#[test]
fn a_bulk_review_leaves_embedded_changes_that_need_word() {
    let overlap =
        r"{\field{\*\fldinst PAGE}{\fldrslt {\revised\revauth1{\deleted\revauthdel1 7}}}}";
    let source = format!(
        r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}\pard\tx900\prauth1{{\*\oldpprops \pard\tx500}}A{{\revised\revauth1 new}}{overlap}B\par}}"
    );
    let file = open_bytes(source.as_bytes()).unwrap();
    for (action, stays) in [
        (
            "accept",
            "2 tracked changes stay in the document: 2 in fields",
        ),
        ("reject", "2 in fields, 1 in paragraph formatting"),
    ] {
        let edit = file.apply(item("/revision", action)).unwrap();
        let warnings = &edit.value().warnings;
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].message().contains(stays), "{warnings:?}");
        let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
        assert!(raw.contains(overlap), "{raw}");
        assert_eq!(raw.contains("new"), action == "accept");
        // Only changes that need Word are left now.
        let error = edit.file().apply(item("/revision", action)).unwrap_err();
        assert!(error.message().contains("/revision[1] ("), "{error}");
    }
    let error = file.apply(item("/revision[1]", "reject")).unwrap_err();
    assert!(error.message().contains("(format, Ada)"), "{error}");
}
