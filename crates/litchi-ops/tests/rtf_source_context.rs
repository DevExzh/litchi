//! Run addresses in RTF bodies with other stories and inline objects.
#![cfg(feature = "rtf")]

use litchi_ops::{BatchMode, File, batch, open_bytes, wire_props};

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn body_run_edits_leave_other_stories_and_breaks_in_place() {
    let row = r"\trowd\cellx2000\pard\intbl First\par second\cell\row";
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt 42}}";
    let rest = r"{\*\bkmkstart x}keep{\*\bkmkend x}{\*\private x}{\pict\pngblip 89504e47}{\super\chftn{\footnote\pard\plain\chftn Note}}";
    let source = format!(
        r"{{\rtf1\ansi{{\header Head\par}}\pard Top\par {row}\pard Left{field}{{\b Middle}}\line Right{rest}\par\sect\pard End\par}}"
    );
    let file = open_bytes(source.as_bytes().to_vec()).unwrap();
    let items = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[2]/r[2]","props":{"text":"Longer","italic":true}},
        {"command":"remove","path":"/body/p[2]/r[1]"},
        {"command":"add","path":"/body/p[2]","type":"r","index":1,"props":{"text":"extra"}},
        {"command":"set","path":"/body/p[2]/r[3]","props":{"text":"Last"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&items, mode).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        for original in [
            field,
            row,
            rest,
            r"{\header Head\par}",
            r"\sect\pard End\par",
        ] {
            assert!(
                std::str::from_utf8(&bytes).unwrap().contains(original),
                "{original}"
            );
        }
        let reopened = open_bytes(bytes).unwrap();
        assert_eq!(text(&reopened, "/body/p[2]"), "Longer\nextraLastkeep");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.as_bytes()
        );
    }
}

#[test]
fn repeated_text_in_cells_is_never_a_body_run() {
    let source = br"{\rtf1\ansi\trowd\cellx1000{\pard\intbl Same\par Same\cell}\row\pard Same\par}";
    let file = open_bytes(source.to_vec()).unwrap();
    let path = "/body/p[1]/r[1]";
    let same = file
        .set(path, wire_props! {"text"=>"Same","bold"=>false})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), source);
    let changed = file
        .set(path, wire_props! {"bold"=>true,"text"=>"New"})
        .unwrap();
    assert_eq!(text(&changed, path), "New");
    assert!(
        changed
            .to_bytes()
            .unwrap()
            .starts_with(br"{\rtf1\ansi\trowd\cellx1000{\pard\intbl Same\par Same\cell}\row\pard ")
    );
}

#[test]
fn run_order_preserves_intervening_objects_formats_and_undo() {
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt 42}}";
    let input = format!(
        r"{{\rtf1\ansi\pard {{\i One}}{field}{{\b Two}}\line Three\par\trowd\cellx1200\intbl Cell\cell\row\pard Tail\par}}"
    );
    let source = open_bytes(input.as_bytes().to_vec()).unwrap();
    let items = batch::from_bytes(
        br#"[
        {"command":"swap","path":"/body/p[1]/r[1]","path2":"/body/p[1]/r[2]"},
        {"command":"move","path":"/body/p[1]/r[2]","index":2}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = source.batch(&items, mode).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        assert!(std::str::from_utf8(&bytes).unwrap().contains(field));
        let reopened = open_bytes(bytes).unwrap();
        assert_eq!(text(&reopened, "/body/p[1]"), "Two\nThreeOne");
        assert_eq!(text(&reopened, "/body/p[2]"), "Tail");
        for (key, expected) in [("bold", "Two"), ("italic", "One")] {
            let selector = format!("r[{key}=true]");
            let node = reopened
                .query(selector.as_str())
                .unwrap()
                .next()
                .unwrap()
                .unwrap();
            assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            input.as_bytes()
        );
    }
    let path = "/body/p[1]/r[1]";
    let noop = source
        .move_to(
            path,
            litchi_ops::Placement::before("/body/p[1]/r[2]").unwrap(),
        )
        .unwrap();
    assert_eq!(noop.to_bytes().unwrap(), input.as_bytes());
    let swapped = source.swap(path, "/body/p[2]/r[1]").unwrap();
    assert_eq!(text(&swapped, "/body/p[1]"), "TailTwo\nThree");
    assert_eq!(text(&swapped, "/body/p[2]"), "One");
}

#[test]
fn reordering_cannot_detach_bookmarked_text() {
    let bytes = br"{\rtf1\ansi{\*\bkmkstart x}A{\*\bkmkend x}B}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    let first = "/body/p[1]/r[1]";
    assert!(file.move_to(first, litchi_ops::Placement::End).is_err());
    assert!(file.swap(first, "/body/p[1]/r[2]").is_err());
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn edits_keep_the_original_frame_type_and_undo_bytes() {
    use litchi_rtf::transport::{CompressionLimits, DecompressionLimits, compress, decompress};
    let input = b"{\\rtf1\\ansi\\ansicpg1252\\pard Caf\xe9{\\b One}\\par\\pard Tail\\par}";
    let items = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[1]/r[2]","props":{"text":"Two","italic":true}},
        {"command":"swap","path":"/body/p[1]/r[1]","path2":"/body/p[1]/r[2]"},
        {"command":"move","path":"/body/p[2]","index":0}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for lzfu in [false, true] {
        let frame = compress(input, lzfu, CompressionLimits::default()).unwrap();
        let file = open_bytes(frame.as_slice()).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&items, mode).unwrap();
            let bytes = commit.file().to_bytes().unwrap();
            assert_eq!(&bytes[8..12], &frame[8..12]);
            let payload = decompress(&bytes, DecompressionLimits::default()).unwrap();
            assert!(payload.windows(9).any(|x| x == br"\pard Tai"));
            let reopened = open_bytes(bytes).unwrap();
            assert_eq!(text(&reopened, "/body/p[2]"), "TwoCafé");
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(&reopened)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                frame
            );
        }
    }
}

#[test]
fn destination_text_can_straddle_character_groups_on_an_eight_bit_source() {
    let bytes=b"{\\rtf1\\ansi\\ansicpg1252{\\header {\\b H}{\\i ead}\\par}Caf\xe9{\\super\\chftn{\\footnote\\pard\\plain\\chftn {\\b N}{\\i ote}}}\\par\\trowd\\cellx1500\\pard\\intbl {\\b C}{\\i ell}\\cell\\row\\pard End\\par}";
    for path in ["/body/tbl[1]/tr[1]/tc[1]", "/header[1]", "/footnote[1]"] {
        let file = open_bytes(bytes.as_slice()).unwrap();
        let changed = file.set(path, wire_props! {"text"=>"Changed"}).unwrap();
        assert_eq!(text(&changed, path), "Changed");
        let output = changed.to_bytes().unwrap();
        assert!(output.windows(4).any(|s| s == b"Caf\xe9"));
        assert!(
            output.windows(17).any(|s| s == br"{\b Changed}{\i }"),
            "{path} {}",
            String::from_utf8_lossy(&output)
        );
    }
}

fn add_run() -> litchi_ops::NewNode<'static> {
    litchi_ops::NewNode::wire("run").prop(litchi_ops::Key::wire("text"), "X")
}

#[test]
fn paragraph_end_follows_objects_and_breaks_but_after_run_stays_beside_text() {
    use litchi_ops::Placement;
    let p = "/body/p[1]";
    let first = "/body/p[1]/r[1]";
    for tail in [
        r"{\field{\*\fldinst PAGE}{\fldrslt 1}}",
        r"{\pict\pngblip 89504e47}",
        r"{\super\chftn{\footnote Note}}",
        r"\line ",
        r"\page ",
    ] {
        let input = format!(r"{{\rtf1\ansi\pard {{\b Page}}{tail}\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let appended = file.add(p, add_run()).unwrap();
        let bytes = String::from_utf8(appended.file.to_bytes().unwrap()).unwrap();
        assert!(
            bytes.starts_with(input.strip_suffix(r"\par}").unwrap()),
            "{bytes}"
        );
        assert_eq!(text(&appended.file, "/body/p[1]/r[2]"), "X");
        let adjacent = file
            .add(p, add_run().at(Placement::after(first).unwrap()))
            .unwrap();
        let bytes = String::from_utf8(adjacent.file.to_bytes().unwrap()).unwrap();
        assert!(bytes.ends_with(&format!(r"{tail}\par}}")), "{bytes}");
        let input = format!(r"{{\rtf1\ansi\pard A{{\b Page}}{tail}\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let moved = file.move_to(first, Placement::End).unwrap();
        let bytes = String::from_utf8(moved.to_bytes().unwrap()).unwrap();
        assert!(
            bytes.split_once(tail).unwrap().1.contains(r"\u65 "),
            "{bytes}"
        );
    }
}

#[test]
fn moving_the_last_run_to_the_end_can_cross_a_line_break() {
    let file = open_bytes(br"{\rtf1\ansi A\line\par}".as_slice()).unwrap();
    let moved = file
        .move_to("/body/p[1]/r[1]", litchi_ops::Placement::End)
        .unwrap();
    assert_eq!(text(&moved, "/body/p[1]"), "\nA");
}

#[test]
fn removing_the_final_run_keeps_trailing_objects_in_the_paragraph() {
    for tail in [
        r"{\field{\*\fldinst PAGE}{\fldrslt 1}}",
        r"{\pict\pngblip 89504e47}",
        r"{\super\chftn{\footnote Note}}",
        r"{\shp{\*\shpinst{\sp{\sn wzName}{\sv Logo}}}}",
        r"{\*\vendor data}{\pict\pngblip 89504e47}",
    ] {
        let source = format!(r"{{\rtf1\ansi Top\par\pard Text{tail}}}");
        let file = open_bytes(source.as_bytes()).unwrap();
        let path = "/body/p[2]/r[1]";
        for result in [file.remove(path), file.set(path, wire_props! {"text"=>""})] {
            let bytes = result.unwrap().to_bytes().unwrap();
            let raw = std::str::from_utf8(&bytes).unwrap();
            assert!(
                raw.starts_with(&format!(r"{{\rtf1\ansi Top\par\pard {tail}")),
                "{raw}"
            );
            let reopened = open_bytes(bytes).unwrap();
            assert_eq!(reopened.query("p").unwrap().count(), 2);
            if tail.contains("pict") {
                assert_eq!(reopened.query("picture").unwrap().count(), 1);
            }
        }
    }
}

#[test]
fn replacement_uses_the_first_visible_text_in_each_story() {
    for (path, source) in [
        (
            "/footnote[1]",
            r"{\rtf1\ansi A{\footnote\pard\plain\chftn {\v h}visible}B}",
        ),
        (
            "/header[1]",
            r"{\rtf1\ansi{\header\pard {\v h}visible\par}Body}",
        ),
        (
            "/body/tbl[1]/tr[1]/tc[1]",
            r"{\rtf1\ansi\trowd\cellx1000\pard\intbl {\v h}visible\cell\row}",
        ),
    ] {
        let file = open_bytes(source.as_bytes()).unwrap();
        let changed = file.set(path, wire_props! {"text"=>"New"}).unwrap();
        let raw = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
        assert!(raw.contains(r"{\v }New"), "{path} {raw}");
    }
}

#[test]
fn hidden_prefixes_respect_nested_groups_and_local_resets() {
    for (runs, expected) in [
        (r"{\v h}{\b visible}", r"{\v }{\b New}"),
        (r"{\v h{\i h}\v0 visible}", r"{\v {\i }\v0 New}"),
        (r"\v hidden\plain visible", r"\v \plain New"),
        (r"{\v hidden}", r"{\v {\v0 New}}"),
    ] {
        let input = format!(r"{{\rtf1\ansi{{\footer {runs}\par}}Body}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let changed = file.set("/footer[1]", wire_props! {"text"=>"New"}).unwrap();
        let bytes = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
        assert!(bytes.contains(expected), "{bytes}");
    }
}

#[test]
fn new_text_does_not_join_an_existing_revision() {
    let input = br"{\rtf1\ansi\pard A{\revised\revauth1 ins}\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let added = file.add("/body/p[1]", add_run()).unwrap();
    let bytes = String::from_utf8(added.file.to_bytes().unwrap()).unwrap();
    assert!(bytes.contains(r"{\revised\revauth1 ins}"), "{bytes}");
}

#[test]
fn a_deleted_run_is_named_if_it_prevents_insertion() {
    let input = br"{\rtf1\ansi\pard A{\deleted old} End\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let error = file.add("/body/p[1]", add_run()).unwrap_err();
    assert!(
        matches!(error.leaf(),litchi_ops::error::Source::RtfEdit(litchi_rtf::edit::Error::Refused(r)) if r.reason().contains("tracked changes")),
        "{error}"
    );
}

#[test]
fn listed_paragraph_append_preserves_the_tracked_insert() {
    let input = br"{\rtf1\ansi{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}}\listid7}}{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}}\pard\ls1\ilvl0 A{\revised\revauth1 ins}\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let added = file.add("/body/p[1]", add_run()).unwrap();
    let package = litchi_rtf::Package::from_bytes(&added.file.to_bytes().unwrap()).unwrap();
    assert_eq!(package.revisions()[0].content, "ins");
    assert_eq!(text(&added.file, "/body/p[1]"), "AinsX");
}

#[test]
fn an_insertion_inside_a_reviewed_group_is_refused() {
    let input = br"{\rtf1\ansi\pard {\revised\revauth1 A{\b B}}\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let error = file
        .add(
            "/body/p[1]",
            add_run().at(litchi_ops::Placement::before("/body/p[1]/r[2]").unwrap()),
        )
        .unwrap_err();
    assert!(
        matches!(error.leaf(),litchi_ops::error::Source::RtfEdit(litchi_rtf::edit::Error::Refused(r)) if r.reason().contains("tracked changes"))
    );
    assert_eq!(file.to_bytes().unwrap(), input);
}

#[test]
fn different_insertion_ids_travel_with_the_text() {
    for (input, ids) in [
        (
            r"{\rtf1\ansi {\insrsid1 A}{\insrsid2 B}\par}",
            [Some(2), Some(1)],
        ),
        (r"{\rtf1\ansi A{\insrsid2 B}\par}", [Some(2), None]),
    ] {
        let file = open_bytes(input.as_bytes()).unwrap();
        let first = "/body/p[1]/r[1]";
        let second = "/body/p[1]/r[2]";
        for changed in [
            file.move_to(first, litchi_ops::Placement::End),
            file.swap(first, second),
        ] {
            let changed = changed.unwrap();
            assert_eq!(text(&changed, "/body/p[1]"), "BA");
            let bytes = changed.to_bytes().unwrap();
            let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
            let got = doc
                .raw()
                .blocks()
                .iter()
                .filter(|b| b.text.contains(['A', 'B']))
                .map(|b| b.formatting.insert_rsid)
                .collect::<Vec<_>>();
            assert_eq!(got, ids);
        }
    }
}

#[test]
fn a_run_that_cannot_be_located_does_not_make_the_document_corrupt() {
    for name in ["test950Encoding.rtf", "testNecCharacters.rtf"] {
        let file = litchi_ops::open(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data/rtf")
                .join(name),
        )
        .unwrap();
        let error = file
            .set("/body/p[1]/r[1]", wire_props! {"text"=>"Hello"})
            .unwrap_err();
        assert_eq!(
            error.code(),
            litchi_ops::Code::UnsupportedCapability,
            "{name} {error}"
        );
        assert!(
            matches!(error.leaf(), litchi_ops::error::Source::RtfEdit(litchi_rtf::edit::Error::Refused(r))
            if r.reason().contains("run boundaries"))
        );
    }
}

#[test]
fn a_line_after_the_table_is_not_a_table_separator() {
    let input = br"{\rtf1\ansi\trowd\cellx1000\pard\intbl Cell\cell\row\pard A\line B\par}";
    let source = open_bytes(input.as_slice()).unwrap();
    let file = source.remove("/body/p[1]/r[1]").unwrap();
    assert_eq!(text(&file, "/body/p[1]"), "\nB");
    let next = file
        .set("/body/p[1]/r[1]", wire_props! {"text"=>"Next"})
        .unwrap();
    assert_eq!(
        text(&open_bytes(next.to_bytes().unwrap()).unwrap(), "/body/p[1]"),
        "\nNext"
    );
}

#[test]
fn visible_entries_keep_the_addresses_of_surrounding_runs() {
    for (entry, after) in [
        (r"{\xe idx}", 3),
        (r"{\tc Head}", 3),
        (r"{\txe see}", 3),
        (r"{\xe {\rtlch idx}}", 3),
        (r"{\tc {Head}\tcl2}", 3),
        (r"{\tcn Head}", 3),
        (r"{\xe idx{\txe see}}", 3),
        (r"{\xe idx{\rxe bm}}", 3),
        (r"{\xe Head\par Body}", 5),
        (r"{\tc Head\line Body}", 5),
        (r"{\xe \u945?idx}", 3),
        (r"{\tc {\b Alpha}Beta}", 4),
        (r"{\xe {\v hide}{\v0 show}}", 3),
        (r"{\v {\xe {\v idx}}}", 2),
        (r"{\*\xe idx}", 2),
        (r"{\pard\plain \xe idx}", 3),
        (r"{\atnid id}", 3),
        (r"{\bkmkstart b}", 3),
        (r"{\bkmkend b}", 3),
    ] {
        let input = format!(r"{{\rtf1\ansi\pard One\par z{entry}Tail\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let path = "/body/p[1]/r[1]";
        let last = format!("/body/p[2]/r[{after}]");
        assert_eq!(text(&file, &last), "Tail", "{entry}");
        for changed in [
            file.set(path, wire_props! {"text"=>"New"}),
            file.set(path, wire_props! {"bold"=>true}),
            file.remove(path),
            file.add("/body/p[1]", add_run()).map(|a| a.file),
            file.set(&last, wire_props! {"text"=>"New"}),
            file.set("/body/p[2]/r[1]", wire_props! {"italic"=>true}),
        ] {
            let edited = changed.unwrap_or_else(|e| panic!("{entry} {e}"));
            let bytes = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
            assert!(bytes.contains(entry), "{bytes}");
        }
    }
}

#[test]
fn blanks_before_a_destination_word_leave_other_runs_editable() {
    for blank in [" ", "\t"] {
        for (group, kept) in [
            (r"\pict\pngblip 89504e47", "89504e47"),
            (r"\header Head", "Head"),
            (r"\*\bkmkstart b", "b"),
            (r"\footnote Note", "Note"),
            (r"\xe idx", "idx"),
            (r"\tc Head", "Head"),
            (r"\field{\*\fldinst PAGE}{\fldrslt 1}", "1"),
        ] {
            let group = format!("{{{blank}{group}}}");
            let input = format!(r"{{\rtf1\ansi\pard One\par z{group}\par}}");
            let file = open_bytes(input.as_bytes()).unwrap();
            let path = "/body/p[1]/r[1]";
            for changed in [
                file.set(path, wire_props! {"text"=>"New"}),
                file.set(path, wire_props! {"bold"=>true}),
                file.remove(path),
                file.add("/body/p[1]", add_run()).map(|a| a.file),
            ] {
                let edited = changed.unwrap_or_else(|e| panic!("{group:?} {e}"));
                let bytes = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
                assert!(bytes.contains(&group), "{bytes}");
                assert!(text(&edited, "/body/p[2]").contains(kept), "{group:?}");
            }
        }
        for entry in [r"\xe idx", r"\tc Head"] {
            let entry = format!("{{{blank}{entry}}}");
            let input = format!(r"{{\rtf1\ansi\pard z{entry}\par}}");
            let file = open_bytes(input.as_bytes()).unwrap();
            let added = file.add("/body/p[1]", add_run()).unwrap();
            let bytes = String::from_utf8(added.file.to_bytes().unwrap()).unwrap();
            assert!(bytes.contains(&entry), "{bytes}");
        }
    }
}

#[test]
fn run_text_and_insertions_never_write_inside_an_entry() {
    use litchi_ops::Placement;
    for entry in [
        r"{\xe idx}",
        r"{\tc Head}",
        r"{\txe see}",
        r"{\tcn {Head}\tcl2}",
        r"{\xe {\rtlch idx}}",
        r"{\pard\plain \xe idx}",
        r"{\xe idx{\txe see}}",
    ] {
        let input = format!(r"{{\rtf1\ansi\pard z{entry}\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let path = "/body/p[1]/r[2]";
        let first = "/body/p[1]/r[1]";
        assert!(
            file.set(path, wire_props! {"text"=>"New"}).is_err(),
            "{entry}"
        );
        assert!(file.remove(path).is_err(), "{entry}");
        assert!(file.swap(first, path).is_err(), "{entry}");
        for node in [
            add_run(),
            add_run().at(Placement::before(path).unwrap()),
            add_run().at(Placement::after(first).unwrap()),
        ] {
            let added = file
                .add("/body/p[1]", node)
                .unwrap_or_else(|e| panic!("{entry} {e}"));
            let bytes = String::from_utf8(added.file.to_bytes().unwrap()).unwrap();
            assert!(bytes.contains(entry), "{bytes}");
        }
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn formatting_the_only_visible_run_wraps_the_entry() {
    let input = br"{\rtf1\ansi\pard {\xe idx}Tail\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let bold = file
        .set("/body/p[1]/r[1]", wire_props! {"bold"=>true})
        .unwrap();
    let bytes = String::from_utf8(bold.to_bytes().unwrap()).unwrap();
    assert!(bytes.contains(r"{\xe idx}"), "{bytes}");
    assert_eq!(text(&bold, "/body/p[1]"), "idxTail");
    let same = file
        .set("/body/p[1]/r[1]", wire_props! {"text"=>"idx","bold"=>true})
        .unwrap();
    assert!(
        String::from_utf8(same.to_bytes().unwrap())
            .unwrap()
            .contains(r"{\xe idx}")
    );
}

#[test]
fn paragraph_text_cannot_replace_an_entry_after_formatting_controls() {
    for entry in [r"{\tcn Head}", r"{\pard\plain \xe idx}", r"{\rxe x}"] {
        let input = format!(r"{{\rtf1\ansi\pard {entry}\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        assert!(
            file.set("/body/p[1]", wire_props! {"text"=>"New"}).is_err(),
            "{entry}"
        );
    }
}

#[test]
fn append_between_a_tracked_run_and_its_tracked_mark() {
    let list = r"{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}}\listid7}}{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}}";
    let run = r"{\revised\revauth1 ins}";
    for mark in [
        r"{\revised\revauth1 \par}",
        r"{\rtlch\fcs1 \af0 \ltrch\fcs0 \revised\revauth1\revdttm1\insrsid7 \par}",
    ] {
        for header in ["", list] {
            let input = format!(r"{{\rtf1\ansi{header}\pard A{run}{mark}\pard End\par}}");
            let file = open_bytes(input.as_bytes()).unwrap();
            let added = file.add("/body/p[1]", add_run()).unwrap();
            let bytes = String::from_utf8(added.file.to_bytes().unwrap()).unwrap();
            assert!(bytes.contains(run) && bytes.contains(mark), "{bytes}");
            assert_eq!(text(&added.file, "/body/p[1]"), "AinsX");
            assert_eq!(text(&added.file, "/body/p[2]"), "End");
        }
    }
}

#[test]
fn run_replacement_preserves_stray_table_boundaries() {
    for boundary in [r"\cell", r"\row"] {
        let input = format!(r"{{\rtf1\ansi\pard One{boundary} two\par Next\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let path = "/body/p[1]/r[1]";
        assert_eq!(text(&file, path), "Onetwo");
        for result in [
            file.remove(path),
            file.set(path, wire_props! {"text"=>"New"}),
        ] {
            assert!(result.is_err(), "{boundary}");
        }
        let next = file
            .set("/body/p[2]/r[1]", wire_props! {"text"=>"OK"})
            .unwrap();
        assert!(
            String::from_utf8(next.to_bytes().unwrap())
                .unwrap()
                .contains(boundary)
        );
    }
}

#[test]
fn ungrouped_entry_controls_do_not_capture_body_runs() {
    for word in ["tc", "tcn", "xe", "txe", "rxe"] {
        let input = format!(r"{{\rtf1\ansi\pard One\par \pa\{word} toc1\par Tail\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let bold = file
            .set("/body/p[2]/r[1]", wire_props! {"bold"=>true})
            .unwrap();
        assert_eq!(text(&bold, "/body/p[2]"), "toc1");
        let next = bold
            .set("/body/p[3]/r[1]", wire_props! {"text"=>"New"})
            .unwrap();
        assert_eq!(text(&next, "/body/p[3]"), "New");
    }
}

#[test]
fn paragraph_text_keeps_inline_anchors_at_character_offsets() {
    let picture = r"{\pict\pngblip 89504e47}";
    let note = r"{\super\chftn{\footnote\pard\plain\chftn original}}";
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt 42}}";
    let source = format!(
        r"{{\rtf1\ansi\pard {{\b \u233?}}{picture}bc{note}d{field}{{\*\bkmkstart tag}}ef{{\*\bkmkend tag}}g\par Next\par}}"
    );
    let file = open_bytes(source.as_bytes()).unwrap();
    let path = "/body/p[1]";
    let same = file.set(path, wire_props! {"text"=>"ébcdefg"}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), source.as_bytes());
    let commands = batch::from_bytes(
        br#"[{"command":"set","path":"/body/p[1]","props":{"text":"ABCDEFGH"}},
             {"command":"set","path":"/body/p[1]","props":{"text":"ABCDEFGH"}}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(&commands, mode).unwrap();
        let bytes = result.file().to_bytes().unwrap();
        let raw = std::str::from_utf8(&bytes).unwrap();
        let mut rest = raw;
        for part in [
            "A}",
            picture,
            "BC}",
            note,
            "D}",
            field,
            r"{\*\bkmkstart tag}",
            "EF}",
            r"{\*\bkmkend tag}",
            "GH}",
            r"\par Next\par",
        ] {
            rest = rest
                .split_once(part)
                .unwrap_or_else(|| panic!("{part} in {raw}"))
                .1;
        }
        let opened = open_bytes(bytes).unwrap();
        assert_eq!(text(&opened, path), "ABCDEFGH");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(&opened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.as_bytes()
        );
    }
    let short = file.set(path, wire_props! {"text"=>"短"}).unwrap();
    assert_eq!(text(&short, path), "短");
    let raw = String::from_utf8(short.to_bytes().unwrap()).unwrap();
    for part in [picture, note, field] {
        assert!(raw.contains(part), "{raw}");
    }
}

#[test]
fn custom_note_warnings_keep_the_other_property() {
    use litchi_ops::{
        BatchItem, Code, ItemResult,
        batch::{Options, Unsupported},
    };
    let source = include_bytes!("../../../test-data/rtf/repeated-deftab.rtf");
    let file = open_bytes(source.as_slice()).unwrap();
    let expected = file
        .set("/body/p[1]", wire_props! {"align"=>"right"})
        .unwrap()
        .to_bytes()
        .unwrap();
    for props in [
        wire_props! {"TeXt"=>"New", "align"=>"right"},
        wire_props! {"align"=>"right", "TeXt"=>"New"},
    ] {
        let mut cmd = BatchItem::new("set");
        cmd.path = Some("/body/p[1]".into());
        cmd.props = Some(litchi_ops::Props::from_props(props).unwrap());
        let err = file.apply(&cmd).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert!(err.message().contains("note"));
        let warn = Options::new().unsupported(Unsupported::Warn);
        let once = file.apply_with(&cmd, &warn).unwrap();
        assert_eq!(once.value().warnings[0].property_wire(), Some("TeXt"));
        assert_eq!(once.file().to_bytes().unwrap(), expected);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch_with([&cmd], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(item) = &result.value()[0] else {
                panic!("missing edit")
            };
            assert_eq!(item.warnings[0].property_wire(), Some("TeXt"));
            assert_eq!(result.file().to_bytes().unwrap(), expected);
        }
    }
}

#[test]
fn runs_can_cross_body_paragraphs_without_moving_objects() {
    use litchi_ops::Placement;
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt 42}}";
    let input =
        format!(r"{{\rtf1\ansi\pard {{\b One}}{{\i Two}}\par Three{field}Four\par Five\par}}");
    let source = open_bytes(input.as_bytes()).unwrap();
    let first = "/body/p[1]/r[1]";
    for (place, before) in [
        (Placement::after("/body/p[2]/r[1]").unwrap(), true),
        (Placement::before("/body/p[2]/r[2]").unwrap(), false),
    ] {
        let moved = source.move_to(first, place).unwrap();
        assert_eq!(text(&moved, "/body/p[1]"), "Two");
        assert_eq!(text(&moved, "/body/p[2]"), "ThreeOneFour");
        let raw = String::from_utf8(moved.to_bytes().unwrap()).unwrap();
        assert_eq!(
            raw.split_once(field).unwrap().0.contains("One"),
            before,
            "{raw}"
        );
    }
    let items = batch::from_bytes(
        br#"[{"command":"swap","path":"/body/p[1]/r[1]","path2":"/body/p[2]/r[1]"},
             {"command":"move","path":"/body/p[1]/r[2]","to":"/body/p[2]","index":1}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source.batch(&items, mode).unwrap();
        let opened = open_bytes(result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(text(&opened, "/body/p[1]"), "Three");
        assert_eq!(text(&opened, "/body/p[2]"), "OneTwoFour");
        assert_eq!(text(&opened, "/body/p[3]"), "Five");
        for (prop, value) in [("bold", "One"), ("italic", "Two")] {
            let selector = format!("r[{prop}=true]");
            let run = opened
                .query(selector.as_str())
                .unwrap()
                .next()
                .unwrap()
                .unwrap();
            assert_eq!(run.view().text().unwrap().as_deref(), Some(value));
        }
        let restored = result.patch().inverse().apply(&opened).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn moving_the_only_run_keeps_empty_paragraphs_and_marked_text() {
    let file =
        open_bytes(br"{\rtf1\ansi\pard \par {\*\bkmkstart x}A{\*\bkmkend x}\par B}").unwrap();
    let place = litchi_ops::Placement::inside("/body/p[1]").unwrap();
    assert!(file.move_to("/body/p[2]/r[1]", place.clone()).is_err());
    let moved = file.move_to("/body/p[3]/r[1]", place).unwrap();
    assert_eq!(text(&moved, "/body/p[1]"), "B");
    assert_eq!(text(&moved, "/body/p[2]"), "A");
    assert_eq!(text(&moved, "/body/p[3]"), "");
    let dump = moved.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let blank = litchi_ops::create(litchi_core::FileFormat::Rtf).unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(text(replay.file(), "/body/p[1]"), "B");
    }
}

#[test]
fn transferring_runs_keeps_opaque_destinations_notes_and_pictures() {
    let objects = r"{\*\private unchanged}{\pict\pngblip 89504e47}{\super\chftn{\footnote Note}}";
    let input = format!(r"{{\rtf1\ansi\pard A{objects}B\par Longer\par}}");
    let source = open_bytes(input.as_bytes()).unwrap();
    let commands = batch::from_bytes(
        br#"[{"command":"swap","path":"/body/p[1]/r[1]","path2":"/body/p[2]/r[1]"},
             {"command":"move","path":"/body/p[1]/r[2]","to":"/body/p[2]"}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source.batch(&commands, mode).unwrap();
        let bytes = result.file().to_bytes().unwrap();
        assert!(std::str::from_utf8(&bytes).unwrap().contains(objects));
        let native = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        let offset = "Longer".len();
        assert_eq!(
            native.opaque()[0].anchor(),
            litchi_rtf::opaque::Anchor::Body(offset)
        );
        assert_eq!(native.notes()[0].position, offset);
        assert_eq!(native.picture_body_offset(0), Some(offset));
        let reopened = open_bytes(bytes).unwrap();
        assert_eq!(text(&reopened, "/body/p[1]"), "Longer");
        assert_eq!(text(&reopened, "/body/p[2]"), "AB");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            input.as_bytes()
        );
    }
}

#[test]
fn a_run_cannot_silently_change_inherited_formatting() {
    for input in [
        r"{\rtf1\ansi\pard {\mystery7 One}\par Two\par}",
        r"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1\b Heading;}}\pard\s1 One\par\pard Two\par}",
    ] {
        let file = open_bytes(input.as_bytes()).unwrap();
        let path = "/body/p[1]/r[1]";
        assert!(file.swap(path, "/body/p[2]/r[1]").is_err());
        assert!(
            file.move_to(path, litchi_ops::Placement::inside("/body/p[2]").unwrap())
                .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn paragraph_replacements_resolve_each_command_against_its_input() {
    let bytes = br"{\rtf1\ansi\pard Left{\field{\*\fldinst PAGE}{\fldrslt 1}}Right\par}";
    let file = open_bytes(bytes).unwrap();
    let path = "/body/p[1]";
    let items = batch::from_bytes(
        br#"[{"command":"set","path":"/body/p[1]","props":{"text":"Changed"}},
             {"command":"set","path":"/body/p[1]","props":{"text":"LeftRight"}}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file.batch(&items, mode).unwrap();
        assert_eq!(text(edit.file(), path), "LeftRight");
    }
    let plain = open_bytes(br"{\rtf1\ansi\pard Start\par}").unwrap();
    let unchanged = plain
        .set(path, wire_props! {"text"=>"Other","text"=>"Start"})
        .unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), plain.to_bytes().unwrap());
    for (first, last) in [("text", "text"), ("text", "TeXt"), ("TeXt", "text")] {
        let mut cmd = litchi_ops::BatchItem::new("set");
        cmd.path = Some(path.into());
        cmd.props = Some(
            litchi_ops::Props::from_props(wire_props! {first=>"A", "align"=>"right",last=>"B"})
                .unwrap(),
        );
        let once = file.apply(&cmd).unwrap();
        assert!(once.value().warnings.is_empty());
        assert_eq!(text(once.file(), path), "B");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch([&cmd], mode).unwrap();
            assert_eq!(
                result.file().to_bytes().unwrap(),
                once.file().to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn a_swap_restores_an_unset_complex_script_weight() {
    let file = open_bytes(br"{\rtf1\ansi\pard {\rtlch\fcs1\ab\ltrch\fcs0\b One}\par {\rtlch\fcs1\ltrch\fcs0 Three}\par}").unwrap();
    let left = "/body/p[1]/r[1]";
    let right = "/body/p[2]/r[1]";
    let changed = file.swap(left, right).unwrap();
    let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, left), "Three");
    assert_eq!(text(&reopened, right), "One");
    let mut bold = reopened.query("r[bold.cs=true]").unwrap();
    assert_eq!(bold.next().unwrap().unwrap().path().to_string(), right);
    assert!(bold.next().is_none());
}

#[test]
fn wrapped_destinations_are_not_text_and_insertions_stay_outside_field_results() {
    for prefix in ["\r", "\n", "\r\n"] {
        let source = format!(
            r"{{\rtf1\ansi{{{prefix}\header Head\par}}\pard One{{{prefix}\pict\pngblip 89504e47}}\par}}"
        );
        let file = open_bytes(source.as_bytes()).unwrap();
        assert_eq!(text(&file, "/body/p[1]"), "One");
        assert_eq!(text(&file, "/header[1]"), "Head");
        assert_eq!(file.query("picture").unwrap().count(), 1);
        let edited = file.add("/body/p[1]", add_run()).unwrap();
        assert_eq!(text(&edited.file, "/body/p[1]"), "OneX");
    }
    for prefix in ["\n", r"\insrsid3"] {
        let group = format!(r"{{{prefix}\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}}");
        let input = format!(r"{{\rtf1\ansi\pard One{group}\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        if let Ok(added) = file.add("/body/p[1]", add_run()) {
            let bytes = added.file.to_bytes().unwrap();
            assert!(String::from_utf8_lossy(&bytes).contains(&group));
        }
    }
}

#[path = "rtf_source_context/run_format.rs"]
mod run_format;

#[path = "rtf_source_context/indices.rs"]
mod indices;

#[path = "rtf_source_context/bookmarks.rs"]
mod bookmarks;
