#![cfg(feature = "rtf")]

use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, Overwrite, open_bytes};
use std::fs;

const WORD: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.rtf");
const LINK: &str =
    r"{\object\objlink{\*\objclass Excel.Sheet.12}{\*\objname Book}{\result cached}}";
const PACKAGE: &str = r"{\object\objemb\objw1440\objh720\objscalex50{\*\objclass Package}{\*\objdata 0105000002000000080000005061636b6167650000000000000000002900000002007265706f72742e747874007265706f72742e7478740000000300020000006100030000006162630105000000000000}{\result package}}";

fn remove(path: &str) -> BatchItem<'_> {
    let mut cmd = BatchItem::new("remove");
    cmd.path = Some(path.into());
    cmd
}

fn prop(f: &File, path: &str, key: &str) -> String {
    f.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn word_objects_with_preview_pairs() {
    let f = open_bytes(WORD).unwrap();
    let first = "/ole[1]";
    assert_eq!(prop(&f, first, "progId"), "Excel.Sheet.12");
    assert_eq!(prop(&f, first, "fileSize"), "18372");
    assert_eq!(prop(&f, first, "display"), "content");
    assert_eq!(prop(&f, first, "name"), "Microsoft Excel Worksheet");
    assert_eq!(prop(&f, "/ole[2]", "fileSize"), "30785");
    assert_eq!(prop(&f, "/object[2]", "progId"), "Excel.Chart.8");
    let dir = tempfile::tempdir().unwrap();
    let files = f.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(files.saved.len(), 2, "{files:?}");
    assert!(fs::read(&files.saved[0].path).unwrap().starts_with(b"PK"));
    let pictures = f.query("picture").unwrap().count();
    let result = f.apply(remove(first)).unwrap();
    assert_eq!(result.file().query("picture").unwrap().count(), pictures);
    assert_eq!(prop(result.file(), first, "progId"), "Excel.Chart.8");
    let after = result.file().to_bytes().unwrap();
    assert!(after.len() < WORD.len() - 300_000);
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(&open_bytes(after).unwrap())
            .unwrap()
            .to_bytes()
            .unwrap(),
        WORD
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = [remove(first), remove(first)];
        let commit = f.batch(&items, mode).unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        assert_eq!(commit.file().query("ole").unwrap().count(), 0);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            WORD
        );
    }
}

#[test]
fn each_story_owns_its_complete_group() {
    let input = format!(
        r"{{\rtf1\ansi{{\header H{PACKAGE} tail\par}}before {LINK} after{{\footnote note {PACKAGE}}}\par\trowd\cellx1800\intbl Cell {PACKAGE}\cell\row\pard end\par}}"
    );
    let f = open_bytes(input.as_bytes()).unwrap();
    assert_eq!(f.query("ole").unwrap().count(), 4);
    assert_eq!(f.query("ole[linked=true]").unwrap().count(), 1);
    assert_eq!(prop(&f, "/ole[2]", "name"), "Book");
    assert_eq!(prop(&f, "/ole[3]", "name"), "report.txt");
    assert_eq!(prop(&f, "/ole[3]", "display"), "content");
    assert_eq!(prop(&f, "/ole[4]", "width"), "1.27cm");
    let dir = tempfile::tempdir().unwrap();
    let files = f.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(files.saved.len(), 3, "{files:?}");
    assert_eq!(files.skipped.len(), 1);
    assert_eq!(files.skipped[0].node, "/ole[2]");
    assert_eq!(files.saved[0].path, dir.path().join("report.txt"));
    for file in files.saved {
        assert_eq!(fs::read(file.path).unwrap(), b"abc");
    }
    let dump = f.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("/ole"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = [remove("/ole[3]"), remove("/ole[1]"), remove("/ole[2]")];
        let commit = f.batch(&items, mode).unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            input.replace(PACKAGE, "").as_bytes()
        );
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
        let blank = litchi_ops::create(litchi_core::FileFormat::Rtf).unwrap();
        blank.batch(dump.items(), mode).unwrap();
    }
    let commit = f.apply(remove("/ ole[linked=false]")).unwrap();
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        input.replace(PACKAGE, "").as_bytes()
    );
}

#[test]
fn malformed_payload_cannot_swallow_the_next_object_or_its_text() {
    let bad = PACKAGE.replace("29000000", "ffffffff");
    let input = format!(r"{{\rtf1\ansi\b{bad}{PACKAGE}tail\par}}");
    let f = open_bytes(input.as_bytes()).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let report = f.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(report.skipped[0].code, Code::CorruptFile);
    assert_eq!(report.saved[0].node, "/ole[2]");
    assert_eq!(
        f.apply(remove("/ ole")).unwrap().file().to_bytes().unwrap(),
        br"{\rtf1\ansi\b tail\par}"
    );
}

#[test]
fn high_bytes_and_compressed_groups_map_back_to_original_transport() {
    let input = format!(r"{{\rtf1\ansi{{\footer text @ {PACKAGE} end\par}} @ {LINK} after\par}}");
    let input: Vec<_> = input
        .bytes()
        .map(|b| if b == b'@' { 0xe9 } else { b })
        .collect();
    for bytes in [
        input.clone(),
        litchi_rtf::transport::compress(&input, true, Default::default()).unwrap(),
    ] {
        let f = open_bytes(bytes.clone()).unwrap();
        assert_eq!(prop(&f, "/ole[1]", "name"), "report.txt");
        let commit = f.apply(remove("/ole[1]")).unwrap();
        assert_eq!(prop(commit.file(), "/ole[1]", "name"), "Book");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        if bytes == input {
            let at = input
                .windows(PACKAGE.len())
                .position(|s| s == PACKAGE.as_bytes())
                .unwrap();
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                [&input[..at], &input[at + PACKAGE.len()..]].concat()
            );
        }
    }
}

#[test]
fn an_empty_packaged_file_keeps_its_name() {
    let empty = PACKAGE
        .replace("29000000", "26000000")
        .replace("03000000616263", "00000000");
    let f = open_bytes(format!(r"{{\rtf1\ansi {empty}\par}}").into_bytes()).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let files = f.extract("/ole[1]", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(files.saved[0].path, dir.path().join("report.txt"));
    assert!(fs::read(&files.saved[0].path).unwrap().is_empty());
}

#[test]
fn too_many_story_objects_leave_ordinary_text_readable() {
    let objects = r"{\object}".repeat(litchi_rtf::MAX_EMBEDDED_OBJECTS + 1);
    let input = format!(r"{{\rtf1\ansi{{\header {objects}\par}}Hello\par}}");
    let file = open_bytes(input.into_bytes()).unwrap();
    assert!(file.get("/body/p[1]").is_ok());
    assert_eq!(file.get("/ole[1]").unwrap_err().code(), Code::LimitExceeded);
}

#[test]
fn word_repeats_section_settings_after_objects_in_notes_and_text_boxes() {
    let section = r"\sectd \linex0\endnhere\sectdefaultcl\sftnbj\pgbrdrt\brdrs\brdrw10 ";
    let input = format!(
        r"{{\rtf1\ansi\sectd\cols2 a{{\footnote one {PACKAGE}{section}{{two}}}}{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt box {PACKAGE}{section}{{text}}\par}}}}}}b\par}}"
    );
    let f = open_bytes(input.as_bytes()).unwrap();
    assert_eq!(f.query("section").unwrap().count(), 1);
    assert_eq!(prop(&f, "/section[1]", "columns"), "2");
    assert_eq!(f.query("ole").unwrap().count(), 2);
    let commit = f.apply(remove("/ole[1]")).unwrap();
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        input.replacen(PACKAGE, "", 1).as_bytes()
    );
    // Without `\sectd` the setting is still out of place in a note.
    let bare = input.replacen(r"\sectd \linex0", r"\linex0", 1);
    assert_eq!(
        open_bytes(bare.into_bytes()).unwrap_err().code(),
        Code::CorruptFile
    );
}

#[test]
fn both_copies_of_a_text_box_hold_one_object() {
    let input = format!(
        r"{{\rtf1\ansi a{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt box {PACKAGE}{LINK}{{text}}\par}}}}{{\shprslt{{\*\do\dobxcolumn\dobypara\dodhgt1\dptxbx{{\dptxbxtext box {PACKAGE}{LINK}{{text}}\par}}\dpx0\dpy0\dpxsize900\dpysize900}}}}}}b\par}}"
    );
    let f = open_bytes(input.as_bytes()).unwrap();
    assert_eq!(f.query("ole").unwrap().count(), 2);
    assert_eq!(
        f.remove("/ole[1]").unwrap().to_bytes().unwrap(),
        input.replace(PACKAGE, "").as_bytes()
    );
    let none = f.apply(remove("/ ole")).unwrap();
    assert_eq!(none.file().query("ole").unwrap().count(), 0);
    let undone = none.patch().inverse().apply(none.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn tracked_objects_follow_the_run_including_preview_controls() {
    use litchi_ops::{Props, view::Mode};
    for (mark, accept_keeps) in [
        (r"\revised\revauth1\threaded", true),
        (r"\deleted\revauthdel1", false),
    ] {
        let preview = mark.trim_end_matches(r"\threaded");
        let object = PACKAGE.replace("package}", &format!(r"{{{preview} package}}}}"));
        let input = format!(
            r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}A{{{mark} x{object}y}}B{{\*\unknown private}}\par}}"
        );
        let f = open_bytes(input.as_bytes()).unwrap();
        assert_eq!(f.query("ole").unwrap().count(), usize::from(accept_keeps));
        assert_eq!(f.query("revision").unwrap().count(), 1);
        let dump = f.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("revision"))
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let copy = litchi_ops::create(litchi_core::FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(
                copy.file().view(Mode::Text).unwrap(),
                f.view(Mode::Text).unwrap()
            );
            for (action, keep) in [("accept", accept_keeps), ("reject", !accept_keeps)] {
                let mut item = BatchItem::new("set");
                item.path = Some("/revision[1]".into());
                item.props = Some(Props::from_wire([("action", action)]));
                let changed = f.batch([item], mode).unwrap();
                let g = changed.file();
                let bytes = g.to_bytes().unwrap();
                let s = std::str::from_utf8(&bytes).unwrap();
                assert_eq!(g.query("ole").unwrap().count(), usize::from(keep));
                assert_eq!(
                    g.view(Mode::Text).unwrap(),
                    if keep { "AxyB\n" } else { "AB\n" }
                );
                assert_eq!(s.contains("616263"), keep);
                assert!(
                    !s.contains("threaded")
                        && !s.contains("revauth")
                        && !s.contains("revised")
                        && !s.contains("deleted")
                );
                assert!(s.contains(r"{\*\unknown private}"));
                assert_eq!(
                    changed
                        .patch()
                        .inverse()
                        .apply(g)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    input.as_bytes()
                );
            }
        }
    }
}

#[test]
fn object_locations_exclude_metadata_and_preserve_sibling_text() {
    let input = format!(
        r"{{\rtf1\ansi A\chatn{{\*\annotation left{PACKAGE}\sectd\sftnbj right}}{{\listtext first{LINK}\tab}}{{\*\do\dptxbx{{\dptxbxtext box{PACKAGE}end}}}}{{\field{{\*\fldinst EMBED Package}}{{\fldrslt head{LINK}tail}}}}B\par}}"
    );
    let f = open_bytes(input.as_bytes()).unwrap();
    assert_eq!(f.query("ole").unwrap().count(), 4);
    assert_eq!(prop(&f, "/ole[2]", "name"), "Book");
    assert_eq!(prop(&f, "/ole[3]", "name"), "report.txt");
    for (path, expected) in [
        ("/comments/comment[1]", "leftright"),
        ("/body/textbox[1]", "boxpackageend"),
        ("/field[1]", "headcachedtail"),
    ] {
        assert_eq!(
            f.get(path).unwrap().view().text().unwrap().as_deref(),
            Some(expected)
        );
    }
    let dump = f.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("/ole"))
            .count(),
        1
    );
    let g = f.remove("/ ole").unwrap();
    assert_eq!(
        g.to_bytes().unwrap(),
        input.replace(PACKAGE, "").replace(LINK, "").as_bytes()
    );
    let sole =
        open_bytes(format!(r"{{\rtf1\ansi{{\pntext {PACKAGE}}}Body\par}}").into_bytes()).unwrap();
    assert_eq!(
        sole.remove("/ole[1]").unwrap().to_bytes().unwrap(),
        br"{\rtf1\ansi Body\par}"
    );
}

#[test]
fn embedded_workbook_and_preview_follow_their_paragraph() {
    let plain = format!(r"{{\rtf1\ansi\pard First\par\pard A{PACKAGE}B\par\pard Last\par}}");
    for (source, path, original) in [(WORD, "/body/p[7]", 2), (plain.as_bytes(), "/body/p[2]", 1)] {
        let f = open_bytes(source).unwrap();
        let mut copy = BatchItem::new("add");
        copy.parent = Some("/body".into());
        copy.from = Some(path.into());
        let mut mov = BatchItem::new("move");
        mov.path = Some(path.into());
        mov.index = Some(0);
        let mut swap = BatchItem::new("swap");
        swap.path = Some(path.into());
        swap.path2 = Some("/body/p[1]".into());
        let marker = if original == 2 {
            "WORD_VISUAL_OBJECTS_007"
        } else {
            "First"
        };
        for (cmd, added) in [(copy, 1), (mov, 0), (swap, 0)] {
            let one = f.apply(&cmd).unwrap();
            let bytes = one.file().to_bytes().unwrap();
            let raw = std::str::from_utf8(&bytes).unwrap();
            let at = raw.find(r"\object").unwrap();
            if added == 0 {
                assert!(at < raw.find(marker).unwrap());
            } else {
                let end = raw.rfind(r"\object").unwrap();
                assert!(raw[at..].starts_with(&raw[end..end + 100]));
                let a = prop(one.file(), "/ole[1]", "fileSize");
                assert_eq!(
                    prop(one.file(), &format!("/ole[{}]", original + 1), "fileSize"),
                    a
                );
            }
            assert_eq!(one.file().query("ole").unwrap().count(), original + added);
            assert_eq!(
                one.patch()
                    .inverse()
                    .apply(&open_bytes(bytes.clone()).unwrap())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                source
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = f.batch([&cmd], mode).unwrap();
                assert_eq!(result.file().to_bytes().unwrap(), bytes);
            }
        }
    }
}

#[test]
fn adjacent_empty_paragraphs_do_not_share_an_object() {
    let mut input = br"{\rtf1\ansi\pard ".to_vec();
    input.extend([0xe9; 100]);
    input.extend_from_slice(format!(r"\par\pard {PACKAGE}\par\pard next\par}}").as_bytes());
    let f = open_bytes(input).unwrap();
    for (i, count) in [(1, 1), (2, 2), (3, 1)] {
        let mut copy = BatchItem::new("add");
        copy.parent = Some("/body".into());
        copy.from = Some(format!("/body/p[{i}]").into());
        let g = f.apply(copy).unwrap();
        assert_eq!(g.file().query("ole").unwrap().count(), count);
    }
}
