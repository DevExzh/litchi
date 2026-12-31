//! Word-saved tracked text boxes, including both compatibility branches.
#![cfg(feature = "docx")]

use litchi_ops::{BatchItem, File, Props};
use std::io::{Cursor, Read as _};

fn fixture(name: &str) -> File {
    let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/word/review");
    litchi_ops::open_bytes(std::fs::read(dir.join(format!("{name}.docx"))).unwrap()).unwrap()
}

fn action(path: &str, verb: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::from_wire([("action", verb)]));
    item
}

fn xml(file: &File, name: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    archive
        .by_name(&format!("word/{name}.xml"))
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

fn reviewed(name: &str, verb: &'static str) -> String {
    let file = fixture(name);
    let result = file.apply(action("/revision", verb)).unwrap();
    assert!(
        result.value().warnings.is_empty(),
        "{name} {verb}: {:?}",
        result.value()
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let s = xml(
        result.file(),
        if name == "hdr" { "header1" } else { "document" },
    );
    for tag in ["<w:ins ", "<w:del ", "<w:moveFrom", "<w:moveTo"] {
        assert!(!s.contains(tag), "{name} {verb} {tag}");
    }
    s
}

#[test]
fn paired_ranges_retain_their_local_ids() {
    for verb in ["accept", "reject"] {
        for n in ["bookmark", "hdr"] {
            let x = reviewed(n, verb);
            assert_eq!(x.matches("<w:bookmarkStart ").count(), 2);
            assert_eq!(x.matches("<w:bookmarkEnd ").count(), 2);
        }
        let x = reviewed("move", verb);
        assert_eq!(x.matches(">MOV<").count(), 2);
        for c in x.split("<w:txbxContent>").skip(1) {
            assert_eq!(
                c.find(">MOV<").unwrap() > c.find(">d <").unwrap(),
                verb == "accept"
            );
        }
    }
}

fn replace(file: &File, old: &str, new: &str) -> File {
    let mut archive = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..archive.len() {
        let mut part = archive.by_index(i).unwrap();
        if part.name().unwrap() == "word/document.xml" {
            use std::io::Write as _;
            let mut text = String::new();
            part.read_to_string(&mut text).unwrap();
            assert!(text.contains(old));
            zip.start_file(
                "word/document.xml",
                zip::write::SimpleFileOptions::default(),
            )
            .unwrap();
            zip.write_all(text.replace(old, new).as_bytes()).unwrap();
        } else {
            zip.raw_copy_file(part).unwrap();
        }
    }
    litchi_ops::open_bytes(zip.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn different_bookmark_pairings_are_not_equivalent() {
    let file = replace(
        &fixture("bookmark"),
        r#"<w:bookmarkEnd w:id="3""#,
        r#"<w:bookmarkEnd w:id="5""#,
    );
    let out = file.apply(action("/revision", "accept")).unwrap();
    assert_eq!(out.value().warnings.len(), 1);
    assert!(out.value().warnings[0].message().contains("text box 1"));
    assert_eq!(out.file().to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn grouped_boxes_follow_their_corresponding_copy() {
    for verb in ["accept", "reject"] {
        let x = reviewed("group", verb);
        assert_eq!(x.matches("<w:txbxContent>").count(), 4);
        assert_eq!(
            x.matches(if verb == "accept" { ">NEW<" } else { ">OLD<" })
                .count(),
            2
        );
        assert_eq!(
            x.matches(">G2<").count(),
            if verb == "accept" { 2 } else { 0 }
        );
    }
}

#[test]
fn group_mismatch_leaves_only_the_disagreeing_member_pending() {
    let file = fixture("group");
    let before = xml(&file, "document");
    let fallback = before.split_once("<mc:Fallback>").unwrap().1;
    let changed = replace(&file, fallback, &fallback.replace(">G2<", ">other<"));
    let result = changed.apply(action("/revision", "accept")).unwrap();
    let x = xml(result.file(), "document");
    assert_eq!(x.matches(">NEW<").count(), 2);
    assert!(!x.contains(">OLD<"));
    assert!(x.contains(">other<") && x.contains(">G2<"));
    assert_eq!(result.value().warnings.len(), 1);
    assert!(result.value().warnings[0].message().contains("text box 2"));
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        changed.to_bytes().unwrap()
    );
}

#[test]
fn word_can_omit_redundant_space_preservation() {
    for verb in ["accept", "reject"] {
        let x = reviewed("spacing", verb);
        assert_eq!(
            x.matches(if verb == "accept" { ">NEW<" } else { ">OLD<" })
                .count(),
            2
        );
    }
}

#[test]
fn a_space_at_the_edge_still_requires_matching_preservation() {
    let file = replace(&fixture("spacing"), ">OLD<", "> OLD<");
    let result = file.apply(action("/revision", "reject")).unwrap();
    assert_eq!(result.value().warnings.len(), 1);
    assert_eq!(result.file().to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn tracked_box_runs_follow_their_outer_change() {
    for verb in ["accept", "reject"] {
        let keep = verb == "accept";
        for name in ["simple", "list", "insbox", "delbox"] {
            let s = reviewed(name, verb);
            let ordinary = usize::from(matches!(name, "simple" | "list"));
            assert_eq!(
                s.matches("<w:txbxContent>").count(),
                2 * (ordinary + usize::from(keep != (name == "delbox"))),
                "{name} {verb}"
            );
            assert!(s.contains("== end"));
            if name == "simple" || name == "delbox" && !keep {
                assert_eq!(s.matches(if keep { ">NEW<" } else { ">OLD<" }).count(), 2);
            }
        }
    }
}

#[test]
fn indexed_review_inside_and_beside_a_tracked_box() {
    let file = fixture("simple");
    for index in [1, 2, 3] {
        let out = file
            .apply(action(&format!("/revision[{index}]"), "accept"))
            .unwrap();
        assert!(out.value().warnings.is_empty());
        assert_eq!(out.file().query("revision").unwrap().count(), 4);
        let x = xml(out.file(), "document");
        assert_eq!(x.matches("words here").count(), 2);
        assert_eq!(x.contains(r#"<w:ins w:id="0""#), index != 1);
        assert_eq!(x.matches("<w:ins ").count(), if index == 1 { 6 } else { 5 });
    }
}

#[test]
fn a_conflict_inside_a_tracked_box_preserves_the_wrapper() {
    let file = fixture("simple");
    let before = xml(&file, "document");
    let first_fallback = before.split_once("<mc:Fallback>").unwrap().1;
    let changed = replace(
        &file,
        first_fallback,
        &first_fallback.replace("words here", "different"),
    );
    for verb in ["accept", "reject"] {
        let result = changed.apply(action("/revision", verb)).unwrap();
        let x = xml(result.file(), "document");
        assert!(x.contains(r#"<w:ins w:id="0""#));
        assert!(x.contains("different") && x.contains("words here"));
        assert_eq!(
            x.matches(if verb == "accept" { ">NEW<" } else { ">OLD<" })
                .count(),
            2
        );
        assert_eq!(result.value().warnings.len(), 1);
        assert!(result.value().warnings[0].message().contains("text box 1"));
    }
}

#[test]
fn filters_can_review_other_matches_beside_a_conflicting_box() {
    let file = fixture("group");
    let before = xml(&file, "document");
    let fallback = before.split_once("<mc:Fallback>").unwrap().1;
    let changed = replace(&file, fallback, &fallback.replace(">G2<", ">other<"));
    for mode in [
        litchi_ops::BatchMode::Atomic,
        litchi_ops::BatchMode::BestEffort,
    ] {
        let result = changed
            .batch(&[action("/revision[@author=Ada]", "accept")], mode)
            .unwrap();
        let x = xml(result.file(), "document");
        assert!(!x.contains(">OLD<"));
        assert_eq!(x.matches(r#"w:author="Agent""#).count(), 4);
        let litchi_ops::ItemResult::Applied(item) = &result.value()[0] else {
            panic!()
        };
        assert!(item.changed && item.warnings[0].message().contains("text box 2"));
    }
}

#[test]
fn blocked_join_does_not_hide_other_changes_in_a_box() {
    for (marker, verb, keep) in [("del", "accept", ">NEW<"), ("ins", "reject", ">OLD<")] {
        let blocked = format!(
            r#"<w:p><w:pPr><w:rPr><w:{marker} w:id="521" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t>stay</w:t></w:r></w:p><w:sdt><w:sdtContent><w:p/><w:p/></w:sdtContent></w:sdt>"#
        );
        let file = replace(
            &fixture("spacing"),
            "<w:txbxContent>",
            &format!("<w:txbxContent>{blocked}"),
        );
        let result = file.apply(action("/revision", verb)).unwrap();
        assert!(result.value().changed);
        assert_eq!(result.value().warnings.len(), 1);
        assert!(result.value().warnings[0].message().contains("text box 1"));
        let x = xml(result.file(), "document");
        assert_eq!(x.matches(&blocked).count(), 2);
        assert_eq!(x.matches(keep).count(), 2);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn range_numbers_are_not_machine_sized() {
    let file = replace(
        &fixture("bookmark"),
        r#"w:id="3""#,
        r#"w:id="100000000000000000000001""#,
    );
    let out = file.apply(action("/revision", "accept")).unwrap();
    assert!(out.value().warnings.is_empty());
    let after = xml(out.file(), "document");
    assert_eq!(
        after.matches(r#"w:id="100000000000000000000001""#).count(),
        2
    );
    assert!(!after.contains("<w:ins "));
}

fn tracked_run(file: &File) -> File {
    let x = xml(file, "document");
    let start = x.find("<w:r><w:rPr><w:noProof/>").unwrap();
    let end = x[start..].find("</mc:AlternateContent></w:r>").unwrap()
        + start
        + "</mc:AlternateContent></w:r>".len();
    let run = &x[start..end];
    replace(
        file,
        run,
        &format!(
            r#"<w:ins w:id="401" w:author="Kim">{run}</w:ins><w:ins w:id="402" w:author="Kim"><w:r><w:t>outside</w:t></w:r></w:ins>"#
        ),
    )
}

#[test]
fn each_conflicting_member_names_the_original_tracked_group() {
    let file = tracked_run(&fixture("group"));
    let x = xml(&file, "document");
    let fallback = x.split_once("<mc:Fallback>").unwrap().1;
    let file = replace(&file, fallback, &fallback.replace(">Wtail<", ">other<"));
    let result = file
        .apply(action("/revision[@author=Kim]", "reject"))
        .unwrap();
    assert_eq!(result.value().warnings.len(), 2);
    let x = xml(result.file(), "document");
    assert!(x.contains(r#"<w:ins w:id="401""#));
    assert!(!x.contains(">outside<"));
    assert_eq!(x.matches(">Wtail<").count(), 2);
    assert_eq!(x.matches(">other<").count(), 2);
}

#[test]
fn keeping_a_tracked_box_does_not_claim_its_moves_controls_or_fields() {
    let extra = r#"<w:p><w:sdt><w:sdtContent><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:sdtContent></w:sdt></w:p>"#;
    let file = replace(
        &fixture("move"),
        "<w:txbxContent>",
        &format!("<w:txbxContent>{extra}"),
    );
    let file = tracked_run(&file);
    let before = xml(&file, "document");
    let result = file
        .apply(action("/revision[@author=Kim]", "accept"))
        .unwrap();
    let after = xml(result.file(), "document");
    assert!(result.value().warnings.is_empty());
    assert!(!after.contains(r#"w:author="Kim""#));
    let shape = |s: &str| {
        s.split_once("<mc:AlternateContent")
            .unwrap()
            .1
            .split_once("</mc:AlternateContent>")
            .unwrap()
            .0
            .to_owned()
    };
    assert_eq!(shape(&after), shape(&before));
    let done = result.file().apply(action("/revision", "reject")).unwrap();
    assert!(done.value().warnings.is_empty());
    assert_eq!(xml(done.file(), "document").matches(extra).count(), 2);
}

#[test]
fn edits_follow_the_selected_group_member_and_review_both_copies() {
    use litchi_ops::BatchMode;
    let file = fixture("group")
        .apply(action("/revision", "accept"))
        .unwrap()
        .into_file();
    let mut item = BatchItem::new("set");
    item.path = Some("/body/textbox[1]/p[2]/r[2]".into());
    item.props = Some(Props::from_wire([
        ("text", " New value "),
        ("revision.author", "Lee"),
        ("revision.id", "30"),
        ("revision.date", "2026-01-01T00:00:00Z"),
    ]));
    let pending = file.apply(&item).unwrap();
    let before = xml(&file, "document");
    let tracked = xml(pending.file(), "document");
    assert_eq!(tracked.matches("> New value <").count(), 2);
    assert_eq!(tracked.matches(r#"w:author="Lee""#).count(), 4);
    assert_eq!(tracked.matches(r#"w:id="30""#).count(), 1);
    let ids = tracked
        .split(r#"w:author="Lee""#)
        .skip(1)
        .map(|s| {
            s.split_once("w:id=\"")
                .unwrap()
                .1
                .split('"')
                .next()
                .unwrap()
        })
        .collect::<std::collections::HashSet<_>>();
    assert_eq!(ids.len(), 4);
    assert_eq!(
        pending
            .patch()
            .inverse()
            .apply(pending.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for verb in ["accept", "reject"] {
            let review = action("/revision", verb);
            let reviewed = file.batch([&item, &review], mode).unwrap();
            let result = xml(reviewed.file(), "document");
            assert!(!result.contains("Lee"));
            if verb == "reject" {
                let restored = result.replace(r#"<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,"<w:r>");
                assert_eq!(restored, before);
            } else {
                assert_eq!(result.matches("> New value <").count(), 2);
                assert_eq!(result.matches(">NEW<").count(), 2);
            }
        }
    }
}

#[test]
fn different_copies_block_a_tracked_edit_even_with_warnings() {
    use litchi_ops::{
        BatchMode, Code,
        batch::{Options, Unsupported},
    };
    let file = fixture("group")
        .apply(action("/revision", "accept"))
        .unwrap()
        .into_file();
    let before = xml(&file, "document");
    let fallback = before.split_once("<mc:Fallback>").unwrap().1;
    let file = replace(&file, fallback, &fallback.replace(">G2<", ">other<"));
    let mut item = BatchItem::new("set");
    item.path = Some("/body/textbox[1]/p[2]".into());
    item.props = Some(Props::from_wire([
        ("text", "overwrite"),
        ("ReVision.Author", "Lee"),
    ]));
    let error = file.apply(&item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert!(error.message().contains("/body/textbox[1]"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let single = file.apply_with(&item, &options).unwrap();
        assert_eq!(
            single.value().warnings[0].property_wire(),
            Some("ReVision.Author")
        );
        assert_eq!(single.file().to_bytes().unwrap(), file.to_bytes().unwrap());
        assert_eq!(
            file.batch_with([&item], &options)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn word_can_compact_one_copy_while_preserving_the_other() {
    let file = fixture("spacing");
    let before = xml(&file, "document");
    let fallback = before.split_once("<mc:Fallback").unwrap().1;
    let expanded = fallback
        .replace(
            "<w:ins ",
            r#"<w:ins xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
        )
        .replace("<w:r>", "\n    <w:r>");
    let changed = replace(&file, fallback, &expanded);
    for verb in ["accept", "reject"] {
        let result = changed.apply(action("/revision", verb)).unwrap();
        assert!(result.value().warnings.is_empty());
        assert_eq!(
            xml(result.file(), "document")
                .matches(if verb == "accept" { ">NEW<" } else { ">OLD<" })
                .count(),
            2
        );
    }
}

#[test]
fn an_unchanged_run_is_not_tracked_because_one_copy_preserves_space() {
    let file = fixture("spacing");
    let file = file
        .apply(action("/revision", "accept"))
        .unwrap()
        .into_file();
    let edit = |text: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some("/body/textbox[1]/p[1]".into());
        item.props = Some(Props::from_wire([
            ("text", text),
            ("revision.author", "Ann"),
        ]));
        item
    };
    let tracked = file.apply(edit("NEW keep more")).unwrap().into_file();
    let document = xml(&tracked, "document");
    assert_eq!(document.matches("<w:ins ").count(), 2, "{document}");
    assert_eq!(document.matches("<w:del ").count(), 2, "{document}");
    assert_eq!(document.matches(">NEW</w:t>").count(), 2, "{document}");
    for (verb, text) in [("accept", "NEW keep more"), ("reject", "NEW keep")] {
        let done = tracked.apply(action("/revision", verb)).unwrap();
        assert!(
            done.value().warnings.is_empty(),
            "{verb}: {:?}",
            done.value()
        );
        let document = xml(done.file(), "document");
        assert!(!document.contains("<w:ins "), "{verb}: {document}");
        let found = done.file().get("/body/textbox[1]/p[1]").unwrap();
        assert_eq!(
            found.view().text().unwrap().as_deref().map(str::trim),
            Some(text),
            "{verb}"
        );
    }

    // The same words inside the text are text.
    let marked = file
        .apply(edit(r#"a xml:space="preserve" b"#))
        .unwrap()
        .into_file()
        .apply(action("/revision", "accept"))
        .unwrap()
        .into_file();
    let changed = marked.apply(edit("a b")).unwrap().into_file();
    assert!(xml(&changed, "document").contains("<w:del "));
}
