use super::super::{applied, cached_field_bytes};
use super::{File, Props, open, reject, tracked, xml};
use litchi_ops::{
    BatchItem, BatchMode, Code, OpenOptions, SourceMode,
    batch::{Options, Unsupported},
};

fn remove(path: &str) -> BatchItem<'_> {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([
        ("revision.type", "del"),
        ("revision.author", "Ada"),
        ("revision.id", "41"),
        ("revision.date", "2026-05-25T10:20:00Z"),
    ]));
    item
}

fn accept(file: &File) -> File {
    file.set("/revision", Props::from_wire([("action", "accept")]))
        .unwrap()
}

#[test]
fn review_paragraph_and_final_break_in_both_batch_modes() {
    let seed = open(
        r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>first</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> last &amp; </w:t></w:r></w:p>"#,
    );
    for (path, keep, alignment) in [
        ("/body/p[1]", "last &", "center"),
        ("/body/p[2]", "first", "right"),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = seed.batch([remove(path)], mode).unwrap();
            applied(&commit.value()[0]);
            let saved = commit.file();
            let undo = commit.patch().inverse().apply(saved).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), seed.to_bytes().unwrap());
            let dump = saved.dump().unwrap();
            let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            for file in [saved, replay.file()] {
                assert_eq!(file.text().unwrap().trim(), keep);
                assert_eq!(
                    file.query("revision[@type=del][@author=Ada]")
                        .unwrap()
                        .count(),
                    2
                );
                assert!(file.get("/revision[@id=41]").is_ok());
                assert!(xml(file).contains("2026-05-25T10:20:00Z"));
                let after = accept(file);
                assert_eq!(after.query("p").unwrap().count(), 1);
                assert_eq!(after.text().unwrap().trim(), keep);
                assert!(xml(&after).contains(alignment));
                let before = reject(file, "/revision");
                assert_eq!(before.text().unwrap(), seed.text().unwrap());
                assert!(xml(&before).contains("right") && xml(&before).contains("center"));
            }
        }
    }
}

#[test]
fn whole_field_keeps_instructions_and_rejects_partial_removal() {
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = litchi_ops::open_bytes_with(
            cached_field_bytes(),
            &OpenOptions::new().source_mode(mode),
        )
        .unwrap();
        for n in 1..=5 {
            let e = file
                .apply(remove(&format!("/body/p[1]/r[{n}]")))
                .unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
        }
        let edit = file.apply(remove("/body/p[1]")).unwrap();
        let changed = edit.file();
        let raw = xml(changed);
        assert!(
            raw.contains("<w:delInstrText>PAGE</w:delInstrText>"),
            "{raw}"
        );
        assert!(raw.contains("<w:delText>cached</w:delText>"));
        assert!(!changed.text().unwrap().contains("cached"));
        assert_eq!(accept(changed).text().unwrap().trim(), "second");
        let restored = reject(changed, "/revision");
        assert_eq!(restored.text().unwrap(), file.text().unwrap());
        assert!(xml(&restored).contains("<w:instrText>PAGE</w:instrText>"));
    }
}

#[test]
fn own_additions_cancel_and_other_authors_can_review_their_runs() {
    let file = open("<w:p><w:r><w:t>first</w:t></w:r></w:p>");
    let added = file.add("/body", tracked()).unwrap().file;
    let back = added.apply(remove("/body/p[2]")).unwrap();
    assert_eq!(back.file().text().unwrap(), file.text().unwrap());
    assert_eq!(back.file().query("revision").unwrap().count(), 0);
    let path = "/body/p[2]/r[1]";
    let back = added.apply(remove(path)).unwrap();
    assert_eq!(back.file().query("revision").unwrap().count(), 1);
    let mut other = remove(path);
    other.props = Some(Props::from_wire([("revision.author", "Bob")]));
    let nested = added.apply(other).unwrap();
    assert!(!nested.file().text().unwrap().contains("NEW"));
    assert_eq!(
        reject(nested.file(), "/revision[@author=Bob]")
            .text()
            .unwrap(),
        added.text().unwrap()
    );
    assert_eq!(
        reject(nested.file(), "/revision").text().unwrap(),
        file.text().unwrap()
    );
    assert!(!accept(nested.file()).text().unwrap().contains("NEW"));
}

#[test]
fn wrapped_runs_retain_namespace_and_warning_retries_only_valid_properties() {
    let file = open(
        r#"<w:p><w:r><w:t>left</w:t></w:r><w:smartTag><w:r xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:t>old</x:t></w:r></w:smartTag><w:hyperlink w:anchor="a"><w:r><w:t>right</w:t></w:r></w:hyperlink></w:p>"#,
    );
    let options = Options::new().unsupported(Unsupported::Warn);
    for (path, remaining) in [
        ("/body/p[1]/r[2]", "leftright"),
        ("/body/p[1]/r[3]", "leftold"),
    ] {
        let mut item = remove(path);
        item.props = Some(Props::from_wire([
            ("independentKey", "ignored"),
            ("revision.author", "Ada"),
        ]));
        let changed = file.apply_with(&item, &options).unwrap();
        assert_eq!(
            changed.value().warnings[0].property_wire(),
            Some("independentKey")
        );
        assert_eq!(changed.file().text().unwrap().trim(), remaining);
        assert_eq!(accept(changed.file()).text().unwrap().trim(), remaining);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch_with([&item], &options.mode(mode)).unwrap();
            let result = applied(&commit.value()[0]);
            assert_eq!(result.warnings[0].property_wire(), Some("independentKey"));
            assert_eq!(xml(commit.file()), xml(changed.file()));
        }
        assert_eq!(
            reject(changed.file(), "/revision").text().unwrap(),
            file.text().unwrap()
        );
        for keys in [
            [("revision.type", "del"), ("Revision.Type", "ins")],
            [("Revision.Type", "ins"), ("revision.type", "del")],
            [("Revision.Type", "ins"), ("revision.date", "bad")],
        ] {
            item.props = Some(Props::from_wire(keys));
            assert_eq!(
                file.apply_with(&item, &options).unwrap_err().code(),
                Code::InvalidValue
            );
        }
    }
}

#[test]
fn picture_and_note_references_stay_in_the_original_package() {
    use litchi_ops::{Key, NewNode};
    let png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let mut file = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    for text in ["delete", "keep"] {
        file = file
            .add("/body", NewNode::wire("p").prop(Key::wire("text"), text))
            .unwrap()
            .file;
    }
    for (kind, key, value) in [
        ("picture", "src", png),
        ("footnote", "text", "note"),
        ("endnote", "text", "end"),
    ] {
        file = file
            .add(
                "/body/p[1]",
                NewNode::wire(kind).prop(Key::wire(key), value),
            )
            .unwrap()
            .file;
    }
    let edit = file
        .apply(remove("/body/p[1]"))
        .unwrap_or_else(|e| panic!("{}", e.message()));
    let changed = edit.file();
    let rejected = xml(&reject(changed, "/revision"));
    let accepted = xml(&accept(changed));
    for child in ["<w:drawing", "<w:footnoteReference", "<w:endnoteReference"] {
        assert!(xml(changed).contains(child));
        assert!(rejected.contains(child));
        assert!(!accepted.contains(child));
    }
    let parts = |f: &File| {
        use std::io::{Cursor, Read as _};
        let mut zip = zip::ZipArchive::new(Cursor::new(f.to_bytes().unwrap())).unwrap();
        (0..zip.len())
            .filter_map(|i| {
                let mut item = zip.by_index(i).unwrap();
                let name = item.name().unwrap().into_owned();
                if name == "word/document.xml" {
                    return None;
                }
                let mut bytes = Vec::new();
                item.read_to_end(&mut bytes).unwrap();
                Some((name, bytes))
            })
            .collect::<std::collections::BTreeMap<_, _>>()
    };
    assert_eq!(parts(&file), parts(changed));
    assert_eq!(parts(&file), parts(&reject(changed, "/revision")));
    let saved = changed.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opened = litchi_ops::open_bytes(saved.clone()).unwrap();
        let mut review = BatchItem::new("set");
        review.path = Some("/revision".into());
        review.props = Some(Props::from_wire([("action", "accept")]));
        let commit = opened.batch([review], mode).unwrap();
        applied(&commit.value()[0]);
        let left = parts(commit.file());
        assert!(!left.keys().any(|name| name.starts_with("word/media/")));
        for name in ["word/footnotes.xml", "word/endnotes.xml"] {
            let notes = std::str::from_utf8(&left[name]).unwrap();
            assert!(notes.contains("separator"));
            assert!(!notes.contains(">note<") && !notes.contains(">end<"));
        }
        let undo = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), saved);
    }
    for index in 2..=4 {
        let single = file
            .apply(remove(&format!("/body/p[1]/r[{index}]")))
            .unwrap();
        assert_eq!(single.file().query("revision").unwrap().count(), 1);
        assert_eq!(parts(&file), parts(single.file()));
    }
}

#[test]
fn simple_fields_reject_as_complete_fields() {
    let original = open(
        r#"<w:p><w:fldSimple w:instr=" MERGEFIELD Name " w:fldLock="1"><w:r><w:t>cached</w:t></w:r></w:fldSimple></w:p><w:p/>"#,
    );
    let result = original.apply(remove("/body/p[1]")).unwrap();
    assert!(!result.file().text().unwrap().contains("cached"));
    let back = reject(result.file(), "/revision");
    assert_eq!(back.text().unwrap(), original.text().unwrap());
    assert!(xml(&back).contains(" MERGEFIELD Name "));
    assert!(xml(&back).contains("fldLock"));
    assert!(!xml(&accept(result.file())).contains("fldChar"));
}

#[test]
fn review_preserves_an_independent_formatting_history() {
    let file = open(
        r#"<w:p><w:pPr><w:jc w:val="right"/><w:pPrChange w:id="4" w:author="Ben"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>keep</w:t></w:r></w:p><w:p><w:r><w:t>remove</w:t></w:r></w:p>"#,
    );
    for p in ["/body/p[1]", "/body/p[2]"] {
        let edit = file.apply(remove(p)).unwrap();
        let restored = reject(edit.file(), "/revision[@author=Ada]");
        assert_eq!(file.text().unwrap(), restored.text().unwrap());
        assert_eq!(restored.query("revision[@author=Ben]").unwrap().count(), 1);
        assert!(xml(&reject(edit.file(), "/revision")).contains("center"));
        let accepted = accept(edit.file());
        assert_eq!(accepted.query("p").unwrap().count(), 1);
        assert_eq!(xml(&accepted).contains("right"), p.ends_with("2]"));
    }
}

#[test]
fn removal_names_the_obstructing_content() {
    for (content, cause) in [
        (
            r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#,
            "equation",
        ),
        (
            "<w:sdt><w:sdtContent><w:r><w:t>text</w:t></w:r></w:sdtContent></w:sdt>",
            "content control",
        ),
        (r#"<w:r><w:commentReference w:id="1"/></w:r>"#, "comment"),
    ] {
        let file = open(&format!("<w:p>{content}</w:p>"));
        let error = file.apply(remove("/body/p[1]")).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(error.message().contains(cause), "{error}");
    }
}

#[test]
fn a_retained_final_mark_needs_no_formatting_revision() {
    for (prefix, target) in [
        ("", "/body/p[1]"),
        (
            "<w:p/><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>",
            "/body/p[2]",
        ),
        (
            r#"<w:p/><w:bookmarkStart w:id="4" w:name="here"/><w:bookmarkEnd w:id="4"/>"#,
            "/body/p[2]",
        ),
        (
            r#"<w:p><w:pPr><w:rPr><w:ins w:id="7" w:author="Ben"/></w:rPr></w:pPr></w:p>"#,
            "/body/p[2]",
        ),
    ] {
        let file = open(&format!(
            r#"{prefix}<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>last</w:t></w:r></w:p>"#
        ));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file.batch([remove(target)], mode).unwrap();
            applied(&edit.value()[0]);
            let saved = edit.file();
            assert_eq!(saved.query("revision[@author=Ada]").unwrap().count(), 1);
            assert!(xml(saved).contains("delText"));
            assert!(!xml(saved).contains("pPrChange"));
            assert!(xml(&accept(saved)).contains("center"));
            assert_eq!(
                reject(saved, "/revision[@author=Ada]").text().unwrap(),
                file.text().unwrap()
            );
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(saved)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}
