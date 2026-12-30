use super::*;

fn source(result: &str) -> String {
    format!(
        r#"{{\rtf1\ansi{{\fonttbl{{\f0 Arial;}}{{\f1 Courier New;}}}}{{\colortbl;\red18\green52\blue86;}}\pard X{{\field{{\*\fldinst HYPERLINK "https://old/"}}{{\fldrslt {result}}}}} tail\par}}"#
    )
}

const EDITS: [(&str, &str); 7] = [
    ("text", "Neu"),
    ("bold", "true"),
    ("italic", "true"),
    ("color", "#123456"),
    ("size", "17pt"),
    ("font", "Courier New"),
    ("underline", "double"),
];

fn label(file: &File) -> String {
    file.get(LINK)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn edits_only_touch_displayed_text() {
    for (result, hidden) in [
        (
            r"{\ul {\*\bkmkstart _Ref1}Label{\*\bkmkend _Ref1}}",
            r"{\*\bkmkstart _Ref1}",
        ),
        (
            r"{\ul Lab}{\super\chftn{\footnote\pard\plain my note\par}}{\ul el}",
            r"{\super\chftn{\footnote\pard\plain my note\par}}",
        ),
        (
            r"Lab{\*\atnid AB}{\*\annotation {\b comment}}el",
            r"{\*\atnid AB}{\*\annotation {\b comment}}",
        ),
        (
            r"Lab{{\*\unmodeled {\i data}}}el",
            r"{\*\unmodeled {\i data}}",
        ),
        (r"{\*\objdata 0102}Label", r"{\*\objdata 0102}"),
        (r"{\v Secret}La{\v more}bel", r"{\v Secret}"),
        (r"Lab{\xe index}el", r"{\xe index}"),
    ] {
        let raw = source(result);
        let before = open_bytes(raw.as_bytes()).unwrap();
        for (key, value) in EDITS {
            let edited = before.apply(set(&[(key, value)])).unwrap();
            let bytes = edited.file().to_bytes().unwrap();
            let data = std::str::from_utf8(&bytes).unwrap();
            assert!(data.contains(hidden), "{key} changed {hidden}: {data}");
            if result.contains("bkmkstart") {
                assert!(data.contains(r"{\*\bkmkend _Ref1}"));
            }
            let after = open_bytes(bytes).unwrap();
            assert_eq!(
                label(&after),
                if key == "text" { "Neu" } else { "Label" },
                "{key} on {result}"
            );
            if key != "text" {
                assert_eq!(property(&after, LINK, key), value);
            }
            assert_eq!(
                edited
                    .patch()
                    .inverse()
                    .apply(edited.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                raw.as_bytes()
            );
        }
        assert_eq!(label(&before), "Label");
    }
}

#[cfg(all(feature = "conversion", feature = "docx"))]
#[test]
fn converted_link_keeps_bookmark_note_and_comment() {
    use std::io::{Cursor, Write};
    let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let rels = "http://schemas.openxmlformats.org/package/2006/relationships";
    let ct = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (path, xml) in [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{ct}.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="{ct}.footnotes+xml"/><Override PartName="/word/comments.xml" ContentType="{ct}.comments+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{rels}"><Relationship Id="main" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="{rels}"><Relationship Id="h" Type="{rel}/hyperlink" Target="https://old/" TargetMode="External"/><Relationship Id="n" Type="{rel}/footnotes" Target="footnotes.xml"/><Relationship Id="c" Type="{rel}/comments" Target="comments.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document xmlns:w="{w}" xmlns:r="{rel}"><w:body><w:p><w:r><w:t>X</w:t></w:r><w:hyperlink r:id="h"><w:bookmarkStart w:id="7" w:name="Mark"/><w:commentRangeStart w:id="2"/><w:r><w:t>Lab</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>el</w:t></w:r><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r><w:bookmarkEnd w:id="7"/></w:hyperlink></w:p><w:sectPr/></w:body></w:document>"#
            ),
        ),
        (
            "word/footnotes.xml",
            format!(
                r#"<w:footnotes xmlns:w="{w}"><w:footnote w:id="1"><w:p><w:r><w:t>NoteBody</w:t></w:r></w:p></w:footnote></w:footnotes>"#
            ),
        ),
        (
            "word/comments.xml",
            format!(
                r#"<w:comments xmlns:w="{w}"><w:comment w:id="2" w:author="Ada" w:initials="AB"><w:p><w:r><w:t>CommentBody</w:t></w:r></w:p></w:comment></w:comments>"#
            ),
        ),
    ] {
        writer
            .start_file(path, zip::write::SimpleFileOptions::default())
            .unwrap();
        writer.write_all(xml.as_bytes()).unwrap();
    }
    let doc = open_bytes(writer.finish().unwrap().into_inner()).unwrap();
    let data = doc.convert_to(FileFormat::Rtf).unwrap().output;
    let before = open_bytes(data).unwrap();
    let original = String::from_utf8(before.to_bytes().unwrap()).unwrap();
    for (key, value) in EDITS {
        let changed = before.apply(set(&[(key, value)])).unwrap();
        let raw = String::from_utf8(changed.file().to_bytes().unwrap()).unwrap();
        let result = raw.split_once(r"\fldrslt").unwrap().1;
        for keep in [
            r"\bkmkstart Mark",
            r"\bkmkend Mark",
            "NoteBody",
            "CommentBody",
            r"\atnauthor Ada",
            r"\atnid AB",
        ] {
            assert!(result.contains(keep), "{keep}: {result}");
        }
        assert_eq!(
            label(changed.file()),
            if key == "text" { "Neu" } else { "Label" }
        );
        if key == "text" {
            assert_eq!(
                raw,
                original.replacen("Lab", "Neu", 1).replacen(" el}", " }", 1)
            );
        }
    }
}

// Group destinations understood by the RTF reader, including destinations
// normally nested inside lists, shapes, objects, math and document metadata.
// Nested generic fields and drawings use their own story-event checks.
#[test]
fn destination_payloads_survive_each_label_property() {
    let words = r"
        aftncn aftnsep aftnsepc annotation atn atnauthor atndate atnicn atnid atnparent
        atnref atntime atrfend atrfstart author background bkmkend bkmkstart blipuid buptim
        category colorschememapping colortbl comment company creatim datafield datastore
        defchp defpap do doccomm docvar dptxbx dptxbxtext endnote falt fchars ffdeftext
        ffentrymcr ffexitmcr ffformat ffhelptext ffl ffname ffstattext file filetbl fldinst
        fldrslt fname fontemb fontfile fonttbl footer footerf footerl footerr footnote
        formfield ftncn ftnsep ftnsepc generator header headerf headerl headerr hl hlfr
        hlinkbase hlloc hlsrc hsv htmltag1 info keywords latentstyles lchars levelnumbers
        leveltext lfolevel linkval list listlevel listname listoverride listoverridetable
        listpict listpicture liststylename listtable listtext lsdlockedexcept macc maccPr
        mailmerge maln malnScr manager margPr margSz mbar mbarPr mbaseJc mbegChr mborderBox
        mborderBoxPr mbox mboxPr mbrk mcGp mcGpRule mcSp mchr mcount mctrlPr md mdPr mdeg
        mdegHide mden mdiff mdiffSty me mendChr meqArr meqArrPr mf mfName mfPr mfunc
        mfuncPr mgroupChr mgroupChrPr mgrow mhideBot mhideLeft mhideRight mhideTop mjc mlim
        mlimLoc mlimLow mlimLowPr mlimUpp mlimUppPr mlimloc mlimlow mlimlowPr mlimupp
        mlimuppPr mlit mm mmPr mmathParaPr mmathPict mmathPr mmc mmcJc
        mmcPr mmconnectstr mmconnectstrdata mmcs mmdatasource mmheadersource mmodso
        mmodsofilter mmodsofldmpdata mmodsomappedname mmodsoname mmodsorecipdata mmodsosort
        mmodsotable mmodsoudl mmodsoudldata mmodsouniquetag mmquery mmr mnary mnaryPr
        mnoBreak mnor mnum moMathParaPr mopEmu mphant mphantPr mplcHide
        mpos mr mrPr mrSp mrSpRule mrad mradPr msPre msPrePr msSub msSubPr msSubSup
        msSubSupPr msSup msSupPr mscr msepChr mshow mshp mstrikeBLTR mstrikeH mstrikeTLBR
        mstrikeV msty msub msubHide msup msupHide mtransp mtype mvertJc mzeroAsc mzeroDesc
        mzeroWid nesttableprops nextfile nonesttables nonshppict objalias objclass objdata
        objname objsect objtime operator panose password pgp pgptbl picprop pict pn
        pnseclvl pntext pntxta pntxtb printim propname protend protstart protusertbl pxe
        revtbl revtim rsidtbl rxe shprslt shptxt staticval stylesheet subject svb
        tc tcn template themedata title txe ud userprops wgrffmtfilter windowcaption
        writereservation writereservhash xe xform xmlattrns1 xmlns1 yxe
        object result xmlnstbl xmlopen xmlclose xmlattr xmlattr1 xmlattrname xmlattrvalue
        factoidname mvfmf mvfml mvtof mvtol shpinst sp sn sv";
    for word in words.split_ascii_whitespace().chain([
        r"*\oldcprops",
        r"*\unknown",
        r"*\b",
        r"*\objdata",
        r"*\xmlopen",
    ]) {
        let group = format!(r"{{\{word} {{\b Payload}}}}");
        let raw = source(&format!(r"{{\i0 {group}Lab}}el"));
        let file = open_bytes(raw.as_bytes()).unwrap_or_else(|e| panic!("{word}: {e}"));
        assert_eq!(label(&file), "Label", "{word}");
        for (key, value) in EDITS {
            let edit = file
                .apply(set(&[(key, value)]))
                .unwrap_or_else(|e| panic!("{key} on {word}: {e}"));
            let bytes = edit.file().to_bytes().unwrap();
            assert!(
                std::str::from_utf8(&bytes).unwrap().contains(&group),
                "{key} on {word}"
            );
            assert_eq!(
                label(edit.file()),
                if key == "text" { "Neu" } else { "Label" },
                "{key} on {word}"
            );
            if key != "text" {
                assert_eq!(property(edit.file(), LINK, key), value);
            }
        }
    }
}

#[test]
fn note_between_visible_runs_never_inherits_link_controls() {
    let before = open_bytes(source(r"Lab{\footnote keep}el").into_bytes()).unwrap();
    let changed = before.apply(set(&[("bold", "true")])).unwrap();
    let bytes = changed.file().to_bytes().unwrap();
    assert!(
        std::str::from_utf8(&bytes)
            .unwrap()
            .contains(r"{\b Lab}{\footnote keep}{\b el}")
    );
}

#[test]
fn alternate_text_and_nested_fields_cannot_be_partially_rewritten() {
    for nested in [
        r"{\upr{L?}{\*\ud{L\u945 ?}}}",
        r"{\field{\*\fldinst PAGE}{\fldrslt 3}}",
    ] {
        let raw = source(&format!("Lab{nested}el"));
        let file = open_bytes(raw.as_bytes()).unwrap();
        let warn = Options::new().unsupported(Unsupported::Warn);
        for (key, value) in EDITS {
            let cmd = set(&[("url", "https://new/"), (key, value)]);
            let err = file.apply(&cmd).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
            let updated = file.apply_with(&cmd, &warn).unwrap();
            assert_eq!(
                updated.file().to_bytes().unwrap(),
                raw.replace("https://old/", "https://new/").as_bytes()
            );
        }
    }
}

#[test]
fn replacement_uses_the_first_visible_format() {
    let raw = source(r"{\i {\*\bkmkstart Mark}}{\b La}{\i bel}{\*\bkmkend Mark}");
    let file = open_bytes(raw.as_bytes()).unwrap();
    let after = file.apply(set(&[("text", "Neu")])).unwrap();
    assert_eq!(property(after.file(), LINK, "bold"), "true");
    assert_eq!(label(after.file()), "Neu");
    assert!(
        std::str::from_utf8(&after.file().to_bytes().unwrap())
            .unwrap()
            .contains(r"{\b Neu}")
    );
}

#[test]
fn displayed_destinations_replay_without_hidden_data_and_refuse_partial_edits() {
    for (result, expected) in [
        (r"{\ul a}{\mmath{\*\moMath{\mr\mscr0 E}}}{\ul b}", "aEb"),
        (
            r"Label{\*\moMath{\mr E=}{\msSup{\me{\mr m}}{\msup{\mr c}}}}",
            "LabelE=mc",
        ),
        (
            r"a{\mmathPara{\moMath{\mf{\mnum{\mr 1}}{\mden{\mr 2}}}}}b",
            "a12b",
        ),
        (
            r"{\object\objemb{\*\objclass Package}{\*\objdata 0102}{\result {\ul Shown}}}{\ul  tail}",
            "Shown tail",
        ),
        (r"{\upr{Old}{\*\ud{N\u945 ?w}}}x", "OldNαwx"),
        (r"{\*\shppict{\b Shown}}{\nonshppict Fallback}", "Shown"),
        (
            r"{\shppict{\pict\pngblip 0102}}{\nonshppict fallback}Label",
            "Label",
        ),
        (
            r"{\*\moMathPara{\mmath{\mr{\mrPr ignore}x}{\mmathPict unused}}}",
            "x",
        ),
        (
            r"a{\object{\result {\mmath{\*\moMath{\mr x{\*\private secret}{\footnote note}{\v hidden}{\*\bkmkstart mark}}}}}}b",
            "axb",
        ),
    ] {
        let raw = source(result).replace(" tail\\par}", "\\par}");
        let file = open_bytes(raw.as_bytes()).unwrap();
        assert_eq!(label(&file), expected, "{result}");
        let dump = file.dump().unwrap();
        assert!(!dump.warnings().is_empty(), "{result}");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(label(replay.file()), expected, "{result}");
        }
        for (key, value) in EDITS {
            let cmd = set(&[("url", "https://new/"), (key, value)]);
            let err = file.apply(&cmd).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let updated = file.apply_with(&cmd, &warn).unwrap();
            assert_eq!(
                updated.file().to_bytes().unwrap(),
                raw.replace("https://old/", "https://new/").as_bytes()
            );
        }
    }
}

#[test]
fn equal_format_on_nested_results_is_a_noop() {
    for inner in [
        r"{\field{\*\fldinst PAGE}{\fldrslt 3}}",
        r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 1}}}}",
    ] {
        let raw = source(&format!(r"{{\b\ul Lab{inner}el}}"));
        let file = open_bytes(raw.as_bytes()).unwrap();
        assert_eq!(property(&file, LINK, "bold"), "true");
        for pair in [
            [("bold", "true"), ("underline", "single")],
            [("underline", "single"), ("bold", "true")],
        ] {
            let same = file.apply(set(&pair)).unwrap();
            assert_eq!(same.file().to_bytes().unwrap(), raw.as_bytes());
        }
        let err = file
            .apply(set(&[("bold", "true"), ("iTalic", "true")]))
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("iTalic"));
        let changed = file
            .apply(set(&[("bold", "true"), ("url", "https://new/")]))
            .unwrap();
        assert_eq!(
            changed.file().to_bytes().unwrap(),
            raw.replace("old", "new").as_bytes()
        );
        let mixed = source(&format!(r"{{\b Lab}}{inner}{{\b0 el}}"));
        let other = open_bytes(mixed.as_bytes()).unwrap();
        let err = other.apply(set(&[("bold", "true")])).unwrap_err();
        assert_eq!(err.property_wire(), Some("bold"));
    }
}

#[test]
fn reads_and_replay_both_exclude_deleted_link_text() {
    for (result, shown) in [
        (r"La{\deleted\revauth1 Old}{\revised\revauth1 New}", "LaNew"),
        (
            r"{\deleted {\b \u945 ?}{\plain x}\deleted0 L}{\revised ab}el",
            "Label",
        ),
        (r"A{\deleted x{\deleted0 y}z}\revised B", "AyB"),
        (r"{\b\deleted Gone}\revised", ""),
    ] {
        let raw = source(result).replace(" tail\\par}", "\\par}");
        let file = open_bytes(raw.as_bytes()).unwrap();
        assert_eq!(label(&file), shown);
        let dump = file.dump().unwrap();
        for control in [r"\deleted", r"\revised"] {
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.message().contains(control)),
                "{control} in {result}"
            );
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(label(replay.file()), shown, "{result}");
        }
    }
}

#[test]
fn deleted_runs_do_not_supply_the_replayed_format() {
    let raw = source(r"{\deleted\b Old}{\revised\i New}").replace(" tail\\par}", "\\par}");
    let dump = open_bytes(raw.as_bytes()).unwrap().dump().unwrap();
    let replay = litchi_ops::create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(label(replay.file()), "New");
    assert_eq!(property(replay.file(), LINK, "italic"), "true");
}

#[test]
fn shape_text_belongs_at_the_drawing_offset_in_the_label() {
    let shape = r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt Bo{\footnote note}{\*\bkmkstart mark}{\v hidden}{\*\annotation comment}x\par}}}";
    for result in [
        format!("A{shape}B"),
        format!(r"A{{\*\shppict{shape}}}{{\nonshppict fallback}}B"),
    ] {
        let raw = source(&result).replace(" tail\\par}", "\\par}");
        let file = open_bytes(raw.as_bytes()).unwrap();
        assert_eq!(label(&file), "ABoxB");
        assert_eq!(
            file.apply(set(&[("text", "ABoxB")]))
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            raw.as_bytes()
        );
        for (key, value) in EDITS {
            let cmd = set(&[("url", "https://new/"), (key, value)]);
            let err = file.apply(&cmd).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let updated = file.apply_with(&cmd, &warn).unwrap();
            assert_eq!(
                updated.file().to_bytes().unwrap(),
                raw.replace("old", "new").as_bytes()
            );
        }
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(label(replay.file()), "ABoxB");
        }
    }
}

#[test]
fn dump_never_turns_deleted_shape_text_into_plain_text() {
    let shape = r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt Gone}}}";
    for (result, expected) in [
        (format!(r"{{\deleted {shape}}}Tail"), "Tail"),
        (
            shape.replace("Gone", r"{\deleted Gone}{\revised New}"),
            "New",
        ),
    ] {
        let raw = source(&result).replace(" tail\\par}", "\\par}");
        let file = open_bytes(raw.as_bytes()).unwrap();
        assert_eq!(label(&file), expected);
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains(r"\deleted"))
        );
        let replay = litchi_ops::create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert!(!String::from_utf8_lossy(&replay.file().to_bytes().unwrap()).contains("Gone"));
    }
}

#[test]
fn cached_label_and_visible_edits_have_separate_ranges() {
    let hidden = |doc: &litchi_rtf::Package| {
        doc.hyperlink_visibility(0)
            .filter(|(_, hidden)| *hidden)
            .map(|(range, _)| doc.fields()[0].result[range].to_owned())
            .collect::<String>()
    };
    for (result, cached, visible) in [
        (r"A{\v B}C", "ABC", "AC"),
        (r"{\v B}A{\v C}D", "BACD", "AD"),
        (r"{\v H{\v0 A}I}Z", "HAIZ", "AZ"),
        (r"A{\v \u945?}{\deleted Old}{\revised New}", "AαNew", "ANew"),
        (r"A{\cs2 B}C", "ABC", "AC"),
        (r"A{\cs3 B}{\cs3\v0 C}", "ABC", "AC"),
    ] {
        let raw = source(result).replace(
            r"\pard X",
            r"{\stylesheet{\s0 Normal;}{\*\cs2\v Hide;}{\*\cs3\sbasedon2 AlsoHidden;}}\pard X",
        );
        let before = open_bytes(raw.as_bytes()).unwrap();
        let native = litchi_rtf::Package::from_bytes(raw.as_bytes()).unwrap();
        assert_eq!(
            native.fields()[0].hyperlink().unwrap().cached_result(),
            Some(cached)
        );
        assert!(!hidden(&native).is_empty());
        assert_eq!(
            before
                .apply(set(&[("text", visible)]))
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            raw.as_bytes()
        );
        assert_eq!(label(&before), visible, "{result}");
        assert_eq!(
            before
                .query(&format!("hyperlink[text={visible}]"))
                .unwrap()
                .count(),
            1
        );
        let edited = before.apply(set(&[("text", "New")])).unwrap();
        let changed = litchi_rtf::Package::from_bytes(&edited.file().to_bytes().unwrap()).unwrap();
        assert_eq!(hidden(&changed), hidden(&native));
        assert_eq!(label(edited.file()), "New");
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            raw.as_bytes()
        );
    }
}

#[test]
fn inserted_links_override_a_hidden_style_without_restyling_neighbors() {
    for style in [r"\s1", r"\cs2", r"\cs3"] {
        let raw = format!(
            r"{{\rtf1\ansi{{\stylesheet{{\s0 Normal;}}{{\s1\v Hidden;}}{{\*\cs2\v Hide;}}{{\*\cs3\sbasedon2 AlsoHidden;}}}}\pard {style} Text\par}}"
        );
        let before = open_bytes(raw.as_bytes()).unwrap();
        for index in [None, Some(0)] {
            let mut add = item("hyperlink", &[("url", "u"), ("text", "Link")]);
            add.index = index;
            let edit = before.apply(add).unwrap();
            assert_eq!(label(edit.file()), "Link");
            let output = edit.file().to_bytes().unwrap();
            assert!(
                std::str::from_utf8(&output)
                    .unwrap()
                    .contains(r"\fldrslt \v0 ")
            );
            assert_eq!(
                edit.file().remove(LINK).unwrap().to_bytes().unwrap(),
                raw.as_bytes()
            );
        }
    }
}

#[cfg(feature = "markdown")]
#[test]
fn rtf_facade_and_markdown_keep_cached_labels_separate_from_body_runs() {
    use litchi_ops::markdown::ToMarkdown;
    use litchi_ops::merge;
    let mut data = merge::Record::new();
    data.insert_wire("Name", "Ada");
    for (result, stored, markdown) in [
        (r"{\v Hidden}", "Hidden", "Hidden"),
        (r"A{\v Hidden}B", "AHiddenB", "AHiddenB"),
        (r"{\v A{\v0 B}C}", "ABC", "ABC"),
        (
            r"A{\v Hidden}{\mmath{\*\moMath{\mr E}}}",
            "AHiddenE",
            "AHiddenE",
        ),
        (
            r"A{\v Hidden}{\pict\pngblip 89504e47}",
            "AHidden",
            "AHidden",
        ),
        (
            r"A{\v Hidden}{\object{\*\objdata 0102}{\result B}}",
            "AHiddenB",
            "AHiddenB",
        ),
        (
            r"A{\v Hidden}{\deleted Old}{\revised New}",
            "AHiddenNew",
            "AHiddenNew",
        ),
        (
            r"A{\v Hidden}{\field{\*\fldinst MERGEFIELD Name}{\fldrslt B}}",
            "AHidden",
            "AHiddenB",
        ),
    ] {
        let raw = format!(
            r#"{{\rtf1\ansi\pard a{{\field{{\*\fldinst HYPERLINK "http://q/"}}{{\fldrslt {result}}}}}b\par}}"#
        );
        let file = open_bytes(raw.as_bytes()).unwrap();
        let doc = litchi_rtf::Package::from_bytes(raw.as_bytes())
            .unwrap()
            .document();
        let field = doc.fields().last().unwrap();
        assert_eq!(field.hyperlink().unwrap().cached_result(), Some(stored));
        assert_eq!(file.text().unwrap().trim(), "ab");
        assert_eq!(
            file.to_markdown().unwrap().trim(),
            format!("a[{markdown}](<http://q/>)b")
        );
        let merged = file.merge(&data, &merge::Options::new()).unwrap();
        assert_eq!(merged.file().to_bytes().unwrap(), raw.as_bytes());
        let replaced = file
            .set("/", wire_props! {"find"=>"Hidden","replace"=>"New"})
            .unwrap();
        assert_eq!(replaced.to_bytes().unwrap(), raw.as_bytes());
    }
}

#[test]
fn editing_visible_text_never_splices_a_deleted_label_run() {
    let deletion = r"{\deleted\revauthdel1\revdttmdel132500111 Old{\b \u945?}}";
    let raw = source(&format!("A{deletion}B"));
    let file = open_bytes(raw.as_bytes()).unwrap();
    assert_eq!(label(&file), "AB");
    assert_eq!(
        file.apply(set(&[("text", "AB")]))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        raw.as_bytes()
    );
    for props in [
        [("bold", "true"), ("text", "New")],
        [("text", "New"), ("bold", "true")],
    ] {
        let edit = file.apply(set(&props)).unwrap();
        assert_eq!(label(edit.file()), "New");
        assert!(String::from_utf8_lossy(&edit.file().to_bytes().unwrap()).contains(deletion));
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            raw.as_bytes()
        );
    }
}
