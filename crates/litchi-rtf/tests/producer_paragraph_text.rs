//! Paragraph text replacement on producer RTF (Word, WordPad, LibreOffice
//! bodies with formatting groups, list markers, bookmarks and tables) by
//! splicing the paragraph's source segment.

use litchi_core::Position;
use litchi_rtf::Package;
use litchi_rtf::edit::ParagraphTextReplacement;

fn replace_first(source: &[u8], text: &str) -> Result<Package, litchi_rtf::edit::Error> {
    let package = Package::from_bytes(source).unwrap();
    let mut edit = package.edit();
    edit.replace_body_paragraph_texts(&[ParagraphTextReplacement::new(Position::new(0), text)])?;
    Ok(edit.commit()?.into_package())
}

fn paragraphs(package: &Package) -> Vec<String> {
    package
        .body()
        .paragraphs()
        .map(|paragraph| paragraph.to_text())
        .collect()
}

#[test]
fn replaces_the_text_of_a_formatted_paragraph_before_a_table() {
    let source = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\pard\plain \qc\f0 {\b\fs28 Old }{\i title}\par \pard Second\par \trowd\cellx1000\pard\intbl Cell\cell\row \pard Tail\par}";
    let edited = replace_first(source, "New {title} \u{e9}").unwrap();
    let bytes = edited.to_bytes().unwrap();
    let text = String::from_utf8(bytes.clone()).unwrap();
    assert!(
        text.starts_with(r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\pard\plain \qc\f0 {\b\fs28 New \{title\} {\uc1\u233?}}{\i }\par \pard Second\par "),
        "{text}"
    );
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(paragraphs(&reopened)[0], "New {title} \u{e9}");
    assert_eq!(paragraphs(&reopened)[1], "Second");
    assert_eq!(reopened.tables().len(), 1);
    // Every byte after the edited paragraph is kept.
    assert!(
        text.ends_with(
            r"\pard Second\par \trowd\cellx1000\pard\intbl Cell\cell\row \pard Tail\par}"
        )
    );
}

#[test]
fn keeps_list_markers_bookmarks_and_numbering_of_the_paragraph() {
    let source = br"{\rtf1{\*\pnseclvl1\pndec}{\pntext\f0 1.\tab}\pard{\*\pn\pnlvlbody\pndec}{\*\bkmkstart one}Item {\b text}{\*\bkmkend one}\par \pard Next\par}";
    let edited = replace_first(source, "Changed").unwrap();
    let text = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(text.contains(r"{\pntext\f0 1.\tab}"), "{text}");
    assert!(
        text.contains(r"{\*\bkmkstart one}Changed{\b }{\*\bkmkend one}"),
        "{text}"
    );
    assert_eq!(edited.raw().legacy_paragraph_numbering_records().len(), 1);
    assert_eq!(paragraphs(&edited), ["Changed", "Next"]);
}

#[test]
fn splits_a_group_spanning_paragraphs_only_at_the_edited_paragraph() {
    let source = br"{\rtf1\pard {\fs24 One\par Two\par }}";
    let edited = replace_first(source, "First").unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1\pard {\fs24 First\par Two\par }}"
    );
}

#[test]
fn reads_eight_bit_transports_and_delimits_control_words() {
    let source = b"{\\rtf1\\ansi\\ansicpg1252\\pard\\b0Caf\xe9{\\i x}\\par \\pard Next\\par}";
    let edited = replace_first(source, "5 items").unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        b"{\\rtf1\\ansi\\ansicpg1252\\pard\\b0 5 items{\\i }\\par \\pard Next\\par}"
    );
    assert_eq!(paragraphs(&edited), ["5 items", "Next"]);
}

#[test]
fn refuses_a_paragraph_with_a_field() {
    // The field's result would stay visible beside the new text.
    let source = br"{\rtf1\pard {\b x}{\field{\*\fldinst PAGE}{\fldrslt 1}}\par \pard Next\par}";
    let error = replace_first(source, "Changed").err().unwrap();
    let litchi_rtf::edit::Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error:?}");
    };
    assert_eq!(
        refusal.kind(),
        litchi_rtf::edit::RefusalKind::UnsupportedContent
    );
}

#[test]
fn refuses_a_protected_document() {
    let source = br"{\rtf1\formprot\pard {\b x}\par \pard Next\par}";
    let error = replace_first(source, "Changed").err().unwrap();
    let litchi_rtf::edit::Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error:?}");
    };
    assert_eq!(refusal.kind(), litchi_rtf::edit::RefusalKind::Protected);
}

#[test]
fn takes_the_formatting_of_the_first_visible_run() {
    // The hidden run keeps nothing; the replacement goes to the first run
    // the reader shows.
    let source = br"{\rtf1\pard{\v hidden}Visible {\b bold}\par \pard Next\par}";
    let edited = replace_first(source, "New text").unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1\pard{\v }New text{\b }\par \pard Next\par}"
    );
    assert_eq!(paragraphs(&edited), ["New text", "Next"]);
}

#[test]
fn refuses_a_paragraph_without_a_visible_run() {
    // A hidden run alone leaves the paragraph mark for the replacement.
    let source = br"{\rtf1\pard{\v hidden}\par \pard Next\par}";
    let edited = replace_first(source, "New text").unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1\pard{\v }New text\par \pard Next\par}"
    );

    // Hidden paragraph state leaves no visible place at all.
    let source = br"{\rtf1\pard\v hidden\par \pard\v0 Next\par}";
    let error = replace_first(source, "New text").err().unwrap();
    let litchi_rtf::edit::Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error:?}");
    };
    assert_eq!(
        refusal.kind(),
        litchi_rtf::edit::RefusalKind::UnsupportedContent
    );
}

#[test]
fn never_writes_the_replacement_into_a_tracked_insertion() {
    // The only other run would leave the tracked insertion without text,
    // dropping the revision, so the replacement is refused.
    let source = br"{\rtf1{\*\revtbl{Unknown;}{A;}}\pard{\revised\revauth1\revdttm0 ins}rest {\b b}\par \pard Next\par}";
    let error = replace_first(source, "New text").err().unwrap();
    let litchi_rtf::edit::Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error:?}");
    };
    assert_eq!(
        refusal.kind(),
        litchi_rtf::edit::RefusalKind::UnsupportedContent
    );
}

#[test]
fn skips_runs_a_hidden_style_hides() {
    // The character style sets `\v`: the replacement goes to the next run.
    let source = br"{\rtf1{\stylesheet{\s0 Normal;}{\*\cs10\additive\v HiddenStyle;}}\pard{\cs10 styled}Visible\par \pard Next\par}";
    let edited = replace_first(source, "New text").unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\stylesheet{\s0 Normal;}{\*\cs10\additive\v HiddenStyle;}}\pard{\cs10 }New text\par \pard Next\par}"
    );

    // A paragraph style that sets `\v` leaves no visible place.
    let source =
        br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\v Hidden;}}\pard\s1 styled\par \pard\s0 Next\par}";
    let error = replace_first(source, "New text").err().unwrap();
    let litchi_rtf::edit::Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error:?}");
    };
    assert_eq!(
        refusal.kind(),
        litchi_rtf::edit::RefusalKind::UnsupportedContent
    );
}

#[test]
fn checks_the_default_paragraph_style() {
    // A paragraph that names no `\sN` uses style 0, explicit (`\s0`) or
    // implicit (a stylesheet entry without `\s`). When it sets `\v`, no
    // visible place remains.
    for source in [
        br"{\rtf1{\stylesheet{\s0\v Normal;}{\s1 Body;}}\pard\plain styled\par \pard\plain\s1 Second\par}"
            .as_slice(),
        br"{\rtf1{\stylesheet{\v Normal;}{\s1 Body;}}\pard\plain styled\par \pard\plain\s1 Second\par}"
            .as_slice(),
    ] {
        let error = replace_first(source, "New text").err().unwrap();
        let litchi_rtf::edit::Error::Refused(refusal) = error else {
            panic!("expected a refusal, got {error:?}");
        };
        assert_eq!(
            refusal.kind(),
            litchi_rtf::edit::RefusalKind::UnsupportedContent
        );
    }

    // A visible default style keeps the edit.
    let source = br"{\rtf1{\stylesheet{\s0 Normal;}{\s1 Body;}}\pard\plain styled\par \pard\plain\s1 Second\par}";
    let edited = replace_first(source, "New text").unwrap();
    assert_eq!(paragraphs(&edited), ["New text", "Second"]);
}

/// Documents whose paragraphs all read alike once took the whole-body
/// rewrite, which kept no hidden check; each of these hides the edited
/// paragraph and is refused.
#[test]
fn uniform_bodies_with_hidden_formatting_are_refused() {
    for source in [
        br"{\rtf1{\stylesheet{\v Normal;}}\pard\plain styled\par \pard\plain Second\par}".as_slice(),
        br"{\rtf1{\stylesheet{\s0\v Normal;}{\s2\sbasedon0 Body;}}\pard\plain\s2 styled\par \pard\plain\s2 Second\par}".as_slice(),
        br"{\rtf1{\stylesheet{\s0\v Normal;}{\s2\sbasedon0 Body;}{\s3\sbasedon2 Inner;}}\pard\plain\s3 styled\par \pard\plain\s3 Second\par}".as_slice(),
        br"{\rtf1{\stylesheet{\v Normal;}{\s2\sbasedon0 Body;}}\pard\plain\s2 styled\par \pard\plain\s2 Second\par}".as_slice(),
        br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\v Hidden;}}\pard\plain\s1 styled\par \pard\plain\s1 Second\par}".as_slice(),
        br"{\rtf1{\stylesheet{\s0 Normal;}{\*\cs10\additive\v Hidden;}}\pard\plain\cs10 styled\par \pard\plain\cs10 Second\par}".as_slice(),
        br"{\rtf1\pard\plain\v styled\par \pard\plain\v Second\par}".as_slice(),
        br"{\rtf1\v styled\par Second\par}".as_slice(),
        // The second paragraph's `\v0` must not be dropped either.
        br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\v Hidden;}}\pard\plain\s1 styled\par \pard\plain\s1\v0 Second\par}".as_slice(),
        br"{\rtf1{\stylesheet{\s0\v Normal;}}\pard\plain styled\par \pard\plain\v0 Second\par}".as_slice(),
    ] {
        let error = replace_first(source, "New text").err().unwrap_or_else(|| {
            panic!("accepted {}", String::from_utf8_lossy(source))
        });
        let litchi_rtf::edit::Error::Refused(refusal) = error else {
            panic!("expected a refusal, got {error:?}");
        };
        assert_eq!(
            refusal.kind(),
            litchi_rtf::edit::RefusalKind::UnsupportedContent,
            "{}",
            String::from_utf8_lossy(source)
        );
    }
}

#[test]
fn untouched_paragraphs_keep_their_overrides() {
    // A `\b0` that undoes a bold style is invisible to the read model; the
    // untouched paragraph keeps its bytes.
    let source = br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\b Bold;}}\pard\plain\s1 one\par \pard\plain\s1\b0 two\par}";
    let edited = replace_first(source, "New text").unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\b Bold;}}\pard\plain\s1 New text\par \pard\plain\s1\b0 two\par}"
    );
}

fn replace_batch(
    source: &[u8],
    texts: &[(usize, &str)],
    alignments: &[(usize, litchi_rtf::Alignment)],
) -> Result<Package, litchi_rtf::edit::Error> {
    let package = Package::from_bytes(source).unwrap();
    let mut edit = package.edit();
    let replacements: Vec<_> = texts
        .iter()
        .map(|(position, text)| ParagraphTextReplacement::new(Position::new(*position), *text))
        .collect();
    if !replacements.is_empty() {
        edit.replace_body_paragraph_texts(&replacements)?;
    }
    if !alignments.is_empty() {
        let updates: Vec<_> = alignments
            .iter()
            .map(|(position, alignment)| {
                litchi_rtf::edit::ParagraphAlignmentUpdate::new(
                    Position::new(*position),
                    *alignment,
                )
            })
            .collect();
        edit.set_body_paragraph_alignments(&updates)?;
    }
    Ok(edit.commit()?.into_package())
}

#[test]
fn a_paragraph_batch_splices_each_paragraph() {
    // Producers write `\pard\plain` before every paragraph; each edited
    // paragraph is spliced and the untouched one keeps its bytes.
    let source =
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain A\par \pard\plain B\par \pard\plain C\par}";
    let edited = replace_batch(source, &[(0, "One"), (1, "Two")], &[]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain One\par \pard\plain Two\par \pard\plain C\par}"
    );

    // A `\b0` that undoes a bold style stays with its untouched paragraph.
    let source = br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\b Bold;}}\pard\plain\s1 A\par \pard\plain\s1\b0 B\par \pard\plain\s1 C\par}";
    let edited = replace_batch(source, &[(0, "One"), (2, "Three")], &[]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\b Bold;}}\pard\plain\s1 One\par \pard\plain\s1\b0 B\par \pard\plain\s1 Three\par}"
    );

    // A paragraph a hidden style hides refuses the whole batch.
    let source =
        br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\v Hidden;}}\pard\plain A\par \pard\plain\s1 B\par}";
    let error = replace_batch(source, &[(0, "One"), (1, "Two")], &[])
        .err()
        .unwrap();
    assert!(
        matches!(error, litchi_rtf::edit::Error::Refused(_)),
        "{error:?}"
    );
}

#[test]
fn text_and_alignment_splice_the_text_and_set_the_alignment() {
    let source = br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain A\par \pard\plain B\par}";
    let edited =
        replace_batch(source, &[(0, "One")], &[(0, litchi_rtf::Alignment::Center)]).unwrap();
    assert_eq!(paragraphs(&edited), ["One", "B"]);
    let formats: Vec<_> = edited
        .body()
        .paragraphs()
        .map(|paragraph| paragraph.format().alignment())
        .collect();
    assert_eq!(
        formats,
        [litchi_rtf::Alignment::Center, litchi_rtf::Alignment::Left]
    );
    // The text is spliced and the alignment control written into the same
    // segment; the untouched paragraph keeps its bytes.
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain\qc One\par \pard\plain B\par}"
    );

    // An existing alignment control is replaced in place.
    let source = br"{\rtf1\pard\plain\qr A\par \pard\plain B\par}";
    let edited = replace_batch(
        source,
        &[(0, "One")],
        &[(0, litchi_rtf::Alignment::Justify)],
    )
    .unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1\pard\plain\qj One\par \pard\plain B\par}"
    );

    // The next paragraph inherits the edited one's `\qr`; a copy of it at
    // the next segment's start keeps it right aligned.
    let source = br"{\rtf1\pard\qr A\par B\par}";
    let edited =
        replace_batch(source, &[(0, "One")], &[(0, litchi_rtf::Alignment::Center)]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1\pard\qc One\par \qr B\par}"
    );
}

#[test]
fn text_and_alignment_keep_the_plain_text_guard() {
    // The splice cannot restore the second paragraph's default alignment:
    // an explicit `\ql` would make the right-to-left text physically left,
    // and a `\pard` replay would repeat a control the reader does not model.
    // The whole-body rewrite would drop the third paragraph's `\pard\plain`:
    // the set is refused.
    let source = br"{\rtf1\future42\rtlpar A\par B\par \pard\plain C\par}";
    let error = replace_batch(source, &[(0, "One")], &[(0, litchi_rtf::Alignment::Center)])
        .err()
        .unwrap();
    let litchi_rtf::edit::Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error:?}");
    };
    assert_eq!(
        refusal.kind(),
        litchi_rtf::edit::RefusalKind::UnsupportedContent
    );
}

#[test]
fn alignment_only_sets_splice_each_paragraph() {
    // Only the realigned paragraph's segment changes; the untouched
    // paragraphs keep `\nowidctlpar\hyphpar0` and every other byte.
    let source = br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain A\par \pard\plain B\par \pard\plain\nowidctlpar\hyphpar0 C\par}";
    let center = litchi_rtf::Alignment::Center;
    let edited = replace_batch(source, &[], &[(1, center)]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain A\par \pard\plain\qc B\par \pard\plain\nowidctlpar\hyphpar0 C\par}"
    );
    let edited = replace_batch(source, &[], &[(0, center)]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain\qc A\par \pard\plain B\par \pard\plain\nowidctlpar\hyphpar0 C\par}"
    );
    let edited = replace_batch(
        source,
        &[],
        &[(0, center), (2, litchi_rtf::Alignment::Right)],
    )
    .unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain\qc A\par \pard\plain B\par \pard\plain\qr\nowidctlpar\hyphpar0 C\par}"
    );
}

#[test]
fn text_and_alignment_on_different_paragraphs_splice_both() {
    let source = br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain A\par \pard\plain B\par \pard\plain\nowidctlpar\hyphpar0 C\par}";
    let edited =
        replace_batch(source, &[(0, "One")], &[(1, litchi_rtf::Alignment::Center)]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain One\par \pard\plain\qc B\par \pard\plain\nowidctlpar\hyphpar0 C\par}"
    );
}

fn alignments(package: &Package) -> Vec<litchi_rtf::Alignment> {
    package
        .body()
        .paragraphs()
        .map(|paragraph| paragraph.format().alignment())
        .collect()
}

fn realign(source: &[u8], position: usize, alignment: litchi_rtf::Alignment) -> Vec<u8> {
    let edited = replace_batch(source, &[], &[(position, alignment)])
        .unwrap_or_else(|error| panic!("realign paragraph {position}: {error:?}"));
    let original = Package::from_bytes(source).unwrap();
    let mut expected = alignments(&original);
    expected[position] = alignment;
    assert_eq!(alignments(&edited), expected);
    assert_eq!(paragraphs(&edited), paragraphs(&original));
    edited.to_bytes().unwrap()
}

#[test]
fn an_inherited_alignment_is_restored_on_the_next_paragraph() {
    use litchi_rtf::Alignment::Center;

    // One copy of the alignment in effect at the end of the edited
    // paragraph, at the next segment's start, restores every paragraph
    // that inherits it.
    assert_eq!(
        realign(br"{\rtf1\pard\qr A\par B\par C\par}", 0, Center),
        br"{\rtf1\pard\qc A\par \qr B\par C\par}"
    );

    // Without an alignment control the inheriting paragraphs are left
    // aligned by default; `\ql` keeps them so, and `\nowidctlpar` stays.
    let inherit = br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\pard\nowidctlpar A\par B\par C\par}";
    assert_eq!(
        realign(inherit, 0, Center),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\pard\qc\nowidctlpar A\par \ql B\par C\par}"
    );
    assert_eq!(
        realign(inherit, 1, Center),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\pard\nowidctlpar A\par \qc B\par \ql C\par}"
    );
    assert_eq!(
        realign(inherit, 2, Center),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\pard\nowidctlpar A\par B\par \qc C\par}"
    );

    // Cocoa ends paragraphs with `\<newline>`.
    let cocoa = b"{\\rtf1\\ansi\\ansicpg1252\\cocoartf2580\n{\\fonttbl\\f0\\fswiss\\fcharset0 Helvetica;}\n\\pard\\tx560\\pardirnatural\\partightenfactor0\n\n\\f0\\fs24 \\cf0 A\\\nB\\\nC}";
    assert_eq!(
        realign(cocoa, 1, Center),
        b"{\\rtf1\\ansi\\ansicpg1252\\cocoartf2580\n{\\fonttbl\\f0\\fswiss\\fcharset0 Helvetica;}\n\\pard\\tx560\\pardirnatural\\partightenfactor0\n\n\\f0\\fs24 \\cf0 A\\\n\\qc B\\\n\\ql C}"
    );
}

#[test]
fn producer_bodies_with_inherited_alignment_restore_it() {
    use litchi_rtf::Alignment::Center;

    // WordPad: one `\pard` opens the body and every paragraph inherits it.
    let wordpad = b"{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Times;}{\\f1 Verdana;}}\\viewkind4\\uc1\\pard\\f0\\fs24\\par\r\n\\b\\f1\\fs36 Title \\par\r\n\\fs28\\par\r\n\\b0\\f0\\fs24 Body\\par\r\n}";
    assert_eq!(
        realign(wordpad, 0, Center),
        b"{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Times;}{\\f1 Verdana;}}\\viewkind4\\uc1\\pard\\qc\\f0\\fs24\\par\r\n\\ql \\b\\f1\\fs36 Title \\par\r\n\\fs28\\par\r\n\\b0\\f0\\fs24 Body\\par\r\n}"
    );
    assert_eq!(
        realign(wordpad, 1, Center),
        b"{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Times;}{\\f1 Verdana;}}\\viewkind4\\uc1\\pard\\f0\\fs24\\par\r\n\\qc \\b\\f1\\fs36 Title \\par\r\n\\ql \\fs28\\par\r\n\\b0\\f0\\fs24 Body\\par\r\n}"
    );

    // Cocoa with an explicit `\ql\qnatural`: Apple readers apply the last
    // alignment control, so `\qnatural` goes on the target and the copy is
    // the source's pair.
    let cocoa = b"{\\rtf1\\ansi\\cocoartf949\n{\\fonttbl\\f0\\fswiss\\fcharset0 Helvetica;}\n\\pard\\tx560\\tx1120\\ql\\qnatural\\pardirnatural\n\n\\f0\\fs24 \\cf0 SIERRA CLUB\\\n\\\nFebruary 6, 2008\\\n}";
    assert_eq!(
        realign(cocoa, 0, Center),
        b"{\\rtf1\\ansi\\cocoartf949\n{\\fonttbl\\f0\\fswiss\\fcharset0 Helvetica;}\n\\pard\\tx560\\tx1120\\qc\\pardirnatural\n\n\\f0\\fs24 \\cf0 SIERRA CLUB\\\n\\ql\\qnatural \\\nFebruary 6, 2008\\\n}"
    );

    // Word: paragraphs that end inside a run group; the copy goes where the
    // next paragraph starts inside the group and again after the group
    // closes back to the root.
    let grouped = b"{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\pard\\plain \\qr \\li0\\widctlpar\\fs20 {\\fs18 FTS}{\\fs18 \r\n\\par Moderator: }{\\fs18 Mary}{\\fs18 \r\n\\par }{\\fs18 Page}\r\n\\par }";
    assert_eq!(
        realign(grouped, 0, Center),
        b"{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\pard\\plain \\qc \\li0\\widctlpar\\fs20 {\\fs18 FTS}{\\fs18 \r\n\\par \\qr Moderator: }\\qr {\\fs18 Mary}{\\fs18 \r\n\\par }{\\fs18 Page}\r\n\\par }"
    );

    // Word 97: several paragraphs inside one run group; the new control and
    // its restore are written inside that group, whose close ends both.
    let inner = b"{\\rtf1\\ansi{\\fonttbl{\\f2 Arial;}}\\pard\\plain \\nowidctlpar\\f6\\fs20 {\\f2\\fs24 \r\nTitle\r\n\\par \r\n\\par \\tab (a) Body\r\n\\par }}";
    assert_eq!(
        realign(inner, 1, Center),
        b"{\\rtf1\\ansi{\\fonttbl{\\f2 Arial;}}\\pard\\plain \\nowidctlpar\\f6\\fs20 {\\f2\\fs24 \r\nTitle\r\n\\par \r\n\\qc \\par \\ql \\tab (a) Body\r\n\\par }}"
    );

    // A body wrapped in a section group: the paragraph's own `\\pard` run
    // sits at that group's depth.
    let wrapped = b"{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\n{\\sectd\n\\pard\\plain\\fs80\\b\\tqc\\tx4680\n\\tab Unit\\par\n\\pard\\plain\\fs40\\b\n\\tab Lookup\\par\n\\pard\\plain\\fs24 Body\\par\n}}";
    assert_eq!(
        realign(wrapped, 1, Center),
        b"{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\n{\\sectd\n\\pard\\plain\\fs80\\b\\tqc\\tx4680\n\\tab Unit\\par\n\\pard\\plain\\qc\\fs40\\b\n\\tab Lookup\\par\n\\pard\\plain\\fs24 Body\\par\n}}"
    );

    // Word 97: a paragraph whose segment starts inside the previous
    // paragraph's run group; its own `\\pard` follows the group's close.
    let after_group = b"{\\rtf1\\ansi{\\fonttbl{\\f3 Symbol;}}\\pard\\plain \\s1\\keepn {\\b Technology\r\n\\par {\\pntext\\pard\\plain\\f3 \\'b7\\tab}}\\pard\\plain \\fi-360\\li360 Item\\par }";
    assert_eq!(
        realign(after_group, 1, Center),
        b"{\\rtf1\\ansi{\\fonttbl{\\f3 Symbol;}}\\pard\\plain \\s1\\keepn {\\b Technology\r\n\\par {\\pntext\\pard\\plain\\f3 \\'b7\\tab}}\\pard\\plain\\qc \\fi-360\\li360 Item\\par }"
    );

    // Word: paragraphs that end with their run group's close.
    let closed = b"{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\pard\\plain \\ql \\li0\\nowidctlpar\\fs24 {\\f1\\fs50 Technical Guide\r\n\\par }{\\f1\\fs42 April 2002}{\\f1\\fs20 \r\n\\par }{\\b\\f1 Table\r\n\\par }}";
    assert_eq!(
        realign(closed, 1, Center),
        b"{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\pard\\plain \\ql \\li0\\nowidctlpar\\fs24 {\\f1\\fs50 Technical Guide\r\n\\par }\\qc {\\f1\\fs42 April 2002}{\\f1\\fs20 \r\n\\par }\\ql {\\b\\f1 Table\r\n\\par }}"
    );
}

#[test]
fn inheritors_without_a_provable_default_get_a_pard_replay() {
    use litchi_rtf::Alignment::{Center, Right};

    // A right-to-left paragraph without an alignment control starts at the
    // right; an explicit `\ql` would make it physically left, so a `\pard`
    // and the controls since the last one restore it.
    assert_eq!(
        realign(br"{\rtf1\pard\rtlpar A\par B\par}", 0, Center),
        br"{\rtf1\pard\qc\rtlpar A\par \pard\rtlpar B\par}"
    );
    // With an alignment control in effect, its copy is exact.
    assert_eq!(
        realign(br"{\rtf1\pard\rtlpar\qr A\par B\par}", 0, Center),
        br"{\rtf1\pard\rtlpar\qc A\par \qr B\par}"
    );
    // `\ql` would override the style's centring of the inheriting
    // paragraph.
    assert_eq!(
        realign(
            br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\qc Centered;}}\pard\s1 A\par B\par}",
            0,
            Right
        ),
        br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\qc Centered;}}\pard\s1\qr A\par \pard\s1 B\par}"
    );
    // Word applies `\defpap` after a `\pard`; `\ql` would override it.
    assert_eq!(
        realign(
            br"{\rtf1{\*\defpap \qc }\pard A\par B\par C\par}",
            0,
            Center
        ),
        br"{\rtf1{\*\defpap \qc }\pard\qc A\par \pard B\par C\par}"
    );
    // A `\defpap` alignment that equals the default keeps `\ql`.
    assert_eq!(
        realign(br"{\rtf1{\*\defpap \ql }\pard A\par B\par}", 0, Center),
        br"{\rtf1{\*\defpap \ql }\pard\qc A\par \ql B\par}"
    );
}

#[test]
fn inherited_state_set_before_a_body_without_pard_is_replayed_or_refused() {
    // Without a `\pard` the `\rtlpar` before the first text is every
    // paragraph's state, and the replay writes it again.
    assert_eq!(
        realign(
            br"{\rtf1\rtlpar A\par B\par}",
            0,
            litchi_rtf::Alignment::Center
        ),
        br"{\rtf1\rtlpar \qc A\par \pard\rtlpar B\par}"
    );
    // A control the reader does not model there is not provable state.
    let source = br"{\rtf1\future42\rtlpar A\par B\par}";
    let error = replace_batch(source, &[], &[(0, litchi_rtf::Alignment::Center)])
        .err()
        .unwrap();
    let litchi_rtf::edit::Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error:?}");
    };
    assert_eq!(
        refusal.kind(),
        litchi_rtf::edit::RefusalKind::UnsupportedContent
    );
}

#[test]
fn the_alignment_control_follows_a_section_break_before_the_text() {
    use litchi_rtf::Alignment::Center;

    // LibreOffice resets paragraph properties at `\sect`.
    assert_eq!(
        realign(br"{\rtf1\pard A\par\sect B\par C\par}", 1, Center),
        br"{\rtf1\pard A\par\sect\qc B\par \ql C\par}"
    );
    assert_eq!(
        realign(
            br"{\rtf1\pard A\par\sect\sectd\pard\qr B\par C\par}",
            1,
            Center
        ),
        br"{\rtf1\pard A\par\sect\sectd\pard\qc B\par \qr C\par}"
    );
}

#[test]
fn cocoa_natural_alignment_is_an_alignment_control() {
    use litchi_rtf::Alignment::Center;

    // Apple readers apply the last alignment control: the target's
    // `\qnatural` is replaced, and the restore copies it after `\ql`.
    let cocoa = b"{\\rtf1\\ansi\\cocoartf949\n\\pard\\tx560\\pardirnatural\\qnatural\n\n\\f0\\fs24 \\cf0 A\\\nB\\\nC}";
    assert_eq!(
        realign(cocoa, 0, Center),
        b"{\\rtf1\\ansi\\cocoartf949\n\\pard\\tx560\\pardirnatural\\qc\n\n\\f0\\fs24 \\cf0 A\\\n\\ql\\qnatural B\\\nC}"
    );
    assert_eq!(
        realign(cocoa, 1, Center),
        b"{\\rtf1\\ansi\\cocoartf949\n\\pard\\tx560\\pardirnatural\\qnatural\n\n\\f0\\fs24 \\cf0 A\\\n\\qc B\\\n\\ql\\qnatural C}"
    );
}

#[test]
fn a_paragraph_inside_nested_paragraph_groups_is_realigned_there() {
    // The target's own `\ql` sits in the innermost group with a `\pard`.
    let nested = br"{\rtf1\pard\plain \ql \li0\f2 {\pard\plain \ql \li0{\pard\plain \ql \li0 Title\par \pard\plain \ql \li0 Body\par }}}";
    assert_eq!(
        realign(nested, 0, litchi_rtf::Alignment::Center),
        br"{\rtf1\pard\plain \ql \li0\f2 {\pard\plain \ql \li0{\pard\plain \qc \li0 Title\par \pard\plain \ql \li0 Body\par }}}"
    );
}

#[test]
fn paragraph_resets_inside_destinations_are_not_the_paragraphs_own() {
    // The header's `\pard` and `\par` belong to the header story.
    let source =
        br"{\rtf1\pard\nowidctlpar\li720{\f0 {\header\pard\nowidctlpar\fs20 Head\par}A}\par B\par}";
    assert_eq!(
        realign(source, 0, litchi_rtf::Alignment::Center),
        br"{\rtf1\pard\qc\nowidctlpar\li720{\f0 {\header\pard\nowidctlpar\fs20 Head\par}A}\par \ql B\par}"
    );
}

#[test]
fn a_field_before_the_first_text_keeps_the_controls_before_it() {
    // The field result is the paragraph's first text; the new control goes
    // before the field, after the body's first controls.
    let source = br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\nowidctlpar\hyphpar0{\field{\*\fldinst PAGE}{\fldrslt 1}} A\par B\par C\par}";
    assert_eq!(
        realign(source, 0, litchi_rtf::Alignment::Center),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\nowidctlpar\hyphpar0\qc{\field{\*\fldinst PAGE}{\fldrslt 1}} A\par \ql B\par C\par}"
    );
}
