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
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\qc \plain One\par \pard\plain B\par}"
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

    // A paragraph whose alignment the next one inherits cannot be spliced
    // alone; the plain body is rewritten instead and keeps the next
    // paragraph's alignment.
    let source = br"{\rtf1\pard\qr A\par B\par}";
    let edited =
        replace_batch(source, &[(0, "One")], &[(0, litchi_rtf::Alignment::Center)]).unwrap();
    let formats: Vec<_> = edited
        .body()
        .paragraphs()
        .map(|paragraph| paragraph.format().alignment())
        .collect();
    assert_eq!(
        formats,
        [litchi_rtf::Alignment::Center, litchi_rtf::Alignment::Right]
    );
    assert_eq!(paragraphs(&edited), ["One", "B"]);
}

#[test]
fn text_and_alignment_keep_the_plain_text_guard() {
    // The splice cannot realign the first paragraph alone (the second
    // inherits its alignment), and the whole-body rewrite would drop the
    // third paragraph's `\pard\plain`: the set is refused.
    let source = br"{\rtf1\pard\plain\qr A\par B\par \pard\plain C\par}";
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
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain A\par \pard\qc \plain B\par \pard\plain\nowidctlpar\hyphpar0 C\par}"
    );
    let edited = replace_batch(source, &[], &[(0, center)]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\qc \plain A\par \pard\plain B\par \pard\plain\nowidctlpar\hyphpar0 C\par}"
    );
    let edited = replace_batch(
        source,
        &[],
        &[(0, center), (2, litchi_rtf::Alignment::Right)],
    )
    .unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\qc \plain A\par \pard\plain B\par \pard\qr \plain\nowidctlpar\hyphpar0 C\par}"
    );
}

#[test]
fn text_and_alignment_on_different_paragraphs_splice_both() {
    let source = br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain A\par \pard\plain B\par \pard\plain\nowidctlpar\hyphpar0 C\par}";
    let edited =
        replace_batch(source, &[(0, "One")], &[(1, litchi_rtf::Alignment::Center)]).unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain One\par \pard\qc \plain B\par \pard\plain\nowidctlpar\hyphpar0 C\par}"
    );
}

#[test]
fn an_inherited_alignment_falls_back_to_the_layout_rewrite() {
    // The second paragraph inherits the first one's `\qr`, so the first
    // cannot be realigned alone; the layout rewrite keeps the second right
    // aligned.
    let source = br"{\rtf1\pard\qr A\par B\par}";
    let edited = replace_batch(source, &[], &[(0, litchi_rtf::Alignment::Center)]).unwrap();
    let formats: Vec<_> = edited
        .body()
        .paragraphs()
        .map(|paragraph| paragraph.format().alignment())
        .collect();
    assert_eq!(
        formats,
        [litchi_rtf::Alignment::Center, litchi_rtf::Alignment::Right]
    );
    assert_eq!(paragraphs(&edited), ["A", "B"]);
}
