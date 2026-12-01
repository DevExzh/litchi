//! Paragraph-layout sets on producer bodies splice the target paragraph's
//! own controls and restore what later paragraphs inherited; untouched
//! paragraphs keep their bytes and properties.

use litchi_core::Position;
use litchi_rtf::Package;
use litchi_rtf::edit::{Error, ParagraphLayoutPatch, ParagraphLayoutUpdate, RefusalKind};

fn formats(package: &Package) -> Vec<String> {
    package
        .body()
        .paragraphs()
        .map(|paragraph| format!("{:?}", paragraph.format()))
        .collect()
}

fn texts(package: &Package) -> Vec<String> {
    package
        .body()
        .paragraphs()
        .map(|paragraph| paragraph.to_text())
        .collect()
}

fn try_relayout(
    source: &[u8],
    position: usize,
    patch: ParagraphLayoutPatch,
) -> Result<Package, Error> {
    let package = Package::from_bytes(source).unwrap();
    let mut edit = package.edit();
    edit.patch_body_paragraph_layouts(&[ParagraphLayoutUpdate::new(
        Position::new(position),
        patch,
    )])?;
    Ok(edit.commit()?.into_package())
}

/// Relayout one paragraph; every other paragraph must read back unchanged
/// and the reopened bytes must match.
fn relayout(source: &[u8], position: usize, patch: ParagraphLayoutPatch) -> Vec<u8> {
    let edited = try_relayout(source, position, patch)
        .unwrap_or_else(|error| panic!("relayout paragraph {position}: {error:?}"));
    let original = Package::from_bytes(source).unwrap();
    let bytes = edited.to_bytes().unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(texts(&reopened), texts(&original));
    for (index, (before, after)) in formats(&original)
        .iter()
        .zip(formats(&reopened))
        .enumerate()
    {
        if index != position {
            assert_eq!(*before, after, "untouched paragraph {index}");
        }
    }
    bytes
}

fn refusal(result: Result<Package, Error>) -> RefusalKind {
    match result {
        Ok(package) => panic!(
            "expected a refusal, got {}",
            String::from_utf8_lossy(&package.to_bytes().unwrap())
        ),
        Err(Error::Refused(refusal)) => refusal.kind(),
        Err(error) => panic!("expected a refusal, got {error:?}"),
    }
}

#[test]
fn word_paragraphs_take_the_new_control_in_their_own_segment() {
    // Word writes `\pard\plain` and the full property run before every
    // paragraph; the untouched paragraph keeps `\nowidctlpar\hyphpar0`.
    let word = br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain \ql \li0\ri0\sa160\widctlpar\rin0\lin0 \f0\fs24 A\par \pard\plain \ql \li0\ri0\nowidctlpar\hyphpar0\rin0\lin0 \f0\fs24 B\par}";
    assert_eq!(
        relayout(word, 1, ParagraphLayoutPatch::new().with_space_before(240)),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain \ql \li0\ri0\sa160\widctlpar\rin0\lin0 \f0\fs24 A\par \pard\plain\sb240 \ql \li0\ri0\nowidctlpar\hyphpar0\rin0\lin0 \f0\fs24 B\par}"
    );
    // The logical indent in effect is written with the physical one.
    assert_eq!(
        relayout(word, 0, ParagraphLayoutPatch::new().with_left_indent(720)),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain \ql \li720\lin720\ri0\sa160\widctlpar\rin0 \f0\fs24 A\par \pard\plain \ql \li0\ri0\nowidctlpar\hyphpar0\rin0\lin0 \f0\fs24 B\par}"
    );
    assert_eq!(
        relayout(
            word,
            0,
            ParagraphLayoutPatch::new()
                .with_first_line_indent(-360)
                .with_right_indent(144)
        ),
        br"{\rtf1{\fonttbl{\f0 Arial;}}\pard\plain \ql \li0\ri144\rin144\fi-360\sa160\widctlpar\lin0 \f0\fs24 A\par \pard\plain \ql \li0\ri0\nowidctlpar\hyphpar0\rin0\lin0 \f0\fs24 B\par}"
    );
    // A `\pard\plain` with no delimiter space before the next control.
    let per_paragraph = b"{\\rtf1{\\fonttbl{\\f0 Arial;}{\\f6 Courier;}}\\pard\\plain\\ltrpar{\\f0\\fs24\\b A}\n\\par\\pard\\plain\\ltrpar{\\f6\\fs24 \n\\par}\\pard\\plain\\ltrpar{\\f0\\fs24 B}\n\\par}";
    assert_eq!(
        relayout(per_paragraph, 2, ParagraphLayoutPatch::new().with_left_indent(720)),
        b"{\\rtf1{\\fonttbl{\\f0 Arial;}{\\f6 Courier;}}\\pard\\plain\\ltrpar{\\f0\\fs24\\b A}\n\\par\\pard\\plain\\ltrpar{\\f6\\fs24 \n\\par}\\pard\\plain\\li720\\ltrpar{\\f0\\fs24 B}\n\\par}"
    );
}

#[test]
fn inherited_layout_is_restored_on_the_next_paragraph() {
    // WordPad: one `\pard` opens the body and every paragraph inherits it.
    let wordpad = br"{\rtf1\ansi\deff0{\fonttbl{\f0 Times;}}\viewkind4\uc1\pard\sb120\f0\fs24 A\par B\par C\par}";
    assert_eq!(
        relayout(wordpad, 1, ParagraphLayoutPatch::new().with_space_before(240)),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Times;}}\viewkind4\uc1\pard\sb120\f0\fs24 A\par \sb240 B\par \sb120 C\par}"
    );
    assert_eq!(
        relayout(wordpad, 0, ParagraphLayoutPatch::new().with_left_indent(720)),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Times;}}\viewkind4\uc1\pard\li720\sb120\f0\fs24 A\par \li0 B\par C\par}"
    );
    // Only a `\pard` switches keep-together off: the next paragraph gets a
    // `\pard` and the controls since the last one.
    assert_eq!(
        relayout(wordpad, 0, ParagraphLayoutPatch::new().with_keep_together(true)),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Times;}}\viewkind4\uc1\pard\keep\sb120\f0\fs24 A\par \pard\sb120\f0\fs24 B\par C\par}"
    );
    // Switching it off on the paragraph that set it keeps it on the
    // paragraph after, which inherited it.
    assert_eq!(
        relayout(
            br"{\rtf1\pard\keep A\par B\par}",
            0,
            ParagraphLayoutPatch::new().with_keep_together(false)
        ),
        br"{\rtf1\pard A\par \keep B\par}"
    );
    // Word: paragraphs that end inside run groups after one `\pard`; the
    // restore goes where the next paragraph's group opens.
    let groups = b"{\\rtf1{\\fonttbl{\\f0 Arial;}}\\pard\\plain \r\n\\qc \\li0\\ri0\\nowidctlpar\\rin0\\lin0 \\fs24 {\\b A\r\n\\par }{\\b\\i B\r\n\\par }{\\fs22 \r\n\\par }\\pard \\ql \\fi-1440\\li1440\\sa240\\nowidctlpar\\rin0\\lin1440 {\\fs22 \\tab 1. C\r\n\\par \\tab 2. D\r\n\\par }}";
    assert_eq!(
        relayout(groups, 1, ParagraphLayoutPatch::new().with_space_before(240)),
        b"{\\rtf1{\\fonttbl{\\f0 Arial;}}\\pard\\plain \r\n\\qc \\li0\\ri0\\nowidctlpar\\rin0\\lin0 \\fs24 {\\b A\r\n\\par }\\sb240 {\\b\\i B\r\n\\par }\\sb0 {\\fs22 \r\n\\par }\\pard \\ql \\fi-1440\\li1440\\sa240\\nowidctlpar\\rin0\\lin1440 {\\fs22 \\tab 1. C\r\n\\par \\tab 2. D\r\n\\par }}"
    );
    // Two paragraphs in one group: the restore goes inside the group.
    assert_eq!(
        relayout(groups, 3, ParagraphLayoutPatch::new().with_left_indent(720)),
        b"{\\rtf1{\\fonttbl{\\f0 Arial;}}\\pard\\plain \r\n\\qc \\li0\\ri0\\nowidctlpar\\rin0\\lin0 \\fs24 {\\b A\r\n\\par }{\\b\\i B\r\n\\par }{\\fs22 \r\n\\par }\\pard \\ql \\fi-1440\\li720\\lin720\\sa240\\nowidctlpar\\rin0 {\\fs22 \\tab 1. C\r\n\\par \\li1440\\lin1440 \\tab 2. D\r\n\\par }}"
    );
}

#[test]
fn a_paragraph_inside_nested_paragraph_groups_takes_the_innermost_control() {
    // Word 97 wraps paragraphs in groups that open with their own `\pard`.
    let nested = br"{\rtf1\pard\plain \ql \li0\f2 {\pard\plain \ql \li0{\pard\plain \ql \li0 Title\par \pard\plain \ql \li0 Body\par }}}";
    assert_eq!(
        relayout(nested, 0, ParagraphLayoutPatch::new().with_left_indent(720)),
        br"{\rtf1\pard\plain \ql \li0\f2 {\pard\plain \ql \li0{\pard\plain \ql \li720 Title\par \pard\plain \ql \li0 Body\par }}}"
    );
}

#[test]
fn layout_the_splice_cannot_prove_is_refused() {
    // `\sbauto1` makes Word ignore `\sb`.
    assert_eq!(
        refusal(try_relayout(
            br"{\rtf1\pard\sbauto1\sb100 A\par B\par}",
            0,
            ParagraphLayoutPatch::new().with_space_before(240)
        )),
        RefusalKind::UnsupportedContent
    );
    // Character-unit indents override twips indents.
    assert_eq!(
        refusal(try_relayout(
            br"{\rtf1\pard\culi200 A\par}",
            0,
            ParagraphLayoutPatch::new().with_left_indent(720)
        )),
        RefusalKind::UnsupportedContent
    );
    // Right-to-left text reads `\lin` as the right side.
    assert_eq!(
        refusal(try_relayout(
            br"{\rtf1\pard\rtlpar\li0\lin0 A\par \pard B\par}",
            0,
            ParagraphLayoutPatch::new().with_left_indent(720)
        )),
        RefusalKind::UnsupportedContent
    );
    // The state the next paragraph inherits was set before the first text
    // of a body without `\pard` by a control the reader does not model, so
    // a `\pard` replay is not provable; the body is not plain text, so it is
    // not rewritten either.
    assert_eq!(
        refusal(try_relayout(
            br"{\rtf1\future42\keepn A\par {\b B}\par}",
            0,
            ParagraphLayoutPatch::new().with_keep_together(true)
        )),
        RefusalKind::UnsupportedContent
    );
}

#[test]
fn a_paragraph_whose_text_starts_inside_a_closing_group_gets_the_control_before_its_text() {
    // LibreOffice applies paragraph controls only before the paragraph's
    // text; Word and the reader take the state at the paragraph's `\par`,
    // which here follows the group's close. Both get the new control.
    let source =
        b"{\\rtf1\\pard\\plain \\qc \\li0 {\\b A\r\n\\par B one}{\\b two\r\n\\par C\r\n\\par }}";
    assert_eq!(
        relayout(source, 1, ParagraphLayoutPatch::new().with_space_before(240)),
        b"{\\rtf1\\pard\\plain \\qc \\li0 {\\b A\r\n\\par \\sb240 B one}\\sb240 {\\b two\r\n\\par \\sb0 C\r\n\\par }}"
    );
}

#[test]
fn bodies_without_pard_replay_the_controls_before_their_first_text() {
    // Without a `\pard` the root-level controls between the header and the
    // first text are every paragraph's state; the `\pard` replay that
    // restores keep-with-next on the next paragraph writes them again.
    let header = r"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}";
    let keep_next = ParagraphLayoutPatch::new().with_keep_with_next(true);
    for (body, expected) in [
        (
            r"\nowidctlpar\hyphpar0 A\par B\par C\par}",
            r"\nowidctlpar\hyphpar0 \keepn A\par \pard\nowidctlpar\hyphpar0 B\par C\par}",
        ),
        (
            r"\li720\nowidctlpar A\par B\par C\par}",
            r"\li720\nowidctlpar \keepn A\par \pard\li720\nowidctlpar B\par C\par}",
        ),
        (
            r"\rtlpar\nowidctlpar A\par B\par C\par}",
            r"\rtlpar\nowidctlpar \keepn A\par \pard\rtlpar\nowidctlpar B\par C\par}",
        ),
    ] {
        let source = format!("{header}{body}");
        assert_eq!(
            String::from_utf8(relayout(source.as_bytes(), 0, keep_next)).unwrap(),
            format!("{header}{expected}")
        );
    }
    // Document-level controls stay out of the replay.
    assert_eq!(
        relayout(br"{\rtf1\ansi One\par Two}", 0, keep_next),
        br"{\rtf1\ansi \keepn One\par \pard Two}"
    );
    // Keep-with-next that the second paragraph inherits from the body's
    // first controls has no control of its own to remove; the whole-body
    // rewrite would reset the controls before the first text: refused.
    let inherited = format!(
        "{header}{}",
        r"\nowidctlpar\hyphpar0\keepn A\par B\par C\par}"
    );
    assert_eq!(
        refusal(try_relayout(
            inherited.as_bytes(),
            1,
            ParagraphLayoutPatch::new().with_keep_with_next(false)
        )),
        RefusalKind::UnsupportedContent
    );
}

#[test]
fn a_pard_replay_leaves_document_level_controls_out() {
    // `\deftab` is document state a `\pard` does not reset; replaying it in
    // the body would not parse.
    let source =
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\uc1\pard\plain\deftab360 \f0\fs20 A\par B\par}";
    assert_eq!(
        relayout(
            source,
            0,
            ParagraphLayoutPatch::new().with_keep_with_next(true)
        ),
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\uc1\pard\plain\keepn\deftab360 \f0\fs20 A\par \pard\plain\f0\fs20 B\par}"
    );
}

#[test]
fn a_root_group_before_the_first_text_keeps_the_controls_around_it() {
    // A bookmark, an ignorable destination or a field between the body's
    // first controls and its text is not a header table: the controls on
    // both sides stay paragraph state, the replay repeats them, and the new
    // control goes before the group, where LibreOffice still reads it.
    let header = r"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}";
    let keep_next = ParagraphLayoutPatch::new().with_keep_with_next(true);
    for (body, expected) in [
        (
            r"\nowidctlpar\hyphpar0{\*\future42 y}A\par B\par C\par}",
            r"\nowidctlpar\hyphpar0\keepn{\*\future42 y}A\par \pard\nowidctlpar\hyphpar0 B\par C\par}",
        ),
        (
            r"\nowidctlpar\hyphpar0{\*\bkmkstart x}A{\*\bkmkend x}\par B\par C\par}",
            r"\nowidctlpar\hyphpar0\keepn{\*\bkmkstart x}A{\*\bkmkend x}\par \pard\nowidctlpar\hyphpar0 B\par C\par}",
        ),
        (
            r"\nowidctlpar{\*\bkmkstart x}\hyphpar0 A{\*\bkmkend x}\par B\par C\par}",
            r"\nowidctlpar\keepn{\*\bkmkstart x}\hyphpar0 A{\*\bkmkend x}\par \pard\nowidctlpar\hyphpar0 B\par C\par}",
        ),
        // A bookmark-only lead.
        (
            r"{\*\bkmkstart x}A{\*\bkmkend x}\par B\par C\par}",
            r"\keepn{\*\bkmkstart x}A{\*\bkmkend x}\par \pard B\par C\par}",
        ),
    ] {
        let source = format!("{header}{body}");
        assert_eq!(
            String::from_utf8(relayout(source.as_bytes(), 0, keep_next)).unwrap(),
            format!("{header}{expected}")
        );
    }
    // The first paragraph's own control after a bookmark is its own: it
    // goes, and the next paragraph, which inherited it, gets a copy.
    let own = format!(
        "{header}{}",
        r"\nowidctlpar{\*\bkmkstart x}\keepn A{\*\bkmkend x}\par B\par C\par}"
    );
    assert_eq!(
        String::from_utf8(relayout(
            own.as_bytes(),
            0,
            ParagraphLayoutPatch::new().with_keep_with_next(false)
        ))
        .unwrap(),
        format!(
            "{header}{}",
            r"\nowidctlpar{\*\bkmkstart x}A{\*\bkmkend x}\par \keepn B\par C\par}"
        )
    );
}

#[test]
fn header_tables_after_the_first_controls_keep_them_in_the_replay() {
    // RTF allows document properties among the header tables; in a body
    // without `\pard` the paragraph controls before or between them are
    // every paragraph's state, and the replay repeats them.
    let keep_next = ParagraphLayoutPatch::new().with_keep_with_next(true);
    let text = r"A\par B\par C\par}";
    let fonts = r"{\fonttbl{\f0 Arial;}}";
    for (lead, tables) in [
        (r"\nowidctlpar\hyphpar0", r"{\info{\title x}}"),
        (
            r"\nowidctlpar\hyphpar0",
            r"{\colortbl;\red255\green0\blue0;}",
        ),
        (r"\nowidctlpar\hyphpar0", r"{\stylesheet{\s0 Normal;}}"),
        (r"\nowidctlpar\hyphpar0", r"{\*\defpap \ql}"),
    ] {
        let source = format!(r"{{\rtf1\ansi\deff0{fonts}{lead}{tables}{text}");
        let expected = format!(
            r"{{\rtf1\ansi\deff0{fonts}{lead}{tables}\keepn A\par \pard{lead} B\par C\par}}"
        );
        assert_eq!(
            String::from_utf8(relayout(source.as_bytes(), 0, keep_next)).unwrap(),
            expected
        );
    }
    // Before the font table, after `\deff0`.
    let source = format!(r"{{\rtf1\ansi\deff0\nowidctlpar\hyphpar0{fonts}{text}");
    assert_eq!(
        String::from_utf8(relayout(source.as_bytes(), 0, keep_next)).unwrap(),
        format!(
            r"{{\rtf1\ansi\deff0\nowidctlpar\hyphpar0{fonts}\keepn A\par \pard\nowidctlpar\hyphpar0 B\par C\par}}"
        )
    );
    // Between two header tables.
    let source = format!(
        r"{{\rtf1\ansi\deff0{fonts}\nowidctlpar{{\colortbl;\red255\green0\blue0;}}\hyphpar0{{\stylesheet{{\s0 Normal;}}}}{text}"
    );
    assert_eq!(
        String::from_utf8(relayout(source.as_bytes(), 0, keep_next)).unwrap(),
        format!(
            r"{{\rtf1\ansi\deff0{fonts}\nowidctlpar{{\colortbl;\red255\green0\blue0;}}\hyphpar0{{\stylesheet{{\s0 Normal;}}}}\keepn A\par \pard\nowidctlpar\hyphpar0 B\par C\par}}"
        )
    );
    // Document and section formatting there is not paragraph state and is
    // never replayed.
    let source = format!(
        r"{{\rtf1\ansi\deff0{fonts}\paperw12240\margl1440\ftnbj\viewkind4\nowidctlpar{{\*\generator x;}}\fet0\formshade {text}"
    );
    assert_eq!(
        String::from_utf8(relayout(source.as_bytes(), 0, keep_next)).unwrap(),
        format!(
            r"{{\rtf1\ansi\deff0{fonts}\paperw12240\margl1440\ftnbj\viewkind4\nowidctlpar{{\*\generator x;}}\fet0\formshade \keepn A\par \pard\nowidctlpar B\par C\par}}"
        )
    );
}
