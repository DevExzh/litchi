use super::{arg, expect, fixture};

#[test]
fn partial_review_distinguishes_pending_changes_from_skipped_properties() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("review.docx");
    let source =
        fixture("libreoffice-core/sw/qa/extras/ooxmlexport/data/tdf157011_ins_del_empty_cols.docx");
    for (action, result) in [("accept", "accepted"), ("reject", "rejected")] {
        std::fs::copy(&source, &file).unwrap();
        let output = expect(
            9,
            [
                "set",
                arg(&file),
                "/revision",
                "--prop",
                &format!("revision.AcTiOn={action}"),
                "--prop",
                "nAtivePath=bad",
                "--unsupported",
                "warn",
            ],
        );
        assert!(
            output.stdout.contains(&format!(
                "partial (pending at 27 locations, other changes {result}) (skipped: nAtivePath)"
            )),
            "{}",
            output.stdout
        );
        assert!(output.stderr.contains("Left document /revision["));
        assert_eq!(
            output.stderr.matches("property: revision.AcTiOn").count(),
            27
        );
    }
}

#[test]
fn a_filtered_review_reports_the_conflicting_box_and_other_matches() {
    let dir = tempfile::tempdir().unwrap();
    let story = |text: &str| {
        format!(
            r#"<w:txbxContent><w:p><w:ins w:id="9" w:author="Ada"><w:r><w:t>{text}</w:t></w:r></w:ins></w:p></w:txbxContent>"#
        )
    };
    let body = format!(
        r#"<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx>{}</wps:txbx></wps:wsp></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>{}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r><w:ins w:id="2" w:author="Ada"><w:r><w:t>other</w:t></w:r></w:ins></w:p>"#,
        story("A"),
        story("B")
    );
    let file = super::markdown_docx(dir.path(), &body, "png", &[]);
    let output = expect(
        9,
        [
            "set",
            arg(&file),
            "/revision[@author=Ada]",
            "--prop",
            "action=reject",
        ],
    );
    assert!(
        output
            .stdout
            .contains("partial (pending at 1 location, other changes rejected)"),
        "{}",
        output.stdout
    );
    assert!(output.stderr.contains("text box 1"));
}
