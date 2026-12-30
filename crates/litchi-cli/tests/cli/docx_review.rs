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
