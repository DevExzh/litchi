use super::{arg, expect};

#[test]
fn a_review_that_leaves_changes_is_partial() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("review.rtf");
    let source = r"{\rtf1\ansi\pard A{\revised new}\par\trowd\clins\clinsauth1\cellx900\pard\intbl c\cell\row\pard\par}";
    for (action, result) in [("accept", "accepted"), ("reject", "rejected")] {
        std::fs::write(&file, source).unwrap();
        let prop = format!("action={action}");
        let review = |code| expect(code, ["set", arg(&file), "/revision", "--prop", &prop]);
        let output = review(9);
        assert!(
            output.stdout.contains(&format!(
                "partial (some changes stay tracked, other changes {result})"
            )),
            "{}",
            output.stdout
        );
        assert_eq!(output.stderr.matches("1 in table formatting").count(), 1);
        // Nothing else is left to review here.
        let output = review(3);
        assert!(
            output.stderr.contains("suggestion: 1 tracked change stays"),
            "{}",
            output.stderr
        );
    }
}
