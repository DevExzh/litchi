//! Empty model queries explain the top-level scope without changing the JSON.
use super::{arg, expect, fixture};

#[test]
fn empty_model_queries_explain_group_scope() {
    let deck = fixture("ooxml/pptx/shapes.pptx");
    for selector in ["model3d", "3dmodel", "glb", "model"] {
        let output = expect(0, ["query", arg(&deck), selector, "--json"]);
        assert_eq!(output.json()["matches"], 0);
        assert!(output.stderr.contains("group"), "{}", output.stderr);
    }
}
