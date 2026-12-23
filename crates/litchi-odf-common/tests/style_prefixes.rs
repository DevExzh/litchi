//! Style projections must preserve source offsets and namespace scope.
use litchi_odf_common::{
    drawing::style::StyleTags,
    namespace::{FONS, STYLENS},
};

#[test]
fn only_the_definition_that_uses_an_alternate_binding_needs_a_guard() {
    let source = format!(
        r#"<root xmlns:s="{STYLENS}" xmlns:f="{FONS}" xmlns:alt="{FONS}">
<s:style s:name="A"><s:text-properties alt:font-weight="normal"/></s:style>
<s:style s:name="B" xmlns:alt="urn:other"><s:text-properties alt:font-weight="extension"/></s:style>
<s:style s:name="C"><s:text-properties xmlns:f="urn:other" f:font-weight="extension"/></s:style></root>"#
    );
    let tags = StyleTags::read(&source, ["s", "draw", "f", "presentation"]);
    let starts = source
        .match_indices("<s:style ")
        .map(|(at, _)| at)
        .collect::<Vec<_>>();
    assert!(tags.check(starts[0], starts[1]).is_err());
    assert!(tags.check(starts[1], starts[2]).is_ok());
    assert!(tags.check(starts[2], source.len()).is_err());
    let tag = tags
        .get(source.find("<s:text-properties").unwrap())
        .unwrap();
    assert_eq!(tag, r#"<s:text-properties f:font-weight="normal"/>"#);
}
