use super::*;

#[test]
fn missing_and_unreferenced_relationships_use_the_smallest_id() {
    let xml = std::str::from_utf8(LOCAL_SNAPSHOT_EFFECTS_EXTENSION)
        .unwrap()
        .replace(r#"r:embed="rIdSnapshot""#, r#"r:embed="zzz" r:link="aaa""#);
    let name = PackURI::new("/webextensions/webextension1.xml").unwrap();
    for _ in 0..24 {
        let mut package = local_fixture_package(LOCAL_VISIBLE_TASK_PANES, xml.as_bytes());
        let error = load(&package, &Limits::standard()).unwrap_err();
        assert!(
            error.to_string().contains("missing relationship 'aaa'"),
            "{error}"
        );
        for id in ["yyy", "bbb"] {
            package
                .get_part_mut(&name)
                .unwrap()
                .rels_mut()
                .add_relationship(
                    IMAGE_RELATIONSHIP_TYPE.into(),
                    "https://example.org/a.png".into(),
                    id.into(),
                    true,
                );
        }
        let error = load(&package, &Limits::standard()).unwrap_err();
        assert!(
            error
                .to_string()
                .contains("unreferenced relationship 'bbb'"),
            "{error}"
        );
    }
}
