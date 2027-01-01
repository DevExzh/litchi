use super::{
    metadata::{cut, remote},
    xml,
};

#[test]
fn other_sheet_ole_anchors_are_local_but_link_targets_can_move() {
    let body = r#"<oleObjects><oleObject shapeId="1" link="Data!A4"/></oleObjects>"#;
    for rule in [
        body.to_owned(),
        format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14">{body}</mc:Choice></mc:AlternateContent>"#
        ),
    ] {
        assert!(remote(&rule, "B3", true).unwrap().contains(&rule));
        assert!(remote(&rule, "A3", true).is_err());
        assert!(remote(&rule.replace("Data!", "Other!"), "A3", true).is_ok());
    }
}

#[test]
fn cache_lists_and_model_metadata_are_not_grid_references() {
    for (uri, kind) in [
        ("BBE1A952-AA13-448e-AADC-164F8A28A991", "slicerCaches"),
        ("46BE6895-7355-4a93-B00E-2C351335B9C9", "slicerCaches"),
        ("D0CA8CA8-9F24-4464-BF8E-62219DCF47F9", "timelineCacheRefs"),
        ("FCE2AD5D-F65C-4FA6-A056-5C36A1767C68", "dataModel"),
        ("841E416B-1EF1-43b6-AB56-02D37102CBD5", "pivotCaches"),
        (
            "983426D0-5260-488c-9760-48F4B6AC55F4",
            "pivotTableReferences",
        ),
        ("A8765BA9-456A-4dab-B4F3-ACF838C121DE", "slicerList"),
        ("7E03D99C-DC04-49d9-9315-930204A7B6E9", "timelineRefs"),
    ] {
        let book = !matches!(kind, "slicerList" | "timelineRefs");
        let root = if book { "workbook" } else { "worksheet" };
        let body = format!(
            r#"<{root} xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><extLst><ext uri="{{{uri}}}"><x14:{kind}/></ext></extLst></{root}>"#
        );
        assert!(
            xml::rewrite(body.as_bytes(), cut("Z90", true), None, "Data", 0, book)
                .unwrap()
                .is_none()
        );
    }
}

#[test]
fn query_table_metadata_does_not_own_worksheet_coordinates() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI};
    let mut parts = OpcPackage::new();
    parts.add_part(Box::new(BlobPart::new(
        PackURI::new("/xl/queryTables/queryTable1.xml").unwrap(),
        crate::QUERY_TABLE_CONTENT_TYPE.to_owned(),
        br#"<queryTable name="sales" connectionId="1"/>"#.to_vec(),
    )));
    super::super::markup::check_parts(
        &parts,
        &[],
        0,
        cut("Z90", true),
        &Default::default(),
        None,
        None,
    )
    .unwrap();
}

#[test]
fn unreadable_cache_identifies_the_part() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, constants::content_type as ct};
    let mut parts = OpcPackage::new();
    let part = "/xl/pivotCache/pivotCacheDefinition2.xml";
    parts.add_part(Box::new(BlobPart::new(
        PackURI::new(part).unwrap(),
        ct::SML_PIVOT_CACHE_DEFINITION.to_owned(),
        b"<pivotCacheDefinition>".to_vec(),
    )));
    let err = super::super::markup::check_parts(
        &parts,
        &[],
        0,
        cut("Z90", true),
        &Default::default(),
        None,
        None,
    )
    .unwrap_err();
    assert!(err.to_string().contains(part), "{err}");
}
