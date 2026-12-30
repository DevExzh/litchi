use litchi_opc::{BlobPart, OpcPackage, PackURI, TargetMode};
use litchi_xlsx::Package;

#[test]
fn edit_transaction_removes_a_worksheet_from_the_new_snapshot() {
    let workbook = Package::new().unwrap();
    let mut add = workbook.edit().unwrap();
    add.add("Second").unwrap();
    let added = add.commit().unwrap().into_package();

    let mut remove = added.edit().unwrap();
    assert!(remove.remove("Sheet1").unwrap().is_some());
    let committed = remove.commit().unwrap();
    assert_eq!(committed.package().workbook_ref().len(), 1);
    assert_eq!(
        committed
            .package()
            .workbook_ref()
            .sheet(0)
            .unwrap()
            .unwrap()
            .name(),
        "Second"
    );
}

fn uri(name: &str) -> PackURI {
    PackURI::new(name).unwrap()
}

fn link(graph: &mut OpcPackage, owner: &str, target: &str, id: &str) {
    graph
        .get_part_mut(&uri(owner))
        .unwrap()
        .rels_mut()
        .try_add_relationship(
            "urn:test:resource".into(),
            target.into(),
            id.into(),
            TargetMode::Internal,
        )
        .unwrap();
}

#[test]
fn sheet_removal_discards_only_newly_unreachable_parts() {
    let book = Package::new().unwrap();
    let mut add = book.edit().unwrap();
    add.add("Keep").unwrap();
    let bytes = add.commit().unwrap().package().to_bytes().unwrap();
    let mut graph = OpcPackage::from_vec(bytes, Default::default()).unwrap();
    for name in ["/a.bin", "/b.bin", "/shared.bin", "/orphan.bin"] {
        graph
            .try_add_part(Box::new(BlobPart::new(
                uri(name),
                "application/octet-stream".into(),
                name.as_bytes().to_vec(),
            )))
            .unwrap();
    }
    link(&mut graph, "/xl/worksheets/sheet1.xml", "/a.bin", "a");
    link(&mut graph, "/a.bin", "/b.bin", "b");
    link(&mut graph, "/b.bin", "/a.bin", "cycle");
    link(&mut graph, "/a.bin", "/shared.bin", "shared");
    link(
        &mut graph,
        "/xl/worksheets/sheet2.xml",
        "/SHARED.bin#here",
        "keep",
    );
    let source = Package::from_opc(graph.clone()).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove("Sheet1").unwrap().unwrap();
    let commit = edit.commit().unwrap();
    let bytes = commit.package().to_bytes().unwrap();
    let next = OpcPackage::from_vec(bytes.clone(), Default::default()).unwrap();
    for name in ["/a.bin", "/b.bin"] {
        assert!(next.part_metadata(&uri(name)).is_none(), "{name}");
    }
    for name in ["/shared.bin", "/orphan.bin"] {
        assert_eq!(next.get_part(&uri(name)).unwrap().blob(), name.as_bytes());
    }
    assert_eq!(
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
    assert_eq!(
        source
            .apply(commit.patch())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        bytes
    );
    // A second owner acquired a relationship since the patch was prepared.
    link(
        &mut graph,
        "/xl/worksheets/sheet2.xml",
        "/b.bin",
        "newOwner",
    );
    assert!(
        Package::from_opc(graph)
            .unwrap()
            .apply(commit.patch())
            .is_err()
    );
}

#[test]
fn removed_excel_chart_sheet_takes_the_cached_series_and_manifests_with_it() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsx");
    let source = Package::from_bytes(bytes).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove("Line_013").unwrap().unwrap();
    let commit = edit.commit().unwrap();
    let saved = commit.package().to_bytes().unwrap();
    let graph = OpcPackage::from_vec(saved, Default::default()).unwrap();
    let manifest = graph.source_content_types(graph.read_limits()).unwrap();
    for name in [
        "/xl/drawings/drawing1.xml",
        "/xl/charts/chart1.xml",
        "/xl/charts/style1.xml",
        "/xl/charts/colors1.xml",
    ] {
        assert!(graph.part_metadata(&uri(name)).is_none(), "{name}");
        assert!(
            !std::str::from_utf8(manifest.bytes())
                .unwrap()
                .contains(name),
            "{name}"
        );
    }
    let restored = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(restored.package().to_bytes().unwrap(), bytes.as_slice());
}

#[test]
fn removing_a_chart_releases_a_cycle_but_keeps_another_charts_image() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-chart-families.xlsx");
    let mut graph = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    link(&mut graph, "/xl/charts/style1.xml", "chart1.xml", "cycle");
    link(
        &mut graph,
        "/xl/charts/chart1.xml",
        "../media/image1.png",
        "shared",
    );
    let book = Package::from_opc(graph).unwrap();
    let mut edit = book.edit_charts().unwrap();
    edit.remove(0, 0).unwrap();
    let saved = edit.commit().unwrap().package().to_bytes().unwrap();
    let next = OpcPackage::from_vec(saved, Default::default()).unwrap();
    for name in [
        "/xl/charts/chart1.xml",
        "/xl/charts/style1.xml",
        "/xl/charts/colors1.xml",
    ] {
        assert!(next.part_metadata(&uri(name)).is_none(), "{name}");
    }
    assert!(next.part_metadata(&uri("/xl/media/image1.png")).is_some());
}

#[test]
fn sheet_removal_preserves_excel_power_query_xml() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-connections.xlsx");
    let source = Package::from_bytes(bytes).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove("Sheet1").unwrap().unwrap();
    let commit = edit.commit().unwrap();
    let saved = commit.package().to_bytes().unwrap();
    let before = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let after = OpcPackage::from_vec(saved, Default::default()).unwrap();
    let query = uri("/customXml/item1.xml");
    assert_eq!(
        after.get_part(&query).unwrap().blob(),
        before.get_part(&query).unwrap().blob()
    );
}

#[test]
fn replacing_a_note_in_one_edit_releases_its_old_dependencies() {
    let source = Package::new().unwrap();
    let mut edit = source.edit_comments().unwrap();
    edit.set(0, "B2", "Ann", "first").unwrap();
    let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
    let mut graph = OpcPackage::from_vec(bytes, Default::default()).unwrap();
    let private = uri("/private.bin");
    graph.add_part(Box::new(BlobPart::new(
        private.clone(),
        "application/octet-stream".into(),
        b"secret".to_vec(),
    )));
    let name = graph
        .iter_parts()
        .find(|p| p.partname().ext() == "vml")
        .unwrap()
        .partname()
        .to_string();
    link(&mut graph, &name, private.as_str(), "data");
    let book = Package::from_opc(graph).unwrap();
    let mut edit = book.edit_comments().unwrap();
    edit.remove(0, "B2").unwrap();
    edit.set(0, "A1", "Bob", "second").unwrap();
    let commit = edit.commit().unwrap();
    let next =
        OpcPackage::from_vec(commit.package().to_bytes().unwrap(), Default::default()).unwrap();
    assert!(next.part_metadata(&private).is_none());
    assert!(next.get_part(&uri(&name)).unwrap().rels().is_empty());
    let restored = commit
        .package()
        .apply_comments(&commit.patch().inverse())
        .unwrap();
    assert!(restored.package().same_content(&book).unwrap());
}

#[test]
fn a_previously_unlinked_drawing_keeps_its_entire_dependency_chain() {
    let book = Package::new().unwrap();
    let mut add = book.edit().unwrap();
    add.add("Keep").unwrap();
    let bytes = add.commit().unwrap().package().to_bytes().unwrap();
    let mut graph = OpcPackage::from_vec(bytes, Default::default()).unwrap();
    for name in ["/orphan.bin", "/chart.bin", "/style.bin", "/private.bin"] {
        graph.add_part(Box::new(BlobPart::new(
            uri(name),
            "application/octet-stream".into(),
            name.as_bytes().to_vec(),
        )));
    }
    link(&mut graph, "/orphan.bin", "/CHART.bin", "old");
    link(&mut graph, "/chart.bin", "/style.bin", "style");
    link(
        &mut graph,
        "/xl/worksheets/sheet1.xml",
        "/chart.bin",
        "shared",
    );
    link(
        &mut graph,
        "/xl/worksheets/sheet1.xml",
        "/private.bin",
        "private",
    );
    let book = Package::from_opc(graph).unwrap();
    let mut edit = book.edit().unwrap();
    edit.remove("Sheet1").unwrap().unwrap();
    let saved = edit.commit().unwrap().package().to_bytes().unwrap();
    let after = OpcPackage::from_vec(saved, Default::default()).unwrap();
    assert!(after.part_metadata(&uri("/private.bin")).is_none());
    for name in ["/orphan.bin", "/chart.bin", "/style.bin"] {
        assert_eq!(after.get_part(&uri(name)).unwrap().blob(), name.as_bytes());
    }
}
