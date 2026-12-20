use litchi_opc::constants::relationship_type as rt;
use litchi_opc::{PackURI, TargetMode};
use litchi_xlsx::{Hyperlink, HyperlinkReference, Package, SourceBackedWorkbook};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_MAIN: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

fn workbook() -> Package {
    Package::new().unwrap()
}

fn strict_workbook() -> Package {
    let mut raw = Package::new().unwrap().into_plain_opc();
    let workbook_uri = raw.main_document_part().unwrap().partname().clone();
    let strict_workbook_xml = std::str::from_utf8(raw.get_part(&workbook_uri).unwrap().blob())
        .unwrap()
        .replace(MAIN, STRICT_MAIN)
        .replace(REL, STRICT_REL)
        .replacen(
            "<workbook ",
            &format!(r#"<s:workbook xmlns:s="{STRICT_MAIN}" "#),
            1,
        )
        .replace("</workbook>", "</s:workbook>")
        .into_bytes();
    let workbook_part = raw.get_part_mut(&workbook_uri).unwrap();
    workbook_part.set_blob(strict_workbook_xml);
    workbook_part.rels_mut().remove("rId1").unwrap();
    workbook_part
        .rels_mut()
        .try_add_relationship(
            rt::STRICT_WORKSHEET.to_owned(),
            "worksheets/sheet1.xml".to_owned(),
            "rId1".to_owned(),
            TargetMode::Internal,
        )
        .unwrap();
    let worksheet_uri = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let strict_worksheet_xml = std::str::from_utf8(raw.get_part(&worksheet_uri).unwrap().blob())
        .unwrap()
        .replace(MAIN, STRICT_MAIN)
        .into_bytes();
    raw.get_part_mut(&worksheet_uri)
        .unwrap()
        .set_blob(strict_worksheet_xml);
    Package::from_opc(raw).unwrap()
}

fn internal(reference: &str, location: &str) -> Hyperlink {
    Hyperlink::internal(
        HyperlinkReference::new(reference).unwrap(),
        location.to_owned(),
    )
    .unwrap()
}

fn external(reference: &str, target: &str) -> Hyperlink {
    Hyperlink::external(
        HyperlinkReference::new(reference).unwrap(),
        target.to_owned(),
    )
    .unwrap()
}

fn links(workbook: &Package) -> Vec<Hyperlink> {
    workbook
        .workbook_ref()
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .hyperlinks()
        .unwrap()
}

#[test]
fn hyperlinks_add_replace_remove_and_reopen() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    {
        let mut sheet = edit.sheet("Sheet1").unwrap().unwrap();
        sheet.put_hyperlink(internal("A1", "Sheet1!B2")).unwrap();
        sheet
            .put_hyperlink(external("B2", "https://example.test/inert"))
            .unwrap();
    }
    let after = edit.commit().unwrap().into_package();

    let initial_links = links(&after);
    assert_eq!(initial_links.len(), 2);
    let internal_link = initial_links
        .iter()
        .find(|link| link.reference().as_str() == "A1");
    assert_eq!(internal_link.unwrap().location(), Some("Sheet1!B2"));
    let external_link = initial_links
        .iter()
        .find(|link| link.reference().as_str() == "B2");
    assert_eq!(
        external_link.unwrap().external_target(),
        Some("https://example.test/inert")
    );

    let mut edit = after.edit().unwrap();
    {
        let mut sheet = edit.sheet("Sheet1").unwrap().unwrap();
        let removed = sheet
            .remove_hyperlink(HyperlinkReference::new("B2").unwrap())
            .unwrap()
            .unwrap();
        assert_eq!(
            removed.external_target(),
            Some("https://example.test/inert")
        );
        sheet
            .put_hyperlink(external("A1", "https://example.test/replaced"))
            .unwrap();
    }
    let after_replace = edit.commit().unwrap().into_package();
    let links = links(&after_replace);
    assert_eq!(links.len(), 1);
    assert_eq!(links[0].reference().as_str(), "A1");
    assert_eq!(links[0].location(), None);
    assert_eq!(
        links[0].external_target(),
        Some("https://example.test/replaced")
    );
}

#[test]
fn hyperlink_patch_inverse_restores_source_snapshot() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(external("C3:D4", "https://example.test/undo"))
        .unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();

    let restored = after.apply(&patch.inverse()).unwrap().into_package();
    assert!(links(&restored).is_empty());
    assert_eq!(
        restored.to_plain_bytes().unwrap(),
        base.to_plain_bytes().unwrap()
    );
}

#[test]
fn hyperlink_add_then_remove_is_an_exact_noop() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    let href = internal("$A$1", "Sheet1!B2");
    {
        let mut sheet = edit.sheet("Sheet1").unwrap().unwrap();
        sheet.put_hyperlink(href.clone()).unwrap();
        let removed = sheet.remove_hyperlink(href.reference().clone()).unwrap();
        assert_eq!(removed, Some(href));
    }
    let commit = edit.commit().unwrap();
    assert!(commit.patch().is_noop());
    let unchanged = commit.into_package();
    assert_eq!(
        unchanged.to_plain_bytes().unwrap(),
        base.to_plain_bytes().unwrap()
    );
}

#[test]
fn hyperlink_joins_keep_disjoint_ranges_and_reject_same_semantic_range() {
    let base = workbook();
    let mut left = base.edit().unwrap();
    left.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(internal("A1", "Sheet1!B2"))
        .unwrap();
    let mut right = base.edit().unwrap();
    right
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(external("C3", "https://example.test/right"))
        .unwrap();
    left.join(right).unwrap();
    let joined = left.commit().unwrap().into_package();
    assert_eq!(links(&joined).len(), 2);

    let mut same_left = base.edit().unwrap();
    same_left
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(internal("A1", "Sheet1!B2"))
        .unwrap();
    let mut same_right = base.edit().unwrap();
    same_right
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(external("$A$1", "https://example.test/conflict"))
        .unwrap();
    assert!(same_left.join(same_right).is_err());
}

#[test]
fn hyperlink_edit_refuses_unknown_owner_markup() {
    let worksheet_uri = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let mut raw = Package::new().unwrap().into_plain_opc();
    raw.get_part_mut(&worksheet_uri).unwrap().set_blob(
        format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData/><hyperlinks><hyperlink ref="A1" location="Sheet1!B2"><vendor/></hyperlink></hyperlinks></worksheet>"#
        )
        .into_bytes(),
    );
    let base = Package::from_opc(raw).unwrap();
    let mut edit = base.edit().unwrap();
    let mut sheet = edit.sheet("Sheet1").unwrap().unwrap();
    assert!(sheet.put_hyperlink(internal("A1", "Sheet1!C3")).is_err());
}

fn with_sheet_children(children: &str) -> Package {
    let mut raw = workbook().into_plain_opc();
    let uri = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}" xmlns:mc="{MC}" xmlns:x14="{X14}" xmlns:u="urn:future"><sheetData/>{children}</worksheet>"#
    );
    raw.get_part_mut(&uri).unwrap().set_blob(xml.into_bytes());
    Package::from_opc(raw).unwrap()
}

fn put_link(base: &Package) -> litchi_xlsx::Result<Package> {
    let mut edit = base.edit()?;
    edit.sheet("Sheet1")?
        .unwrap()
        .put_hyperlink(internal("A1", "Sheet1!B2"))?;
    Ok(edit.commit()?.into_package())
}

#[test]
fn both_editors_refuse_branch_links_under_literal_and_escaped_namespaces() {
    for uri in [MAIN.to_owned(), MAIN.replace("/main", "&#47;main")] {
        for payload in [
            r#"<s:hyperlinks><s:hyperlink ref="Z9" location="Sheet1!A1"/></s:hyperlinks>"#,
            r#"<s:hyperlink ref="Z9" location="Sheet1!A1"/>"#,
            r#"<controls><mc:AlternateContent><mc:Choice Requires="x14"><s:hyperlinks/></mc:Choice></mc:AlternateContent></controls>"#,
        ] {
            let base = with_sheet_children(&format!(
                r#"<mc:AlternateContent><mc:Choice Requires="x14" xmlns:s="{uri}">{payload}</mc:Choice></mc:AlternateContent>"#
            ));
            let bytes = base.to_bytes().unwrap();
            assert!(
                matches!(
                    put_link(&base),
                    Err(litchi_xlsx::Error::Unsupported { feature }) if feature.contains("AlternateContent")
                ),
                "Package accepted or misclassified {payload} with {uri}"
            );
            let source = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
            assert!(
                matches!(
                    source.edit_hyperlinks("Sheet1"),
                    Err(litchi_xlsx::Error::Unsupported { feature }) if feature.contains("AlternateContent")
                ),
                "source-backed editor accepted or misclassified {payload} with {uri}"
            );
        }
    }
}

#[test]
fn foreign_branch_payload_blocks_insertion_like_a_direct_child() {
    for children in [
        "<u:future/>",
        r#"<mc:AlternateContent><mc:Choice Requires="u"><u:future/></mc:Choice></mc:AlternateContent>"#,
    ] {
        let base = with_sheet_children(children);
        assert!(matches!(
            put_link(&base),
            Err(litchi_xlsx::Error::Invalid(message)) if message.contains("unknown direct worksheet children")
        ));
        let bytes = base.to_bytes().unwrap();
        let source = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
        let mut edit = source.edit_hyperlinks("Sheet1").unwrap();
        edit.put(internal("A1", "Sheet1!B2")).unwrap();
        assert!(matches!(
            edit.commit(),
            Err(litchi_xlsx::Error::Invalid(message)) if message.contains("unknown direct worksheet children")
        ));
    }
}

#[test]
fn package_insertion_requires_a_common_position_across_branches() {
    let base = with_sheet_children(
        r#"<mc:AlternateContent><mc:Choice Requires="x14"><controls/></mc:Choice><mc:Fallback><dataValidations/></mc:Fallback></mc:AlternateContent>"#,
    );
    assert!(matches!(
        put_link(&base),
        Err(litchi_xlsx::Error::Unsupported { feature }) if feature.contains("common position")
    ));
}

#[test]
fn package_preserves_excel_controls_and_ole_objects_when_inserting_links() {
    let sheet = "xl/worksheets/sheet1.xml";
    for bytes in [
        include_bytes!("../../../test-data/microsoft-office/excel/excel-form-controls.xlsx")
            .as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-links-objects.xlsx")
            .as_slice(),
    ] {
        let original = String::from_utf8(zip_member(bytes, sheet).unwrap()).unwrap();
        assert!(original.contains("<mc:AlternateContent"));
        let edited = put_link(&Package::from_bytes(bytes).unwrap()).unwrap();
        let output = edited.to_bytes().unwrap();
        assert_eq!(
            links(&Package::from_bytes(&output).unwrap()),
            [internal("A1", "Sheet1!B2")]
        );
        let xml = String::from_utf8(zip_member(&output, sheet).unwrap()).unwrap();
        let (before, rest) = xml.split_once("<hyperlinks>").unwrap();
        let (_, after) = rest.split_once("</hyperlinks>").unwrap();
        assert!(after.starts_with("<pageMargins"));
        // Package serialization drops the line break after the XML declaration.
        // Compare the entire worksheet element outside the inserted links.
        let before = &before[before.find("<worksheet").unwrap()..];
        let original = &original[original.find("<worksheet").unwrap()..];
        assert_eq!(format!("{before}{after}"), original);
    }
}

#[test]
fn strict_worksheet_external_hyperlink_commit_reopens_with_strict_relationship() {
    let base = strict_workbook();
    let mut edit = base.edit().unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(external("A1", "https://example.test/strict"))
        .unwrap();
    let committed = edit.commit().unwrap().into_package();
    let bytes = committed.to_plain_bytes().unwrap();
    let raw = Package::from_bytes(&bytes).unwrap().into_plain_opc();
    let worksheet_uri = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let relationship = raw
        .get_part(&worksheet_uri)
        .unwrap()
        .rels()
        .iter()
        .find(|relationship| relationship.target_ref() == "https://example.test/strict")
        .unwrap();
    assert_eq!(relationship.reltype(), rt::STRICT_HYPERLINK);
    assert_eq!(relationship.target_mode(), TargetMode::External);

    let reopened = Package::from_bytes(&bytes).unwrap();
    let reopened_links = links(&reopened);
    assert_eq!(reopened_links.len(), 1);
    assert_eq!(reopened_links[0].reference().as_str(), "A1");
    assert_eq!(
        reopened_links[0].external_target(),
        Some("https://example.test/strict")
    );
}

#[test]
fn hyperlink_patch_rejects_stale_relationship_without_mutating_target() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(external("A1", "https://example.test/original"))
        .unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let after_raw = Package::from_bytes(&after.to_plain_bytes().unwrap())
        .unwrap()
        .into_plain_opc();
    let worksheet_uri = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let relationship_id = after_raw
        .get_part(&worksheet_uri)
        .unwrap()
        .rels()
        .iter()
        .find(|relationship| relationship.target_ref() == "https://example.test/original")
        .unwrap()
        .r_id()
        .to_owned();

    let mut stale_opc = Package::from_bytes(&base.to_plain_bytes().unwrap())
        .unwrap()
        .into_plain_opc();
    stale_opc
        .get_part_mut(&worksheet_uri)
        .unwrap()
        .rels_mut()
        .try_add_relationship(
            rt::HYPERLINK.to_owned(),
            "https://example.test/stale".to_owned(),
            relationship_id,
            TargetMode::External,
        )
        .unwrap();
    let stale = Package::from_opc(stale_opc).unwrap();
    let before = stale.to_plain_bytes().unwrap();
    assert!(matches!(
        stale.apply(&patch),
        Err(litchi_xlsx::Error::PatchConflict { .. })
    ));
    assert_eq!(stale.to_plain_bytes().unwrap(), before);
}

#[test]
fn hyperlink_values_reject_non_stable_xml_whitespace() {
    for location in ["Sheet1!A\t1", "Sheet1!A\n1", "Sheet1!A\r1"] {
        assert!(Hyperlink::internal(HyperlinkReference::new("A1").unwrap(), location).is_err());
    }
}

fn sheet_links(workbook: &Package, name: &str) -> Vec<Hyperlink> {
    workbook
        .workbook_ref()
        .sheet(name)
        .unwrap()
        .unwrap()
        .hyperlinks()
        .unwrap()
}

/// The part name of the one worksheet that is not `Sheet1`.
fn added_sheet_part(raw: &litchi_opc::OpcPackage) -> PackURI {
    let mut parts = raw.iter_parts().filter(|part| {
        part.partname().as_str() != "/xl/worksheets/sheet1.xml"
            && part.content_type() == litchi_opc::constants::content_type::SML_WORKSHEET
    });
    let part = parts.next().unwrap().partname().clone();
    assert!(parts.next().is_none());
    part
}

fn zip_member(bytes: &[u8], name: &str) -> Option<Vec<u8>> {
    soapberry_zip::office::ArchiveReader::new(
        bytes,
        soapberry_zip::office::ArchiveLimits::default(),
    )
    .unwrap()
    .read(name)
    .ok()
}

fn full(reference: &str, location: Option<&str>, url: Option<&str>) -> Hyperlink {
    Hyperlink::new(
        HyperlinkReference::new(reference).unwrap(),
        location.map(str::to_owned),
        url.map(str::to_owned),
        Some(format!("Show {reference}")),
        Some(format!("Tip {reference}")),
    )
    .unwrap()
}

#[test]
fn new_sheet_hyperlinks_commit_reopen_and_read_back() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    let staged = vec![
        full("A1", Some("Sheet1!B2"), None),
        full("B2:C3", None, Some("https://example.test/range?a=1&b=2")),
        full(
            "D4",
            Some("frag"),
            Some("https://example.test/with-location"),
        ),
    ];
    {
        let mut sheet = edit.add("Links").unwrap();
        sheet.set("A1", "go").unwrap();
        for link in &staged {
            sheet.put_hyperlink(link.clone()).unwrap();
        }
    }
    let commit = edit.commit().unwrap();
    let recorded = commit
        .patch()
        .changes()
        .iter()
        .filter_map(|change| match change {
            litchi_xlsx::Change::Hyperlink {
                sheet,
                before,
                after,
                ..
            } => {
                assert_eq!(&**sheet, "Links");
                assert!(before.is_none());
                after.clone()
            },
            _ => None,
        })
        .collect::<Vec<_>>();
    assert_eq!(recorded, staged);
    let bytes = commit.into_package().to_plain_bytes().unwrap();

    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(sheet_links(&reopened, "Links"), staged);
    assert!(sheet_links(&reopened, "Sheet1").is_empty());

    let raw = reopened.into_plain_opc();
    let part = raw.get_part(&added_sheet_part(&raw)).unwrap();
    let relationships = part.rels().iter().collect::<Vec<_>>();
    assert_eq!(relationships.len(), 2);
    for (index, target) in [
        "https://example.test/range?a=1&b=2",
        "https://example.test/with-location",
    ]
    .into_iter()
    .enumerate()
    {
        let relationship = part.rels().get(&format!("rId{}", index + 1)).unwrap();
        assert_eq!(relationship.target_ref(), target);
        assert_eq!(relationship.reltype(), rt::HYPERLINK);
        assert_eq!(relationship.target_mode(), TargetMode::External);
    }
    let rels_name = format!(
        "xl/worksheets/_rels/{}.rels",
        part.partname().as_str().rsplit('/').next().unwrap()
    );
    assert!(zip_member(&bytes, &rels_name).is_some());
    let types = String::from_utf8(zip_member(&bytes, "[Content_Types].xml").unwrap()).unwrap();
    assert!(types.contains(
        r#"Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml""#
    ));
}

#[test]
fn new_sheet_internal_hyperlinks_create_no_relationships_part() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    edit.add("Inner")
        .unwrap()
        .put_hyperlink(internal("C3", "Sheet1!A1"))
        .unwrap();
    let bytes = edit
        .commit()
        .unwrap()
        .into_package()
        .to_plain_bytes()
        .unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(
        sheet_links(&reopened, "Inner"),
        vec![internal("C3", "Sheet1!A1")]
    );
    let raw = reopened.into_plain_opc();
    let part = added_sheet_part(&raw);
    assert!(raw.get_part(&part).unwrap().rels().is_empty());
    let name = part.as_str().rsplit('/').next().unwrap();
    assert!(zip_member(&bytes, &format!("xl/worksheets/_rels/{name}.rels")).is_none());
}

#[test]
fn new_sheet_hyperlink_replace_and_remove_in_the_same_session() {
    let base = workbook();

    let mut plain = base.edit().unwrap();
    plain.add("Plain").unwrap().set("A1", 1_i32).unwrap();
    let plain = plain
        .commit()
        .unwrap()
        .into_package()
        .to_plain_bytes()
        .unwrap();

    let mut edit = base.edit().unwrap();
    {
        let mut sheet = edit.add("Plain").unwrap();
        sheet.set("A1", 1_i32).unwrap();
        sheet
            .put_hyperlink(external("A1", "https://example.test/first"))
            .unwrap();
        sheet
            .put_hyperlink(external("A1", "https://example.test/second"))
            .unwrap();
        sheet.put_hyperlink(internal("B1:B4", "Sheet1!A1")).unwrap();
        let removed = sheet
            .remove_hyperlink(HyperlinkReference::new("B1:B4").unwrap())
            .unwrap();
        assert_eq!(removed, Some(internal("B1:B4", "Sheet1!A1")));
        assert_eq!(
            sheet
                .remove_hyperlink(HyperlinkReference::new("B1:B4").unwrap())
                .unwrap(),
            None
        );
    }
    let replaced = edit.commit().unwrap().into_package();
    assert_eq!(
        sheet_links(&replaced, "Plain"),
        vec![external("A1", "https://example.test/second")]
    );
    let raw = Package::from_bytes(&replaced.to_plain_bytes().unwrap())
        .unwrap()
        .into_plain_opc();
    let part = raw.get_part(&added_sheet_part(&raw)).unwrap();
    assert_eq!(part.rels().len(), 1);
    assert_eq!(
        part.rels().get("rId1").unwrap().target_ref(),
        "https://example.test/second"
    );

    // Staging and then removing every link leaves the same bytes as never
    // staging one.
    let mut edit = base.edit().unwrap();
    {
        let mut sheet = edit.add("Plain").unwrap();
        sheet.set("A1", 1_i32).unwrap();
        sheet
            .put_hyperlink(external("A1", "https://example.test/gone"))
            .unwrap();
        sheet
            .remove_hyperlink(HyperlinkReference::new("A1").unwrap())
            .unwrap();
    }
    let removed = edit.commit().unwrap();
    assert!(
        !removed
            .patch()
            .changes()
            .iter()
            .any(|change| matches!(change, litchi_xlsx::Change::Hyperlink { .. }))
    );
    assert_eq!(removed.into_package().to_plain_bytes().unwrap(), plain);
}

#[test]
fn hyperlinks_on_a_sheet_added_by_an_earlier_session() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    edit.add("Later")
        .unwrap()
        .put_hyperlink(external("A1", "https://example.test/one"))
        .unwrap();
    let first = edit.commit().unwrap().into_package();
    let first_bytes = first.to_plain_bytes().unwrap();

    // An equal value is no change and keeps the bytes.
    let mut edit = first.edit().unwrap();
    edit.sheet("Later")
        .unwrap()
        .unwrap()
        .put_hyperlink(external("A1", "https://example.test/one"))
        .unwrap();
    let same = edit.commit().unwrap();
    assert!(same.patch().is_noop());
    assert_eq!(same.into_package().to_plain_bytes().unwrap(), first_bytes);

    // Replace keeps the relationship ID; a second external link gets a new one.
    let mut edit = first.edit().unwrap();
    {
        let mut sheet = edit.sheet("Later").unwrap().unwrap();
        sheet
            .put_hyperlink(external("A1", "https://example.test/two"))
            .unwrap();
        sheet
            .put_hyperlink(external("C1", "https://example.test/three"))
            .unwrap();
    }
    let second = edit.commit().unwrap().into_package();
    let reopened = Package::from_bytes(&second.to_plain_bytes().unwrap()).unwrap();
    assert_eq!(
        sheet_links(&reopened, "Later"),
        vec![
            external("A1", "https://example.test/two"),
            external("C1", "https://example.test/three"),
        ]
    );
    let raw = reopened.into_plain_opc();
    let part = raw.get_part(&added_sheet_part(&raw)).unwrap();
    assert_eq!(
        part.rels().get("rId1").unwrap().target_ref(),
        "https://example.test/two"
    );
    assert_eq!(part.rels().len(), 2);

    // Removing every link drops every relationship.
    let mut edit = second.edit().unwrap();
    {
        let mut sheet = edit.sheet("Later").unwrap().unwrap();
        for reference in ["A1", "C1"] {
            assert!(
                sheet
                    .remove_hyperlink(HyperlinkReference::new(reference).unwrap())
                    .unwrap()
                    .is_some()
            );
        }
    }
    let cleared = edit.commit().unwrap().into_package();
    let reopened = Package::from_bytes(&cleared.to_plain_bytes().unwrap()).unwrap();
    assert!(sheet_links(&reopened, "Later").is_empty());
    let raw = reopened.into_plain_opc();
    assert!(
        raw.get_part(&added_sheet_part(&raw))
            .unwrap()
            .rels()
            .is_empty()
    );
}

#[test]
fn new_sheet_unicode_hyperlinks_round_trip() {
    let base = workbook();
    let link = Hyperlink::new(
        HyperlinkReference::new("B2").unwrap(),
        Some("'Données ✓'!A1".to_owned()),
        Some("https://例え.テスト/パス?名前=値#片".to_owned()),
        Some("表示 — ñ 😀".to_owned()),
        Some("ヒント «quote» & <tag>".to_owned()),
    )
    .unwrap();
    let mut edit = base.edit().unwrap();
    edit.add("Données ✓")
        .unwrap()
        .put_hyperlink(link.clone())
        .unwrap();
    let bytes = edit
        .commit()
        .unwrap()
        .into_package()
        .to_plain_bytes()
        .unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(sheet_links(&reopened, "Données ✓"), vec![link]);
}

#[test]
fn unrelated_edits_keep_a_linked_new_sheet_byte_identical() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    edit.add("Linked")
        .unwrap()
        .put_hyperlink(external("A1", "https://example.test/kept"))
        .unwrap();
    let linked = edit.commit().unwrap().into_package();
    let before = Package::from_bytes(&linked.to_plain_bytes().unwrap())
        .unwrap()
        .into_plain_opc();
    let part = added_sheet_part(&before);

    let mut edit = linked.edit().unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("A1", "unrelated")
        .unwrap();
    let after = Package::from_bytes(
        &edit
            .commit()
            .unwrap()
            .into_package()
            .to_plain_bytes()
            .unwrap(),
    )
    .unwrap()
    .into_plain_opc();
    let old = before.get_part(&part).unwrap();
    let new = after.get_part(&part).unwrap();
    assert_eq!(new.blob(), old.blob());
    assert_eq!(new.rels().len(), old.rels().len());
    for relationship in old.rels().iter() {
        let other = new.rels().get(relationship.r_id()).unwrap();
        assert_eq!(other.target_ref(), relationship.target_ref());
        assert_eq!(other.reltype(), relationship.reltype());
        assert_eq!(other.target_mode(), relationship.target_mode());
    }
}

#[test]
fn new_sheet_hyperlink_patch_replays_and_inverts() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    {
        let mut sheet = edit.add("Patched").unwrap();
        sheet
            .put_hyperlink(external("A1", "https://example.test/patch"))
            .unwrap();
        sheet.put_hyperlink(internal("B2", "Sheet1!A1")).unwrap();
    }
    let (after, patch) = edit.commit().unwrap().into_parts();

    let replayed = base.apply(&patch).unwrap().into_package();
    assert_eq!(
        replayed.to_plain_bytes().unwrap(),
        after.to_plain_bytes().unwrap()
    );
    let restored = after.apply(&patch.inverse()).unwrap().into_package();
    assert_eq!(
        restored.to_plain_bytes().unwrap(),
        base.to_plain_bytes().unwrap()
    );
}

#[test]
fn strict_new_sheet_external_hyperlink_uses_strict_relationship() {
    let base = strict_workbook();
    let mut edit = base.edit().unwrap();
    edit.add("Strict")
        .unwrap()
        .put_hyperlink(external("A1", "https://example.test/strict-new"))
        .unwrap();
    let bytes = edit
        .commit()
        .unwrap()
        .into_package()
        .to_plain_bytes()
        .unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(
        sheet_links(&reopened, "Strict"),
        vec![external("A1", "https://example.test/strict-new")]
    );
    let raw = reopened.into_plain_opc();
    let part = raw.get_part(&added_sheet_part(&raw)).unwrap();
    assert_eq!(
        part.rels().get("rId1").unwrap().reltype(),
        rt::STRICT_HYPERLINK
    );
}

#[test]
fn hyperlink_patch_tracks_renamed_locations_on_existing_and_created_sheets() {
    let base = workbook();
    let previous = internal("A1", "Sheet1!A2");
    let removed = external("B1", "https://example.test/gone");
    let mut setup = base.edit().unwrap();
    setup.put_hyperlink(0, previous.clone()).unwrap().unwrap();
    setup.put_hyperlink(0, removed.clone()).unwrap().unwrap();
    let base = setup.commit().unwrap().into_package();

    let mut edit = base.edit().unwrap();
    edit.tab(0).unwrap().unwrap().rename("New Title").unwrap();
    let remote = full("C1", Some("Sheet1!B5"), Some("https://example.test/file"));
    edit.put_hyperlink(0, full("$A$1", Some("Sheet1!B3"), None))
        .unwrap()
        .unwrap();
    edit.remove_hyperlink(0, removed.reference().clone())
        .unwrap();
    edit.put_hyperlink(0, remote.clone()).unwrap().unwrap();

    // Reuse the old name and range, but with a different destination.
    edit.add_before("Sheet1", 0)
        .unwrap()
        .unwrap()
        .put_hyperlink(internal("A1", "Sheet1!C4"))
        .unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let reopened = Package::from_bytes(&after.to_plain_bytes().unwrap()).unwrap();
    let original = sheet_links(&reopened, "New Title");
    let created = links(&reopened);
    assert_eq!(
        original,
        [full("$A$1", Some("'New Title'!B3"), None), remote]
    );
    assert_eq!(created, [internal("A1", "'New Title'!C4")]);

    let changes = patch
        .changes()
        .iter()
        .filter_map(|change| match change {
            litchi_xlsx::Change::Hyperlink { before, after, .. } => {
                Some((before.as_ref(), after.as_ref()))
            },
            _ => None,
        })
        .collect::<Vec<_>>();
    assert_eq!(
        changes,
        [
            (Some(&previous), Some(&original[0])),
            (Some(&removed), None),
            (None, Some(&original[1])),
            (None, Some(&created[0])),
        ]
    );
    let restored = after.apply(&patch.inverse()).unwrap().into_package();
    assert_eq!(
        restored.to_plain_bytes().unwrap(),
        base.to_plain_bytes().unwrap()
    );
}

#[test]
fn only_hyperlink_edits_select_a_pending_worksheet() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    let position = edit.add("New").unwrap().position();
    assert!(edit.sheet("New").unwrap().is_none());
    assert!(edit.sheet(position).unwrap().is_none());

    let kept = internal("A1", "Sheet1!B2");
    let removed = external("B1", "https://example.test/gone");
    edit.put_hyperlink("New", kept.clone()).unwrap().unwrap();
    edit.put_hyperlink("New", removed.clone()).unwrap().unwrap();
    assert_eq!(
        edit.remove_hyperlink("New", removed.reference().clone())
            .unwrap(),
        Some(removed)
    );
    let after = edit.commit().unwrap().into_package();
    assert_eq!(sheet_links(&after, "New"), [kept]);
    assert!(links(&after).is_empty());
}

#[test]
fn hyperlink_selectors_keep_source_positions_after_insertions() {
    let base = workbook();
    let mut edit = base.edit().unwrap();
    let first = internal("A1", "Sheet1!B2");
    let last = external("A1", "https://example.test/last");
    edit.add_before("First", 0)
        .unwrap()
        .unwrap()
        .put_hyperlink(first.clone())
        .unwrap();
    let position = edit.add("Last").unwrap().position();
    assert!(edit.sheet("missing").unwrap().is_none());
    assert!(
        edit.put_hyperlink("missing", first.clone())
            .unwrap()
            .is_none()
    );
    // Source positions remain stable even after inserting before Sheet1.
    edit.put_hyperlink(0, first.clone()).unwrap().unwrap();
    assert_eq!(
        edit.remove_hyperlink("FIRST", first.reference().clone())
            .unwrap(),
        Some(first.clone())
    );
    edit.put_hyperlink("First", last.clone()).unwrap().unwrap();
    edit.put_hyperlink("first", first.clone()).unwrap().unwrap();
    edit.put_hyperlink(position, last.clone()).unwrap().unwrap();
    assert_eq!(
        edit.remove_hyperlink("Last", last.reference().clone())
            .unwrap(),
        Some(last.clone())
    );
    edit.put_hyperlink(position, last.clone()).unwrap().unwrap();

    let bytes = edit
        .commit()
        .unwrap()
        .into_package()
        .to_plain_bytes()
        .unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(links(&reopened), std::slice::from_ref(&first));
    assert_eq!(sheet_links(&reopened, "First"), [first]);
    assert_eq!(sheet_links(&reopened, "Last"), std::slice::from_ref(&last));
    let mut equal = reopened.edit().unwrap();
    equal.put_hyperlink("Last", last).unwrap().unwrap();
    let same = equal.commit().unwrap();
    assert!(same.patch().is_noop());
    assert_eq!(same.into_package().to_plain_bytes().unwrap(), bytes);
}

#[test]
fn hyperlink_reader_rejects_a_display_label_without_a_destination() {
    let mut raw = workbook().into_plain_opc();
    let uri = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    raw.get_part_mut(&uri).unwrap().set_blob(
        format!(r#"<worksheet xmlns="{MAIN}"><sheetData/><hyperlinks><hyperlink ref="A1" display="label"/></hyperlinks></worksheet>"#).into_bytes(),
    );
    let base = Package::from_opc(raw).unwrap();
    let sheet = base.workbook_ref().sheet(0).unwrap().unwrap();
    assert!(
        matches!(sheet.hyperlinks(), Err(litchi_xlsx::Error::Invalid(message))
        if message.contains("internal location or external target"))
    );
}
