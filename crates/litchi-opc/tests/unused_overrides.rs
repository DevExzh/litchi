//! Part creation uses the physical graph to distinguish an unused declaration
//! from an attempt to change the type of an existing part.
use litchi_opc::constants::content_type as ct;
use litchi_opc::{
    BlobPart, ContentTypeEdit, OpcPackage, PackURI, SourceBackedPackage, SourceCacheLimits,
    SourceLimits, SourceTopologyPlan,
};
use soapberry_zip::office::StreamingArchiveWriter;

const PARTS: &[(&str, &str)] = &[
    ("/docProps/app.xml", ct::OFC_EXTENDED_PROPERTIES),
    ("/docProps/core.xml", ct::OPC_CORE_PROPERTIES),
    ("/docProps/custom.xml", ct::OFC_CUSTOM_PROPERTIES),
    ("/customXml/item1.xml", ct::XML),
    ("/customXml/itemProps1.xml", ct::OFC_CUSTOM_XML_PROPERTIES),
    ("/word/header1.xml", ct::WML_HEADER),
    ("/word/footer1.xml", ct::WML_FOOTER),
    ("/word/comments.xml", ct::WML_COMMENTS),
    ("/word/endnotes.xml", ct::WML_ENDNOTES),
    ("/word/footnotes.xml", ct::WML_FOOTNOTES),
    ("/word/numbering.xml", ct::WML_NUMBERING),
    ("/word/settings.xml", ct::WML_SETTINGS),
    ("/word/styles.xml", ct::WML_STYLES),
    (
        "/word/stylesWithEffects.xml",
        "application/vnd.ms-word.stylesWithEffects+xml",
    ),
    ("/word/fontTable.xml", ct::WML_FONT_TABLE),
    ("/word/webSettings.xml", ct::WML_WEB_SETTINGS),
    ("/word/theme/theme1.xml", ct::OFC_THEME),
    ("/word/ink/ink1.xml", "application/inkml+xml"),
    ("/word/vbaProject.bin", ct::OFC_VBA_PROJECT),
    ("/word/media/image1.png", ct::PNG),
    ("/word/charts/chart1.xml", ct::DML_CHART),
    ("/ppt/slides/slide2.xml", ct::PML_SLIDE),
    ("/ppt/slideMasters/slideMaster2.xml", ct::PML_SLIDE_MASTER),
    ("/ppt/slideLayouts/slideLayout2.xml", ct::PML_SLIDE_LAYOUT),
    ("/ppt/notesSlides/notesSlide1.xml", ct::PML_NOTES_SLIDE),
    ("/ppt/notesMasters/notesMaster1.xml", ct::PML_NOTES_MASTER),
    ("/ppt/comments/comment1.xml", ct::PML_COMMENTS),
    ("/ppt/commentAuthors.xml", ct::PML_COMMENT_AUTHORS),
    ("/ppt/tableStyles.xml", ct::PML_TABLE_STYLES),
    ("/ppt/theme/theme2.xml", ct::OFC_THEME),
    ("/ppt/theme/themeOverride1.xml", ct::OFC_THEME_OVERRIDE),
    ("/ppt/diagrams/data1.xml", ct::DML_DIAGRAM_DATA),
    ("/ppt/diagrams/drawing1.xml", ct::DML_DIAGRAM_DRAWING),
    ("/ppt/diagrams/layout1.xml", ct::DML_DIAGRAM_LAYOUT),
    ("/ppt/diagrams/colors1.xml", ct::DML_DIAGRAM_COLORS),
    ("/ppt/diagrams/quickStyle1.xml", ct::DML_DIAGRAM_STYLE),
    ("/ppt/embeddings/oleObject1.bin", ct::OFC_OLE_OBJECT),
    ("/ppt/media/audio1.wav", ct::AUDIO_WAV),
    ("/ppt/media/video1.mp4", ct::VIDEO_MP4),
    ("/xl/theme/theme1.xml", ct::OFC_THEME),
    ("/xl/worksheets/sheet2.xml", ct::SML_WORKSHEET),
    ("/xl/styles.xml", ct::SML_STYLES),
    ("/xl/sharedStrings.xml", ct::SML_SHARED_STRINGS),
    ("/xl/comments1.xml", ct::SML_COMMENTS),
    (
        "/xl/threadedComments/threadedComment1.xml",
        ct::SML_THREADED_COMMENTS,
    ),
    ("/xl/persons/person.xml", ct::SML_PERSONS),
    ("/xl/drawings/drawing1.xml", ct::OFC_DRAWING),
    ("/xl/drawings/vmlDrawing1.vml", ct::OFC_VML_DRAWING),
    ("/xl/media/image1.svg", "image/svg+xml"),
    ("/xl/tables/table1.xml", ct::SML_TABLE),
    ("/xl/pivotTables/pivotTable1.xml", ct::SML_PIVOT_TABLE),
    (
        "/xl/pivotCache/pivotCacheDefinition1.xml",
        ct::SML_PIVOT_CACHE_DEFINITION,
    ),
    (
        "/xl/pivotCache/pivotCacheRecords1.xml",
        ct::SML_PIVOT_CACHE_RECORDS,
    ),
    ("/xl/metadata.xml", ct::SML_SHEET_METADATA),
    (
        "/xl/worksheets/sheet2.bin",
        "application/vnd.ms-excel.worksheet",
    ),
    ("/xl/styles.bin", "application/vnd.ms-excel.styles"),
    (
        "/xl/sharedStrings.bin",
        "application/vnd.ms-excel.sharedStrings",
    ),
    ("/xl/comments1.bin", "application/vnd.ms-excel.comments"),
    ("/xl/tables/table1.bin", "application/vnd.ms-excel.table"),
    (
        "/xl/worksheets/binaryIndex2.bin",
        "application/vnd.ms-excel.binIndexWs",
    ),
    ("/xl/externalLinks/externalLink1.xml", ct::SML_EXTERNAL_LINK),
    (
        "/xl/externalLinks/externalLink1.bin",
        "application/vnd.ms-excel.externalLink",
    ),
    (
        "/xl/surveys/survey1.xml",
        "application/vnd.ms-excel.Survey+xml",
    ),
    (
        "/xl/ctrlProps/ctrlProp1.xml",
        "application/vnd.ms-excel.controlproperties+xml",
    ),
    (
        "/xl/webextensions/webextension1.xml",
        "application/vnd.ms-office.webextension+xml",
    ),
    (
        "/xl/webextensions/taskpanes.xml",
        "application/vnd.ms-office.webextensiontaskpanes+xml",
    ),
    ("/xl/charts/userShapes1.xml", ct::DML_CHARTSHAPES),
    (
        "/xl/charts/style1.xml",
        "application/vnd.ms-office.chartstyle+xml",
    ),
    (
        "/xl/charts/colors1.xml",
        "application/vnd.ms-office.chartcolorstyle+xml",
    ),
    (
        "/xl/charts/chartEx1.xml",
        "application/vnd.ms-office.chartex+xml",
    ),
    (
        "/ppt/handoutMasters/handoutMaster1.xml",
        ct::PML_HANDOUT_MASTER,
    ),
    ("/ppt/presProps.xml", ct::PML_PRES_PROPS),
    ("/ppt/viewProps.xml", ct::PML_VIEW_PROPS),
    ("/ppt/embeddings/book1.xlsx", ct::SML_SHEET),
    (
        "/ppt/authors.xml",
        "application/vnd.ms-powerpoint.authors+xml",
    ),
    (
        "/ppt/comments/modernComment1.xml",
        "application/vnd.ms-powerpoint.comments+xml",
    ),
    ("/word/glossary/document.xml", ct::WML_DOCUMENT_GLOSSARY),
    ("/word/vbaData.xml", ct::WML_VBA_DATA),
    ("/word/embeddings/package1.bin", ct::OFC_PACKAGE),
];

fn source(matching: bool) -> Vec<u8> {
    use std::fmt::Write;
    let mut types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="{}"/><Override PartName="/word/document.xml" ContentType="{}"/><!--retain--><Override PartName="/other.xml" ContentType="application/other"><![CDATA[ ]]>&#x9;</Override>"#,
        ct::OPC_RELATIONSHIPS,
        ct::WML_DOCUMENT
    );
    for &(name, kind) in PARTS {
        let ty = if matching { kind } else { "application/old" };
        write!(types, "<Override PartName='{name}' ContentType='{ty}'/>").unwrap();
    }
    types.push_str("</Types>");
    with_manifest(&types)
}

fn with_manifest(types: &str) -> Vec<u8> {
    let mut zip = StreamingArchiveWriter::new(Default::default());
    zip.write_stored("[Content_Types].xml", types.as_bytes())
        .unwrap();
    zip.write_stored("_rels/.rels",br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#).unwrap();
    zip.write_stored("word/document.xml", b"<doc/>").unwrap();
    zip.finish_to_bytes().unwrap()
}

#[test]
fn both_manifest_planners_reuse_or_replace_only_unused_overrides() {
    let limits = SourceLimits::default();
    for matching in [true, false] {
        let mut package = OpcPackage::from_bytes(&source(matching), limits).unwrap();
        let before = package.source_content_types(limits).unwrap();
        let names: Vec<_> = PARTS
            .iter()
            .map(|(path, _)| PackURI::new(*path).unwrap())
            .collect();
        let specs: Vec<_> = names
            .iter()
            .zip(PARTS)
            .map(|(part, (_, kind))| (part, *kind))
            .collect();
        let edits: Vec<_> = specs
            .iter()
            .map(|&(part_name, content_type)| ContentTypeEdit {
                part_name,
                content_type,
            })
            .collect();
        let direct = before
            .with_part_overrides(&specs, limits.max_content_types_bytes())
            .unwrap();
        let planned = before.plan_edit(&edits, &[], limits).unwrap();
        assert_eq!(planned.is_noop(), matching);
        assert_eq!(planned.mapping_count(), before.mapping_count());
        let after = planned.materialize(limits).unwrap();
        assert_eq!(direct.bytes(), after.bytes());
        assert_eq!(before.bytes() == after.bytes(), matching);
        for &(name, ty) in &specs {
            package
                .try_add_part(Box::new(BlobPart::new(
                    name.clone(),
                    ty.to_owned(),
                    b"<part/>".to_vec(),
                )))
                .unwrap();
        }
        let current = package.source_content_types(limits).unwrap();
        package
            .try_replace_content_types(current.bytes(), &after, limits)
            .unwrap();
        let mut saved = Vec::new();
        package.write_to(&mut saved).unwrap();
        let mut reopened = OpcPackage::from_bytes(&saved, limits).unwrap();
        let published = reopened.source_content_types(limits).unwrap();
        assert!(published.bytes() == after.bytes());
        assert!(
            published
                .with_part_overrides(&specs, limits.max_content_types_bytes())
                .is_err()
        );
        for &(name, ty) in &specs {
            assert_eq!(reopened.get_part(name).unwrap().content_type(), ty);
            assert!(reopened.remove_part(name));
        }
        let current = reopened.source_content_types(limits).unwrap();
        reopened
            .try_replace_content_types_bytes(current.bytes(), before.bytes_arc(), limits)
            .unwrap();
        assert!(reopened.source_content_types(limits).unwrap().bytes() == before.bytes());
    }
}

#[test]
fn source_topology_measures_publishes_and_reverses_the_same_overrides() {
    for parts in PARTS.chunks(64) {
        check_source_topology(parts);
    }
}

fn check_source_topology(parts: &[(&str, &str)]) {
    let limits = SourceLimits::default();
    let open = |bytes| {
        SourceBackedPackage::from_vec(bytes, limits, SourceCacheLimits::default(), None).unwrap()
    };
    for matching in [true, false] {
        let input = source(matching);
        let before = OpcPackage::from_bytes(&input, limits)
            .unwrap()
            .source_content_types(limits)
            .unwrap();
        let owner = PackURI::new("/").unwrap();
        let package = open(input);
        let plan = || {
            let mut plan = SourceTopologyPlan::new();
            for &(name, ty) in parts {
                plan.try_add_part(PackURI::new(name).unwrap(), ty, b"<part/>".to_vec())
                    .unwrap();
            }
            plan
        };
        let (_, len) = package.topology_metadata_lengths(&owner, plan()).unwrap();
        let mut saved = Vec::new();
        package
            .write_topology_to_stream(&mut saved, plan())
            .unwrap();
        let after = OpcPackage::from_bytes(&saved, limits)
            .unwrap()
            .source_content_types(limits)
            .unwrap();
        assert_eq!(len, after.bytes().len());
        assert_eq!(before.bytes() == after.bytes(), matching);
        let mut reverse = SourceTopologyPlan::new();
        for &(name, ty) in parts {
            let name = PackURI::new(name).unwrap();
            assert_eq!(after.part_content_type(&name), Some(ty));
            reverse.try_remove_part(name).unwrap();
        }
        reverse
            .try_restore_content_types_xml(after.bytes_arc(), before.bytes_arc())
            .unwrap();
        let mut restored = Vec::new();
        open(saved)
            .write_topology_to_stream(&mut restored, reverse)
            .unwrap();
        assert!(
            OpcPackage::from_bytes(&restored, limits)
                .unwrap()
                .source_content_types(limits)
                .unwrap()
                .bytes()
                == before.bytes()
        );
    }
}

#[test]
fn ordinary_part_creation_and_inverse_preserve_the_manifest() {
    use litchi_opc::patch::{ContentTypesChange, PartChange, PartState, PublicationPolicy};
    let limits = SourceLimits::default();
    for matching in [true, false] {
        let original = OpcPackage::from_bytes(&source(matching), limits).unwrap();
        let before = original.source_content_types(limits).unwrap();
        for &(path, kind) in PARTS {
            let name = PackURI::new(path).unwrap();
            let mut package = original.clone();
            package
                .try_add_part(Box::new(BlobPart::new(
                    name.clone(),
                    kind.to_owned(),
                    b"<part/>".to_vec(),
                )))
                .unwrap();
            let expected = before
                .with_part_overrides(&[(&name, kind)], limits.max_content_types_bytes())
                .unwrap();
            assert!(
                package.source_content_types(limits).unwrap().bytes() == expected.bytes(),
                "{path}"
            );
            let policy = PublicationPolicy::TrackSource;
            let state =
                PartState::read(&package, package.get_part(&name).unwrap(), policy).unwrap();
            let delta = PartChange {
                name: name.clone(),
                before: None,
                after: Some(state),
            };
            let patch = ContentTypesChange::between(&original, &package, &[delta])
                .unwrap()
                .unwrap();
            let mut restored = package.clone();
            assert!(restored.remove_part(&name));
            patch
                .inverse()
                .apply_to(&package, &mut restored, policy)
                .unwrap();
            assert!(
                restored.source_content_types(limits).unwrap().bytes() == before.bytes(),
                "{path}"
            );
        }
    }
}

const KEPT: &str = "<ct:Override PartName='/other.xml' ContentType='application/other'> <![CDATA[ ]]> <!--keep--> </ct:Override>";

fn paired_types() -> litchi_opc::OwnedContentTypes {
    let types = format!(
        r#"<ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types"><ct:Default Extension='rels' ContentType='{}'/><ct:Override PartName='/word/document.xml' ContentType='{}'/>{KEPT}<ct:Override PartName='/docProps/app.xml' ContentType='application/old'>
<!--replace-->&#32;<![CDATA[
 ]]> </ct:Override><ct:Default Extension='bin' ContentType='application/old'></ct:Default></ct:Types>"#,
        ct::OPC_RELATIONSHIPS,
        ct::WML_DOCUMENT
    );
    manifest_token(&types)
}

fn manifest_token(types: &str) -> litchi_opc::OwnedContentTypes {
    let limits = SourceLimits::default();
    OpcPackage::from_bytes(&with_manifest(types), limits)
        .unwrap()
        .source_content_types(limits)
        .unwrap()
}

#[test]
fn planned_replacement_removes_the_entire_paired_mapping() {
    let before = paired_types();
    let name = PackURI::new("/docProps/app.xml").unwrap();
    let limits = SourceLimits::default();
    let edit = ContentTypeEdit {
        part_name: &name,
        content_type: ct::OFC_EXTENDED_PROPERTIES,
    };
    let plan = before
        .plan_edit_with_defaults(&[edit], &[], &["bin"], limits)
        .unwrap();
    let (len, events) = (plan.final_len(), plan.event_count());
    let after = plan.materialize(limits).unwrap();
    let xml = std::str::from_utf8(after.bytes()).unwrap();
    assert!(xml.contains(KEPT));
    assert!(!xml.contains("replace") && !xml.contains("application/old"));
    assert_eq!(
        after.part_content_type(&name),
        Some(ct::OFC_EXTENDED_PROPERTIES)
    );
    assert_eq!(len, after.bytes().len());
    assert_eq!(
        events,
        after.plan_edit(&[], &[], limits).unwrap().event_count()
    );
}

#[test]
fn direct_removal_keeps_unrelated_paired_mappings() {
    let before = paired_types();
    let name = PackURI::new("/docProps/APP.xml").unwrap();
    let after = before.without_part_overrides_only(&[name], 4096).unwrap();
    let xml = std::str::from_utf8(after.bytes()).unwrap();
    assert!(xml.contains(KEPT) && xml.contains("</ct:Default>"));
    assert!(!xml.contains("replace") && !xml.contains("/docProps/app.xml"));
}

#[test]
fn adding_an_uncovered_property_part_preserves_unused_declarations() {
    let limits = SourceLimits::default();
    let mut package = OpcPackage::from_bytes(&source(true), limits).unwrap();
    let name = PackURI::new("/properties/core.xml").unwrap();
    package
        .try_add_part(Box::new(BlobPart::new(
            name.clone(),
            ct::OPC_CORE_PROPERTIES.into(),
            b"<part/>".to_vec(),
        )))
        .unwrap();
    let after = package.source_content_types(limits).unwrap();
    assert_eq!(
        after.part_content_type(&name),
        Some(ct::OPC_CORE_PROPERTIES)
    );
    assert!(
        std::str::from_utf8(after.bytes())
            .unwrap()
            .contains("<!--retain-->")
    );
    assert!(after.has_part_override(&PackURI::new("/other.xml").unwrap()));
}

#[test]
fn removal_counts_whitespace_joined_across_adjacent_mappings() {
    let limits = SourceLimits::default();
    let name = PackURI::new("/docProps/app.xml").unwrap();
    let other = PackURI::new("/other.xml").unwrap();
    let original = paired_types();
    let raw = std::str::from_utf8(original.bytes()).unwrap();
    let source = manifest_token(
        &raw.replace(KEPT, &format!("\n{KEPT}"))
            .replace("</ct:Override><ct:Default", "</ct:Override>\n<ct:Default"),
    );
    for replace in [false, true] {
        let edit = ContentTypeEdit {
            part_name: &name,
            content_type: ct::OFC_EXTENDED_PROPERTIES,
        };
        let additions = replace.then_some(edit);
        let plan = || {
            source
                .plan_edit(additions.as_slice(), &[other.clone(), name.clone()], limits)
                .unwrap()
        };
        let after = plan().materialize(limits).unwrap();
        let measured = after.plan_edit(&[], &[], limits).unwrap().event_count();
        assert_eq!(plan().event_count(), measured);
        let exact = SourceLimits::builder()
            .max_events(measured)
            .unwrap()
            .build()
            .unwrap();
        assert!(plan().materialize(exact).is_ok());
    }
}
