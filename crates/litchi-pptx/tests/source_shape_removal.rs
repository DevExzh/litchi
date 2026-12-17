//! Shape removal across the eager and source-backed primary APIs.

use std::collections::BTreeMap;
use std::num::{NonZeroU64, NonZeroUsize};
use std::sync::Arc;

use litchi_core::{
    Budget, CancellationSource, ExecutionContext, ExecutionLimits, Limits as CoreLimits,
    OwnedSource, Position, Resource,
};
use litchi_opc::constants::relationship_type as rt;
use litchi_opc::{BlobPart, OpcPackage, PackURI, PackageWriter, SourceLimits, TargetMode};
use litchi_pptx::Package;
use litchi_pptx::builder::Builder;
use litchi_pptx::shape::Scene;
use litchi_pptx::source::{Package as SourcePackage, Patch as SourcePatch};
use soapberry_zip::office::{ArchiveReader, StreamingArchiveWriter};

const SLIDE: &str = "ppt/slides/slide1.xml";
const SLIDE_RELS: &str = "ppt/slides/_rels/slide1.xml.rels";
const UNUSED_MEDIA: &str = "ppt/media/unused-shape-removal.bin";
const P14: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const SHOW_EVENTS_URI: &str = "{E180D4A7-C9FB-4DFB-919C-405C955672EB}";

fn fixture(slide_count: usize, shape_count: usize) -> Vec<u8> {
    let mut builder = Builder::new().unwrap();
    for slide_index in 0..slide_count {
        let slide = builder.presentation().unwrap().add_slide().unwrap();
        for shape_index in 0..shape_count {
            slide.add_text_box(
                &format!("slide {slide_index} shape {shape_index}"),
                (shape_index as i64) * 10,
                (shape_index as i64) * 20,
                914_400,
                457_200,
            );
        }
    }
    builder.build().unwrap().to_bytes().unwrap()
}

fn open_source(bytes: &[u8]) -> SourcePackage {
    SourcePackage::from_read_at(Arc::new(OwnedSource::new(bytes.to_vec()))).unwrap()
}

fn managed_context(memory: u64) -> (Budget, CancellationSource, ExecutionContext) {
    let budget = Budget::root(
        "pptx-source-shape-removal-test",
        CoreLimits::new(memory, u64::MAX, u64::MAX, u64::MAX, u64::MAX, u64::MAX),
    );
    let (cancellation_source, cancellation) = CancellationSource::pair();
    let limits = ExecutionLimits::new(
        NonZeroUsize::new(1).unwrap(),
        NonZeroUsize::new(1).unwrap(),
        NonZeroU64::new(memory.max(1)).unwrap(),
        0,
    )
    .unwrap();
    (
        budget.clone(),
        cancellation_source,
        ExecutionContext::new(budget, cancellation, limits),
    )
}

fn members(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let archive =
        ArchiveReader::new(bytes, soapberry_zip::office::ArchiveLimits::default()).unwrap();
    archive
        .file_names()
        .map(|name| (name.to_owned(), archive.read(name).unwrap()))
        .collect()
}

fn member(bytes: &[u8], name: &str) -> Vec<u8> {
    ArchiveReader::new(bytes, soapberry_zip::office::ArchiveLimits::default())
        .unwrap()
        .read(name)
        .unwrap()
}

fn rewrite_slide(bytes: &[u8], transform: impl FnOnce(Vec<u8>) -> Vec<u8>) -> Vec<u8> {
    rewrite_member(bytes, SLIDE, transform)
}

fn rewrite_member(bytes: &[u8], part: &str, transform: impl FnOnce(Vec<u8>) -> Vec<u8>) -> Vec<u8> {
    let archive =
        ArchiveReader::new(bytes, soapberry_zip::office::ArchiveLimits::default()).unwrap();
    let names = archive.file_names().map(str::to_owned).collect::<Vec<_>>();
    let mut transform = Some(transform);
    let mut writer =
        StreamingArchiveWriter::new(soapberry_zip::office::StreamingArchiveLimits::default());
    for name in names {
        let payload = archive.read(&name).unwrap();
        if name == part {
            writer
                .write_stored(&name, &transform.take().unwrap()(payload))
                .unwrap();
        } else {
            writer.write_stored(&name, &payload).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}

fn inject(bytes: &[u8], marker: &str, extra: &str) -> Vec<u8> {
    rewrite_slide(bytes, |payload| {
        let xml = String::from_utf8(payload).unwrap();
        assert_eq!(
            xml.matches(marker).count(),
            1,
            "fixture marker must be unique"
        );
        xml.replacen(marker, &format!("{extra}{marker}"), 1)
            .into_bytes()
    })
}

fn shape_ids(bytes: &[u8]) -> Vec<u32> {
    let xml = member(bytes, SLIDE);
    Scene::read(&xml, litchi_pptx::shape::Limits::DEFAULT)
        .unwrap()
        .iter()
        .map(|shape| shape.id().unwrap())
        .collect()
}

fn eager_texts(package: &Package) -> Vec<String> {
    package
        .presentation()
        .unwrap()
        .slide(0)
        .unwrap()
        .unwrap()
        .shapes()
        .unwrap()
        .iter()
        .map(|shape| shape.text().unwrap_or_default().to_owned())
        .collect()
}

fn source_texts(package: &SourcePackage) -> Vec<String> {
    package
        .presentation()
        .unwrap()
        .slide(Position::new(0))
        .unwrap()
        .scene()
        .unwrap()
        .iter()
        .map(|shape| shape.view().text().unwrap_or_default().to_owned())
        .collect()
}

fn transported(patch: &SourcePatch) -> SourcePatch {
    SourcePatch::from_bytes(&patch.to_bytes().unwrap()).unwrap()
}

fn replace_same_width(mut bytes: Vec<u8>, from: &[u8], to: &[u8]) -> Vec<u8> {
    assert_eq!(from.len(), to.len());
    let mut cursor = 0;
    let mut replaced = false;
    while let Some(offset) = bytes[cursor..]
        .windows(from.len())
        .position(|window| window == from)
    {
        let start = cursor + offset;
        bytes[start..start + from.len()].copy_from_slice(to);
        cursor = start + to.len();
        replaced = true;
    }
    assert!(replaced, "test payload did not contain the expected bytes");
    bytes
}

fn with_unused_relationship(bytes: &[u8]) -> (Vec<u8>, Vec<u8>) {
    let payload = b"unused relationship resource".to_vec();
    let mut package = OpcPackage::from_bytes(bytes, SourceLimits::default()).unwrap();
    package
        .try_add_part(Box::new(BlobPart::new(
            PackURI::new(format!("/{UNUSED_MEDIA}")).unwrap(),
            "application/octet-stream".to_owned(),
            payload.clone(),
        )))
        .unwrap();
    package
        .get_part_mut(&PackURI::new(format!("/{SLIDE}")).unwrap())
        .unwrap()
        .rels_mut()
        .try_add_relationship(
            rt::IMAGE.to_owned(),
            "../media/unused-shape-removal.bin".to_owned(),
            "rIdUnusedShapeRemoval".to_owned(),
            TargetMode::Internal,
        )
        .unwrap();
    (PackageWriter::to_bytes(&package).unwrap(), payload)
}

fn with_grouped_first_shape(bytes: &[u8]) -> Vec<u8> {
    rewrite_slide(bytes, |payload| {
        let scene = Scene::read(&payload, litchi_pptx::shape::Limits::DEFAULT).unwrap();
        let shape = scene.roots().next().unwrap();
        let id = shape.id().unwrap();
        let span = shape.common().span().unwrap();
        let start = usize::try_from(span.start()).unwrap();
        let end = usize::try_from(span.end().unwrap()).unwrap();
        let original = std::str::from_utf8(&payload[start..end]).unwrap();
        let group = format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{}" name="Removal group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>{original}</p:grpSp>"#,
            id.saturating_add(100)
        );
        let mut replacement = payload;
        replacement.splice(start..end, group.as_bytes().iter().copied());
        replacement
    })
}

fn with_grouped_first_shape_and_internal_connector(bytes: &[u8]) -> Vec<u8> {
    rewrite_slide(bytes, |payload| {
        let scene = Scene::read(&payload, litchi_pptx::shape::Limits::DEFAULT).unwrap();
        let shape = scene.roots().next().unwrap();
        let id = shape.id().unwrap();
        let span = shape.common().span().unwrap();
        let start = usize::try_from(span.start()).unwrap();
        let end = usize::try_from(span.end().unwrap()).unwrap();
        let original = std::str::from_utf8(&payload[start..end]).unwrap();
        let group_id = id.saturating_add(100);
        let connector_id = id.saturating_add(101);
        let group = format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{group_id}" name="Removal group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>{original}<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{connector_id}" name="Internal connector"/><p:cNvCxnSpPr><a:stCxn id="{id}" idx="0"/><a:endCxn id="{id}" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp></p:grpSp>"#
        );
        let mut replacement = payload;
        replacement.splice(start..end, group.as_bytes().iter().copied());
        replacement
    })
}

fn assert_source_remove_refused(bytes: &[u8]) {
    let source = open_source(bytes);
    let original = source.to_bytes().unwrap();
    let result = source.edit().and_then(|mut edit| {
        edit.remove_shape(0, 0_usize).map(|changed| {
            assert!(changed);
        })
    });
    assert!(result.is_err());
    assert_eq!(source.to_bytes().unwrap(), original);
}

#[test]
fn eager_and_source_remove_one_plain_top_level_shape() {
    let before = fixture(1, 2);

    let mut eager = Package::from_reader(std::io::Cursor::new(before.clone())).unwrap();
    let mut eager_edit = eager.edit().unwrap();
    assert!(eager_edit.remove_shape(0, 0_usize).unwrap());
    eager = eager_edit.commit().unwrap().into_package();
    assert_eq!(eager_texts(&eager).len(), 1);
    assert!(eager_texts(&eager)[0].contains("shape 1"));

    let source = open_source(&before);
    let mut source_edit = source.edit().unwrap();
    assert!(source_edit.remove_shape(0, 0_usize).unwrap());
    let source_after = source_edit.commit().unwrap().into_package();
    assert_eq!(source_texts(&source_after), ["slide 0 shape 1"]);
}

#[test]
fn source_shape_removal_patch_transports_inverts_and_reopens() {
    let before = fixture(1, 2);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).unwrap());
    let (after, patch) = edit.commit().unwrap().into_parts();
    let patch = transported(&patch);
    let after_bytes = after.to_bytes().unwrap();

    assert_eq!(
        source
            .apply(&patch)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        after_bytes
    );
    let inverse = transported(&patch.inverse());
    let restored = open_source(&after_bytes)
        .apply(&inverse)
        .unwrap()
        .into_package();
    assert_eq!(members(&restored.to_bytes().unwrap()), members(&before));
}

#[test]
fn source_shape_removal_composes_set_add_and_remove() {
    let before = fixture(1, 3);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.set_shape_text(0, 0_usize, "updated").unwrap());
    edit.add_text_box(0, "added", (1, 2, 300_000, 200_000))
        .unwrap();
    assert!(edit.remove_shape(0, 1_usize).unwrap());
    let (after, patch) = edit.commit().unwrap().into_parts();
    let patch = transported(&patch);
    assert_eq!(
        source
            .apply(&patch)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        after.to_bytes().unwrap()
    );
    let inverse = transported(&patch.inverse());
    assert_eq!(
        members(
            &open_source(&after.to_bytes().unwrap())
                .apply(&inverse)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
        ),
        members(&before)
    );

    assert_eq!(
        source_texts(&after),
        ["updated", "slide 0 shape 2", "added"]
    );
}

#[test]
fn source_shape_removal_then_add_replaces_removed_highest_id() {
    let before = fixture(1, 2);
    let ids = shape_ids(&before);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 1_usize).unwrap());
    let added_id = edit
        .add_text_box(0, "replacement", (1, 2, 300_000, 200_000))
        .unwrap();
    assert_eq!(added_id, ids[1]);

    let (after, patch) = edit.commit().unwrap().into_parts();
    let patch = transported(&patch);
    let after_bytes = after.to_bytes().unwrap();
    assert_eq!(
        source
            .apply(&patch)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        after_bytes
    );
    assert_eq!(source_texts(&after), ["slide 0 shape 0", "replacement"]);

    let inverse = transported(&patch.inverse());
    let restored = open_source(&after_bytes)
        .apply(&inverse)
        .unwrap()
        .into_package();
    assert_eq!(members(&restored.to_bytes().unwrap()), members(&before));
}

#[test]
fn source_v4_rejects_an_added_id_colliding_with_a_dangling_timing_reference() {
    let base = fixture(1, 2);
    let ids = shape_ids(&base);
    let dangling_id = ids[1] + 1;
    let before = inject(
        &base,
        "</p:sld>",
        &format!(
            r#"<p:timing><p:tnLst><p:par><p:cTn id="1"><p:stCondLst><p:cond evt="onClick"><p:tgtEl><p:spTgt spid="{dangling_id}"/></p:tgtEl></p:cond></p:stCondLst></p:cTn></p:par></p:tnLst></p:timing>"#
        ),
    );
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).unwrap());
    let added_id = edit
        .add_text_box(0, "safe", (1, 2, 300_000, 200_000))
        .unwrap();
    assert_eq!(added_id, dangling_id + 1);
    let (_, patch) = edit.commit().unwrap().into_parts();

    let forged = replace_same_width(
        replace_same_width(
            patch.to_bytes().unwrap(),
            format!(r#"id="{added_id}""#).as_bytes(),
            format!(r#"id="{dangling_id}""#).as_bytes(),
        ),
        format!("Text Box {added_id}").as_bytes(),
        format!("Text Box {dangling_id}").as_bytes(),
    );
    assert!(SourcePatch::from_bytes(&forged).is_err());
    assert_eq!(source.to_bytes().unwrap(), before);
}

#[test]
fn managed_shape_removal_admission_keeps_prior_stage_and_releases_on_drop() {
    const MEMORY: u64 = 16 * 1024 * 1024;
    let before = fixture(1, 3);
    let (budget, _cancellation, context) = managed_context(MEMORY);
    let source = SourcePackage::from_read_at_with_options(
        Arc::new(OwnedSource::new(before.clone())),
        litchi_pptx::OpenOptions::default()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .unwrap();
    let mut edit = source.edit().unwrap();
    assert!(edit.set_shape_text(0, 0_usize, "kept").unwrap());

    let used = budget.used(Resource::Memory);
    let pressure = budget.reserve(Resource::Memory, MEMORY - used).unwrap();
    assert!(edit.remove_shape(0, 1_usize).is_err());
    drop(pressure);

    let changed = edit.commit().unwrap().into_package();
    assert_eq!(
        source_texts(&changed),
        ["kept", "slide 0 shape 1", "slide 0 shape 2"]
    );
    assert_eq!(source.to_bytes().unwrap(), before);
    drop(changed);
    drop(source);
    assert_eq!(budget.used(Resource::Memory), 0);
}

#[test]
fn managed_shape_removal_cancellation_leaves_edit_unpublished_and_releases_on_drop() {
    const MEMORY: u64 = 16 * 1024 * 1024;
    let before = fixture(1, 2);
    let (budget, cancellation, context) = managed_context(MEMORY);
    let source = SourcePackage::from_read_at_with_options(
        Arc::new(OwnedSource::new(before)),
        litchi_pptx::OpenOptions::default()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .unwrap();
    let mut edit = source.edit().unwrap();
    assert!(edit.set_shape_text(0, 0_usize, "kept").unwrap());
    cancellation.cancel();
    assert!(edit.remove_shape(0, 1_usize).is_err());
    assert!(edit.commit().is_err());
    drop(source);
    assert_eq!(budget.used(Resource::Memory), 0);
}

#[test]
fn shape_removal_accepts_an_xml_declaration() {
    let before = inject(
        &fixture(1, 2),
        "<p:sld",
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
    );

    let mut eager = Package::from_reader(std::io::Cursor::new(before.clone())).unwrap();
    let mut eager_edit = eager.edit().unwrap();
    assert!(eager_edit.remove_shape(0, 0_usize).unwrap());
    eager = eager_edit.commit().unwrap().into_package();
    assert_eq!(eager_texts(&eager).len(), 1);

    let source = open_source(&before);
    let mut source_edit = source.edit().unwrap();
    assert!(source_edit.remove_shape(0, 0_usize).unwrap());
    assert_eq!(
        source_texts(&source_edit.commit().unwrap().into_package()).len(),
        1
    );
}

#[test]
fn removing_the_only_group_child_requires_selecting_its_group() {
    let before = with_grouped_first_shape(&fixture(1, 2));
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 1_usize).is_err());
    assert!(edit.commit().unwrap().patch().is_noop());
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0usize).unwrap());
    let after = edit.commit().unwrap().into_package();
    assert_eq!(source_texts(&after), ["slide 0 shape 1"]);
    assert_eq!(source.to_bytes().unwrap(), before);
}

#[test]
fn removing_a_group_removes_its_internal_connector_with_it() {
    let before = with_grouped_first_shape_and_internal_connector(&fixture(1, 2));
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).unwrap());
    let after = edit.commit().unwrap().into_package();
    assert_eq!(source_texts(&after), ["slide 0 shape 1"]);
}

#[test]
fn removing_a_group_refuses_a_retained_connector_to_its_child() {
    let base = fixture(1, 2);
    let child_id = shape_ids(&base)[0];
    let grouped = with_grouped_first_shape(&base);
    let connector = format!(
        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{}" name="Retained connector"/><p:cNvCxnSpPr><a:stCxn id="{child_id}" idx="0"/><a:endCxn id="{child_id}" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#,
        child_id.saturating_add(200)
    );
    let before = inject(&grouped, "</p:spTree>", &connector);
    assert_source_remove_refused(&before);
}

#[test]
fn shape_removal_refuses_all_powerpoint_show_event_targets() {
    let shape_id = shape_ids(&fixture(1, 2))[0];
    let events = [
        format!(r#"<p14:triggerEvt type="onClick" time="1" objId="{shape_id}"/>"#),
        format!(r#"<p14:playEvt time="1" objId="{shape_id}"/>"#),
        format!(r#"<p14:stopEvt time="1" objId="{shape_id}"/>"#),
        format!(r#"<p14:pauseEvt time="1" objId="{shape_id}"/>"#),
        format!(r#"<p14:resumeEvt time="1" objId="{shape_id}"/>"#),
        format!(r#"<p14:seekEvt time="1" objId="{shape_id}" seek="1"/>"#),
        format!(r#"<p14:nullEvt time="1" objId="{shape_id}"/>"#),
    ];
    for event in events {
        let extension = format!(
            r#"<p:extLst xmlns:p14="{P14}"><p:ext uri="{SHOW_EVENTS_URI}"><p14:showEvtLst>{event}</p14:showEvtLst></p:ext></p:extLst>"#
        );
        let before = inject(&fixture(1, 2), "</p:sld>", &extension);
        let source = open_source(&before);
        let mut edit = source.edit().unwrap();
        assert!(edit.remove_shape(0, 0_usize).is_err(), "event: {event}");
        assert_eq!(source.to_bytes().unwrap(), before);
    }
}

#[test]
fn shape_removal_refuses_a_control_target() {
    let shape_id = shape_ids(&fixture(1, 2))[0];
    let extra = format!(
        r#"<p:controls><p:control spid="{shape_id}" name="Target control" showAsIcon="0" imgW="10" imgH="20"/></p:controls>"#
    );
    let before = inject(&fixture(1, 2), "</p:cSld>", &extra);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).is_err());
    assert_eq!(source.to_bytes().unwrap(), before);
}

#[test]
fn shape_removal_refuses_an_unknown_extension_target() {
    let shape_id = shape_ids(&fixture(1, 2))[0];
    let extra =
        format!(r#"<x:opaque xmlns:x="urn:litchi:future-shape-ref" shapeId="{shape_id}"/>"#);
    let before = inject(&fixture(1, 2), "</p:sld>", &extra);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).is_err());
    assert_eq!(source.to_bytes().unwrap(), before);
}

#[test]
fn shape_removal_refuses_missing_or_invalid_known_reference_identities() {
    let cases = [
        r#"<p:spTgt/>"#,
        r#"<p:spTgt spid="not-a-number"/>"#,
        r#"<a:stCxn/>"#,
        r#"<a:endCxn id="not-a-number"/>"#,
    ];
    for reference in cases {
        let before = inject(&fixture(1, 2), "</p:sld>", reference);
        assert_source_remove_refused(&before);
    }
}

#[test]
fn source_shape_removal_keeps_unused_relationship_resources() {
    let (before, payload) = with_unused_relationship(&fixture(1, 2));
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).unwrap());
    let after = edit.commit().unwrap().into_package().to_bytes().unwrap();

    assert_eq!(member(&after, UNUSED_MEDIA), payload);
    assert_eq!(member(&after, SLIDE_RELS), member(&before, SLIDE_RELS));
    let before_members = members(&before);
    let after_members = members(&after);
    for (name, bytes) in before_members {
        if name != SLIDE {
            assert_eq!(after_members.get(&name), Some(&bytes), "{name}");
        }
    }
}

#[test]
fn source_focused_slide_edit_removal_publishes() {
    let before = fixture(1, 2);
    let editor =
        litchi_pptx::source::Package::from_read_at(Arc::new(OwnedSource::new(before.clone())))
            .unwrap();
    let mut edit = editor.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).unwrap());
    let commit = edit.commit().unwrap();
    let mut output = Vec::new();
    commit.package().write_to(&mut output).unwrap();
    assert_eq!(source_texts(&open_source(&output)), ["slide 0 shape 1"]);
}

#[test]
fn source_multiple_removals_transport_but_retained_name_tampering_does_not() {
    let before = fixture(1, 4);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    edit.remove_shape(0, 3_usize).unwrap();
    edit.remove_shape(0, 1_usize).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let patch = transported(&patch);
    assert_eq!(source_texts(&after), ["slide 0 shape 0", "slide 0 shape 2"]);
    let inverse = transported(&patch.inverse());
    assert_eq!(
        members(
            &open_source(&after.to_bytes().unwrap())
                .apply(&inverse)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
        ),
        members(&before)
    );
    let xml = member(&after.to_bytes().unwrap(), SLIDE);
    let scene = Scene::read(&xml, litchi_pptx::shape::Limits::DEFAULT).unwrap();
    let name = scene.roots().next().unwrap().name().unwrap();
    let needle = format!("name=\"{name}\"");
    let mut wire = patch.to_bytes().unwrap();
    let offset = wire
        .windows(needle.len())
        .rposition(|window| window == needle.as_bytes())
        .unwrap();
    wire[offset + 6] = if wire[offset + 6] == b'Z' { b'Y' } else { b'Z' };
    assert!(SourcePatch::from_bytes(&wire).is_err());
}

#[test]
fn removal_wire_is_explicit_and_cannot_nest_envelopes() {
    let before = fixture(1, 2);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    edit.remove_shape(0, 0_usize).unwrap();
    let (_, patch) = edit.commit().unwrap().into_parts();
    let wire = patch.to_bytes().unwrap();
    assert!(wire.starts_with(b"LPSX0004LPSX0002"));
    assert_eq!(patch.retained_bytes(), wire.len());
    assert!(SourcePatch::from_bytes(&wire[8..]).is_err());
    let mut nested = b"LPSX0004".to_vec();
    nested.extend_from_slice(&wire);
    assert!(SourcePatch::from_bytes(&nested).is_err());
    assert!(
        transported(&patch)
            .inverse()
            .to_bytes()
            .unwrap()
            .starts_with(b"LPSX0004")
    );
}

#[test]
fn source_removal_envelope_carries_slide_topology_and_shape_changes() {
    let before = fixture(2, 2);
    let source = open_source(&before);
    let mut edit = source.edit().unwrap();
    edit.remove_shape(0, 0_usize).unwrap();
    edit.remove_slide(Position::new(1)).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let wire = patch.to_bytes().unwrap();
    assert!(wire.starts_with(b"LPSX0004LPSX0003"));
    assert_eq!(patch.retained_bytes(), wire.len());
    let patch = SourcePatch::from_bytes(&wire).unwrap();
    let after_bytes = after.to_bytes().unwrap();
    assert_eq!(
        source
            .apply(&patch)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        after_bytes
    );
    let restored = open_source(&after_bytes)
        .apply(&transported(&patch.inverse()))
        .unwrap()
        .into_package();
    assert_eq!(members(&restored.to_bytes().unwrap()), members(&before));
}

#[test]
fn repeated_group_removals_round_once_and_replay_from_the_original_coordinates() {
    let before = rewrite_slide(&fixture(1, 1), |payload| {
        let scene = Scene::read(&payload, litchi_pptx::shape::Limits::DEFAULT).unwrap();
        let span = scene.roots().next().unwrap().common().span().unwrap();
        let mut group = String::from(concat!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="42" name="Group"/>"#,
            r#"<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>"#,
            r#"<a:off x="0" y="0"/><a:ext cx="100" cy="100"/>"#,
            r#"<a:chOff x="0" y="0"/><a:chExt cx="3" cy="3"/></a:xfrm></p:grpSpPr>"#,
        ));
        for x in 0..3 {
            group.push_str(&format!(
                concat!(
                    r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box"/>"#,
                    r#"<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>"#,
                    r#"<a:off x="{x}" y="0"/><a:ext cx="1" cy="3"/></a:xfrm></p:spPr></p:sp>"#,
                ),
                id = 43 + x,
                x = x,
            ));
        }
        group.push_str("</p:grpSp>");
        let mut result = payload;
        result.splice(
            span.start() as usize..span.end().unwrap() as usize,
            group.bytes(),
        );
        result
    });
    let source = open_source(&before);
    for order in [[3usize, 2], [2, 2]] {
        let mut edit = source.edit().unwrap();
        for index in order {
            assert!(edit.remove_shape(0, index).unwrap());
        }
        let commit = edit.commit().unwrap();
        let patch = transported(commit.patch());
        let after = source.apply(&patch).unwrap().into_package();
        assert_eq!(
            after.to_bytes().unwrap(),
            commit.package().to_bytes().unwrap()
        );
        assert_eq!(
            after
                .apply(&transported(&patch.inverse()))
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap(),
            before
        );
        let scene = after
            .presentation()
            .unwrap()
            .slide(0)
            .unwrap()
            .scene()
            .unwrap();
        assert_eq!(
            scene
                .roots()
                .next()
                .unwrap()
                .view()
                .bounds()
                .unwrap()
                .width(),
            33
        );
    }
}

mod namespace_declarations {
    use super::*;

    const SAMPLE: &[u8] = include_bytes!("../../../test-data/ooxml/pptx/sample.pptx");
    const CONNECTORS: &[u8] =
        include_bytes!("../../../test-data/ooxml/pptx/connectorConnection.pptx");
    const PML: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

    // Vary declarations without changing character data, relationship IDs or
    // embedded payloads. Default namespaces qualify elements only.
    fn spelling(xml: &str, prefix: &str, uri: &str, alias: &str) -> String {
        let ns = if alias.is_empty() {
            String::new()
        } else {
            format!(":{alias}")
        };
        let name = if alias.is_empty() {
            String::new()
        } else {
            format!("{alias}:")
        };
        xml.replace(
            &format!(r#"xmlns:{prefix}="{uri}""#),
            &format!(r#"xmlns{ns}="{uri}""#),
        )
        .replace(&format!("<{prefix}:"), &format!("<{name}"))
        .replace(&format!("</{prefix}:"), &format!("</{name}"))
    }

    fn add_twice(bytes: &[u8], next: u32) -> Vec<u8> {
        let mut package = open_source(bytes);
        for id in [next, next + 1] {
            let mut edit = package.edit().unwrap();
            assert_eq!(edit.add_text_box(0, "New", (0, 0, 100, 100)).unwrap(), id);
            let (updated, patch) = edit.commit().unwrap().into_parts();
            let patch = transported(&patch);
            assert_eq!(
                package
                    .apply(&patch)
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap(),
                updated.to_bytes().unwrap()
            );
            assert_eq!(
                updated
                    .apply(&transported(&patch.inverse()))
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap(),
                package.to_bytes().unwrap()
            );
            package = updated;
        }
        member(&package.to_bytes().unwrap(), SLIDE)
    }

    #[test]
    fn tracked_slides_keep_identity_and_text_under_literal_prefix_rewrites() {
        for (bytes, next) in [(SAMPLE, 2051), (CONNECTORS, 10)] {
            let ids = shape_ids(bytes);
            let texts = source_texts(&open_source(bytes));
            for (prefix, uri) in [("p", PML), ("a", DML)] {
                for alias in [prefix, "other", ""] {
                    let rewritten = rewrite_slide(bytes, |xml| {
                        spelling(std::str::from_utf8(&xml).unwrap(), prefix, uri, alias)
                            .into_bytes()
                    });
                    assert_eq!(shape_ids(&rewritten), ids);
                    assert_eq!(source_texts(&open_source(&rewritten)), texts);
                    add_twice(&rewritten, next);
                }
            }
        }
    }

    const OFFICE: &[u8] =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.pptx");

    fn redeclare(part: &str, tag: &str, uri: &str) -> Vec<u8> {
        rewrite_member(OFFICE, part, |data| {
            let xml = std::str::from_utf8(&data).unwrap();
            assert!(xml.contains(&format!("<{tag}>")));
            xml.replace(&format!("<{tag}>"), &format!(r#"<{tag} xmlns:a="{uri}">"#))
                .into_bytes()
        })
    }

    #[test]
    fn local_declarations_keep_notes_and_scene_text_lexical() {
        for (uri, visible) in [
            (DML.to_owned(), true),
            (DML.replace("/main", "/ma&#x69;n"), false),
        ] {
            let bytes = redeclare("ppt/notesSlides/notesSlide1.xml", "p:txBody", &uri);
            let source = open_source(&bytes);
            let page = source
                .presentation()
                .unwrap()
                .slide(Position::new(0))
                .unwrap()
                .notes()
                .unwrap()
                .unwrap();
            let marker = |text: &str| text.contains("PPT_NOTES_001");
            assert_eq!(page.text().is_some_and(marker), visible);
            assert_eq!(
                page.scene()
                    .views()
                    .any(|shape| shape.text().is_some_and(marker)),
                visible
            );
            let package = Package::from_bytes(&bytes).unwrap();
            let eager = package.presentation().unwrap();
            let slide = eager.slide(0).unwrap().unwrap();
            assert_eq!(
                slide.notes().unwrap().unwrap().text().is_some_and(marker),
                visible
            );
        }
    }

    #[test]
    fn local_declarations_keep_shape_and_cell_text_lexical() {
        for (uri, visible) in [
            (DML.to_owned(), true),
            (DML.replace("/main", "/ma&#105;n"), false),
        ] {
            let bytes = redeclare("ppt/slides/slide3.xml", "a:t", &uri);
            let source = open_source(&bytes);
            let scene = source
                .presentation()
                .unwrap()
                .slide(Position::new(2))
                .unwrap()
                .scene()
                .unwrap();
            let title = scene
                .iter()
                .find(|h| h.view().text_body().unwrap().is_some())
                .unwrap();
            assert_eq!(
                title
                    .view()
                    .text()
                    .unwrap_or_default()
                    .contains("Native table"),
                visible
            );
            assert_eq!(
                title
                    .view()
                    .text_body()
                    .unwrap()
                    .unwrap()
                    .text()
                    .contains("Native table"),
                visible
            );
            let frame = scene
                .iter()
                .find(|h| matches!(h.view(), litchi_pptx::shape::Shape::Table(_)))
                .unwrap();
            let table = frame.table().unwrap();
            let row = table.rows().unwrap()[0];
            let cell = row.cells().unwrap()[0];
            assert_eq!(cell.text().unwrap(), if visible { "Item" } else { "" });
            assert_eq!(
                cell.text_body().unwrap().unwrap().text(),
                if visible { "Item" } else { "" }
            );
        }
    }

    #[test]
    fn unused_undefined_binding_is_readable_but_refuses_id_allocation() {
        let bytes = rewrite_slide(SAMPLE, |data| {
            String::from_utf8(data)
                .unwrap()
                .replace(
                    "<p:spTree>",
                    r#"<p:spTree xmlns:unused="urn:&unresolved;">"#,
                )
                .into_bytes()
        });
        let source = open_source(&bytes);
        assert_eq!(source_texts(&source), source_texts(&open_source(SAMPLE)));
        let mut edit = source.edit().unwrap();
        assert!(matches!(
            edit.add_text_box(0, "New", (0, 0, 100, 100)),
            Err(litchi_pptx::Error::Xml(_))
        ));
        assert_eq!(source.to_bytes().unwrap(), bytes);
    }

    #[test]
    fn malformed_declarations_preserve_read_results_and_error_kinds() {
        for value in ["urn:&unresolved;", "urn:&#x110000;", ""] {
            for prefix in ["unused", "default", "p", "a", "r"] {
                for part in [
                    "ppt/presentation.xml",
                    SLIDE,
                    "ppt/notesSlides/notesSlide1.xml",
                    "ppt/slideLayouts/slideLayout1.xml",
                    "ppt/slideMasters/slideMaster1.xml",
                ] {
                    let bytes = rewrite_member(OFFICE, part, |data| {
                        let mut xml = String::from_utf8(data).unwrap();
                        let start = xml.find("<p:").unwrap();
                        let end = start + xml[start..].find('>').unwrap();
                        let attr = if prefix == "default" {
                            "xmlns".to_string()
                        } else {
                            format!("xmlns:{prefix}")
                        };
                        let needle = format!(" {attr}=\"");
                        if let Some(offset) = xml[start..end].find(&needle) {
                            let begin = start + offset + needle.len();
                            let finish = begin + xml[begin..].find('"').unwrap();
                            xml.replace_range(begin..finish, value);
                        } else {
                            let pos = start + xml[start..].find(' ').unwrap();
                            xml.insert_str(pos, &format!(r#" {attr}="{value}""#));
                        }
                        xml.into_bytes()
                    });
                    let result = SourcePackage::from_read_at(Arc::new(OwnedSource::new(bytes)))
                        .and_then(|s| s.presentation());
                    if part == "ppt/presentation.xml"
                        && matches!(prefix, "p" | "r")
                        && !value.is_empty()
                    {
                        assert!(matches!(
                            result.and_then(|p| p.slide_count()),
                            Err(litchi_pptx::Error::Invalid(_))
                        ));
                        continue;
                    }
                    let presentation = result.unwrap();
                    assert_eq!(presentation.slide_count().unwrap(), 3);
                    let slide = presentation.slide(Position::new(0)).unwrap();
                    let scene = slide.scene();
                    let notes = slide.notes();
                    if part == SLIDE && !(prefix == "default" && value.is_empty()) {
                        if prefix == "p" && !value.is_empty() {
                            assert!(matches!(scene, Err(litchi_pptx::Error::Invalid(_))));
                        } else {
                            assert!(matches!(
                                scene,
                                Err(litchi_pptx::Error::MarkupCompatibility(_))
                            ));
                        }
                        assert!(matches!(
                            notes,
                            Err(litchi_pptx::Error::MarkupCompatibility(_))
                        ));
                        continue;
                    }
                    assert_eq!(scene.unwrap().len(), 2);
                    match (part, prefix, value) {
                        ("ppt/notesSlides/notesSlide1.xml", "p", _)
                        | ("ppt/notesSlides/notesSlide1.xml", "a", "")
                        | ("ppt/presentation.xml", "p" | "a" | "r", "") => {
                            assert!(matches!(notes, Err(litchi_pptx::Error::Invalid(_))));
                        },
                        ("ppt/notesSlides/notesSlide1.xml", "a", _) => {
                            assert!(notes.unwrap().unwrap().text().is_none());
                        },
                        _ => assert!(
                            notes
                                .unwrap()
                                .unwrap()
                                .text()
                                .unwrap()
                                .contains("PPT_NOTES_001")
                        ),
                    }
                }
            }
        }
    }
}

fn assert_published_source_patch(
    source: &SourcePackage,
    after: &SourcePackage,
    patch: &SourcePatch,
) {
    let before = source.to_bytes().unwrap();
    let published = after.to_bytes().unwrap();
    let forward = transported(patch);
    let inverse = transported(&patch.inverse());
    let applied = source.apply(&forward).unwrap().into_package();
    assert_eq!(applied.to_bytes().unwrap(), published);
    assert_eq!(
        applied
            .apply(&inverse)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        before
    );
    assert_eq!(
        members(
            &open_source(&published)
                .apply(&inverse)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
        ),
        members(&before)
    );
}

fn connector_deck(tag: &str, main: &str) -> Vec<u8> {
    let before = fixture(1, 2);
    let target = shape_ids(&before)[0];
    let connector = format!(
        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="8" name="Connector"/><p:cNvCxnSpPr><d:{tag} xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/{main}" id="{target}" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>"#
    );
    inject(&before, "</p:spTree>", &connector)
}

#[test]
fn connector_targets_are_protected_at_staging_in_both_editors() {
    for tag in ["stCxn", "endCxn"] {
        for spelling in ["main", "m&#97;in", "ma&#x69;n"] {
            let bytes = connector_deck(tag, spelling);
            let source = open_source(&bytes);
            let mut edit = source.edit().unwrap();
            let text = edit.set_shape_text(0, 1usize, "kept");
            // A part declaring a namespace with character references takes
            // no text edit.
            let literal = spelling == "main";
            assert_eq!(text.is_ok(), literal, "{text:?}");
            let error = edit.remove_shape(0, 0usize).unwrap_err();
            assert_eq!(
                error.refusal().unwrap().kind(),
                litchi_core::edit::RefusalKind::UnsupportedTarget
            );
            let (after, patch) = edit.commit().unwrap().into_parts();
            assert_eq!(source_texts(&after)[1] == "kept", literal);
            assert_published_source_patch(&source, &after, &patch);
            assert_eq!(source.to_bytes().unwrap(), bytes);

            let eager = Package::from_reader(std::io::Cursor::new(bytes)).unwrap();
            let mut edit = eager.edit().unwrap();
            let error = edit.remove_shape(0usize, 0usize).unwrap_err();
            assert_eq!(
                error.refusal().unwrap().kind(),
                litchi_core::edit::RefusalKind::UnsupportedTarget
            );
            assert!(edit.commit().unwrap().patch().is_noop());
        }
    }
}

#[test]
fn removal_staging_checks_the_restored_tree_before_publication() {
    let bytes = fixture(1, 2);
    let id = shape_ids(&bytes)[0];
    let duplicate = rewrite_slide(&bytes, |xml| {
        String::from_utf8(xml)
            .unwrap()
            .replacen(r#"<p:cNvPr id="1""#, &format!(r#"<p:cNvPr id="{id}""#), 1)
            .into_bytes()
    });
    assert_ne!(duplicate, bytes);
    assert_source_remove_refused(&duplicate);
    let misplaced = rewrite_slide(&bytes, |xml| {
        String::from_utf8(xml)
            .unwrap()
            .replacen("<p:sp>", "<p:extLst/><p:sp>", 1)
            .into_bytes()
    });
    assert_source_remove_refused(&misplaced);
    let source = open_source(&misplaced);
    let mut edit = source.edit().unwrap();
    assert!(edit.add_text_box(0, "new", (0, 0, 100, 100)).is_err());
    assert!(edit.commit().unwrap().patch().is_noop());
}

#[test]
fn published_shape_edits_and_transfers_replay_in_both_directions() {
    let mut decks = vec![
        fixture(1, 3),
        with_grouped_first_shape_and_internal_connector(&fixture(1, 2)),
    ];
    for tag in ["stCxn", "endCxn"] {
        for spelling in ["main", "m&#97;in", "ma&#x69;n"] {
            decks.push(connector_deck(tag, spelling));
        }
    }
    decks.push(inject(&fixture(1, 2), "</p:spTree>", "<p:extLst/>"));
    decks.push(rewrite_slide(&fixture(1, 2), |xml| {
        let marker =
            r#"<p:spTree xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006">"#;
        String::from_utf8(xml)
            .unwrap()
            .replace("<p:spTree>", marker)
            .into_bytes()
    }));
    decks.push(rewrite_slide(&fixture(1, 2), |xml| {
        String::from_utf8(xml)
            .unwrap()
            .replace(
                "slide 0 shape 0",
                "http://schemas.openxmlformats.org/markup-compatibility/2006",
            )
            .into_bytes()
    }));
    let destination = Package::from_reader(std::io::Cursor::new(fixture(1, 1))).unwrap();
    let original = destination.to_bytes().unwrap();
    let mut published = 0;
    let mut transfers = 0;
    for bytes in decks {
        let source = open_source(&bytes);
        let other = Package::from_reader(std::io::Cursor::new(bytes.clone()))
            .unwrap()
            .opened_presentation()
            .unwrap();
        for index in 0..shape_ids(&bytes).len() {
            for op in 0..5 {
                let mut edit = source.edit().unwrap();
                let staged = match op {
                    0 => edit.remove_shape(0, index).map(|_| ()),
                    1 => edit.set_shape_text(0, index, "new").map(|_| ()),
                    2 => edit.add_text_box(0, "added", (0, 0, 100, 100)).map(|_| ()),
                    3 => edit
                        .remove_shape(0, index)
                        .and_then(|_| edit.add_text_box(0, "new", (0, 0, 100, 100)))
                        .map(|_| ()),
                    _ => edit
                        .add_text_box(0, "new", (0, 0, 100, 100))
                        .and_then(|_| edit.remove_shape(0, index))
                        .map(|_| ()),
                };
                if staged.is_err() {
                    continue;
                }
                let (after, patch) = edit.commit().unwrap().into_parts();
                if op == 1
                    && source
                        .presentation()
                        .unwrap()
                        .slide(0)
                        .unwrap()
                        .scene()
                        .unwrap()
                        .is_rewritten()
                {
                    for direction in [&patch, &patch.inverse()] {
                        let error = direction.to_bytes().unwrap_err();
                        let refusal = error.refusal().unwrap();
                        assert_eq!(
                            refusal.kind(),
                            litchi_core::edit::RefusalKind::UnsupportedOperation
                        );
                        assert_eq!(refusal.operation(), "set_shape_text");
                    }
                    let undo = after.apply(&patch.inverse()).unwrap().into_package();
                    assert!(undo.to_bytes().unwrap() == bytes);
                } else {
                    assert_published_source_patch(&source, &after, &patch);
                    published += 1;
                }
            }
            let mut edit = destination.edit().unwrap();
            if edit.transfer_shape(&other, 0usize, index, 0usize).is_err() {
                continue;
            }
            let (after, patch) = edit.commit().unwrap().into_parts();
            let decode = |patch: &litchi_pptx::opened::Patch| {
                litchi_pptx::opened::Patch::from_bytes(
                    &patch.to_bytes().unwrap(),
                    litchi_pptx::opened::Limits::default(),
                )
                .unwrap()
            };
            let applied = destination.apply(&decode(&patch)).unwrap().into_package();
            assert_eq!(applied.to_bytes().unwrap(), after.to_bytes().unwrap());
            assert_eq!(
                applied
                    .apply(&decode(&patch.inverse()))
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap(),
                original
            );
            transfers += 1;
        }
        assert_eq!(source.to_bytes().unwrap(), bytes);
    }
    // The text edits of the four connector decks that declare a namespace
    // with character references are refused.
    assert!(
        published >= 98 && transfers >= 29,
        "{published} edits, {transfers} transfers"
    );
}

#[test]
fn drawing_ids_skip_tokens_but_reserve_decimal_references() {
    let initial = fixture(1, 2);
    let next = shape_ids(&initial).into_iter().max().unwrap() + 1;
    for (value, expected) in [
        ("_x0000_s1031", next),
        ("CheckBox1", next),
        ("name", next),
        (" +01031 ", 1032),
        ("&#x31;031", 1032),
    ] {
        for prefix in ["main", "ma&#x69;n"] {
            let controls = format!(
                r#"<p:controls><q:control xmlns:q="http://schemas.openxmlformats.org/presentationml/2006/{prefix}" spid="{value}" name="Option"/></p:controls>"#
            );
            let bytes = inject(&initial, "</p:cSld>", &controls);
            let source = open_source(&bytes);
            let mut edit = source.edit().unwrap();
            assert_eq!(
                edit.add_text_box(0, "new", (0, 0, 100, 100)).unwrap(),
                expected
            );
            let (after, patch) = edit.commit().unwrap().into_parts();
            assert_published_source_patch(&source, &after, &patch);
        }
    }
}

#[test]
fn undecodable_bindings_never_enter_the_text_slot_cache() {
    let bytes = rewrite_slide(&fixture(1, 2), |xml| {
        String::from_utf8(xml)
            .unwrap()
            .replace(
                "<p:spTree>",
                r#"<p:spTree xmlns:unused="urn:&unresolved;">"#,
            )
            .into_bytes()
    });
    let source = open_source(&bytes);
    for text in ["plain", "again", "A & B"] {
        let mut edit = source.edit().unwrap();
        assert!(matches!(
            edit.set_shape_text(0, 0usize, text),
            Err(litchi_pptx::Error::Xml(_))
        ));
        assert!(edit.commit().unwrap().patch().is_noop());
    }
    assert_eq!(source.to_bytes().unwrap(), bytes);
}

#[test]
fn a_noncanonical_text_box_can_be_saved_but_never_encoded_as_a_canonical_append() {
    let source = open_source(&fixture(1, 2));
    let original = source.to_bytes().unwrap();
    let mut edit = source.edit().unwrap();
    edit.add_text_box(0, "added", (0, 0, 100, 100)).unwrap();
    edit.set_shape_text(0, 2usize, "two\nlines").unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(
        source_texts(&open_source(&after.to_bytes().unwrap()))[2],
        "two\nlines"
    );
    for direction in [&patch, &patch.inverse()] {
        let error = direction.to_bytes().unwrap_err();
        assert_eq!(
            error.refusal().unwrap().kind(),
            litchi_core::edit::RefusalKind::UnsupportedOperation
        );
    }
    assert!(
        after
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
            == original
    );
}
