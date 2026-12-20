use std::collections::BTreeMap;
use std::io::{self, Write};
use std::num::{NonZeroU64, NonZeroUsize};
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, AtomicUsize, Ordering};

use litchi_core::{
    Budget, CancellationSource, ExecutionContext, ExecutionError, ExecutionLimits, Limits, ReadAt,
    Resource, SourceVersion,
};
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcError, OpcPackage, PackURI};
use litchi_xlsx::{
    Error, Hyperlink, HyperlinkReference, Package, SourceBackedWorkbook, SourceLimits,
};
use soapberry_zip::{PreservationIndex, ZipArchive};

const SML: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const PACKAGE_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const MAIN: &str = "/xl/workbook.xml";
const SHEET: &str = "/xl/worksheets/sheet1.xml";
const SECOND: &str = "/xl/worksheets/sheet2.xml";
const SECOND_MARKER: &str = "source-backed-hyperlink-unselected-sheet-marker";
const EXTERNAL_TARGET: &str = "https://127.0.0.1:9/original?q=1#fragment";
const NEW_EXTERNAL_TARGET: &str = "https://127.0.0.1:9/new?q=2#fragment";

struct CountingSource {
    bytes: Vec<u8>,
    second_marker_offset: usize,
    second_body_marker_reads: AtomicUsize,
    revision: AtomicU64,
}

impl CountingSource {
    fn new(bytes: Vec<u8>) -> Self {
        let second_marker_offset = bytes
            .windows(SECOND_MARKER.len())
            .position(|window| window == SECOND_MARKER.as_bytes())
            .expect("second worksheet marker is stored in archive");
        Self {
            bytes,
            second_marker_offset,
            second_body_marker_reads: AtomicUsize::new(0),
            revision: AtomicU64::new(0),
        }
    }

    fn changed(&self) {
        self.revision.fetch_add(1, Ordering::SeqCst);
    }
}

impl ReadAt for CountingSource {
    fn len(&self) -> io::Result<u64> {
        Ok(self.bytes.len() as u64)
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
        let offset = usize::try_from(offset)
            .map_err(|_| io::Error::new(io::ErrorKind::InvalidInput, "offset too large"))?;
        if offset >= self.bytes.len() {
            return Ok(0);
        }
        let end = offset.saturating_add(output.len()).min(self.bytes.len());
        if offset < self.second_marker_offset + SECOND_MARKER.len()
            && self.second_marker_offset < end
        {
            self.second_body_marker_reads.fetch_add(1, Ordering::SeqCst);
        }
        output[..end - offset].copy_from_slice(&self.bytes[offset..end]);
        Ok(end - offset)
    }

    fn version(&self) -> io::Result<SourceVersion> {
        Ok(SourceVersion::new(
            342,
            self.revision.load(Ordering::SeqCst),
        ))
    }
}

struct FailingSink {
    accepted: usize,
    limit: usize,
}

impl Write for FailingSink {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if self.accepted >= self.limit {
            return Err(io::Error::other("injected sink failure"));
        }
        let written = bytes.len().min(self.limit - self.accepted);
        self.accepted += written;
        Ok(written)
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[derive(Debug, PartialEq, Eq)]
struct RawMember {
    local: Vec<u8>,
    central_without_offset: Vec<u8>,
}

fn raw_members(bytes: &[u8]) -> BTreeMap<String, RawMember> {
    let archive = ZipArchive::from_slice(bytes).unwrap().into_zip_archive();
    let mut buffer = vec![0_u8; soapberry_zip::RECOMMENDED_BUFFER_SIZE];
    let index = PreservationIndex::new(
        &archive,
        &mut buffer,
        soapberry_zip::office::ArchiveLimits::default(),
    )
    .unwrap();
    let mut records = archive.entries(&mut buffer);
    index
        .entries()
        .iter()
        .map(|preserved| {
            let record = records.next_entry().unwrap().unwrap();
            let name = record
                .file_path()
                .try_normalize()
                .unwrap()
                .as_ref()
                .to_owned();
            let local = bytes
                [preserved.local_span().start as usize..preserved.local_span().end as usize]
                .to_vec();
            let central_range = preserved.central_record();
            let mut central_without_offset =
                bytes[central_range.start as usize..central_range.end as usize].to_vec();
            central_without_offset[42..46].fill(0);
            (
                name,
                RawMember {
                    local,
                    central_without_offset,
                },
            )
        })
        .collect()
}

fn relationship_signatures(relationships: &litchi_opc::Relationships) -> Vec<String> {
    let mut values = relationships
        .iter()
        .map(|relationship| {
            format!(
                "{}\u{1f}{}\u{1f}{}\u{1f}{:?}",
                relationship.r_id(),
                relationship.reltype(),
                relationship.target_ref(),
                relationship.target_mode()
            )
        })
        .collect::<Vec<_>>();
    values.sort_unstable();
    values
}

fn internal(
    reference: &str,
    location: &str,
    display: Option<&str>,
    tooltip: Option<&str>,
) -> Hyperlink {
    Hyperlink::new(
        HyperlinkReference::new(reference).unwrap(),
        Some(location.to_owned()),
        None,
        display.map(String::from),
        tooltip.map(String::from),
    )
    .unwrap()
}

fn external(
    reference: &str,
    target: &str,
    display: Option<&str>,
    tooltip: Option<&str>,
) -> Hyperlink {
    Hyperlink::new(
        HyperlinkReference::new(reference).unwrap(),
        None,
        Some(target.to_owned()),
        display.map(String::from),
        tooltip.map(String::from),
    )
    .unwrap()
}

fn worksheet_xml() -> String {
    format!(
        r#"<worksheet xmlns="{SML}" xmlns:r="{REL}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" location="Sheet1!B2" display="local"/><hyperlink ref="C3" r:id="rIdHyperlink" display="remote" tooltip="old"/></hyperlinks><extLst><ext uri="urn:opaque"><vendor:opaque xmlns:vendor="urn:vendor">keep</vendor:opaque></ext></extLst></worksheet>"#
    )
}

fn fixture_with_sheet(sheet_xml: String, signed: bool) -> Vec<u8> {
    let sheet_relationships = format!(
        r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rIdHyperlink" Type="{hyperlink}" Target="{EXTERNAL_TARGET}" TargetMode="External"/><Relationship Id="rIdDrawing" Type="{drawing}" Target="../media/opaque.bin"/></Relationships>"#,
        hyperlink = rt::HYPERLINK,
        drawing = rt::DRAWING,
    );
    fixture_with_parts(sheet_xml, Some(sheet_relationships), signed)
}

fn fixture_with_parts(
    sheet_xml: String,
    sheet_relationships: Option<String>,
    signed: bool,
) -> Vec<u8> {
    fixture_with_layout(sheet_xml, sheet_relationships, signed, true)
}

/// Without `rels_default`, the manifest maps each existing relationships
/// part through its own Override instead of a `rels` Default.
fn fixture_with_layout(
    sheet_xml: String,
    sheet_relationships: Option<String>,
    signed: bool,
    rels_default: bool,
) -> Vec<u8> {
    let workbook_xml = format!(
        r#"<workbook xmlns="{SML}" xmlns:r="{REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rIdSheet"/><sheet name="Second" sheetId="2" r:id="rIdSecond"/></sheets></workbook>"#
    );
    let second_xml = format!(
        r#"<worksheet xmlns="{SML}"><sheetData/><!--{SECOND_MARKER}{}--></worksheet>"#,
        "x".repeat(16 * 1024)
    );
    let rels_mapping = if rels_default {
        r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#.to_owned()
    } else {
        let mut overrides = String::new();
        let mut parts = vec!["/_rels/.rels", "/xl/_rels/workbook.xml.rels"];
        if sheet_relationships.is_some() {
            parts.push("/xl/worksheets/_rels/sheet1.xml.rels");
        }
        for part in parts {
            overrides.push_str(&format!(
                r#"<Override PartName="{part}" ContentType="{}"/>"#,
                ct::OPC_RELATIONSHIPS
            ));
        }
        overrides
    };
    let mut content_types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{rels_mapping}<Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="{MAIN}" ContentType="{}"/><Override PartName="{SHEET}" ContentType="{}"/><Override PartName="{SECOND}" ContentType="{}"/>"#,
        ct::SML_SHEET_MAIN,
        ct::SML_WORKSHEET,
        ct::SML_WORKSHEET,
    );
    if signed {
        content_types.push_str(&format!(
            r#"<Override PartName="/_xmlsignatures/origin.sigs" ContentType="{}"/>"#,
            ct::OPC_DIGITAL_SIGNATURE_ORIGIN
        ));
    }
    content_types.push_str("</Types>");

    let root_relationships = if signed {
        format!(
            r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rIdOffice" Type="{office}" Target="xl/workbook.xml"/><Relationship Id="rIdSignature" Type="{signature}" Target="_xmlsignatures/origin.sigs"/></Relationships>"#,
            office = rt::OFFICE_DOCUMENT,
            signature = rt::DIGITAL_SIGNATURE_ORIGIN,
        )
    } else {
        format!(
            r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rIdOffice" Type="{office}" Target="xl/workbook.xml"/></Relationships>"#,
            office = rt::OFFICE_DOCUMENT,
        )
    };
    let workbook_relationships = format!(
        r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rIdSheet" Type="{worksheet}" Target="worksheets/sheet1.xml"/><Relationship Id="rIdSecond" Type="{worksheet}" Target="worksheets/sheet2.xml"/></Relationships>"#,
        worksheet = rt::WORKSHEET,
    );
    let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
        soapberry_zip::office::StreamingArchiveLimits::default(),
    );
    writer
        .write_stored("[Content_Types].xml", content_types.as_bytes())
        .unwrap();
    writer
        .write_stored("_rels/.rels", root_relationships.as_bytes())
        .unwrap();
    writer
        .write_stored("xl/workbook.xml", workbook_xml.as_bytes())
        .unwrap();
    writer
        .write_stored(
            "xl/_rels/workbook.xml.rels",
            workbook_relationships.as_bytes(),
        )
        .unwrap();
    writer
        .write_stored("xl/worksheets/sheet1.xml", sheet_xml.as_bytes())
        .unwrap();
    writer
        .write_stored("xl/worksheets/sheet2.xml", second_xml.as_bytes())
        .unwrap();
    if let Some(sheet_relationships) = sheet_relationships {
        writer
            .write_stored(
                "xl/worksheets/_rels/sheet1.xml.rels",
                sheet_relationships.as_bytes(),
            )
            .unwrap();
    }
    writer
        .write_stored(
            "xl/media/opaque.bin",
            &(0..8 * 1024)
                .map(|value| (value % 251) as u8)
                .collect::<Vec<_>>(),
        )
        .unwrap();
    if signed {
        writer
            .write_stored("_xmlsignatures/origin.sigs", b"<origin/>")
            .unwrap();
    }
    writer.finish_to_bytes().unwrap()
}

fn fixture(signed: bool) -> Vec<u8> {
    fixture_with_sheet(worksheet_xml(), signed)
}

fn eager_links(bytes: &[u8]) -> Vec<Hyperlink> {
    let workbook = Package::from_bytes(bytes).unwrap();
    workbook
        .workbook_ref()
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .hyperlinks()
        .unwrap()
}

fn eager_links_from_opc(package: OpcPackage) -> Vec<Hyperlink> {
    let workbook = Package::from_opc(package).unwrap();
    workbook
        .workbook_ref()
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .hyperlinks()
        .unwrap()
}

fn source_links(snapshot: &litchi_xlsx::hyperlinks::Snapshot) -> Vec<Hyperlink> {
    snapshot.hyperlinks().to_vec()
}

fn stage_change(edit: &mut litchi_xlsx::hyperlinks::source::Edit) {
    edit.put(internal("B2", "Sheet1!D4", Some("added"), None))
        .unwrap();
    edit.put(internal("A1", "Sheet1!C3", Some("replaced"), Some("tip")))
        .unwrap();
    edit.put(external(
        "C3",
        EXTERNAL_TARGET,
        Some("updated remote"),
        Some("updated tip"),
    ))
    .unwrap();
    assert!(
        edit.remove(HyperlinkReference::new("B2").unwrap())
            .unwrap()
            .is_some()
    );
}

fn changed_edit(editor: &SourceBackedWorkbook) -> litchi_xlsx::hyperlinks::source::Edit {
    let mut edit = editor.edit_hyperlinks("Sheet1").unwrap();
    stage_change(&mut edit);
    edit
}

fn changed_commit(editor: &SourceBackedWorkbook) -> litchi_xlsx::hyperlinks::source::Commit {
    let commit = changed_edit(editor).commit().unwrap();
    assert!(commit.diagnostics().changed());
    commit
}

fn eager_changed_links(bytes: &[u8]) -> Vec<Hyperlink> {
    let workbook = Package::from_bytes(bytes).unwrap();
    let mut edit = workbook.edit().unwrap();
    {
        let mut sheet = edit.sheet("Sheet1").unwrap().unwrap();
        sheet
            .put_hyperlink(internal("B2", "Sheet1!D4", Some("added"), None))
            .unwrap();
        sheet
            .put_hyperlink(internal("A1", "Sheet1!C3", Some("replaced"), Some("tip")))
            .unwrap();
        sheet
            .put_hyperlink(external(
                "C3",
                EXTERNAL_TARGET,
                Some("updated remote"),
                Some("updated tip"),
            ))
            .unwrap();
        assert!(
            sheet
                .remove_hyperlink(HyperlinkReference::new("B2").unwrap())
                .unwrap()
                .is_some()
        );
    }
    let committed = edit.commit().unwrap().into_package();
    committed
        .workbook_ref()
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .hyperlinks()
        .unwrap()
}

fn part_len(bytes: &[u8], member: &str) -> u64 {
    OpcPackage::from_bytes(bytes, SourceLimits::default())
        .unwrap()
        .get_part(&PackURI::new(member).unwrap())
        .unwrap()
        .blob()
        .len() as u64
}

fn managed_context(memory: u64) -> (Budget, CancellationSource, ExecutionContext) {
    let budget = Budget::root(
        "xlsx-source-hyperlink-managed-test",
        Limits::new(memory, u64::MAX, u64::MAX, u64::MAX, u64::MAX, u64::MAX),
    );
    let (cancellation_source, cancellation) = CancellationSource::pair();
    let execution_limits = ExecutionLimits::new(
        NonZeroUsize::new(1).unwrap(),
        NonZeroUsize::new(1).unwrap(),
        NonZeroU64::new(memory.max(1)).unwrap(),
        0,
    )
    .unwrap();
    let context = ExecutionContext::new(budget.clone(), cancellation, execution_limits);
    (budget, cancellation_source, context)
}

#[test]
fn internal_edits_and_external_metadata_match_eager_semantics_and_stay_local() {
    let source_bytes = fixture(false);
    let eager_before = eager_links(&source_bytes);
    let source = Arc::new(CountingSource::new(source_bytes.clone()));
    let editor = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let before = editor
        .edit_hyperlinks("Sheet1")
        .map(|edit| edit.before().clone())
        .unwrap();
    assert_eq!(source_links(&before), eager_before);
    assert_eq!(
        source.second_body_marker_reads.load(Ordering::SeqCst),
        0,
        "selected hyperlink snapshot must not materialize the unselected worksheet"
    );

    let commit = changed_commit(&editor);
    assert_eq!(
        source_links(commit.patch().after()),
        eager_changed_links(&source_bytes)
    );
    assert_eq!(
        source.second_body_marker_reads.load(Ordering::SeqCst),
        0,
        "source-backed hyperlink commit must remain selected-sheet local"
    );

    let mut output = Vec::new();
    commit.package().write_to(&mut output).unwrap();
    assert_eq!(eager_links(&output), source_links(commit.patch().after()));
}

#[test]
fn exact_noop_including_signed_source_bytes_and_changed_signed_source_refusal() {
    for signed in [false, true] {
        let source_bytes = fixture(signed);
        let editor =
            SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(source_bytes.clone())))
                .unwrap();
        let noop = editor.edit_hyperlinks("Sheet1").unwrap().commit().unwrap();
        assert!(!noop.diagnostics().changed());
        assert!(noop.patch().is_noop());
        let mut output = Vec::new();
        noop.package().write_to(&mut output).unwrap();
        assert_eq!(output, source_bytes);
    }

    let source_bytes = fixture(true);
    let editor =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(source_bytes))).unwrap();
    let mut edit = editor.edit_hyperlinks("Sheet1").unwrap();
    edit.put(internal("D4", "Sheet1!D4", None, None)).unwrap();
    // A changed edit of a signed source is refused at commit.
    assert!(matches!(
        edit.commit(),
        Err(Error::Package(OpcError::SignedSourceRequiresExplicitPolicy))
    ));
}

#[test]
fn patch_forward_inverse_restore_exact_worksheet_and_relationships_and_reject_stale_foreign() {
    let source_bytes = fixture(false);
    let editor =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(source_bytes.clone())))
            .unwrap();
    let commit = changed_commit(&editor);
    let patch: &litchi_xlsx::hyperlinks::source::Patch = commit.patch();

    let original = OpcPackage::from_bytes(&source_bytes, SourceLimits::default()).unwrap();
    let sheet_uri = PackURI::new(SHEET).unwrap();
    let before_sheet = original.get_part(&sheet_uri).unwrap().blob().to_vec();
    let before_relationships =
        relationship_signatures(original.get_part(&sheet_uri).unwrap().rels());
    // Replay onto a second open of the source bytes, then invert onto a
    // reopened copy of the output.
    let forward = replay_bytes(&source_bytes, patch).unwrap();
    let replay = OpcPackage::from_bytes(&forward, SourceLimits::default()).unwrap();
    assert_eq!(
        eager_links_from_opc(replay.clone()),
        source_links(commit.patch().after())
    );
    let restored = replay_bytes(&forward, &patch.inverse()).unwrap();
    let replay = OpcPackage::from_bytes(&restored, SourceLimits::default()).unwrap();
    assert_eq!(replay.get_part(&sheet_uri).unwrap().blob(), before_sheet);
    assert_eq!(
        relationship_signatures(replay.get_part(&sheet_uri).unwrap().rels()),
        before_relationships
    );

    let source = Arc::new(CountingSource::new(source_bytes.clone()));
    let editor = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let commit = changed_commit(&editor);
    source.changed();
    let mut output = Vec::new();
    assert!(matches!(
        commit.package().write_to(&mut output),
        Err(Error::Package(OpcError::SourceChanged { .. }))
    ));
    assert!(output.is_empty());

    let editor =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(source_bytes))).unwrap();
    let commit = changed_commit(&editor);
    let foreign = fixture_with_sheet(
        format!(
            r#"<worksheet xmlns="{SML}"><sheetData/><hyperlinks/><extLst><ext uri="urn:foreign"/></extLst></worksheet>"#
        ),
        false,
    );
    let foreign_editor =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(foreign))).unwrap();
    // A replay compares content: the foreign worksheet does not hold the
    // patch's before state (it does not even load as one).
    assert!(foreign_editor.apply_hyperlinks(commit.patch()).is_err());
}

#[test]
fn changed_publication_raw_preserves_relationships_and_unselected_members() {
    let source_bytes = fixture(false);
    let source = Arc::new(CountingSource::new(source_bytes.clone()));
    let editor = SourceBackedWorkbook::from_read_at(source.clone()).unwrap();
    let commit = changed_commit(&editor);
    assert_eq!(source.second_body_marker_reads.load(Ordering::SeqCst), 0);

    let mut output = Vec::new();
    commit.package().write_to(&mut output).unwrap();
    let source_package = OpcPackage::from_bytes(&source_bytes, SourceLimits::default()).unwrap();
    let output_package = OpcPackage::from_bytes(&output, SourceLimits::default()).unwrap();
    assert_eq!(source_package.part_count(), output_package.part_count());
    for source_part in source_package
        .try_iter_parts()
        .map(|part| part.expect("part payload decodes"))
    {
        let output_part = output_package.get_part(source_part.partname()).unwrap();
        assert_eq!(output_part.content_type(), source_part.content_type());
        assert_eq!(
            relationship_signatures(output_part.rels()),
            relationship_signatures(source_part.rels())
        );
        if source_part.partname().as_str() != SHEET {
            assert_eq!(output_part.blob(), source_part.blob());
        }
    }

    let source_raw = raw_members(&source_bytes);
    let output_raw = raw_members(&output);
    assert_eq!(
        source_raw.keys().collect::<Vec<_>>(),
        output_raw.keys().collect::<Vec<_>>()
    );
    for (name, source_member) in source_raw {
        if name == "xl/worksheets/sheet1.xml" {
            assert_ne!(output_raw[&name].local, source_member.local);
        } else {
            assert_eq!(
                output_raw.get(&name),
                Some(&source_member),
                "raw member {name}"
            );
        }
    }
}

#[test]
fn relationship_round_trips_and_opaque_owners_refuse_before_output() {
    let editor =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(fixture(false)))).unwrap();
    let mut edit = editor.edit_hyperlinks("Sheet1").unwrap();
    let baseline = edit.values().unwrap();
    edit.remove(HyperlinkReference::new("C3").unwrap()).unwrap();
    assert!(edit.set(baseline).unwrap());
    assert!(!edit.commit().unwrap().diagnostics().changed());

    let editor =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(fixture(false)))).unwrap();
    let mut edit = editor.edit_hyperlinks("Sheet1").unwrap();
    edit.replace_at(
        HyperlinkReference::new("C3").unwrap(),
        external("D4", EXTERNAL_TARGET, Some("moved"), None),
    )
    .unwrap();
    let staged = edit.values().unwrap();
    assert!(!edit.set(staged).unwrap());
    assert!(edit.commit().unwrap().diagnostics().changed());

    let opaque = fixture_with_sheet(
        format!(
            r#"<worksheet xmlns="{SML}"><sheetData/><hyperlinks><hyperlink ref="A1" location="Sheet1!B2"><vendor/></hyperlink></hyperlinks></worksheet>"#
        ),
        false,
    );
    let editor = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(opaque))).unwrap();
    assert!(matches!(
        editor.edit_hyperlinks("Sheet1"),
        Err(Error::Invalid(_))
    ));

    let mce = fixture_with_sheet(
        format!(
            r#"<worksheet xmlns="{SML}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:future"><sheetData/><mc:AlternateContent><mc:Choice Requires="u"><u:hyperlinks/></mc:Choice><mc:Fallback><hyperlinks/></mc:Fallback></mc:AlternateContent></worksheet>"#
        ),
        false,
    );
    let editor = SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(mce))).unwrap();
    assert!(editor.edit_hyperlinks("Sheet1").is_err());
}

#[test]
fn managed_limits_cancellation_and_partial_sink_are_typed() {
    let source_bytes = fixture(false);
    let exact = part_len(&source_bytes, MAIN) + part_len(&source_bytes, SHEET);
    let (budget, _cancellation_source, context) = managed_context(exact - 1);
    let editor = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(CountingSource::new(source_bytes.clone())),
        litchi_xlsx::OpenOptions::new()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .unwrap();
    assert!(matches!(
        editor
            .edit_hyperlinks("Sheet1")
            .map(|edit| edit.before().clone()),
        Err(Error::Package(OpcError::Execution(
            ExecutionError::ResourceLimit(_)
        )))
    ));
    drop(editor);
    assert_eq!(budget.used(Resource::Memory), 0);

    let limits = SourceLimits::builder()
        .max_part_bytes(1)
        .unwrap()
        .build()
        .unwrap();
    assert!(matches!(
        SourceBackedWorkbook::from_read_at_with_options(
            Arc::new(CountingSource::new(source_bytes.clone())),
            litchi_xlsx::OpenOptions::new().source_limits(limits)
        ),
        Err(Error::Package(OpcError::Limit { .. }))
    ));

    let (budget, cancellation_source, context) = managed_context(exact);
    let editor = SourceBackedWorkbook::from_read_at_with_options(
        Arc::new(CountingSource::new(source_bytes.clone())),
        litchi_xlsx::OpenOptions::new()
            .source_limits(SourceLimits::default())
            .execution_context(context),
    )
    .unwrap();
    let commit = changed_commit(&editor);
    cancellation_source.cancel();
    let mut output = Vec::new();
    assert!(matches!(
        commit.package().write_to(&mut output),
        Err(Error::Package(OpcError::Cancelled))
    ));
    assert!(output.is_empty());
    drop(commit);
    assert!(budget.used(Resource::Memory) <= exact);
    drop(editor);
    assert_eq!(budget.used(Resource::Memory), 0);

    let editor =
        SourceBackedWorkbook::from_read_at(Arc::new(CountingSource::new(source_bytes))).unwrap();
    let commit = changed_commit(&editor);
    let mut sink = FailingSink {
        accepted: 0,
        limit: 128,
    };
    assert!(matches!(
        commit.package().write_to(&mut sink),
        Err(Error::Package(OpcError::IncompleteOutput { .. }))
    ));
    assert_eq!(sink.accepted, 128);
}

/// Replay a source-backed patch onto a source-backed workbook over `bytes`
/// and return its output.
fn replay_bytes(
    bytes: &[u8],
    patch: &litchi_xlsx::hyperlinks::source::Patch,
) -> litchi_xlsx::Result<Vec<u8>> {
    let workbook = SourceBackedWorkbook::from_read_at(Arc::new(litchi_core::OwnedSource::new(
        bytes.to_vec(),
    )))?;
    workbook.apply_hyperlinks(patch)?.into_package().to_bytes()
}

fn open(bytes: &[u8]) -> SourceBackedWorkbook {
    SourceBackedWorkbook::from_read_at(Arc::new(litchi_core::OwnedSource::new(bytes.to_vec())))
        .unwrap()
}

fn commit_bytes(commit: &litchi_xlsx::hyperlinks::source::Commit) -> Vec<u8> {
    let mut output = Vec::new();
    commit.package().write_to(&mut output).unwrap();
    output
}

fn sheet_relationships(bytes: &[u8]) -> Vec<String> {
    let package = OpcPackage::from_bytes(bytes, SourceLimits::default()).unwrap();
    relationship_signatures(
        package
            .get_part(&PackURI::new(SHEET).unwrap())
            .unwrap()
            .rels(),
    )
}

fn signature(id: &str, reltype: &str, target: &str, external: bool) -> String {
    let mode = if external { "External" } else { "Internal" };
    format!("{id}\u{1f}{reltype}\u{1f}{target}\u{1f}{mode}")
}

fn drawing_signature() -> String {
    signature("rIdDrawing", rt::DRAWING, "../media/opaque.bin", false)
}

/// Every raw ZIP member except the selected worksheet and its relationships
/// keeps its exact bytes.
fn assert_only_sheet_members_changed(source: &[u8], output: &[u8]) {
    let source_raw = raw_members(source);
    let output_raw = raw_members(output);
    for (name, member) in &source_raw {
        if name == "xl/worksheets/sheet1.xml" || name == "xl/worksheets/_rels/sheet1.xml.rels" {
            continue;
        }
        assert_eq!(output_raw.get(name), Some(member), "raw member {name}");
    }
}

fn first_sheet_xml(bytes: &[u8]) -> String {
    let package = OpcPackage::from_bytes(bytes, SourceLimits::default()).unwrap();
    let part = package.get_part(&PackURI::new(SHEET).unwrap()).unwrap();
    std::str::from_utf8(part.blob()).unwrap().to_owned()
}

#[test]
fn excel_controls_and_embedded_objects_survive_hyperlink_edits() {
    for source in [
        include_bytes!("../../../test-data/microsoft-office/excel/excel-form-controls.xlsx")
            .as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-links-objects.xlsx")
            .as_slice(),
    ] {
        let original = first_sheet_xml(source);
        assert!(original.contains("<mc:AlternateContent"));
        let first = external("A1", EXTERNAL_TARGET, None, None);
        let second = external("A2", NEW_EXTERNAL_TARGET, None, None);
        let mut edit = open(source).edit_hyperlinks("Sheet1").unwrap();
        edit.put(first.clone()).unwrap();
        let inserted = commit_bytes(&edit.commit().unwrap());

        let mut edit = open(&inserted).edit_hyperlinks("Sheet1").unwrap();
        edit.replace_at(first.reference().clone(), second.clone())
            .unwrap();
        let replaced = commit_bytes(&edit.commit().unwrap());
        for (output, link) in [(&inserted, first), (&replaced, second.clone())] {
            assert_eq!(eager_links(output), [link]);
            assert_only_sheet_members_changed(source, output);
            let xml = first_sheet_xml(output);
            let (before, rest) = xml.split_once("<hyperlinks").unwrap();
            let (_, after) = rest.split_once("</hyperlinks>").unwrap();
            assert!(after.starts_with("<pageMargins"));
            assert_eq!(format!("{before}{after}"), original);
        }

        let mut edit = open(&replaced).edit_hyperlinks("Sheet1").unwrap();
        assert_eq!(
            edit.remove(second.reference().clone()).unwrap(),
            Some(second)
        );
        let removed = commit_bytes(&edit.commit().unwrap());
        assert_eq!(first_sheet_xml(&removed), original);
        assert_eq!(sheet_relationships(&removed), sheet_relationships(source));
        assert_only_sheet_members_changed(source, &removed);
    }
}

#[test]
fn insertion_respects_every_alternative_and_keeps_wrappers_intact() {
    let before = r#"<m:AlternateContent><m:Choice Requires="u"><dataValidations/></m:Choice><m:Fallback/></m:AlternateContent>"#;
    let after = r#"<m:AlternateContent><m:Choice Requires="u"><m:AlternateContent><m:Choice Requires="u"><controls/></m:Choice></m:AlternateContent></m:Choice><m:Fallback/></m:AlternateContent>"#;
    let mc = MC.replace("/2006", "&#47;2006");
    let xml = format!(
        r#"<worksheet xmlns="{SML}" xmlns:m="{mc}" xmlns:u="urn:future"><sheetData/>{before}{after}</worksheet>"#
    );
    let source = fixture_with_parts(xml.clone(), None, false);
    let mut edit = open(&source).edit_hyperlinks("Sheet1").unwrap();
    edit.put(internal("A1", "Sheet1!B2", None, None)).unwrap();
    let output = commit_bytes(&edit.commit().unwrap());
    let links = r#"<hyperlinks><hyperlink ref="A1" location="Sheet1!B2"/></hyperlinks>"#;
    assert_eq!(
        first_sheet_xml(&output),
        xml.replace(after, &format!("{links}{after}"))
    );
}

#[test]
fn refuses_branch_dependent_hyperlinks_even_in_an_unselected_choice() {
    let links = r#"<hyperlinks><hyperlink ref="A1" location="Sheet1!B2"/></hyperlinks>"#;
    for (choice, fallback) in [(links, ""), ("", links), (links, links)] {
        let xml = format!(
            r#"<worksheet xmlns="{SML}" xmlns:m="{MC}" xmlns:u="urn:future"><sheetData/><m:AlternateContent><m:Choice Requires="u">{choice}</m:Choice><m:Fallback>{fallback}</m:Fallback></m:AlternateContent></worksheet>"#
        );
        let source = fixture_with_parts(xml, None, false);
        assert!(matches!(
            open(&source).edit_hyperlinks("Sheet1"),
            Err(Error::Unsupported { feature }) if feature.contains("AlternateContent")
        ));
    }
}

#[test]
fn refuses_alternate_links_inside_a_direct_container() {
    let xml = format!(
        r#"<worksheet xmlns="{SML}" xmlns:m="{MC}" xmlns:u="urn:future"><sheetData/><hyperlinks><m:AlternateContent><m:Choice Requires="u"><hyperlink ref="A1" location="Sheet1!B2"/></m:Choice></m:AlternateContent></hyperlinks></worksheet>"#
    );
    let source = fixture_with_parts(xml, None, false);
    assert!(matches!(
        open(&source).edit_hyperlinks("Sheet1"),
        Err(Error::Unsupported { feature }) if feature.contains("AlternateContent")
    ));
}

#[test]
fn insertion_requires_a_common_position_outside_the_branches() {
    let xml = format!(
        r#"<worksheet xmlns="{SML}" xmlns:m="{MC}" xmlns:u="urn:future"><sheetData/><m:AlternateContent><m:Choice Requires="u"><dataValidations/></m:Choice><m:Fallback><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/></m:Fallback></m:AlternateContent></worksheet>"#
    );
    let source = fixture_with_parts(xml, None, false);
    let mut edit = open(&source).edit_hyperlinks("Sheet1").unwrap();
    edit.put(internal("A1", "Sheet1!B2", None, None)).unwrap();
    assert!(matches!(
        edit.commit(),
        Err(Error::Unsupported { feature }) if feature.contains("common position")
    ));
}

#[test]
fn inactive_branches_cannot_hide_protection_or_share_a_link_relationship() {
    let alternate = |choice: &str| {
        format!(
            r#"<m:AlternateContent xmlns:m="{MC}" xmlns:u="urn:future"><m:Choice Requires="u">{choice}</m:Choice><m:Fallback/></m:AlternateContent>"#
        )
    };
    let mut workbook = OpcPackage::from_bytes(&fixture(false), SourceLimits::default()).unwrap();
    let main = workbook.get_part_mut(&PackURI::new(MAIN).unwrap()).unwrap();
    let xml = std::str::from_utf8(main.blob()).unwrap().replace(
        "<sheets>",
        &format!("{}<sheets>", alternate("<workbookProtection/>")),
    );
    main.set_blob(xml.into_bytes());
    assert!(matches!(
        litchi_xlsx::hyperlinks::Snapshot::load(&workbook, "Sheet1"),
        Err(Error::Unsupported { feature }) if feature.contains("protection")
    ));

    let xml = worksheet_xml().replace(
        "<hyperlinks>",
        &format!(
            "{}<hyperlinks>",
            alternate(r#"<sheetProtection sheet="1"/>"#)
        ),
    );
    let source = fixture_with_sheet(xml, false);
    assert!(matches!(
        open(&source).edit_hyperlinks("Sheet1"),
        Err(Error::Unsupported { feature }) if feature.contains("protection")
    ));

    for rel in [REL.to_owned(), REL.replace("/2006", "&#47;2006")] {
        let hidden = alternate(&format!(r#"<u:link xmlns:r="{rel}" r:id="rIdHyperlink"/>"#));
        let xml = worksheet_xml().replace("<extLst>", &format!("{hidden}<extLst>"));
        let source = fixture_with_sheet(xml, false);
        assert!(matches!(
            open(&source).edit_hyperlinks("Sheet1"),
            Err(Error::Invalid(message)) if message.contains("relationship ID")
        ));
    }
}

#[test]
fn new_external_link_gets_a_fresh_unique_relationship() {
    let source_bytes = fixture(false);
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    let added = external("D4:E5", NEW_EXTERNAL_TARGET, Some("new"), Some("tip"));
    assert!(edit.put(added.clone()).unwrap());
    let commit = edit.commit().unwrap();
    assert!(commit.diagnostics().changed());
    let output = commit_bytes(&commit);

    let links = eager_links(&output);
    assert_eq!(links.len(), 3);
    assert_eq!(links[2], added);
    assert_eq!(links, source_links(commit.patch().after()));
    assert_eq!(
        sheet_relationships(&output),
        vec![
            signature("rId1", rt::HYPERLINK, NEW_EXTERNAL_TARGET, true),
            drawing_signature(),
            signature("rIdHyperlink", rt::HYPERLINK, EXTERNAL_TARGET, true),
        ]
    );
    assert_only_sheet_members_changed(&source_bytes, &output);

    // The same edit through the eager editor reads back identically.
    let workbook = Package::from_bytes(&source_bytes).unwrap();
    let mut eager = workbook.edit().unwrap();
    eager
        .sheet("Sheet1")
        .unwrap()
        .unwrap()
        .put_hyperlink(added)
        .unwrap();
    let eager_output = eager.commit().unwrap().into_package().to_bytes().unwrap();
    assert_eq!(eager_links(&eager_output), links);

    // Reopened, a second new link skips every ID already in use.
    let mut edit = open(&output).edit_hyperlinks("Sheet1").unwrap();
    edit.put(external("F6", "https://127.0.0.1:9/third", None, None))
        .unwrap();
    let output = commit_bytes(&edit.commit().unwrap());
    assert!(sheet_relationships(&output).contains(&signature(
        "rId2",
        rt::HYPERLINK,
        "https://127.0.0.1:9/third",
        true
    )));
}

#[test]
fn retargeting_keeps_the_relationship_id() {
    let source_bytes = fixture(false);
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    edit.put(external(
        "C3",
        NEW_EXTERNAL_TARGET,
        Some("retargeted"),
        None,
    ))
    .unwrap();
    let commit = edit.commit().unwrap();
    let output = commit_bytes(&commit);
    assert_eq!(
        sheet_relationships(&output),
        vec![
            drawing_signature(),
            signature("rIdHyperlink", rt::HYPERLINK, NEW_EXTERNAL_TARGET, true),
        ]
    );
    let links = eager_links(&output);
    assert_eq!(links[1].external_target(), Some(NEW_EXTERNAL_TARGET));
    assert_eq!(links[1].display(), Some("retargeted"));
    assert_only_sheet_members_changed(&source_bytes, &output);
}

#[test]
fn removing_or_internalizing_an_external_link_drops_its_relationship() {
    let source_bytes = fixture(false);
    let mut removed = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    assert!(
        removed
            .remove(HyperlinkReference::new("C3").unwrap())
            .unwrap()
            .is_some()
    );
    let mut internalized = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    internalized
        .put(internal("C3", "Second!A1", Some("remote"), None))
        .unwrap();
    let mut cleared = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    assert!(cleared.clear().unwrap());
    for (edit, expected_links) in [(removed, 1), (internalized, 2), (cleared, 0)] {
        let commit = edit.commit().unwrap();
        let output = commit_bytes(&commit);
        assert_eq!(sheet_relationships(&output), vec![drawing_signature()]);
        let links = eager_links(&output);
        assert_eq!(links.len(), expected_links);
        assert!(links.iter().all(|link| link.external_target().is_none()));
        assert_only_sheet_members_changed(&source_bytes, &output);
    }
}

#[test]
fn moved_link_keeps_its_id_and_a_new_link_on_the_old_cell_gets_a_fresh_one() {
    let source_bytes = fixture(false);
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    edit.replace_at(
        HyperlinkReference::new("C3").unwrap(),
        external("D4", EXTERNAL_TARGET, None, None),
    )
    .unwrap();
    edit.put(external("C3", NEW_EXTERNAL_TARGET, None, None))
        .unwrap();
    let output = commit_bytes(&edit.commit().unwrap());
    let relationships = sheet_relationships(&output);
    assert!(relationships.contains(&signature(
        "rIdHyperlink",
        rt::HYPERLINK,
        EXTERNAL_TARGET,
        true
    )));
    assert!(relationships.contains(&signature("rId1", rt::HYPERLINK, NEW_EXTERNAL_TARGET, true)));
    let links = eager_links(&output);
    assert_eq!(links[1].reference().as_str(), "D4");
    assert_eq!(links[1].external_target(), Some(EXTERNAL_TARGET));
    assert_eq!(links[2].reference().as_str(), "C3");
    assert_eq!(links[2].external_target(), Some(NEW_EXTERNAL_TARGET));
}

#[test]
fn unicode_and_markup_in_targets_and_text_round_trip() {
    let target = "https://例え.test/päth?q=a&b=<c>\"d\"#frag";
    let display = "Ünïcode & <markup> \"quoted\" 'single'";
    let tooltip = "tip > & < \u{1F600}";
    let source_bytes = fixture(false);
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    let added = external("B7", target, Some(display), Some(tooltip));
    edit.put(added.clone()).unwrap();
    let commit = edit.commit().unwrap();
    let output = commit_bytes(&commit);
    let links = eager_links(&output);
    assert_eq!(links.last(), Some(&added));
    assert!(sheet_relationships(&output).contains(&signature("rId1", rt::HYPERLINK, target, true)));
    // The source-backed reader agrees after a reopen.
    let reopened = open(&output).edit_hyperlinks("Sheet1").unwrap();
    assert_eq!(reopened.values().unwrap(), links);
}

#[test]
fn topology_patch_inverse_restores_worksheet_and_relationships() {
    let source_bytes = fixture(false);
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    edit.remove(HyperlinkReference::new("C3").unwrap()).unwrap();
    edit.put(external("E5", NEW_EXTERNAL_TARGET, None, None))
        .unwrap();
    let commit = edit.commit().unwrap();
    let patch = commit.patch();

    let forward = replay_bytes(&source_bytes, patch).unwrap();
    assert_eq!(eager_links(&forward), source_links(patch.after()));
    assert_eq!(
        sheet_relationships(&forward),
        vec![
            signature("rId1", rt::HYPERLINK, NEW_EXTERNAL_TARGET, true),
            drawing_signature(),
        ]
    );
    let restored = replay_bytes(&forward, &patch.inverse()).unwrap();
    let original = OpcPackage::from_bytes(&source_bytes, SourceLimits::default()).unwrap();
    let replay = OpcPackage::from_bytes(&restored, SourceLimits::default()).unwrap();
    let sheet_uri = PackURI::new(SHEET).unwrap();
    assert_eq!(
        replay.get_part(&sheet_uri).unwrap().blob(),
        original.get_part(&sheet_uri).unwrap().blob()
    );
    assert_eq!(
        sheet_relationships(&restored),
        sheet_relationships(&source_bytes)
    );

    // The forward patch no longer applies once its before state is gone.
    assert!(matches!(
        open(&forward).apply_hyperlinks(patch),
        Err(Error::PatchConflict { .. })
    ));
}

#[test]
fn worksheet_without_relationships_member_gains_one() {
    let source_bytes = fixture_with_parts(
        format!(r#"<worksheet xmlns="{SML}"><sheetData/></worksheet>"#),
        None,
        false,
    );
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    let added = external("A1", NEW_EXTERNAL_TARGET, None, None);
    edit.put(added.clone()).unwrap();
    let output = commit_bytes(&edit.commit().unwrap());
    assert_eq!(eager_links(&output), vec![added]);
    assert_eq!(
        sheet_relationships(&output),
        vec![signature("rId1", rt::HYPERLINK, NEW_EXTERNAL_TARGET, true)]
    );
}

#[test]
fn putting_an_identical_link_keeps_source_bytes() {
    let source_bytes = fixture(false);
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    let existing = edit.values().unwrap()[1].clone();
    assert!(!edit.put(existing).unwrap());
    let commit = edit.commit().unwrap();
    assert!(commit.patch().is_noop());
    assert_eq!(commit_bytes(&commit), source_bytes);
}

#[test]
fn created_relationships_part_gets_a_content_type_without_a_rels_default() {
    let sheet = format!(r#"<worksheet xmlns="{SML}"><sheetData/></worksheet>"#);
    for rels_default in [false, true] {
        let source_bytes = fixture_with_layout(sheet.clone(), None, false, rels_default);
        let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
        let added = external("A1", NEW_EXTERNAL_TARGET, None, None);
        edit.put(added.clone()).unwrap();
        let output = commit_bytes(&edit.commit().unwrap());
        assert_eq!(eager_links(&output), vec![added]);
        let read = |bytes: &[u8]| {
            soapberry_zip::office::ArchiveReader::new(
                bytes,
                soapberry_zip::office::ArchiveLimits::default(),
            )
            .unwrap()
            .read("[Content_Types].xml")
            .unwrap()
        };
        let types = String::from_utf8(read(&output)).unwrap();
        let override_entry = format!(
            r#"<Override PartName="/xl/worksheets/_rels/sheet1.xml.rels" ContentType="{}"/>"#,
            ct::OPC_RELATIONSHIPS
        );
        if rels_default {
            assert_eq!(read(&output), read(&source_bytes));
        } else {
            assert!(types.contains(&override_entry), "{types}");
        }
    }
}

#[test]
fn an_edit_that_changes_and_restores_every_link_keeps_source_bytes() {
    let source_bytes = fixture(false);
    let mut edit = open(&source_bytes).edit_hyperlinks("Sheet1").unwrap();
    let original = edit.values().unwrap();
    edit.put(external("C3", NEW_EXTERNAL_TARGET, Some("other"), None))
        .unwrap();
    edit.put(internal("A1", "Sheet1!Z9", None, None)).unwrap();
    for link in original {
        assert!(edit.put(link).unwrap());
    }
    let commit = edit.commit().unwrap();
    assert!(!commit.diagnostics().changed());
    assert!(commit.patch().is_noop());
    assert_eq!(commit_bytes(&commit), source_bytes);
}
