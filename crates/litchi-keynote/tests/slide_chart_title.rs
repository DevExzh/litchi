use std::io;

use litchi_iwa_archive::{Limits, package::Catalog};
use litchi_iwa_common::wire::{append_length_delimited_field, append_varint_field};
use litchi_iwa_core::{Archive, ArchiveObject, RawMessage, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::{kn, tsa, tsch, tsd, tsk, tsp};
use litchi_keynote::{
    ChartSelector, Package, Position, SlideSelector, chart::title::Error as ChartTitleError,
};

const DOCUMENT_MEMBER: &str = "Index/Document.iwa";
const SLIDE_NODE: u64 = 3;
const SLIDE: u64 = 4;
const CHARTS: [u64; 2] = [100, 101];
const TITLES: [u64; 2] = [110, 111];
const NON_STYLES: [u64; 2] = [120, 121];
const CHART_MESSAGE_TYPE: u32 = 5_021;
const STANDIN_MESSAGE_TYPE: u32 = 3_097;
const CHART_NON_STYLE_MESSAGE_TYPE: u32 = 5_023;

type TestResult<T> = Result<T, Box<dyn std::error::Error>>;

#[path = "support/archive_framing.rs"]
mod archive_framing;

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        ..tsp::Reference::default()
    }
}

fn object(identifier: u64, type_: u32, data: Vec<u8>) -> TestResult<ArchiveObject> {
    Ok(ArchiveObject::new(
        identifier,
        vec![RawMessage { type_, data }],
        Default::default(),
    )?)
}

fn chart_payload(chart: usize) -> TestResult<Vec<u8>> {
    chart_payload_with_graph(TITLES[chart], NON_STYLES[chart])
}

fn chart_payload_with_title(chart: usize, title_identifier: u64) -> TestResult<Vec<u8>> {
    chart_payload_with_graph(title_identifier, NON_STYLES[chart])
}

fn chart_payload_with_graph(
    title_identifier: u64,
    non_style_identifier: u64,
) -> TestResult<Vec<u8>> {
    let drawable = tsd::DrawableArchive {
        parent: Some(reference(SLIDE)),
        title: Some(reference(title_identifier)),
        ..tsd::DrawableArchive::default()
    };
    let chart_data = tsch::ChartArchive {
        chart_non_style: Some(reference(non_style_identifier)),
        ..tsch::ChartArchive::default()
    };
    let mut payload = Vec::new();
    append_length_delimited_field(
        &mut payload,
        1,
        &drawable.encode_to_vec(),
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    append_length_delimited_field(
        &mut payload,
        10_000,
        &chart_data.encode_to_vec(),
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    Ok(payload)
}

fn non_style_payload_state(
    title_visible: Option<bool>,
    title: Option<&str>,
) -> TestResult<Vec<u8>> {
    let mut extension = Vec::new();
    if let Some(title_visible) = title_visible {
        append_varint_field(&mut extension, 21, u64::from(title_visible))?;
    }
    if let Some(title) = title {
        append_length_delimited_field(
            &mut extension,
            23,
            title.as_bytes(),
            litchi_iwa_common::WireLimits::DEFAULT,
        )?;
    }
    let mut payload = Vec::new();
    append_length_delimited_field(
        &mut payload,
        10_000,
        &extension,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    Ok(payload)
}

fn non_style_payload_state_with_unknown_title_fields(
    title_visible: Option<bool>,
    title: Option<&str>,
) -> TestResult<Vec<u8>> {
    let mut extension = Vec::new();
    append_varint_field(&mut extension, 4_000, 7)?;
    if let Some(title_visible) = title_visible {
        append_varint_field(&mut extension, 21, u64::from(title_visible))?;
    }
    append_length_delimited_field(
        &mut extension,
        4_001,
        b"opaque title metadata",
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    if let Some(title) = title {
        append_length_delimited_field(
            &mut extension,
            23,
            title.as_bytes(),
            litchi_iwa_common::WireLimits::DEFAULT,
        )?;
    }
    append_varint_field(&mut extension, 4_002, 9)?;

    let mut payload = Vec::new();
    append_length_delimited_field(
        &mut payload,
        10_000,
        &extension,
        litchi_iwa_common::WireLimits::DEFAULT,
    )?;
    Ok(payload)
}

fn component(objects: Vec<ArchiveObject>) -> TestResult<Vec<u8>> {
    Ok(SnappyStream::compress(
        &Archive { objects }.to_bytes(Default::default())?,
        Default::default(),
    )?)
}

fn synthetic_package() -> TestResult<Vec<u8>> {
    synthetic_package_with_states([(Some(true), Some("Revenue")), (Some(true), Some("Costs"))])
}

fn synthetic_package_with_states(states: [(Option<bool>, Option<&str>); 2]) -> TestResult<Vec<u8>> {
    let document = kn::DocumentArchive {
        super_: tsa::DocumentArchive {
            super_: tsk::DocumentArchive::default(),
            ..tsa::DocumentArchive::default()
        },
        show: reference(2),
        ..kn::DocumentArchive::default()
    };
    let show = kn::ShowArchive {
        theme: reference(80),
        slide_tree: kn::SlideTreeArchive {
            slides: vec![reference(SLIDE_NODE)],
            ..kn::SlideTreeArchive::default()
        },
        size: tsp::Size {
            width: 1_024.0,
            height: 768.0,
        },
        stylesheet: reference(81),
        ..kn::ShowArchive::default()
    };
    #[allow(deprecated, reason = "native schema retains cache fields")]
    let node = kn::SlideNodeArchive {
        slide: Some(reference(SLIDE)),
        is_skipped: false,
        has_builds: false,
        has_transition: false,
        ..kn::SlideNodeArchive::default()
    };
    let slide = kn::SlideArchive {
        style: reference(90),
        transition: kn::TransitionArchive::default(),
        owned_drawables: CHARTS.iter().copied().map(reference).collect(),
        drawables_z_order: CHARTS.iter().copied().map(reference).collect(),
        name: Some("Charts".to_owned()),
        in_document: true,
        ..kn::SlideArchive::default()
    };
    let mut objects = vec![
        object(1, 1, document.encode_to_vec())?,
        object(2, 2, show.encode_to_vec())?,
        object(SLIDE_NODE, 4, node.encode_to_vec())?,
        object(SLIDE, 5, slide.encode_to_vec())?,
    ];
    for chart in 0..CHARTS.len() {
        objects.push(object(
            CHARTS[chart],
            CHART_MESSAGE_TYPE,
            chart_payload(chart)?,
        )?);
        objects.push(object(TITLES[chart], STANDIN_MESSAGE_TYPE, Vec::new())?);
        objects.push(object(
            NON_STYLES[chart],
            CHART_NON_STYLE_MESSAGE_TYPE,
            non_style_payload_state(states[chart].0, states[chart].1)?,
        )?);
    }
    let document_component = component(objects)?;
    Ok(litchi_iwa_archive::package::to_bytes(
        [
            ("Data/sentinel.bin", b"unrelated ZIP sentinel".as_slice()),
            (DOCUMENT_MEMBER, document_component.as_slice()),
        ],
        Limits::default(),
    )?)
}

fn synthetic_package_with_unknown_title_fields() -> TestResult<Vec<u8>> {
    let source = synthetic_package()?;
    let mut stream = document_stream(&source)?;
    let mut archive = Archive::parse(&stream, Default::default())?;
    let object = archive
        .object_mut(NON_STYLES[0])
        .ok_or_else(|| io::Error::other("missing synthetic chart non-style object"))?;
    let message = object
        .messages
        .iter_mut()
        .find(|message| message.type_ == CHART_NON_STYLE_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing synthetic chart non-style message"))?;
    message.data = non_style_payload_state_with_unknown_title_fields(Some(true), Some("Revenue"))?;
    stream = archive.to_bytes(Default::default())?;
    let compressed = SnappyStream::compress(&stream, Default::default())?;
    Ok(
        Catalog::from_bytes(&source, Default::default())?.reassemble_to_bytes(
            &[litchi_iwa_archive::package::EntryEdit::new(
                DOCUMENT_MEMBER,
                &compressed,
            )],
            Limits::default(),
        )?,
    )
}

fn exact_bytes(package: &Package) -> TestResult<Vec<u8>> {
    let mut bytes = Vec::new();
    package.write_to(&mut bytes)?;
    Ok(bytes)
}

fn document_stream(package: &[u8]) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == DOCUMENT_MEMBER)
        .ok_or_else(|| io::Error::other("missing synthetic document component"))?;
    Ok(SnappyStream::decompress(entry.data(), Default::default())?.into_bytes())
}

fn message_payload(package: &[u8], identifier: u64, type_: u32) -> TestResult<Vec<u8>> {
    let archive = Archive::parse(&document_stream(package)?, Default::default())?;
    let object = archive
        .object(identifier)
        .ok_or_else(|| io::Error::other("missing synthetic object"))?;
    object
        .messages
        .iter()
        .find(|message| message.type_ == type_)
        .map(|message| message.data.clone())
        .ok_or_else(|| io::Error::other("missing synthetic message").into())
}

fn assert_only_document_payload_changed(before: &[u8], after: &[u8]) -> TestResult<()> {
    let before_catalog = Catalog::from_bytes(before, Default::default())?;
    let after_catalog = Catalog::from_bytes(after, Default::default())?;
    let mut changed = 0;
    for (before_entry, after_entry) in before_catalog.iter().zip(after_catalog.iter()) {
        assert_eq!(before_entry.name(), after_entry.name());
        if before_entry.name() == DOCUMENT_MEMBER {
            assert_ne!(before_entry.data(), after_entry.data());
            changed += 1;
        } else {
            assert_eq!(before_entry.data(), after_entry.data());
            assert_eq!(before_entry.metadata(), after_entry.metadata());
        }
    }
    assert_eq!(changed, 1);
    Ok(())
}

#[test]
fn selector_first_chart_title_transaction_is_exact_and_reversible() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(package.slide_chart_catalog("Charts")?.len(), 2);
    assert_eq!(
        package.slide_chart_title(SlideSelector::index(0), ChartSelector::name("Revenue"))?,
        Some("Revenue".to_owned())
    );
    assert_eq!(
        package.slide_chart_title("Charts", ChartSelector::index(1))?,
        Some("Costs".to_owned())
    );

    let source = exact_bytes(&package)?;
    let edit = package.edit_slide_chart_title("Charts", "Revenue")?;
    assert!(format!("{edit:?}").contains("has_selection: false"));
    assert_eq!(edit.slide_position()?, Position::new(0));
    assert_eq!(edit.chart_position()?, Position::new(0));
    assert_eq!(edit.before()?, Some("Revenue"));
    assert!(format!("{edit:?}").contains("has_selection: true"));
    let commit = edit.set("Revenue by region")?.commit()?;
    assert_eq!(
        commit.package().slide_chart_title(0usize, 0usize)?,
        Some("Revenue by region".to_owned())
    );
    assert_eq!(commit.patch().before(), Some("Revenue"));
    assert_eq!(commit.patch().after(), Some("Revenue by region"));
    assert!(!commit.patch().is_noop());
    assert!(commit.diagnostics().changed());
    assert!(commit.diagnostics().full_reparse_performed());
    assert_only_document_payload_changed(&source, &exact_bytes(commit.package())?)?;
    assert_eq!(
        message_payload(&source, NON_STYLES[1], CHART_NON_STYLE_MESSAGE_TYPE)?,
        message_payload(
            &exact_bytes(commit.package())?,
            NON_STYLES[1],
            CHART_NON_STYLE_MESSAGE_TYPE
        )?
    );

    let applied = package.apply_slide_chart_title(commit.patch())?;
    assert_eq!(
        exact_bytes(applied.package())?,
        exact_bytes(commit.package())?
    );
    let inverse = commit.patch().inverse();
    assert_eq!(inverse.before(), commit.patch().after());
    assert_eq!(inverse.after(), commit.patch().before());
    assert_eq!(inverse.inverse(), commit.patch().clone());
    let restored = commit.package().apply_slide_chart_title(&inverse)?;
    assert_eq!(exact_bytes(restored.package())?, source);
    assert_eq!(
        restored.package().slide_chart_title(0usize, 0usize)?,
        Some("Revenue".to_owned())
    );
    Ok(())
}

#[test]
fn chart_title_noop_and_clear_preserve_exact_source() -> TestResult<()> {
    let package = Package::from_bytes(&synthetic_package()?)?;
    let source = exact_bytes(&package)?;
    let noop = package
        .edit_slide_chart_title(0usize, 0usize)?
        .set("Revenue")?
        .commit()?;
    assert!(noop.patch().is_noop());
    assert!(!noop.diagnostics().changed());
    assert_eq!(exact_bytes(noop.package())?, source);

    let cleared = package
        .edit_slide_chart_title("Charts", "Revenue")?
        .clear()?
        .commit()?;
    assert_eq!(cleared.package().slide_chart_title(0usize, 0usize)?, None);
    let restored = cleared
        .package()
        .apply_slide_chart_title(&cleared.patch().inverse())?;
    assert_eq!(
        restored.package().slide_chart_title(0usize, 0usize)?,
        Some("Revenue".to_owned())
    );
    Ok(())
}

#[test]
fn chart_title_set_accepts_owned_text_without_changing_transaction_wire_behavior() -> TestResult<()>
{
    let package = Package::from_bytes(&synthetic_package()?)?;
    let title = String::from("Revenue by region");
    let committed = package
        .edit_slide_chart_title(0usize, 0usize)?
        .set(title)?
        .commit()?;

    assert_eq!(
        committed.package().slide_chart_title(0usize, 0usize)?,
        Some("Revenue by region".to_owned())
    );
    assert!(!committed.patch().is_noop());
    Ok(())
}

#[test]
fn longer_chart_title_undo_restores_the_original_message_framing() -> TestResult<()> {
    let source =
        synthetic_package_with_states([(Some(true), Some("Q1")), (Some(true), Some("Q2"))])?;
    let package = Package::from_bytes(&source)?;
    let title = "Quarterly revenue by region ".repeat(12);
    let commit = package
        .edit_slide_chart_title(0usize, 0usize)?
        .set(&title)?
        .commit()?;
    let applied = package.apply_slide_chart_title(commit.patch())?;
    let restored = applied
        .package()
        .apply_slide_chart_title(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    Ok(())
}

#[test]
fn shortening_a_long_chart_title_publishes_canonical_message_framing() -> TestResult<()> {
    let long = "Quarterly revenue by region ".repeat(12);
    let source = synthetic_package_with_states([
        (Some(true), Some(long.as_str())),
        (Some(true), Some("Q2")),
    ])?;
    let package = Package::from_bytes(&source)?;
    let commit = package
        .edit_slide_chart_title(0usize, 0usize)?
        .set("Q1")?
        .commit()?;
    assert_eq!(
        commit.package().slide_chart_title(0usize, 0usize)?,
        Some("Q1".to_owned())
    );
    let reopened = Package::from_bytes(&exact_bytes(commit.package())?)?;
    let restored = reopened.apply_slide_chart_title(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, exact_bytes(&package)?);
    Ok(())
}

#[test]
fn chart_title_empty_visible_clear_inverse_restores_presence_and_bytes() -> TestResult<()> {
    let bytes = synthetic_package_with_states([(Some(true), None), (Some(true), Some("Costs"))])?;
    let package = Package::from_bytes(&bytes)?;
    let source = exact_bytes(&package)?;
    assert_eq!(
        package.slide_chart_title(0usize, 0usize)?,
        Some(String::new())
    );

    let cleared = package
        .edit_slide_chart_title(0usize, 0usize)?
        .clear()?
        .commit()?;
    assert_eq!(cleared.package().slide_chart_title(0usize, 0usize)?, None);
    assert_eq!(
        message_payload(
            &exact_bytes(cleared.package())?,
            NON_STYLES[0],
            CHART_NON_STYLE_MESSAGE_TYPE
        )?,
        non_style_payload_state(Some(false), None)?
    );

    let restored = cleared
        .package()
        .apply_slide_chart_title(&cleared.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    assert_eq!(
        restored.package().slide_chart_title(0usize, 0usize)?,
        Some(String::new())
    );
    assert_eq!(
        message_payload(
            &exact_bytes(restored.package())?,
            NON_STYLES[0],
            CHART_NON_STYLE_MESSAGE_TYPE
        )?,
        non_style_payload_state(Some(true), None)?
    );
    Ok(())
}

#[test]
fn chart_title_explicit_empty_text_clear_inverse_restores_exact_presence() -> TestResult<()> {
    let bytes =
        synthetic_package_with_states([(Some(true), Some("")), (Some(true), Some("Costs"))])?;
    let package = Package::from_bytes(&bytes)?;
    let source = exact_bytes(&package)?;
    assert_eq!(
        package.slide_chart_title(0usize, 0usize)?,
        Some(String::new())
    );

    let cleared = package
        .edit_slide_chart_title(0usize, 0usize)?
        .clear()?
        .commit()?;
    assert_eq!(cleared.package().slide_chart_title(0usize, 0usize)?, None);
    assert_eq!(
        message_payload(
            &exact_bytes(cleared.package())?,
            NON_STYLES[0],
            CHART_NON_STYLE_MESSAGE_TYPE,
        )?,
        non_style_payload_state(Some(false), None)?,
    );

    let restored = cleared
        .package()
        .apply_slide_chart_title(&cleared.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    assert_eq!(
        restored.package().slide_chart_title(0usize, 0usize)?,
        Some(String::new())
    );
    assert_eq!(
        message_payload(
            &exact_bytes(restored.package())?,
            NON_STYLES[0],
            CHART_NON_STYLE_MESSAGE_TYPE,
        )?,
        non_style_payload_state(Some(true), Some(""))?,
    );
    Ok(())
}

#[test]
fn chart_title_clear_hidden_or_absent_stale_text_is_exact_noop() -> TestResult<()> {
    for state in [(Some(false), Some("stale")), (None, Some("stale"))] {
        let bytes = synthetic_package_with_states([state, (Some(true), Some("Costs"))])?;
        let package = Package::from_bytes(&bytes)?;
        let source = exact_bytes(&package)?;
        assert_eq!(package.slide_chart_title(0usize, 0usize)?, None);

        let cleared = package
            .edit_slide_chart_title(0usize, 0usize)?
            .clear()?
            .commit()?;
        assert!(cleared.patch().is_noop());
        assert!(!cleared.diagnostics().changed());
        assert_eq!(exact_bytes(cleared.package())?, source);
        assert_eq!(
            message_payload(
                &exact_bytes(cleared.package())?,
                NON_STYLES[0],
                CHART_NON_STYLE_MESSAGE_TYPE
            )?,
            non_style_payload_state(state.0, state.1)?
        );
    }
    Ok(())
}

#[test]
fn selector_edit_preserves_unknown_generated_title_spans_and_other_owners() -> TestResult<()> {
    let package = Package::from_bytes(&synthetic_package_with_unknown_title_fields()?)?;
    let source_bytes = exact_bytes(&package)?;
    let source_other_owner =
        message_payload(&source_bytes, NON_STYLES[1], CHART_NON_STYLE_MESSAGE_TYPE)?;

    let committed = package
        .edit_slide_chart_title("Charts", "Revenue")?
        .set("Revenue by region")?
        .commit()?;
    assert_eq!(
        message_payload(
            &exact_bytes(committed.package())?,
            NON_STYLES[0],
            CHART_NON_STYLE_MESSAGE_TYPE,
        )?,
        non_style_payload_state_with_unknown_title_fields(Some(true), Some("Revenue by region"))?,
    );
    assert_eq!(
        message_payload(
            &exact_bytes(committed.package())?,
            NON_STYLES[1],
            CHART_NON_STYLE_MESSAGE_TYPE,
        )?,
        source_other_owner,
    );
    assert_eq!(
        committed
            .package()
            .slide_chart_title(0usize, ChartSelector::name("Revenue by region"))?,
        Some("Revenue by region".to_owned()),
    );
    Ok(())
}

#[test]
fn chart_title_selectors_and_graph_guards_fail_closed() -> TestResult<()> {
    let bytes = synthetic_package()?;
    let package = Package::from_bytes(&bytes)?;
    assert_eq!(
        package.slide_chart_title(0usize, ChartSelector::name("Revenue"))?,
        Some("Revenue".to_owned())
    );
    assert!(matches!(
        package.slide_chart_title(0usize, ChartSelector::name("revenue")),
        Err(ChartTitleError::Refused(
            litchi_keynote::chart::title::Refusal::ChartNameNotFound
        ))
    ));
    assert!(matches!(
        package.slide_chart_title(0usize, ChartSelector::name("Missing")),
        Err(ChartTitleError::Refused(
            litchi_keynote::chart::title::Refusal::ChartNameNotFound
        ))
    ));
    assert!(matches!(
        package.slide_chart_title("charts", 0usize),
        Err(ChartTitleError::Refused(
            litchi_keynote::chart::title::Refusal::SlideNameNotFound
        ))
    ));
    assert!(matches!(
        package
            .edit_slide_chart_title("Missing", 0usize)
            .and_then(|edit| edit.commit()),
        Err(ChartTitleError::Refused(
            litchi_keynote::chart::title::Refusal::SlideNameNotFound
        ))
    ));
    assert!(matches!(
        package
            .edit_slide_chart_title(0usize, 4usize)
            .and_then(|edit| edit.commit()),
        Err(ChartTitleError::Refused(litchi_keynote::chart::title::Refusal::ChartPositionNotFound { position })) if position == Position::new(4)
    ));
    assert!(matches!(
        package
            .edit_slide_chart_title(0usize, ChartSelector::name(""))
            .and_then(|edit| edit.commit()),
        Err(ChartTitleError::Refused(
            litchi_keynote::chart::title::Refusal::EmptyChartName
        ))
    ));
    assert_eq!(exact_bytes(&package)?, bytes);

    let duplicate = Package::from_bytes(&synthetic_package_with_states([
        (Some(true), Some("Revenue")),
        (Some(true), Some("Revenue")),
    ])?)?;
    assert_eq!(
        duplicate.slide_chart_title(0usize, ChartSelector::index(0))?,
        Some("Revenue".to_owned())
    );
    assert_eq!(
        duplicate.slide_chart_title(0usize, ChartSelector::index(1))?,
        Some("Revenue".to_owned())
    );
    assert!(matches!(
        duplicate.slide_chart_title(0usize, ChartSelector::name("Revenue")),
        Err(ChartTitleError::Refused(
            litchi_keynote::chart::title::Refusal::AmbiguousSelector
        ))
    ));
    let duplicate_source = exact_bytes(&duplicate)?;
    assert!(matches!(
        duplicate
            .edit_slide_chart_title(0usize, ChartSelector::name("Revenue"))
            .and_then(|edit| edit.commit()),
        Err(ChartTitleError::Refused(
            litchi_keynote::chart::title::Refusal::AmbiguousSelector
        ))
    ));
    assert_eq!(exact_bytes(&duplicate)?, duplicate_source);

    let malformed = {
        let mut stream = document_stream(&bytes)?;
        let mut archive = Archive::parse(&stream, Default::default())?;
        let object = archive
            .object_mut(CHARTS[0])
            .ok_or_else(|| io::Error::other("missing synthetic chart"))?;
        let message = object
            .messages
            .iter_mut()
            .find(|message| message.type_ == CHART_MESSAGE_TYPE)
            .ok_or_else(|| io::Error::other("missing synthetic chart message"))?;
        let drawable = tsd::DrawableArchive {
            parent: Some(reference(999)),
            title: Some(reference(TITLES[0])),
            ..tsd::DrawableArchive::default()
        }
        .encode_to_vec();
        let mut malformed_chart = Vec::new();
        append_length_delimited_field(
            &mut malformed_chart,
            1,
            &drawable,
            litchi_iwa_common::WireLimits::DEFAULT,
        )?;
        message.data = malformed_chart;
        stream = archive.to_bytes(Default::default())?;
        let compressed = SnappyStream::compress(&stream, Default::default())?;
        Catalog::from_bytes(&bytes, Default::default())?.reassemble_to_bytes(
            &[litchi_iwa_archive::package::EntryEdit::new(
                DOCUMENT_MEMBER,
                &compressed,
            )],
            Limits::default(),
        )?
    };
    let malformed_package = Package::from_bytes(&malformed)?;
    assert!(matches!(
        malformed_package.slide_chart_title(0usize, 0usize),
        Err(ChartTitleError::InvalidSource)
    ));
    assert_eq!(exact_bytes(&malformed_package)?, malformed);
    Ok(())
}

#[test]
fn chart_title_rejects_shared_title_standin_ownership() -> TestResult<()> {
    let source = synthetic_package()?;
    let mut stream = document_stream(&source)?;
    let mut archive = Archive::parse(&stream, Default::default())?;
    let chart = archive
        .object_mut(CHARTS[1])
        .ok_or_else(|| io::Error::other("missing second synthetic chart"))?;
    let message = chart
        .messages
        .iter_mut()
        .find(|message| message.type_ == CHART_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing second synthetic chart message"))?;
    message.data = chart_payload_with_title(1, TITLES[0])?;
    stream = archive.to_bytes(Default::default())?;
    let compressed = SnappyStream::compress(&stream, Default::default())?;
    let malformed = Catalog::from_bytes(&source, Default::default())?.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            &compressed,
        )],
        Limits::default(),
    )?;

    let package = Package::from_bytes(&malformed)?;
    let before = exact_bytes(&package)?;
    assert!(matches!(
        package.slide_chart_title(0usize, 0usize),
        Err(ChartTitleError::InvalidSource)
    ));
    assert!(matches!(
        package
            .edit_slide_chart_title(0usize, 0usize)
            .and_then(|edit| edit.commit()),
        Err(ChartTitleError::InvalidSource)
    ));
    assert_eq!(exact_bytes(&package)?, before);
    Ok(())
}

#[test]
fn chart_title_rejects_shared_non_style_ownership() -> TestResult<()> {
    let source = synthetic_package()?;
    let mut stream = document_stream(&source)?;
    let mut archive = Archive::parse(&stream, Default::default())?;
    let chart = archive
        .object_mut(CHARTS[1])
        .ok_or_else(|| io::Error::other("missing second synthetic chart"))?;
    let message = chart
        .messages
        .iter_mut()
        .find(|message| message.type_ == CHART_MESSAGE_TYPE)
        .ok_or_else(|| io::Error::other("missing second synthetic chart message"))?;
    message.data = chart_payload_with_graph(TITLES[1], NON_STYLES[0])?;
    stream = archive.to_bytes(Default::default())?;
    let compressed = SnappyStream::compress(&stream, Default::default())?;
    let malformed = Catalog::from_bytes(&source, Default::default())?.reassemble_to_bytes(
        &[litchi_iwa_archive::package::EntryEdit::new(
            DOCUMENT_MEMBER,
            &compressed,
        )],
        Limits::default(),
    )?;

    let package = Package::from_bytes(&malformed)?;
    let before = exact_bytes(&package)?;
    assert!(matches!(
        package.slide_chart_title(0usize, 0usize),
        Err(ChartTitleError::InvalidSource)
    ));
    assert!(matches!(
        package
            .edit_slide_chart_title(0usize, 0usize)
            .and_then(|edit| edit.commit()),
        Err(ChartTitleError::InvalidSource)
    ));
    assert_eq!(exact_bytes(&package)?, before);
    Ok(())
}

/// Set the first chart title on `source`, then check that the patch applies
/// to a fresh copy of the source and that its inverse restores the exact
/// source from the reopened edited package.
fn assert_chart_title_round_trips(source: &[u8], title: &str) -> TestResult<Vec<u8>> {
    let commit = Package::from_bytes(source)?
        .edit_slide_chart_title(0usize, 0usize)?
        .set(title)?
        .commit()?;
    let target = exact_bytes(commit.package())?;
    let applied = Package::from_bytes(source)?.apply_slide_chart_title(commit.patch())?;
    assert_eq!(exact_bytes(applied.package())?, target);
    let reopened = Package::from_bytes(&target)?;
    assert_eq!(
        reopened.slide_chart_title(0usize, 0usize)?,
        Some(title.to_owned())
    );
    let restored = reopened.apply_slide_chart_title(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    let redone = Package::from_bytes(source)?
        .apply_slide_chart_title(&commit.patch().inverse().inverse())?;
    assert_eq!(exact_bytes(redone.package())?, target);
    Ok(target)
}

fn chart_title_framing(package: &[u8]) -> TestResult<(usize, usize)> {
    archive_framing::message_length_framing(
        package,
        DOCUMENT_MEMBER,
        NON_STYLES[0],
        CHART_NON_STYLE_MESSAGE_TYPE,
    )
}

fn chart_title_source(base: &[u8], length: usize, width: usize) -> TestResult<Vec<u8>> {
    let padded = archive_framing::with_message_length(
        base,
        DOCUMENT_MEMBER,
        NON_STYLES[0],
        CHART_NON_STYLE_MESSAGE_TYPE,
        length,
    )?;
    let source = archive_framing::with_message_length_width(
        &padded,
        DOCUMENT_MEMBER,
        NON_STYLES[0],
        CHART_NON_STYLE_MESSAGE_TYPE,
        width,
    )?;
    exact_bytes(&Package::from_bytes(&source)?)
}

#[test]
fn chart_title_edits_cross_length_prefix_widths_in_both_directions() -> TestResult<()> {
    let base = synthetic_package_with_states([(Some(true), Some("T")), (Some(true), Some("Q2"))])?;
    let titled = synthetic_package_with_states([
        (Some(true), Some("L".repeat(60).as_str())),
        (Some(true), Some("Q2")),
    ])?;
    for boundary in archive_framing::VARINT_BOUNDARIES {
        for extra_width in [0, 1] {
            for (base, length, title, lengthens) in [
                (&base, boundary - 2, "X".repeat(40), true),
                (&titled, boundary + 2, "S".to_owned(), false),
            ] {
                let width = archive_framing::canonical_width(length) + extra_width;
                let source = chart_title_source(base, length, width)?;
                let target = assert_chart_title_round_trips(&source, &title)?;
                let (edited, edited_width) = chart_title_framing(&target)?;
                assert_eq!(edited > boundary, lengthens, "{boundary}: {edited}");
                let retained = if extra_width == 0 { 0 } else { width };
                assert_eq!(
                    edited_width,
                    archive_framing::canonical_width(edited).max(retained)
                );
            }
        }
    }
    Ok(())
}
