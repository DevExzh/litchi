//! Native Keynote chart-data reads.

use std::path::PathBuf;

use litchi_keynote::{
    ChartData, ChartSelector, Package, Position, SlideSelector,
    chart::data::Error as SlideChartDataError,
};

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

#[path = "support/archive_framing.rs"]
mod archive_framing;

const CHART_MESSAGE_TYPE: u32 = 5_021;

const ROWS: [&str; 2] = ["Region 1", "Region 2"];
const COLUMNS: [&str; 4] = ["April", "May", "June", "July"];
const VALUES: [[f64; 4]; 2] = [[17.0, 26.0, 53.0, 96.0], [55.0, 43.0, 70.0, 58.0]];

fn fixture_path() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/keynote/chart-caption-native.key")
}

fn data_fixture_path() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/keynote/chart-data-native.key")
}

fn edited_data_fixture_path() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/keynote/chart-data-edited-native.key")
}

fn expected(values: [[Option<f64>; 4]; 2]) -> ChartData {
    ChartData::new(
        ROWS.iter().map(|value| (*value).to_owned()).collect(),
        COLUMNS.iter().map(|value| (*value).to_owned()).collect(),
        values
            .into_iter()
            .map(|row| row.into_iter().collect())
            .collect(),
    )
    .expect("native chart data is rectangular")
}

fn exact_bytes(package: &Package) -> TestResult<Vec<u8>> {
    let mut bytes = Vec::new();
    package.write_to(&mut bytes)?;
    Ok(bytes)
}

#[test]
fn native_chart_data_reads_the_selected_grid_and_preserves_exact_bytes() -> TestResult {
    let source = std::fs::read(fixture_path())?;
    let package = Package::from_bytes(&source)?;

    let data = package.slide_chart_data(
        SlideSelector::position(Position::new(0)),
        ChartSelector::index(0),
    )?;

    assert_eq!(data, expected(VALUES.map(|row| row.map(Some))));
    assert_eq!(exact_bytes(&package)?, source);
    Ok(())
}

#[test]
fn native_chart_data_preserves_missing_numeric_cells() -> TestResult {
    let source = std::fs::read(data_fixture_path())?;
    let package = Package::from_bytes(&source)?;

    let data = package.slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?;

    assert_eq!(
        data,
        expected([
            [Some(17.25), None, Some(53.0), Some(96.0)],
            [Some(55.0), Some(43.0), Some(70.0), Some(58.0)],
        ])
    );
    assert_eq!(exact_bytes(&package)?, source);
    Ok(())
}

#[test]
fn native_keynote_saved_chart_data_matches_the_golden_grid_and_caption() -> TestResult {
    let source = std::fs::read(edited_data_fixture_path())?;
    let package = Package::from_bytes(&source)?;

    let data = package.slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?;
    assert_eq!(
        data,
        expected([
            [Some(27.5), Some(12.75), Some(53.0), Some(96.0)],
            [Some(55.0), Some(43.0), Some(70.0), Some(58.0)],
        ])
    );
    assert_eq!(
        package.slide_chart_caption(SlideSelector::index(0), ChartSelector::index(0))?,
        Some(String::from("Native chart caption marker"))
    );
    assert_eq!(exact_bytes(&package)?, source);
    Ok(())
}

#[test]
fn chart_data_rejects_unknown_selectors_before_reading_a_grid() -> TestResult {
    let source = std::fs::read(fixture_path())?;
    let package = Package::from_bytes(&source)?;

    assert!(matches!(
        package.slide_chart_data(SlideSelector::index(0), ChartSelector::index(1)),
        Err(SlideChartDataError::Refused(litchi_keynote::chart::data::Refusal::ChartPositionNotFound { position }))
            if position == Position::new(1)
    ));
    assert!(matches!(
        package.slide_chart_data(SlideSelector::index(1), ChartSelector::index(0)),
        Err(SlideChartDataError::Refused(litchi_keynote::chart::data::Refusal::SlidePositionNotFound { position }))
            if position == Position::new(1)
    ));
    assert!(matches!(
        package.slide_chart_data(SlideSelector::index(0), ChartSelector::name("")),
        Err(SlideChartDataError::Refused(
            litchi_keynote::chart::data::Refusal::EmptyChartName
        ))
    ));
    assert_eq!(exact_bytes(&package)?, source);
    Ok(())
}

#[test]
fn native_chart_data_transaction_rewrites_values_and_restores_exact_source() -> TestResult {
    let source = std::fs::read(data_fixture_path())?;
    let package = Package::from_bytes(&source)?;
    let before = package.slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?;
    let mut values = before.values().to_owned();
    values[0][0] = Some(27.5);
    values[0][1] = Some(12.75);
    let requested = ChartData::new(
        before.row_names().to_owned(),
        before.column_names().to_owned(),
        values,
    )?;

    let edit = package.edit_slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?;
    assert!(format!("{edit:?}").contains("has_selection: false"));
    let noop = edit.set(before.clone()).commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(&noop.patch().inverse(), noop.patch());
    assert!(!noop.diagnostics().changed());
    assert_eq!(exact_bytes(noop.package())?, source);

    let commit = package
        .edit_slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?
        .set(requested.clone())
        .commit()?;
    assert!(commit.diagnostics().changed());
    assert_eq!(commit.diagnostics().touched_components(), 1);
    assert_eq!(
        commit
            .package()
            .slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?,
        requested
    );
    assert!(!commit.patch().is_noop());
    assert!(matches!(
        commit.package().apply_slide_chart_data(commit.patch()),
        Err(SlideChartDataError::PatchConflict)
    ));

    let restored = commit
        .package()
        .apply_slide_chart_data(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    assert_eq!(
        restored
            .package()
            .slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?,
        before
    );
    Ok(())
}

#[test]
fn chart_data_transaction_refuses_label_and_shape_changes() -> TestResult {
    let source = std::fs::read(data_fixture_path())?;
    let package = Package::from_bytes(&source)?;
    let before = package.slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?;

    let mut labels = before.row_names().to_owned();
    labels[0].push_str(" changed");
    let changed_labels = ChartData::new(
        labels,
        before.column_names().to_owned(),
        before.values().to_owned(),
    )?;
    assert!(matches!(
        package
            .edit_slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?
            .set(changed_labels)
            .commit(),
        Err(SlideChartDataError::Refused(
            litchi_keynote::chart::data::Refusal::LabelsChanged
        ))
    ));

    let mut changed_shape = before.values().to_owned();
    for row in &mut changed_shape {
        row.push(None);
    }
    let mut changed_columns = before.column_names().to_owned();
    changed_columns.push(String::from("August"));
    let changed_shape = ChartData::new(
        before.row_names().to_owned(),
        changed_columns,
        changed_shape,
    )?;
    assert!(matches!(
        package
            .edit_slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?
            .set(changed_shape)
            .commit(),
        Err(SlideChartDataError::Refused(
            litchi_keynote::chart::data::Refusal::LabelsChanged
        ))
    ));
    Ok(())
}

/// Commit `target` on the first chart of `source`, then check that the patch
/// applies to a fresh copy of the source and that its inverse restores the
/// exact source from the reopened edited package.
fn assert_data_round_trips(source: &[u8], target: &ChartData) -> TestResult<Vec<u8>> {
    let commit = Package::from_bytes(source)?
        .edit_slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?
        .set(target.clone())
        .commit()?;
    let edited = exact_bytes(commit.package())?;
    let applied = Package::from_bytes(source)?.apply_slide_chart_data(commit.patch())?;
    assert_eq!(exact_bytes(applied.package())?, edited);
    let reopened = Package::from_bytes(&edited)?;
    assert_eq!(
        &reopened.slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?,
        target
    );
    let restored = reopened.apply_slide_chart_data(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    let redone =
        Package::from_bytes(source)?.apply_slide_chart_data(&commit.patch().inverse().inverse())?;
    assert_eq!(exact_bytes(redone.package())?, edited);
    Ok(edited)
}

fn with_value(
    data: &ChartData,
    row: usize,
    column: usize,
    value: Option<f64>,
) -> TestResult<ChartData> {
    let mut values = data.values().to_owned();
    values[row][column] = value;
    Ok(ChartData::new(
        data.row_names().to_owned(),
        data.column_names().to_owned(),
        values,
    )?)
}

#[test]
fn chart_data_edits_cross_length_prefix_widths_in_both_directions() -> TestResult {
    let base = std::fs::read(data_fixture_path())?;
    let chart = archive_framing::unique_object_with_message(&base, CHART_MESSAGE_TYPE)?;
    let member = archive_framing::member_with_object(&base, chart)?;
    let framing = |package: &[u8]| {
        archive_framing::message_length_framing(package, &member, chart, CHART_MESSAGE_TYPE)
    };
    let source_with = |length: usize, width: usize| -> TestResult<Vec<u8>> {
        let padded = archive_framing::with_message_length(
            &base,
            &member,
            chart,
            CHART_MESSAGE_TYPE,
            length,
        )?;
        let source = archive_framing::with_message_length_width(
            &padded,
            &member,
            chart,
            CHART_MESSAGE_TYPE,
            width,
        )?;
        exact_bytes(&Package::from_bytes(&source)?)
    };
    let before = Package::from_bytes(&base)?
        .slide_chart_data(SlideSelector::index(0), ChartSelector::index(0))?;
    // The native fixture's second cell is missing: filling it lengthens the
    // chart message and clearing the first cell shortens it.
    let filled = with_value(&before, 0, 1, Some(12.75))?;
    let cleared = with_value(&before, 0, 0, None)?;
    let (natural, natural_width) = framing(&base)?;
    assert_eq!(natural_width, 2);
    // A native chart message with a data grid never fits a one-byte length,
    // so its narrowest boundary is between two and three bytes.
    let boundary = archive_framing::VARINT_BOUNDARIES[1];
    let mut cases = vec![
        // No boundary is crossed; only the source width is noncanonical.
        (natural, 3, filled.clone(), None),
        (natural, 3, cleared.clone(), None),
    ];
    for extra_width in [0, 1] {
        cases.push((boundary - 1, 2 + extra_width, filled.clone(), Some(true)));
        cases.push((boundary + 1, 3 + extra_width, cleared.clone(), Some(false)));
    }
    for (length, width, target, lengthens) in cases {
        let source = source_with(length, width)?;
        let edited = assert_data_round_trips(&source, &target)?;
        let (edited_length, edited_width) = framing(&edited)?;
        if let Some(lengthens) = lengthens {
            assert_eq!(edited_length > boundary, lengthens, "{edited_length}");
        }
        let retained = if width == archive_framing::canonical_width(length) {
            0
        } else {
            width
        };
        assert_eq!(
            edited_width,
            archive_framing::canonical_width(edited_length).max(retained)
        );
    }
    Ok(())
}
