use super::*;
use buffa::Message as _;
use litchi_iwa_protos::tsch;

fn request<'source>(
    rows: &'source [String],
    columns: &'source [String],
    values: &'source [Vec<Option<f64>>],
    seed: u64,
) -> ChartGridCreationRequest<'source> {
    ChartGridCreationRequest::new(rows, columns, values, seed)
}

fn legacy(rows: &[String], columns: &[String], values: &[Vec<Option<f64>>], seed: u64) -> Vec<u8> {
    let row_id_map = rows
        .iter()
        .enumerate()
        .map(
            |(index, _)| tsch::chart_grid_archive::chart_grid_row_column_id_map::Entry {
                unique_id: deterministic_uuid(seed.wrapping_add(index as u64)),
                index: u32::try_from(index).expect("test index"),
            },
        )
        .collect();
    let column_id_map = columns
        .iter()
        .enumerate()
        .map(
            |(index, _)| tsch::chart_grid_archive::chart_grid_row_column_id_map::Entry {
                unique_id: deterministic_uuid(
                    seed.wrapping_add(1u64 << 47).wrapping_add(index as u64),
                ),
                index: u32::try_from(index).expect("test index"),
            },
        )
        .collect();
    tsch::ChartGridArchive {
        row_name: rows.to_vec(),
        column_name: columns.to_vec(),
        grid_row: values
            .iter()
            .map(|row| tsch::GridRow {
                value: row
                    .iter()
                    .map(|numeric_value| tsch::GridValue {
                        numeric_value: *numeric_value,
                        ..Default::default()
                    })
                    .collect(),
            })
            .collect(),
        id_map: Some(tsch::chart_grid_archive::ChartGridRowColumnIdMap {
            row_id_map,
            column_id_map,
        }),
    }
    .encode_to_vec()
}

fn deterministic_uuid(seed: u64) -> String {
    format!("00000000-0000-4000-8000-{:012X}", seed & UUID_SUFFIX_MASK)
}

fn sample() -> (Vec<String>, Vec<String>, Vec<Vec<Option<f64>>>) {
    (
        vec![String::from("North"), String::from("South")],
        vec![
            String::from("April"),
            String::from("May"),
            String::from("June"),
        ],
        vec![
            vec![Some(27.5), None, Some(-0.0)],
            vec![Some(55.0), Some(12.75), None],
        ],
    )
}

#[test]
fn matches_legacy_native_grid_bytes() {
    let (rows, columns, values) = sample();
    let request = request(&rows, &columns, &values, u64::MAX);
    let output = encode_chart_grid(request, EncodeOptions::for_request(&request))
        .expect("bounded grid encoding");
    assert_eq!(output.bytes(), legacy(&rows, &columns, &values, u64::MAX));
    assert_eq!(output.report().cells, 6);
    assert_eq!(output.report().labels, 5);
    assert_eq!(output.report().allocations, 1);
}

#[test]
fn prepared_execution_is_exact_and_one_below_each_resource_refuses() {
    let (rows, columns, values) = sample();
    let request = request(&rows, &columns, &values, 17);
    let prepared = prepare_chart_grid_creation(request, EncodeOptions::for_request(&request))
        .expect("prepare");
    let exact = prepared.execution_requirements();
    assert!(prepared.execute(exact.exact()).is_ok());

    let cases = [
        (
            "output",
            exact.exact().with_output_bytes(exact.output_bytes() - 1),
        ),
        ("fields", exact.exact().with_fields(exact.fields() - 1)),
        (
            "work",
            exact.exact().with_work_bytes(exact.work_bytes() - 1),
        ),
        (
            "allocations",
            exact.exact().with_allocations(exact.allocations() - 1),
        ),
        (
            "retained",
            exact
                .exact()
                .with_retained_bytes(exact.retained_bytes() - 1),
        ),
        (
            "scratch",
            exact.exact().with_scratch_bytes(exact.scratch_bytes() - 1),
        ),
        ("cells", exact.exact().with_cells(exact.cells() - 1)),
        ("labels", exact.exact().with_labels(exact.labels() - 1)),
        (
            "text",
            exact.exact().with_text_bytes(exact.text_bytes() - 1),
        ),
        ("depth", exact.exact().with_max_depth(exact.max_depth - 1)),
    ];
    for (name, limits) in cases {
        assert!(
            matches!(prepared.execute(limits), Err(EncodeError::Limit(_))),
            "one-below {name} must refuse"
        );
    }
}

#[test]
fn rejects_shape_and_nonfinite_values_before_output() {
    let rows = vec![String::from("row")];
    let columns = vec![String::from("value")];
    let values = vec![vec![]];
    let request_value = request(&rows, &columns, &values, 0);
    assert!(matches!(
        prepare_chart_grid_creation(request_value, EncodeOptions::for_request(&request_value)),
        Err(EncodeError::InvalidInput(
            InvalidInput::ColumnCountMismatch { .. }
        ))
    ));

    let values = vec![vec![Some(f64::NAN)]];
    let request = request(&rows, &columns, &values, 0);
    assert!(matches!(
        prepare_chart_grid_creation(request, EncodeOptions::for_request(&request)),
        Err(EncodeError::InvalidInput(InvalidInput::NonFiniteNumeric {
            row: 0,
            column: 0
        }))
    ));
}

#[test]
fn preserves_empty_grid_values_as_repeated_empty_messages() {
    let rows = vec![String::from("r")];
    let columns = vec![String::from("c")];
    let values = vec![vec![None]];
    let request = request(&rows, &columns, &values, 0);
    let output =
        encode_chart_grid(request, EncodeOptions::for_request(&request)).expect("empty scalar");
    assert_eq!(output.bytes(), legacy(&rows, &columns, &values, 0));
}
