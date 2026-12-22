//! Public integration coverage for selector-first Numbers cell reads and batches.

use std::{fmt::Debug, path::PathBuf};

use litchi_iwa_archive::{Limits, package::Catalog};
use litchi_iwa_core::{Archive, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::tst;
use litchi_numbers::{
    Package, SheetSelector, TableSelector,
    cell::Value,
    table::{
        Area, At, Dimensions,
        cells::{
            Change, Commit, DependencyKind, Diagnostics, Edit, Error, Input, LimitKind, Patch,
            Path, State, Storage,
        },
    },
};

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

const FIXTURE_MARKER: &str = "Litchi native Numbers fixture";
const CANONICAL_PREVIEWS: [&str; 3] = ["preview.jpg", "preview-micro.jpg", "preview-web.jpg"];

fn fixture_path() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../test-data/iwork/numbers/basic.numbers")
}

fn assert_send_sync_debug<T: Send + Sync + Debug>() {}

trait ExactBytes {
    fn exact_bytes(&self) -> Vec<u8>;
}

impl ExactBytes for Package {
    fn exact_bytes(&self) -> Vec<u8> {
        let mut bytes = Vec::new();
        self.write_to(&mut bytes)
            .expect("an in-memory Vec accepts package bytes");
        bytes
    }
}

fn assert_exact_scalar_locality(
    source: &[u8],
    target: &[u8],
    expected_changed_members: &[&str],
) -> TestResult {
    let source = Catalog::from_bytes(source, Default::default())?;
    let target = Catalog::from_bytes(target, Default::default())?;
    let mut changed_members = Vec::new();

    for before in source.iter() {
        let after = target
            .iter()
            .find(|candidate| candidate.name() == before.name());
        if CANONICAL_PREVIEWS.contains(&before.name()) {
            assert!(after.is_none(), "preview {} was retained", before.name());
            continue;
        }
        let after = after.ok_or_else(|| {
            std::io::Error::other(format!("member {} was unexpectedly deleted", before.name()))
        })?;
        if before.data() == after.data() {
            assert_eq!(
                before.raw_record().local_record(),
                after.raw_record().local_record(),
                "unchanged member {} lost its exact local record",
                before.name()
            );
        } else {
            changed_members.push(before.name());
        }
    }
    assert_eq!(changed_members, expected_changed_members);
    assert_eq!(target.len() + CANONICAL_PREVIEWS.len(), source.len());
    Ok(())
}

fn string_lists(package: &[u8]) -> TestResult<Vec<tst::TableDataList>> {
    let catalog = Catalog::from_bytes(package, Default::default())?;
    let mut lists = Vec::new();
    for entry in catalog
        .iter()
        .filter(|entry| entry.name().ends_with(".iwa"))
    {
        let stream = SnappyStream::decompress(entry.data(), Default::default())?;
        let archive = Archive::parse(stream.as_bytes(), Default::default())?;
        for message in archive
            .objects
            .iter()
            .flat_map(|object| object.messages.iter())
            .filter(|message| matches!(message.type_, 6_005 | 6_201))
        {
            let Ok(list) = tst::TableDataList::decode_from_slice(message.data.as_slice()) else {
                continue;
            };
            if list.list_type == tst::table_data_list::ListType::String as i32 {
                lists.push(list);
            }
        }
    }
    Ok(lists)
}

fn string_list_with_text(package: &[u8], text: &str) -> TestResult<tst::TableDataList> {
    let mut lists = string_lists(package)?
        .into_iter()
        .filter(|list| {
            list.entries
                .iter()
                .any(|entry| entry.string.as_deref() == Some(text))
        })
        .collect::<Vec<_>>();
    if lists.len() != 1 {
        return Err(std::io::Error::other(format!(
            "expected one native string list containing selected text, found {}",
            lists.len()
        ))
        .into());
    }
    Ok(lists.remove(0))
}

#[test]
fn native_single_reads_use_checked_index_and_name_selectors() -> TestResult {
    let package = Package::open(fixture_path())?;
    let b2 = At::from_a1("B2")?;
    let b3 = At::from_a1("B3")?;
    let g22 = At::from_a1("G22")?;

    let text_by_index = package.table_cell(0usize, 0usize, b2)?;
    let text_by_name = package.table_cell(
        SheetSelector::name("Sheet 1"),
        TableSelector::name("Table 1"),
        b2,
    )?;
    assert_eq!(text_by_name, text_by_index);
    assert_eq!(text_by_index.position(), b2);
    assert!(matches!(
        text_by_index.storage(),
        Storage::Stored(Value::Text(text)) if text == FIXTURE_MARKER
    ));
    assert_eq!(
        text_by_index.storage().value().map(Value::cell_type),
        Some(litchi_numbers::cell::Type::Text)
    );

    let number = package.table_cell("Sheet 1", "Table 1", b3)?;
    assert_eq!(number.position(), b3);
    assert!(matches!(
        number.storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 42.0
    ));

    let missing = package.table_cell("Sheet 1", "Table 1", g22)?;
    assert_eq!(missing.position(), g22);
    assert!(missing.storage().is_missing());
    assert_eq!(missing.storage().value(), None);
    assert!(matches!(missing.storage(), Storage::Missing));
    Ok(())
}

#[test]
fn native_a1_read_helpers_match_checked_coordinate_reads() -> TestResult {
    let package = Package::open(fixture_path())?;

    let coordinate = package.table_cell("Sheet 1", "Table 1", At::from_a1("B2")?)?;
    let a1 = package.table_cell_a1("Sheet 1", "Table 1", "B2")?;
    assert_eq!(a1, coordinate);

    let coordinate_range = package.table_cells("Sheet 1", "Table 1", Area::from_a1("B2:C3")?)?;
    let a1_range = package.table_cells_a1("Sheet 1", "Table 1", "$B$2:$C$3")?;
    assert_eq!(a1_range, coordinate_range);

    assert!(matches!(
        package.table_cell_a1("Sheet 1", "Table 1", "A0"),
        Err(Error::Refused(
            litchi_numbers::table::cells::Refusal::InvalidAddress
        ))
    ));
    assert!(matches!(
        package.table_cells_a1("Sheet 1", "Table 1", "A1:B2:C3"),
        Err(Error::Refused(
            litchi_numbers::table::cells::Refusal::InvalidAddress
        ))
    ));
    Ok(())
}

#[test]
fn native_scalar_shortcuts_share_selector_atomic_and_inverse_paths() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let b3 = At::from_a1("B3")?;

    let no_op = package.set_table_cell(
        SheetSelector::index(0),
        TableSelector::index(0),
        b3,
        Input::number(42.0)?,
    )?;
    assert!(no_op.patch().is_noop());
    assert!(!no_op.diagnostics().changed());
    assert_eq!(no_op.package().exact_bytes(), source);

    let changed = package.set_table_cell_a1(
        SheetSelector::name("Sheet 1"),
        TableSelector::name("Table 1"),
        "B3",
        Input::number(43.0)?,
    )?;
    assert_eq!(changed.diagnostics().requested_cells(), 1);
    assert_eq!(changed.diagnostics().changed_cells(), 1);
    assert!(matches!(
        changed.package().table_cell(0usize, 0usize, b3)?.storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 43.0
    ));

    let cleared = changed.package().clear_table_cell(0usize, 0usize, b3)?;
    assert!(matches!(
        cleared.package().table_cell(0usize, 0usize, b3)?.storage(),
        Storage::Stored(Value::Empty)
    ));
    assert_eq!(
        cleared
            .package()
            .apply_table_cells(&cleared.patch().inverse())?
            .package()
            .exact_bytes(),
        changed.package().exact_bytes()
    );

    let restored = changed
        .package()
        .apply_table_cells(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);

    assert!(matches!(
        package.clear_table_cell_a1(0usize, 0usize, "A0"),
        Err(Error::Refused(
            litchi_numbers::table::cells::Refusal::InvalidAddress
        ))
    ));
    assert_eq!(package.exact_bytes(), source);
    Ok(())
}

#[test]
fn a_native_formula_error_survives_an_independent_cache_refresh() -> TestResult {
    use litchi_numbers::table::{FormulaCachedValue, cells::Refusal};

    let path = fixture_path().with_file_name("cell-value-native.numbers");
    let package = Package::open(path)?;
    let source = package.exact_bytes();
    let sum = At::from_a1("B6")?;
    let broken = At::from_a1("B7")?;
    let original = package.table(0usize, 0usize)?.unwrap();
    assert!(matches!(original.get(broken), Some(Value::Formula(_))));
    assert!(original.formula_cache(broken).is_none());
    let changed = package.set_table_cell_a1(0usize, 0usize, "B2", Input::number(91.0)?)?;
    assert_exact_scalar_locality(
        &source,
        &changed.package().exact_bytes(),
        &["Index/Tables/Tile-905023.iwa"],
    )?;
    let reopened = Package::from_bytes(&changed.package().exact_bytes())?;
    let table = reopened.table(0usize, 0usize)?.unwrap();
    assert_eq!(table.get(sum), original.get(sum));
    assert!(matches!(
        table.formula_cache(sum),
        Some(FormulaCachedValue::Number(value)) if value.get() == 92.0
    ));
    assert_eq!(table.get(broken), original.get(broken));
    assert_eq!(table.formula_cache(broken), original.formula_cache(broken));
    let replay = package.apply_table_cells(changed.patch())?;
    assert_eq!(replay.package().exact_bytes(), reopened.exact_bytes());
    let undo = reopened.apply_table_cells(&changed.patch().inverse())?;
    assert_eq!(undo.package().exact_bytes(), source);

    for attempt in [
        package.set_table_cell(0usize, 0usize, broken, Input::number(1.0)?),
        package.clear_table_cell(0usize, 0usize, broken),
    ] {
        assert!(matches!(
            attempt,
            Err(Error::Refused(Refusal::UnsupportedDependency {
                kind: DependencyKind::FormulaCache,
                ..
            }))
        ));
    }
    assert_eq!(package.exact_bytes(), source);
    Ok(())
}

#[test]
fn two_error_hosts_in_reverse_grid_order_remain_intact() -> TestResult {
    let package = Package::open(fixture_path().with_file_name("table-data-list-native.numbers"))?;
    let changed = package.set_table_cell_a1(0usize, 0usize, "B2", Input::number(51.0)?)?;
    let result = changed.package();
    for address in ["C10", "B7"] {
        assert_eq!(
            package.table_cell_a1(0usize, 0usize, address)?,
            result.table_cell_a1(0usize, 0usize, address)?
        );
        assert!(result.clear_table_cell_a1(0usize, 0usize, address).is_err());
    }
    Ok(())
}

#[test]
fn native_dense_range_is_row_major_and_presence_preserving() -> TestResult {
    let package = Package::open(fixture_path())?;
    let states = package.table_cells(
        SheetSelector::index(0),
        TableSelector::index(0),
        Area::from_a1("B2:B3")?,
    )?;

    assert_eq!(states.len(), 2);
    assert_eq!(states[0].position(), At::from_a1("B2")?);
    assert_eq!(states[1].position(), At::from_a1("B3")?);
    assert!(matches!(
        states[0].storage(),
        Storage::Stored(Value::Text(text)) if text == FIXTURE_MARKER
    ));
    assert!(matches!(
        states[1].storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 42.0
    ));

    let missing = package.table_cells(0usize, 0usize, Area::from_a1("F21:G22")?)?;
    assert_eq!(missing.len(), 4);
    assert_eq!(
        missing.iter().map(State::position).collect::<Vec<_>>(),
        ["F21", "G21", "F22", "G22"]
            .map(At::from_a1)
            .into_iter()
            .collect::<Result<Vec<_>, _>>()?
    );
    assert!(missing.iter().all(|state| state.storage().is_missing()));
    Ok(())
}

#[test]
fn missing_selectors_and_bounds_return_typed_errors() -> TestResult {
    let package = Package::open(fixture_path())?;
    let b2 = At::from_a1("B2")?;
    assert!(matches!(
        package.table_cell("missing sheet", 0usize, b2),
        Err(Error::Refused(
            litchi_numbers::table::cells::Refusal::SheetNotFound
        ))
    ));
    assert!(matches!(
        package.table_cell(0usize, "missing table", b2),
        Err(Error::Refused(
            litchi_numbers::table::cells::Refusal::TableNotFound
        ))
    ));

    let dimensions = Dimensions::new(22, 7);
    let outside = At::new(22, 0);
    assert!(matches!(
        package.table_cell(0usize, 0usize, outside),
        Err(Error::Refused(litchi_numbers::table::cells::Refusal::OutOfBounds {
            position,
            dimensions: actual,
        })) if position == outside && actual == dimensions
    ));

    let end = At::new(22, 8);
    let outside_range = Area::new(At::new(21, 6), end)?;
    assert!(matches!(
        package.table_cells(0usize, 0usize, outside_range),
        Err(Error::Refused(litchi_numbers::table::cells::Refusal::OutOfBounds {
            position,
            dimensions: actual,
        })) if position == end && actual == dimensions
    ));
    Ok(())
}

#[test]
fn public_read_values_are_send_sync_and_debug_redacted() -> TestResult {
    assert_send_sync_debug::<Package>();
    assert_send_sync_debug::<Storage>();
    assert_send_sync_debug::<State>();
    assert_send_sync_debug::<Error>();
    assert_send_sync_debug::<LimitKind>();
    assert_send_sync_debug::<Path>();

    let package = Package::open(fixture_path())?;
    let state = package.table_cell("Sheet 1", "Table 1", At::from_a1("B2")?)?;
    for rendered in [format!("{state:?}"), format!("{:?}", state.storage())] {
        assert!(rendered.contains("Text"));
        assert!(!rendered.contains(FIXTURE_MARKER));
    }

    let error = package
        .table_cell("private missing sheet name", 0usize, At::new(0, 0))
        .expect_err("missing selector must fail");
    for rendered in [format!("{error:?}"), error.to_string()] {
        assert!(!rendered.contains("private missing sheet name"));
        assert!(!rendered.contains(FIXTURE_MARKER));
    }
    Ok(())
}

#[test]
fn native_number_change_is_exact_reversible_and_source_bound() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let b3 = At::from_a1("B3")?;

    let commit = package
        .edit_table_cells(0usize, 0usize)?
        .set(b3, Input::number(43.0)?)?
        .commit()?;
    let diagnostics = commit.diagnostics();
    assert!(diagnostics.changed());
    assert_eq!(diagnostics.requested_cells(), 1);
    assert_eq!(diagnostics.changed_cells(), 1);
    assert_eq!(diagnostics.touched_components(), 1);
    assert_eq!(diagnostics.refreshed_formula_caches(), 0);
    assert_eq!(diagnostics.deleted_previews(), 3);
    assert!(diagnostics.full_reparse_performed());

    let patch = commit.patch();
    assert_eq!(patch.path(), Path::Table { sheet: 0, table: 0 });
    assert_eq!(patch.len(), 1);
    assert!(!patch.is_noop());
    assert_ne!(patch.source_fingerprint(), patch.target_fingerprint());
    assert!(matches!(
        commit.package().table_cell(0usize, 0usize, b3)?.storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 43.0
    ));

    let target = commit.package().exact_bytes();
    assert_ne!(target, source);
    assert_exact_scalar_locality(&source, &target, &["Index/Tables/Tile.iwa"])?;
    assert_eq!(
        package.apply_table_cells(patch)?.package().exact_bytes(),
        target
    );

    let reopened = Package::from_bytes(&target)?;
    assert!(matches!(
        reopened.apply_table_cells(patch),
        Err(Error::PatchConflict)
    ));
    let inverse = patch.inverse();
    assert_eq!(inverse.inverse(), *patch);
    let restored = reopened.apply_table_cells(&inverse)?;
    assert_eq!(restored.package().exact_bytes(), source);
    assert!(matches!(
        restored
            .package()
            .table_cell("Sheet 1", "Table 1", b3)?
            .storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 42.0
    ));
    Ok(())
}

#[test]
fn changed_patch_preserves_exact_source_preview_subset() -> TestResult {
    let native = std::fs::read(fixture_path())?;
    let masked = Catalog::from_bytes(&native, Default::default())?
        .reassemble_with_deletions_to_bytes(
            &[],
            &["preview.jpg", "preview-web.jpg"],
            Limits::default(),
        )?;
    let masked_catalog = Catalog::from_bytes(&masked, Default::default())?;
    assert_eq!(
        CANONICAL_PREVIEWS
            .iter()
            .copied()
            .filter(|name| masked_catalog.iter().any(|entry| entry.name() == *name))
            .collect::<Vec<_>>(),
        ["preview-micro.jpg"]
    );

    let package = Package::from_bytes(&masked)?;
    let source = package.exact_bytes();
    let commit = package
        .edit_table_cells(0usize, 0usize)?
        .set_a1("B3", Input::number(43.0)?)?
        .commit()?;
    assert_eq!(commit.diagnostics().deleted_previews(), 1);
    let target = commit.package().exact_bytes();
    let target_catalog = Catalog::from_bytes(&target, Default::default())?;
    assert!(
        CANONICAL_PREVIEWS
            .iter()
            .all(|preview| target_catalog.iter().all(|entry| entry.name() != *preview))
    );
    assert_eq!(
        package
            .apply_table_cells(commit.patch())?
            .package()
            .exact_bytes(),
        target
    );
    assert_eq!(
        commit
            .package()
            .apply_table_cells(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        source
    );
    Ok(())
}

#[test]
fn native_mixed_scalar_batch_roundtrips_from_one_final_state() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let commit = package
        .edit_table_cells("Sheet 1", "Table 1")?
        .set_a1("B3", Input::number(43.5)?)?
        .set_a1("C3", Input::boolean(true))?
        .set_a1("D3", Input::date(123_456.25)?)?
        .set_a1("E3", Input::duration(90.5)?)?
        .commit()?;

    assert_eq!(commit.patch().len(), 4);
    assert_eq!(commit.diagnostics().requested_cells(), 4);
    assert_eq!(commit.diagnostics().changed_cells(), 4);
    // The tile and both header buckets: C3:E3 add cells to their columns.
    assert_eq!(commit.diagnostics().touched_components(), 3);
    let states = commit
        .package()
        .table_cells(0usize, 0usize, Area::from_a1("B3:E3")?)?;
    assert!(matches!(
        states[0].storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 43.5
    ));
    assert!(matches!(
        states[1].storage(),
        Storage::Stored(Value::Boolean(true))
    ));
    assert!(matches!(
        states[2].storage(),
        Storage::Stored(Value::Date(value)) if value.get() == 123_456.25
    ));
    assert!(matches!(
        states[3].storage(),
        Storage::Stored(Value::Duration(value)) if value.get() == 90.5
    ));

    let restored = commit
        .package()
        .apply_table_cells(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn native_same_tile_mixed_equal_and_changed_counts_final_delta() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let commit = package
        .edit_table_cells(0usize, 0usize)?
        .set_a1("B3", Input::number(42.0)?)?
        .set_a1("C3", Input::boolean(true))?
        .commit()?;

    assert_eq!(commit.patch().len(), 2);
    assert_eq!(commit.diagnostics().requested_cells(), 2);
    assert_eq!(commit.diagnostics().changed_cells(), 1);
    // The tile and both header buckets: C3 adds a cell to column C.
    assert_eq!(commit.diagnostics().touched_components(), 3);
    assert!(matches!(
        commit
            .package()
            .table_cell(0usize, 0usize, At::from_a1("B3")?)?
            .storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 42.0
    ));
    assert!(matches!(
        commit
            .package()
            .table_cell(0usize, 0usize, At::from_a1("C3")?)?
            .storage(),
        Storage::Stored(Value::Boolean(true))
    ));
    let target = commit.package().exact_bytes();
    assert_exact_scalar_locality(
        &source,
        &target,
        &[
            "Index/Tables/Tile.iwa",
            "Index/Tables/HeaderStorageBucket-904855-2.iwa",
            "Index/Tables/HeaderStorageBucket-904899-2.iwa",
        ],
    )?;
    assert_eq!(
        commit
            .package()
            .apply_table_cells(&commit.patch().inverse())?
            .package()
            .exact_bytes(),
        source
    );
    Ok(())
}

#[test]
fn native_clear_preserves_stored_empty_as_distinct_from_missing() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let b3 = At::from_a1("B3")?;
    let g22 = At::from_a1("G22")?;
    let commit = package
        .edit_table_cells(0usize, 0usize)?
        .clear(b3)?
        .commit()?;

    assert!(commit.diagnostics().changed());
    assert_eq!(commit.diagnostics().requested_cells(), 1);
    assert_eq!(commit.diagnostics().changed_cells(), 1);
    assert!(matches!(
        commit.package().table_cell(0usize, 0usize, b3)?.storage(),
        Storage::Stored(Value::Empty)
    ));
    assert!(matches!(
        commit.package().table_cell(0usize, 0usize, g22)?.storage(),
        Storage::Missing
    ));

    let restored = commit
        .package()
        .apply_table_cells(&commit.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    assert!(matches!(
        restored.package().table_cell(0usize, 0usize, b3)?.storage(),
        Storage::Stored(Value::Number(value)) if value.get() == 42.0
    ));

    let cleared = commit.into_package();
    let cleared_source = cleared.exact_bytes();
    let noop = cleared
        .edit_table_cells(0usize, 0usize)?
        .clear(b3)?
        .commit()?;
    assert!(noop.patch().is_noop());
    assert!(!noop.diagnostics().changed());
    assert_eq!(noop.diagnostics().requested_cells(), 1);
    assert_eq!(noop.diagnostics().changed_cells(), 0);
    assert_eq!(noop.diagnostics().touched_components(), 0);
    assert_eq!(noop.diagnostics().deleted_previews(), 0);
    assert_eq!(noop.package().exact_bytes(), cleared_source);
    Ok(())
}

#[test]
fn native_text_replacement_and_clear_update_exact_string_ownership() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let source_strings = string_list_with_text(&source, FIXTURE_MARKER)?;
    let original = source_strings
        .entries
        .iter()
        .find(|entry| entry.string.as_deref() == Some(FIXTURE_MARKER))
        .ok_or_else(|| std::io::Error::other("fixture marker string entry is missing"))?;
    let original_key = original.key;
    assert_eq!(original.refcount, 1);

    let replacement = "Focused native batch text";
    let changed = package
        .edit_table_cells(0usize, 0usize)?
        .set_a1("B2", Input::text(replacement)?)?
        .commit()?;
    assert!(matches!(
        changed
            .package()
            .table_cell(0usize, 0usize, At::from_a1("B2")?)?
            .storage(),
        Storage::Stored(Value::Text(value)) if value == replacement
    ));
    let changed_bytes = changed.package().exact_bytes();
    let changed_strings = string_list_with_text(&changed_bytes, replacement)?;
    assert!(
        changed_strings
            .entries
            .iter()
            .all(|entry| entry.key != original_key)
    );
    let inserted = changed_strings
        .entries
        .iter()
        .find(|entry| entry.string.as_deref() == Some(replacement))
        .ok_or_else(|| std::io::Error::other("replacement string entry is missing"))?;
    assert_eq!(inserted.refcount, 1);
    assert_ne!(inserted.key, original_key);
    assert_eq!(
        changed_strings.next_list_id,
        source_strings.next_list_id + 1
    );

    let cleared = changed
        .package()
        .edit_table_cells(0usize, 0usize)?
        .clear_a1("B2")?
        .commit()?;
    assert!(matches!(
        cleared
            .package()
            .table_cell(0usize, 0usize, At::from_a1("B2")?)?
            .storage(),
        Storage::Stored(Value::Empty)
    ));
    assert!(
        string_lists(&cleared.package().exact_bytes())?
            .iter()
            .flat_map(|list| list.entries.iter())
            .all(|entry| entry.string.as_deref() != Some(replacement))
    );

    let restored = changed
        .package()
        .apply_table_cells(&changed.patch().inverse())?;
    assert_eq!(restored.package().exact_bytes(), source);
    Ok(())
}

#[test]
fn native_exact_noop_bypasses_changed_path_and_preserves_source() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let commit = package
        .edit_table_cells("Sheet 1", "Table 1")?
        .set_a1("B3", Input::number(42.0)?)?
        .clear_a1("G22")?
        .commit()?;

    assert!(commit.patch().is_noop());
    assert_eq!(commit.patch().len(), 2);
    assert_eq!(
        commit.patch().source_fingerprint(),
        commit.patch().target_fingerprint()
    );
    assert_eq!(commit.package().exact_bytes(), source);
    let diagnostics = commit.diagnostics();
    assert!(!diagnostics.changed());
    assert_eq!(diagnostics.requested_cells(), 2);
    assert_eq!(diagnostics.changed_cells(), 0);
    assert_eq!(diagnostics.touched_components(), 0);
    assert_eq!(diagnostics.refreshed_formula_caches(), 0);
    assert_eq!(diagnostics.deleted_previews(), 0);
    assert!(!diagnostics.full_reparse_performed());

    let applied = package.apply_table_cells(commit.patch())?;
    assert!(applied.patch().is_noop());
    assert_eq!(applied.package().exact_bytes(), source);
    assert_eq!(
        applied
            .package()
            .apply_table_cells(&applied.patch().inverse())?
            .package()
            .exact_bytes(),
        source
    );
    Ok(())
}

#[test]
fn duplicate_bounds_and_addresses_fail_before_publication() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let b3 = At::from_a1("B3")?;
    let duplicate = package
        .edit_table_cells(0usize, 0usize)?
        .set(b3, Input::number(43.0)?)?
        .clear(b3)?
        .commit()
        .expect_err("duplicate coordinates must fail");
    assert!(matches!(
        duplicate,
        Error::Refused(litchi_numbers::table::cells::Refusal::DuplicatePosition { position }) if position == b3
    ));

    let outside = At::new(22, 0);
    let bounds = package
        .edit_table_cells(0usize, 0usize)?
        .set(outside, Input::number(43.0)?)
        .expect_err("out-of-bounds coordinate must fail while staging");
    assert!(matches!(
        bounds,
        Error::Refused(litchi_numbers::table::cells::Refusal::OutOfBounds {
            position,
            dimensions,
        }) if position == outside && dimensions == Dimensions::new(22, 7)
    ));
    assert!(matches!(
        package
            .edit_table_cells(0usize, 0usize)?
            .set_a1("private invalid address", Input::boolean(true)),
        Err(Error::Refused(
            litchi_numbers::table::cells::Refusal::InvalidAddress
        ))
    ));
    assert_eq!(package.exact_bytes(), source);
    Ok(())
}

#[test]
fn native_header_name_index_allows_noop_and_refuses_change() -> TestResult {
    let package = Package::open(fixture_path())?;
    let source = package.exact_bytes();
    let noop = package
        .edit_table_cells(0usize, 0usize)?
        .clear_a1("A1")?
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), source);

    let error = package
        .edit_table_cells(0usize, 0usize)?
        .set_a1("A1", Input::text("Input batch")?)?
        .commit()
        .expect_err("header-name indexed edits must refuse atomically");
    assert!(matches!(
        error,
        Error::Refused(
            litchi_numbers::table::cells::Refusal::UnsupportedDependency {
                path: Path::Table { sheet: 0, table: 0 },
                kind: DependencyKind::HeaderNameIndex,
            }
        )
    ));
    assert_eq!(package.exact_bytes(), source);
    Ok(())
}

#[test]
fn locked_table_allows_exact_noop_and_refuses_changed_cell() -> TestResult {
    let package = Package::open(fixture_path())?;
    let mut lock = package.edit_table_lock(0usize, 0usize)?;
    lock.lock();
    let locked = lock.commit()?.into_package();
    let source = locked.exact_bytes();

    let noop = locked
        .edit_table_cells(0usize, 0usize)?
        .set_a1("B3", Input::number(42.0)?)?
        .commit()?;
    assert!(noop.patch().is_noop());
    assert_eq!(noop.package().exact_bytes(), source);

    let error = locked
        .edit_table_cells(0usize, 0usize)?
        .set_a1("B3", Input::number(43.0)?)?
        .commit()
        .expect_err("a locked table must refuse a changed cell batch");
    assert!(matches!(
        error,
        Error::Refused(litchi_numbers::table::cells::Refusal::TableLocked {
            path: Path::Table { sheet: 0, table: 0 }
        })
    ));
    assert_eq!(locked.exact_bytes(), source);
    Ok(())
}

#[test]
fn public_mutation_values_are_send_sync_and_debug_redacted() -> TestResult {
    assert_send_sync_debug::<Input>();
    assert_send_sync_debug::<Change>();
    assert_send_sync_debug::<Edit<'static>>();
    assert_send_sync_debug::<Patch>();
    assert_send_sync_debug::<Commit>();
    assert_send_sync_debug::<Diagnostics>();
    assert_send_sync_debug::<DependencyKind>();

    let secret = "private authored mutation text";
    let input = Input::text(secret)?;
    let change = Change::set_a1("B3", input.clone())?;
    for rendered in [format!("{input:?}"), format!("{change:?}")] {
        assert!(!rendered.contains(secret));
        assert!(!rendered.contains(FIXTURE_MARKER));
    }

    let package = Package::open(fixture_path())?;
    let edit = package
        .edit_table_cells("Sheet 1", "Table 1")?
        .change(change)?;
    let rendered = format!("{edit:?}");
    assert!(!rendered.contains(secret));
    assert!(!rendered.contains(FIXTURE_MARKER));

    let commit = package
        .edit_table_cells(0usize, 0usize)?
        .set_a1("B3", Input::number(42.0)?)?
        .commit()?;
    for rendered in [format!("{:?}", commit.patch()), format!("{commit:?}")] {
        assert!(!rendered.contains(secret));
        assert!(!rendered.contains(FIXTURE_MARKER));
        assert!(!rendered.contains("Index/Tables.iwa"));
        assert!(!rendered.contains("preview.jpg"));
    }
    Ok(())
}

#[test]
fn replacing_existing_formulas_and_their_inputs_reopens_with_fresh_caches() -> TestResult {
    use litchi_numbers::formula::Expression;
    use litchi_numbers::table::FormulaCachedValue;
    let a = At::new(0, 0);
    let b = At::new(0, 1);
    let write = |pkg: &Package, n: f64, formula: &str| -> TestResult<Package> {
        let changes = [
            Change::set(a, Input::number(n)?),
            Change::set_formula(b, Expression::parse(formula)?),
        ];
        let commit = pkg
            .edit_table_cells(0usize, 0usize)?
            .extend(changes)?
            .commit()?;
        Ok(Package::from_bytes(&commit.package().to_bytes()?)?)
    };
    for (original, expected) in [
        ("=1+1", 2.0),
        ("=A1+1", 3.0),
        ("=1", 1.0),
        ("=B2+1", 1.0),
        ("=SUM(A1:A2)", 2.0),
    ] {
        let first = write(&Package::new(), 1.0, original)?;
        for (next, expected) in [(original, expected), ("=1+2", 3.0)] {
            let result = write(&first, 2.0, next)?;
            let table = result.table(0usize, 0usize)?.unwrap();
            assert_eq!(table.get(a), Some(&Value::number(2.0)?));
            let Some(FormulaCachedValue::Number(value)) = table.formula_cache(b) else {
                panic!("missing cache for {next}")
            };
            assert_eq!(value.get(), expected, "{original} to {next}");
            assert_eq!(write(&result, 2.0, next)?.to_bytes()?, result.to_bytes()?);
        }
    }
    Ok(())
}
