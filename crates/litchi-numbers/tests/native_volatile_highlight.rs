//! A volatile conditional highlight authored in Numbers 14.4.
//!
//! `volatile-highlight-native.numbers`: A2 today, A3 yesterday, A4 tomorrow as
//! authored on 2026-11-04, with the rule "Date is today" and the preset style
//! "Red Fill" on A2:A4.

use std::io;
use std::path::PathBuf;

use litchi_iwa_archive::package::Catalog;
use litchi_iwa_common::color::{RgbColorSpace, Rgba};
use litchi_iwa_core::{Archive, SnappyStream};
use litchi_iwa_protos::{tsce, tst};
use litchi_numbers::cell::conditional_highlight::{Condition, Rule, Style};
use litchi_numbers::table::At;
use litchi_numbers::{Builder, Identity, Package};
use prost::Message as _;

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

fn fixture() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/volatile-highlight-native.numbers")
}

fn exact_bytes(package: &Package) -> TestResult<Vec<u8>> {
    let mut bytes = Vec::new();
    package.write_to(&mut bytes)?;
    Ok(bytes)
}

fn engine(source: &[u8]) -> TestResult<Archive> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let entry = catalog
        .iter()
        .find(|entry| entry.name() == "Index/CalculationEngine.iwa")
        .ok_or_else(|| io::Error::other("no calculation engine"))?;
    let stream = SnappyStream::decompress(entry.data(), Default::default())?;
    Ok(Archive::parse(stream.as_bytes(), Default::default())?)
}

/// The table's volatile-time cells as `(column, rows)`, the rows expanded, and
/// the engine's formula count.
fn volatile_state(source: &[u8]) -> TestResult<(Vec<(u32, Vec<i32>)>, u64)> {
    let engine = engine(source)?;
    let mut cells = None;
    let mut count = None;
    for object in &engine.objects {
        for message in &object.messages {
            if message.type_ == 4_000 {
                let archive = tsce::CalculationEngineArchive::decode(message.data.as_slice())?;
                count = archive.dependency_tracker.number_of_formulas;
            }
            if message.type_ == 4_008 {
                let owner = tsce::FormulaOwnerDependenciesArchive::decode(message.data.as_slice())?;
                if owner.owner_kind == Some(3) {
                    let set = owner
                        .volatile_dependencies
                        .and_then(|set| set.volatile_time_cells)
                        .unwrap_or_default();
                    cells = Some(
                        set.column_entries
                            .iter()
                            .map(|entry| {
                                let rows = entry
                                    .row_set
                                    .entries
                                    .iter()
                                    .flat_map(|range| {
                                        range.range_begin
                                            ..=range.range_end.unwrap_or(range.range_begin)
                                    })
                                    .collect();
                                (entry.column, rows)
                            })
                            .collect::<Vec<_>>(),
                    );
                }
            }
        }
    }
    Ok((
        cells.ok_or_else(|| io::Error::other("no conditional-style owner"))?,
        count.ok_or_else(|| io::Error::other("no formula count"))?,
    ))
}

/// The engine's `uuid_reference_map`, as `(table UUID lower, owner, cells)`.
fn engine_uuid_map(source: &[u8]) -> TestResult<Vec<(u64, u32, Vec<(u32, Vec<i32>)>)>> {
    let mut output = Vec::new();
    for object in &engine(source)?.objects {
        for message in &object.messages {
            if message.type_ != 4_000 {
                continue;
            }
            let archive = tsce::CalculationEngineArchive::decode(message.data.as_slice())?;
            for entry in archive
                .uuid_reference_map
                .iter()
                .flat_map(|map| &map.cell_refs_for_uuid)
            {
                for owner in entry.cell_refs.iter().flat_map(|refs| &refs.owner_entries) {
                    output.push((
                        entry.uuid.lower,
                        owner.owner_id,
                        owner
                            .coord_set
                            .column_entries
                            .iter()
                            .map(|column| {
                                (
                                    column.column,
                                    column
                                        .row_set
                                        .entries
                                        .iter()
                                        .flat_map(|range| {
                                            range.range_begin
                                                ..=range.range_end.unwrap_or(range.range_begin)
                                        })
                                        .collect(),
                                )
                            })
                            .collect(),
                    ));
                }
            }
        }
    }
    Ok(output)
}

fn native_rule() -> TestResult<Rule> {
    Ok(Rule::new(
        Condition::DateIsToday,
        Style::new(
            Some(Rgba::new(
                1.0,
                0.592_156_9,
                0.505_882_4,
                0.9,
                RgbColorSpace::Srgb,
            )?),
            Some(Rgba::new(0.0, 0.0, 0.0, 1.0, RgbColorSpace::Srgb)?),
            false,
        )?,
    ))
}

fn fill_rule(condition: Condition) -> TestResult<Rule> {
    Ok(Rule::new(
        condition,
        Style::with_fill(Rgba::new(1.0, 0.0, 0.0, 1.0, RgbColorSpace::Srgb)?),
    ))
}

/// The leaf reads Numbers' own rule; A1 and A5 have none.
#[test]
fn native_rule_reads_on_every_cell_of_its_range() -> TestResult {
    let package = Package::open(fixture())?;
    let rule = native_rule()?;
    for row in 1..=3 {
        let rules = package.table_cell_conditional_highlight(0usize, 0usize, At::new(row, 0))?;
        assert_eq!(rules, Some(vec![rule.clone()]), "row {row}");
    }
    for row in [0, 4] {
        let rules = package.table_cell_conditional_highlight(0usize, 0usize, At::new(row, 0))?;
        assert_eq!(rules, None, "row {row}");
    }
    let (cells, count) = volatile_state(&exact_bytes(&package)?)?;
    assert_eq!(cells, [(0, vec![1, 2, 3])]);
    assert_eq!(count, 8);
    Ok(())
}

/// The rule Numbers itself added to a cell that had one: A2 holds tomorrow's date
/// with "today" and "tomorrow", A3 and A4 keep "today" alone. The second rule's
/// preset fill is read, not assumed.
#[test]
fn native_second_rule_reads_in_order() -> TestResult {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/volatile-highlight-native-second.numbers");
    let package = Package::open(path)?;
    let first = native_rule()?;
    let rules = package
        .table_cell_conditional_highlight(0usize, 0usize, At::new(1, 0))?
        .ok_or_else(|| io::Error::other("no rule on A2"))?;
    assert_eq!(rules.len(), 2);
    assert_eq!(rules[0], first);
    assert!(format!("{:?}", rules[1]).contains("DateIsTomorrow"));
    for row in [2, 3] {
        assert_eq!(
            package.table_cell_conditional_highlight(0usize, 0usize, At::new(row, 0))?,
            Some(vec![first.clone()]),
            "row {row}"
        );
    }
    // The volatile set does not grow: A2 was registered by the first rule.
    let (cells, count) = volatile_state(&exact_bytes(&package)?)?;
    assert_eq!(cells, [(0, vec![1, 2, 3])]);
    assert_eq!(count, 8);
    Ok(())
}

/// The two rules the leaf writes on A2 hold the predicates Numbers wrote there:
/// a rule set of its own, the same conditions, and no new volatile cell.
#[test]
fn leaf_second_rule_matches_what_numbers_wrote() -> TestResult {
    let second = std::fs::read(
        PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/iwork/numbers/volatile-highlight-native-second.numbers"),
    )?;
    let at = At::new(1, 0);
    let rules = Package::from_bytes(&second)?
        .table_cell_conditional_highlight(0usize, 0usize, at)?
        .ok_or_else(|| io::Error::other("no rule on A2"))?;
    let package = Package::open(fixture())?;
    let bytes = exact_bytes(
        package
            .edit_table_cell_conditional_highlights(0usize, 0usize)?
            .set(at, rules.clone())?
            .commit()?
            .package(),
    )?;
    assert_eq!(
        Package::from_bytes(&bytes)?.table_cell_conditional_highlight(0usize, 0usize, at)?,
        Some(rules)
    );
    assert_eq!(two_rule_predicates(&bytes)?, two_rule_predicates(&second)?);
    let (cells, count) = volatile_state(&bytes)?;
    assert_eq!(cells, [(0, vec![1, 2, 3])]);
    assert_eq!(count, 8);
    Ok(())
}

/// The predicates of every two-rule set of the file's conditional-style list.
fn two_rule_predicates(source: &[u8]) -> TestResult<Vec<tst::FormulaPredicateArchive>> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let mut output = Vec::new();
    for entry in catalog.iter() {
        if !entry.name().ends_with(".iwa") {
            continue;
        }
        let stream = SnappyStream::decompress(entry.data(), Default::default())?;
        let archive = Archive::parse(stream.as_bytes(), Default::default())?;
        for message in archive.objects.iter().flat_map(|object| &object.messages) {
            if message.type_ == 6_010 {
                let set = tst::ConditionalStyleSetArchive::decode(message.data.as_slice())?;
                let rules = set.rules.map(|rules| rules.rule).unwrap_or_default();
                if rules.len() == 2 {
                    output.extend(rules.into_iter().filter_map(|rule| rule.predicate));
                }
            }
        }
    }
    Ok(output)
}

/// A new volatile rule registers in Numbers' family, and clearing it restores
/// the volatile cells and the formula count.
#[test]
fn native_family_takes_a_new_cell_and_gives_it_back() -> TestResult {
    let package = Package::open(fixture())?;
    let at = At::new(2, 1);
    let commit = package
        .edit_table_cell_conditional_highlights(0usize, 0usize)?
        .set(at, [fill_rule(Condition::DateIsTomorrow)?])?
        .commit()?;
    let bytes = exact_bytes(commit.package())?;
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(
        reopened.table_cell_conditional_highlight(0usize, 0usize, at)?,
        Some(vec![fill_rule(Condition::DateIsTomorrow)?])
    );
    assert_eq!(
        reopened.table_cell_conditional_highlight(0usize, 0usize, At::new(1, 0))?,
        Some(vec![native_rule()?])
    );
    let (cells, count) = volatile_state(&bytes)?;
    assert_eq!(cells, [(0, vec![1, 2, 3]), (1, vec![2])]);
    assert_eq!(count, 9);
    let map = engine_uuid_map(&bytes)?;
    assert_eq!(map.len(), 1);
    assert_eq!(map[0].2, [(0, vec![1, 2, 3]), (1, vec![2])]);

    let cleared = reopened
        .edit_table_cell_conditional_highlights(0usize, 0usize)?
        .clear(at)?
        .commit()?;
    let bytes = exact_bytes(cleared.package())?;
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(
        reopened.table_cell_conditional_highlight(0usize, 0usize, at)?,
        None
    );
    let (cells, count) = volatile_state(&bytes)?;
    assert_eq!(cells, [(0, vec![1, 2, 3])]);
    assert_eq!(count, 8);
    assert_eq!(
        engine_uuid_map(&bytes)?,
        engine_uuid_map(&std::fs::read(fixture())?)?
    );
    Ok(())
}

/// Numbers stores A2:A4 as one range. Clearing A3 splits it; the other cells
/// keep their rule.
#[test]
fn clearing_inside_a_native_range_splits_it() -> TestResult {
    let package = Package::open(fixture())?;
    let cleared = package
        .edit_table_cell_conditional_highlights(0usize, 0usize)?
        .clear(At::new(2, 0))?
        .commit()?;
    let bytes = exact_bytes(cleared.package())?;
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(
        reopened.table_cell_conditional_highlight(0usize, 0usize, At::new(2, 0))?,
        None
    );
    for row in [1, 3] {
        assert_eq!(
            reopened.table_cell_conditional_highlight(0usize, 0usize, At::new(row, 0))?,
            Some(vec![native_rule()?]),
            "row {row}"
        );
    }
    let (cells, count) = volatile_state(&bytes)?;
    assert_eq!(cells, [(0, vec![1, 3])]);
    assert_eq!(count, 7);
    assert_eq!(engine_uuid_map(&bytes)?[0].2, [(0, vec![1, 3])]);
    Ok(())
}

/// The file before Numbers wrote its rule is not available, but `basic.numbers`
/// registers the same 13 owners; the first volatile rule gives the
/// conditional-style owner the set, UUID reference and tile Numbers gives it.
#[test]
fn first_volatile_rule_on_a_numbers_saved_table_builds_what_numbers_builds() -> TestResult {
    let basic = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/basic.numbers");
    let package = Package::open(basic)?;
    let source = exact_bytes(&package)?;
    let at = At::new(1, 1);
    let rule = fill_rule(Condition::DateIsToday)?;
    let commit = package
        .edit_table_cell_conditional_highlights(0usize, 0usize)?
        .set(at, [rule.clone()])?
        .commit()?;
    let bytes = exact_bytes(commit.package())?;
    let reopened = Package::from_bytes(&bytes)?;
    assert_eq!(
        reopened.table_cell_conditional_highlight(0usize, 0usize, at)?,
        Some(vec![rule])
    );
    let owner_of =
        |source: &[u8], kind: u32| -> TestResult<tsce::FormulaOwnerDependenciesArchive> {
            for object in &engine(source)?.objects {
                for message in &object.messages {
                    if message.type_ == 4_008 {
                        let owner =
                            tsce::FormulaOwnerDependenciesArchive::decode(message.data.as_slice())?;
                        if owner.owner_kind == Some(kind) {
                            return Ok(owner);
                        }
                    }
                }
            }
            Err(io::Error::other("no owner").into())
        };
    // The same 13 owners, and only the conditional-style owner changed.
    for kind in [1, 4, 5, 6, 7, 8, 9, 10, 11, 12, 35, 200] {
        assert_eq!(owner_of(&source, kind)?, owner_of(&bytes, kind)?, "{kind}");
    }
    // The shape Numbers wrote for its own first rule.
    let native = owner_of(&std::fs::read(fixture())?, 3)?;
    let written = owner_of(&bytes, 3)?;
    let shape = |owner: &tsce::FormulaOwnerDependenciesArchive| {
        (
            owner.cell_dependencies.as_ref().map(|cells| {
                cells.cell_record[0]
                    .expanded_edges
                    .as_ref()
                    .map(|edges| edges.edge_with_owner_rows.len())
            }),
            owner
                .tiled_cell_dependencies
                .as_ref()
                .map(|tiled| tiled.cell_record_tiles.len()),
            owner
                .uuid_references
                .as_ref()
                .map(|refs| refs.table_refs.len()),
        )
    };
    assert_eq!(shape(&written), shape(&native));
    let (cells, count) = volatile_state(&bytes)?;
    assert_eq!(cells, [(1, vec![1])]);
    assert_eq!(count, volatile_state_count(&source)? + 1);
    // Numbers lists the rule's cell under the table and the conditional-style
    // owner (internal 9 in both files); its re-save keeps whatever the file holds.
    let native_map = engine_uuid_map(&std::fs::read(fixture())?)?;
    assert_eq!(native_map, [(native_map[0].0, 9, vec![(0, vec![1, 2, 3])])]);
    assert_eq!(engine_uuid_map(&source)?, []);
    assert_eq!(
        engine_uuid_map(&bytes)?,
        [(native_map[0].0, 9, vec![(1, vec![1])])]
    );
    // Inverse.
    let restored = commit
        .package()
        .apply_table_cell_conditional_highlights(&commit.patch().inverse())?;
    assert_eq!(exact_bytes(restored.package())?, source);
    Ok(())
}

/// Every Numbers-saved table registers the owner family, without the
/// conditional-style owner's tile until its first volatile rule. The retired
/// host failed here ("dependency tile is missing"); the leaf builds the tile
/// (formerly the leaf half of
/// `numbers_native_conditional_highlight_volatile_host_fails_leaf_registers`).
#[test]
fn numbers_saved_tables_register_their_first_volatile_rule() -> TestResult {
    for name in ["basic.numbers", "custom-number-native.numbers"] {
        let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/iwork/numbers")
            .join(name);
        let package = Package::open(path)?;
        let rule = fill_rule(Condition::DateIsToday)?;
        let commit = package
            .edit_table_cell_conditional_highlights(0usize, 0usize)?
            .set(At::new(1, 1), [rule.clone()])?
            .commit()?;
        assert_eq!(
            commit
                .package()
                .table_cell_conditional_highlight(0usize, 0usize, At::new(1, 1))?,
            Some(vec![rule]),
            "{name}"
        );
    }
    Ok(())
}

/// The cells of the conditional-style owner (kind 3).
fn conditional_style_cells(source: &[u8]) -> TestResult<Vec<(u32, u32)>> {
    for object in &engine(source)?.objects {
        for message in &object.messages {
            if message.type_ == 4_008 {
                let owner = tsce::FormulaOwnerDependenciesArchive::decode(message.data.as_slice())?;
                if owner.owner_kind == Some(3) {
                    return Ok(owner
                        .cell_dependencies
                        .map(|cells| {
                            cells
                                .cell_record
                                .iter()
                                .map(|record| (record.row, record.column))
                                .collect()
                        })
                        .unwrap_or_default());
                }
            }
        }
    }
    Ok(Vec::new())
}

/// A document built by `Builder`, which the retired host's volatile parity
/// (`numbers_conditional_highlight_volatile_{,lifecycle_}parity`) ran on: the
/// first rule registers the family, a second cell joins it, a non-volatile
/// replacement and a clear each take their cell out, a volatile replacement
/// keeps it, and every inverse restores the input's bytes.
#[test]
fn built_document_volatile_lifecycle() -> TestResult {
    let identity = Identity::from_bytes([1; 16], [2; 16], [3; 16])?;
    let package = Builder::new().identity(identity).build()?;
    let today = fill_rule(Condition::DateIsToday)?;
    let first = package
        .edit_table_cell_conditional_highlights(0usize, 0usize)?
        .set(At::new(1, 1), [today.clone()])?
        .commit()?;
    let inverse = first
        .package()
        .apply_table_cell_conditional_highlights(&first.patch().inverse())?;
    assert_eq!(exact_bytes(inverse.package())?, exact_bytes(&package)?);
    let first = first.package().clone();
    let first_bytes = exact_bytes(&first)?;
    assert_eq!(conditional_style_cells(&first_bytes)?, [(1, 1)]);

    let tomorrow = fill_rule(Condition::DateIsTomorrow)?;
    let yesterday = fill_rule(Condition::DateIsYesterday)?;
    let blank = fill_rule(Condition::CellIsBlank)?;
    for (label, at, rule, cells) in [
        (
            "second cell",
            At::new(2, 2),
            Some(&tomorrow),
            vec![(1, 1), (2, 2)],
        ),
        (
            "non-volatile replacement",
            At::new(1, 1),
            Some(&blank),
            vec![],
        ),
        (
            "volatile replacement",
            At::new(1, 1),
            Some(&yesterday),
            vec![(1, 1)],
        ),
        ("clear", At::new(1, 1), None, vec![]),
    ] {
        let edit = first.edit_table_cell_conditional_highlights(0usize, 0usize)?;
        let commit = match rule {
            Some(rule) => edit.set(at, [rule.clone()])?,
            None => edit.clear(at)?,
        }
        .commit()?;
        let bytes = exact_bytes(commit.package())?;
        assert_eq!(conditional_style_cells(&bytes)?, cells, "{label}");
        let reopened = Package::from_bytes(&bytes)?;
        assert_eq!(
            reopened.table_cell_conditional_highlight(0usize, 0usize, at)?,
            rule.map(|rule| vec![rule.clone()]),
            "{label}"
        );
        let restored = commit
            .package()
            .apply_table_cell_conditional_highlights(&commit.patch().inverse())?;
        assert_eq!(
            exact_bytes(restored.package())?,
            first_bytes,
            "{label} inverse"
        );
    }
    Ok(())
}

fn volatile_state_count(source: &[u8]) -> TestResult<u64> {
    for object in &engine(source)?.objects {
        for message in &object.messages {
            if message.type_ == 4_000 {
                let archive = tsce::CalculationEngineArchive::decode(message.data.as_slice())?;
                return archive
                    .dependency_tracker
                    .number_of_formulas
                    .ok_or_else(|| io::Error::other("no formula count").into());
            }
        }
    }
    Err(io::Error::other("no engine").into())
}

#[test]
fn non_binary_decimal_refuses_a_rounded_highlight_result() -> TestResult {
    use litchi_numbers::cell::conditional_highlight::{Error, Refusal};
    use litchi_numbers::table::cells::Input;

    let source = Package::new()
        .edit_table_cells(0usize, 0usize)?
        .set_a1("A1", Input::decimal("1e-400")?)?
        .commit()?
        .into_package();
    let before = exact_bytes(&source)?;
    let result = source
        .edit_table_cell_conditional_highlights(0usize, 0usize)?
        .set(At::new(0, 0), [fill_rule(Condition::NumberIsPositive)?])?
        .commit();
    assert!(matches!(
        result,
        Err(Error::Refused(Refusal::UnsupportedSource))
    ));
    assert_eq!(exact_bytes(&source)?, before);
    Ok(())
}

#[test]
fn numeric_highlights_agree_with_the_stored_cell_and_both_predicate_graphs() -> TestResult {
    use litchi_numbers::cell::{
        Decimal,
        conditional_highlight::{Error, Number, Refusal},
    };
    use litchi_numbers::table::cells::Input;
    use litchi_numbers_wire::{BncCell, Limits, table_write::tile_cell};

    for (amount, threshold, expected) in [
        ("123456789012345.13", 123_456_789_012_345.0 + 0.125, Some(0)),
        (
            "1000000000000000.3",
            1_000_000_000_000_000.0 + 0.25,
            Some(0),
        ),
        ("1000000000000000100", 1e18 + 128.0, Some(0)),
        ("0.1", 0.1, Some(0)),
        ("1", 1.0, Some(0)),
        ("1", 2.0, Some(15)),
        ("123456789012345.12", 123_456_789_012_345.0 + 0.125, Some(0)),
        (
            "123456789012345.125",
            123_456_789_012_345.0 + 0.125,
            Some(0),
        ),
        ("1e-400", 0.0, None),
    ] {
        let original = Package::new()
            .edit_table_cells(0usize, 0usize)?
            .set_a1("A1", Input::decimal(amount)?)?
            .commit()?
            .into_package();
        let before = exact_bytes(&original)?;
        let a = At::new(0, 0);
        let rule = fill_rule(Condition::EqualTo(Number::new(threshold)?))?;
        let result = original
            .edit_table_cell_conditional_highlights(0usize, 0usize)?
            .set(a, [rule.clone()])?
            .commit();
        assert_eq!(before, exact_bytes(&original)?);
        let Some(applied) = expected else {
            assert!(matches!(
                result,
                Err(Error::Refused(Refusal::UnsupportedSource))
            ));
            continue;
        };
        let data = exact_bytes(result?.package())?;
        let reopened = Package::from_bytes(&data)?;
        assert_eq!(
            reopened.table_cell_conditional_highlight(0usize, 0usize, a)?,
            Some(vec![rule])
        );
        let catalog = Catalog::from_bytes(&data, Default::default())?;
        let mut num_cells = 0;
        let mut num_sets = 0;
        for member in catalog
            .iter()
            .filter(|member| member.name().ends_with(".iwa"))
        {
            let stream = SnappyStream::decompress(member.data(), Default::default())?;
            let archive = Archive::parse(stream.as_bytes(), Default::default())?;
            for message in archive.objects.iter().flat_map(|object| &object.messages) {
                if message.type_ == 6002
                    && let Some(bytes) = tile_cell(&message.data, 0, 0, &Limits::DEFAULT)?
                {
                    let cell = BncCell::parse(&bytes, &Limits::DEFAULT)?;
                    if cell.conditional_style_identifier().is_some() {
                        assert_eq!(cell.stored_decimal()?, Some(amount.parse::<Decimal>()?));
                        assert_eq!(cell.conditional_style_applied_rule(), Some(applied));
                        num_cells += 1;
                    }
                }
                if message.type_ == 6010 {
                    let set = tst::ConditionalStyleSetArchive::decode(message.data.as_slice())?;
                    let predicate = set.rules.as_ref().unwrap().rule[0]
                        .predicate
                        .as_ref()
                        .unwrap();
                    let argument = predicate
                        .param_value1
                        .as_ref()
                        .unwrap()
                        .arg_value
                        .as_ref()
                        .unwrap();
                    let decimal = if threshold == 123_456_789_012_345.0 + 0.125 {
                        "123456789012345.12".parse::<Decimal>()?
                    } else if threshold == 1_000_000_000_000_000.0 + 0.25 {
                        "1000000000000000.2".parse::<Decimal>()?
                    } else {
                        threshold.to_string().parse::<Decimal>()?
                    };
                    let bits =
                        decimal.coefficient() | (((decimal.exponent() + 6176) as u128) << 113);
                    let parts = (Some(bits as u64), Some((bits >> 64) as u64));
                    assert_eq!((argument.decimal_low, argument.decimal_high), parts);
                    assert_eq!(argument.double_value, Some(threshold));
                    for formula in [
                        predicate.formula.as_ref().unwrap(),
                        &set.rules_prepivot[0].predicate.formula,
                    ] {
                        let number = &formula.ast_node_array.ast_node[1];
                        assert_eq!(
                            (
                                number.ast_number_node_decimal_low,
                                number.ast_number_node_decimal_high
                            ),
                            parts
                        );
                        assert_eq!(number.ast_number_node_number, Some(threshold));
                    }
                    num_sets += 1;
                }
            }
        }
        assert_eq!((num_cells, num_sets), (1, 1));
    }
    Ok(())
}
