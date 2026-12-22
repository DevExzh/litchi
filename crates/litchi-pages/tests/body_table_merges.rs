//! Focused Pages merge readback coverage.
//!
//! The native fixture exercises the package ownership proof and the shared
//! borrowed merge decoder together.  Corruption cases rewrite only the
//! selected model payload, then assert that the public Pages API refuses the
//! result without exposing native identifiers.

use std::error::Error as StdError;

use litchi_iwa_archive::Limits;
use litchi_iwa_archive::package::{Catalog, EntryEdit};
use litchi_iwa_common::table::merge::Region;
use litchi_iwa_core::{Archive, RawMessage, SnappyStream};
use litchi_iwa_protos::Message as _;
use litchi_iwa_protos::{tsce, tst};
use litchi_pages::{
    BodyTableSelector, Package, table::merge::transaction::Error as BodyTableMergesError,
};

const NATIVE: &[u8] = include_bytes!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/iwork/pages/body-table-merges-native.pages"
));

type TestResult<T = ()> = Result<T, Box<dyn StdError>>;

fn exact_bytes(package: &Package) -> TestResult<Vec<u8>> {
    let mut output = Vec::new();
    package.write_to(&mut output)?;
    Ok(output)
}

fn rewrite_first_table_model(
    source: &[u8],
    mutate: impl FnOnce(&mut tst::TableModelArchive),
) -> TestResult<Vec<u8>> {
    let catalog = Catalog::from_bytes(source, Default::default())?;
    let mut replacement = None;
    let mut mutate = Some(mutate);
    for entry in catalog
        .iter()
        .filter(|entry| entry.name().ends_with(".iwa"))
    {
        let mut archive = Archive::parse(
            SnappyStream::decompress(entry.data(), Default::default())?.as_bytes(),
            Default::default(),
        )?;
        let mut changed = false;
        for object in &mut archive.objects {
            for message_index in 0..object.messages.len() {
                let message_type = object.messages[message_index].type_;
                let Ok(mut model) = tst::TableModelArchive::decode_from_slice(
                    object.messages[message_index].data.as_slice(),
                ) else {
                    continue;
                };
                if model.merge_owner.is_none() {
                    continue;
                }
                (mutate
                    .take()
                    .expect("the selected native model is visited only once"))(
                    &mut model
                );
                object.replace_message_preserving_header(
                    message_index,
                    RawMessage {
                        type_: message_type,
                        data: model.encode_to_vec(),
                    },
                    Default::default(),
                )?;
                changed = true;
                break;
            }
            if changed {
                break;
            }
        }
        if changed {
            replacement = Some((
                entry.name().to_owned(),
                SnappyStream::compress(&archive.to_bytes(Default::default())?, Default::default())?
                    .to_vec(),
            ));
            break;
        }
    }
    let Some((name, component)) = replacement else {
        return Err("native merge-owner model is missing".into());
    };
    Ok(catalog.reassemble_to_bytes(
        &[EntryEdit::new(&name, component.as_slice())],
        Limits::default(),
    )?)
}

fn first_formula_mut(model: &mut tst::TableModelArchive) -> TestResult<&mut tsce::FormulaArchive> {
    model
        .merge_owner
        .as_mut()
        .and_then(|owner| owner.formula_store.as_mut())
        .and_then(|store| store.formulas.first_mut())
        .map(|pair| &mut pair.formula)
        .ok_or_else(|| "native merge formula is missing".into())
}

fn assert_invalid(source: &[u8]) -> TestResult {
    let package = Package::from_bytes(source)?;
    assert_eq!(
        package.body_table_merges(BodyTableSelector::index(0)),
        Err(BodyTableMergesError::InvalidSource)
    );
    Ok(())
}

#[test]
fn native_merge_reads_by_name_and_position_without_rewriting_source() -> TestResult {
    let expected = vec![Region::new(3, 2, 1, 2)?];
    let package = Package::from_bytes(NATIVE)?;

    assert_eq!(package.body_table_merges("Table 1")?, expected);
    assert_eq!(
        package.body_table_merges(BodyTableSelector::index(0))?,
        expected
    );
    assert!(
        package
            .body_table_merges(BodyTableSelector::index(1))?
            .is_empty()
    );
    assert_eq!(
        package.body_table_merges(BodyTableSelector::name("missing")),
        Err(BodyTableMergesError::Refused(
            litchi_pages::table::merge::transaction::Refusal::TableNotFound
        ))
    );
    assert_eq!(exact_bytes(&package)?, NATIVE);
    Ok(())
}

#[test]
fn malformed_merge_formula_is_refused_before_publication() -> TestResult {
    let malformed = rewrite_first_table_model(NATIVE, |model| {
        let formula = first_formula_mut(model).expect("native formula exists");
        let function = formula
            .ast_node_array
            .ast_node
            .iter_mut()
            .find(|node| {
                node.ast_node_type == tsce::ast_node_array_archive::AstNodeType::FunctionNode as i32
            })
            .expect("native merge formula has a function node");
        function.ast_function_node_index = Some(167);
    })?;
    assert_invalid(&malformed)
}

#[test]
fn foreign_merge_formula_is_refused_before_publication() -> TestResult {
    let foreign = rewrite_first_table_model(NATIVE, |model| {
        let formula = first_formula_mut(model).expect("native formula exists");
        let range = formula
            .ast_node_array
            .ast_node
            .iter_mut()
            .find(|node| {
                node.ast_node_type
                    == tsce::ast_node_array_archive::AstNodeType::ColonTractNode as i32
            })
            .expect("native merge formula has a range node");
        let table_id = &mut range
            .ast_cross_table_reference_extra_info
            .as_mut()
            .expect("native merge formula has a table identity")
            .table_id;
        table_id.uuid_bytes = None;
        table_id.uuid_w0 = Some(1);
        table_id.uuid_w1 = Some(2);
        table_id.uuid_w2 = Some(3);
        table_id.uuid_w3 = Some(4);
    })?;
    assert_invalid(&foreign)
}

#[test]
fn overlapping_merge_regions_are_refused_without_partial_results() -> TestResult {
    let overlapping = rewrite_first_table_model(NATIVE, |model| {
        let owner = model
            .merge_owner
            .as_mut()
            .expect("native merge owner exists");
        let store = owner
            .formula_store
            .as_mut()
            .expect("native formula store exists");
        let pair = store
            .formulas
            .first()
            .cloned()
            .expect("native merge pair exists");
        let next = store.next_formula_index;
        store.next_formula_index = next.checked_add(1).expect("fixture index fits");
        let mut duplicate = pair;
        duplicate.formula_index = next;
        store.formulas.push(duplicate);
    })?;
    assert_invalid(&overlapping)
}

#[test]
fn empty_merge_owner_is_a_valid_rooted_empty_result() -> TestResult {
    let package = Package::from_bytes(NATIVE)?;
    assert!(
        package
            .body_table_merges(BodyTableSelector::index(1))?
            .is_empty()
    );
    Ok(())
}

#[test]
fn merge_transaction_rewrites_one_component_and_inverse_restores_exact_source() -> TestResult {
    let package = Package::from_bytes(NATIVE)?;
    let baseline = exact_bytes(&package)?;
    let existing = Region::new(3, 2, 1, 2)?;
    let replacement = Region::new(0, 0, 1, 2)?;

    let mut edit = package.edit_body_table_merges(BodyTableSelector::name("Table 1"))?;
    assert!(edit.unmerge(existing)?);
    assert_eq!(edit.merge(replacement)?.regions()?, &[replacement]);
    let commit = edit.commit()?;

    assert_eq!(
        commit
            .package()
            .body_table_merges(BodyTableSelector::name("Table 1"))?,
        vec![replacement]
    );
    assert!(commit.diagnostics().changed());
    assert_eq!(commit.diagnostics().touched_components(), 1);
    assert!(commit.diagnostics().full_reparse_performed());
    assert!(!commit.patch().is_noop());

    let restored = commit
        .package()
        .apply_body_table_merges(&commit.patch().inverse())?;
    assert_eq!(
        restored
            .package()
            .body_table_merges(BodyTableSelector::name("Table 1"))?,
        vec![existing]
    );
    assert_eq!(exact_bytes(restored.package())?, baseline);
    Ok(())
}

#[test]
fn merge_transaction_removes_one_of_multiple_staged_regions() -> TestResult {
    let package = Package::from_bytes(NATIVE)?;
    let first = Region::new(0, 0, 1, 2)?;
    let second = Region::new(0, 2, 1, 2)?;

    let mut edit = package.edit_body_table_merges(BodyTableSelector::index(0))?;
    assert!(edit.unmerge(Region::new(3, 2, 1, 2)?)?);
    edit.merge(first)?.merge(second)?;
    let added = edit.commit()?;
    assert_eq!(
        added
            .package()
            .body_table_merges(BodyTableSelector::index(0))?,
        vec![first, second]
    );

    let mut edit = added
        .package()
        .edit_body_table_merges(BodyTableSelector::index(0))?;
    assert!(edit.unmerge(second)?);
    let removed = edit.commit()?;
    assert_eq!(
        removed
            .package()
            .body_table_merges(BodyTableSelector::index(0))?,
        vec![first]
    );
    assert!(removed.diagnostics().changed());

    let restored = removed
        .package()
        .apply_body_table_merges(&removed.patch().inverse())?;
    assert_eq!(
        restored
            .package()
            .body_table_merges(BodyTableSelector::index(0))?,
        vec![first, second]
    );
    assert_eq!(
        exact_bytes(restored.package())?,
        exact_bytes(added.package())?
    );
    Ok(())
}

#[test]
fn merge_transaction_limit_failure_is_atomic() -> TestResult {
    let existing = Region::new(3, 2, 1, 2)?;
    let replacement = Region::new(0, 0, 1, 2)?;
    let mut found_boundary = false;

    for fields in 1..=4_096 {
        let archive_limits = litchi_iwa_core::Limits::default().with_header_fields(fields)?;
        let limits = Limits::default().with_archive_limits(archive_limits)?;
        let Ok(package) = Package::from_bytes_with_options(
            NATIVE,
            litchi_pages::OpenOptions::new().__archive_limits(limits),
        ) else {
            continue;
        };
        let before = exact_bytes(&package)?;
        let result = package
            .edit_body_table_merges(BodyTableSelector::index(0))
            .and_then(|mut edit| {
                edit.unmerge(existing)?;
                edit.merge(replacement)?;
                edit.commit()
            });
        if matches!(result, Err(BodyTableMergesError::Limit { .. })) {
            assert_eq!(exact_bytes(&package)?, before);
            found_boundary = true;
            break;
        }
    }
    assert!(found_boundary, "no merge transaction limit boundary found");
    Ok(())
}

#[test]
fn merge_transaction_noop_and_missing_unmerge_are_byte_exact() -> TestResult {
    let package = Package::from_bytes(NATIVE)?;
    let baseline = exact_bytes(&package)?;
    let existing = Region::new(3, 2, 1, 2)?;
    let missing = Region::new(0, 0, 1, 2)?;

    let mut edit = package.edit_body_table_merges(BodyTableSelector::index(0))?;
    assert!(!edit.unmerge(missing)?);
    let commit = edit.commit()?;
    assert!(commit.patch().is_noop());
    assert!(!commit.diagnostics().changed());
    assert_eq!(exact_bytes(commit.package())?, baseline);

    let mut edit = package.edit_body_table_merges(BodyTableSelector::index(0))?;
    assert!(matches!(
        edit.merge(existing),
        Err(BodyTableMergesError::Refused(
            litchi_pages::table::merge::transaction::Refusal::OverlappingRegion
        ))
    ));
    Ok(())
}

#[test]
fn merge_transaction_rejects_out_of_bounds_regions_before_mutation() -> TestResult {
    let package = Package::from_bytes(NATIVE)?;
    let region = Region::new(u32::MAX, 0, 1, 2)?;
    let mut edit = package.edit_body_table_merges(BodyTableSelector::index(0))?;
    assert!(matches!(
        edit.merge(region),
        Err(BodyTableMergesError::Refused(
            litchi_pages::table::merge::transaction::Refusal::InvalidRegion
        ))
    ));
    assert!(!edit.unmerge(region)?);
    let commit = edit.commit()?;
    assert!(commit.patch().is_noop());
    Ok(())
}

#[test]
fn merge_creating_an_owner_recovers_its_native_identity() -> TestResult {
    let mut expected = None;
    let source = rewrite_first_table_model(NATIVE, |model| {
        expected = model.merge_owner.take().map(|owner| owner.owner_id);
    })?;
    let expected = expected.ok_or("missing native merge owner")?;
    let region = Region::new(0, 0, 1, 2)?;
    let merge = || -> TestResult<Vec<u8>> {
        let package = Package::from_bytes(&source)?;
        let mut edit = package.edit_body_table_merges(BodyTableSelector::index(0))?;
        edit.merge(region)?;
        let commit = edit.commit()?;
        assert_eq!(
            commit
                .package()
                .body_table_merges(BodyTableSelector::index(0))?,
            vec![region]
        );
        exact_bytes(commit.package())
    };
    let first = merge()?;
    assert_eq!(first, merge()?);
    let mut actual = None;
    rewrite_first_table_model(&first, |model| {
        actual = model
            .merge_owner
            .as_ref()
            .map(|owner| owner.owner_id.clone());
    })?;
    assert_eq!(actual.as_ref(), Some(&expected));
    Ok(())
}

#[test]
fn inline_merge_reads_preserve_attachment_text_limits() -> TestResult {
    use litchi_pages::{OpenOptions, SemanticLimits};
    for (fixture, needed) in [
        ("body-table-cells-native.pages", 153),
        ("body-table-cross-reference-native.pages", 219),
        ("body-table-merges-native.pages", 153),
        ("body-table-read-native.pages", 203),
    ] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/iwork/pages")
            .join(fixture);
        let bytes = std::fs::read(path)?;
        for limit in [needed - 1, needed] {
            let options = OpenOptions::new()
                .semantic_limits(SemanticLimits::builder().max_text_bytes(limit)?.build()?);
            let package = Package::from_bytes_with_options(&bytes, options)?;
            if limit == needed {
                assert!(!package.inline_table_merges()?.is_empty());
            } else {
                assert!(
                    matches!(package.inline_table_merges(),Err(BodyTableMergesError::Limit{observed,maximum,..}) if observed==needed as u64 && maximum==limit as u64),
                    "{fixture}"
                );
            }
        }
    }
    Ok(())
}

/// Replicate the second table's owners, keeping its native sidecars and tile shared.
fn shared_body_tables(owners: u32) -> TestResult<Vec<u8>> {
    use litchi_iwa_common::{
        WireLimits,
        wire::{WireView, append_length_delimited_field},
    };
    use litchi_iwa_core::ArchiveObject;
    use litchi_iwa_protos::{tsp, tswp};
    const DOC: &str = "Index/Document.iwa";
    const ENGINE: &str = "Index/CalculationEngine-1732611.iwa";
    const BODY: u64 = 1_732_536;
    const ATTACHMENT: u64 = 1_734_667;
    const INFO: u64 = 1_734_600;
    const MODEL: u64 = 1_734_603;

    fn replace(object: &mut ArchiveObject, fields: &[(u32, Vec<u8>)]) -> TestResult {
        let mut data = Vec::new();
        let message = &object.messages[0];
        for f in WireView::parse(&message.data, WireLimits::default())?.fields() {
            if let Some((_, value)) = fields.iter().find(|(key, _)| *key == f.number()) {
                append_length_delimited_field(&mut data, f.number(), value, WireLimits::default())?;
            } else {
                data.extend_from_slice(f.raw());
            }
        }
        object.replace_message_preserving_header(
            0,
            RawMessage {
                type_: message.type_,
                data,
            },
            Default::default(),
        )?;
        Ok(())
    }
    fn point(object: &mut ArchiveObject, field: u32, old: u64, new: u64) -> TestResult {
        let reference = tsp::Reference {
            identifier: new,
            ..Default::default()
        };
        replace(object, &[(field, reference.encode_to_vec())])?;
        let info = &mut object.archive_info.message_infos[0];
        for id in info.object_references.iter_mut().chain(
            info.field_infos
                .iter_mut()
                .flat_map(|f| &mut f.object_references),
        ) {
            if *id == old {
                *id = new;
            }
        }
        Ok(())
    }
    let catalog = Catalog::from_bytes(
        include_bytes!("../../../test-data/iwork/pages/body-table-cells-native.pages"),
        Default::default(),
    )?;
    let parse = |name: &str| -> TestResult<Archive> {
        let bytes = catalog.iter().find(|e| e.name() == name).unwrap().data();
        Ok(Archive::parse(
            SnappyStream::decompress(bytes, Default::default())?.as_bytes(),
            Default::default(),
        )?)
    };
    let mut doc = parse(DOC)?;
    let mut engine = parse(ENGINE)?;
    let mut body = tswp::StorageArchive::decode_from_slice(
        doc.object(BODY).unwrap().messages[0].data.as_slice(),
    )?;
    let text = &mut body.text[0];
    let attachments = body.table_attachment.as_mut().unwrap();
    for n in 1..owners {
        let id = 1_810_000 + u64::from(n);
        let mut anchor = doc.object(ATTACHMENT).unwrap().clone();
        let mut info = engine.object(INFO).unwrap().clone();
        let mut model = engine.object(MODEL).unwrap().clone();
        anchor.archive_info.identifier = Some(id);
        info.archive_info.identifier = Some(id + 10_000);
        model.archive_info.identifier = Some(id + 20_000);
        point(&mut anchor, 1, INFO, id + 10_000)?;
        point(&mut info, 2, MODEL, id + 20_000)?;
        replace(
            &mut model,
            &[
                (1, format!("11223344-5566-7788-99AA-{n:012X}").into_bytes()),
                (8, format!("T{n}").into_bytes()),
            ],
        )?;
        text.push_str("\n\u{fffc}");
        attachments
            .entries
            .push(tswp::object_attribute_table::ObjectAttribute {
                character_index: 47 + 2 * n,
                object: Some(tsp::Reference {
                    identifier: id,
                    ..Default::default()
                }),
            });
        doc.object_mut(BODY).unwrap().archive_info.message_infos[0]
            .object_references
            .push(id);
        doc.objects.push(anchor);
        engine.objects.extend([info, model]);
    }
    replace(
        doc.object_mut(BODY).unwrap(),
        &[
            (3, text.as_bytes().to_vec()),
            (9, attachments.encode_to_vec()),
        ],
    )?;
    let encode = |a: Archive| -> TestResult<Vec<u8>> {
        Ok(SnappyStream::compress(&a.to_bytes(Default::default())?, Default::default())?.to_vec())
    };
    Ok(catalog.reassemble_to_bytes(
        &[
            EntryEdit::new(DOC, &encode(doc)?),
            EntryEdit::new(ENGINE, &encode(engine)?),
        ],
        Limits::default(),
    )?)
}

#[test]
fn inline_merges_and_cells_admit_the_same_table_batch() -> TestResult {
    for count in [64, 256, 1024] {
        let bytes = shared_body_tables(count)?;
        let package = Package::from_bytes(&bytes)?;
        let plain = package.text()?;
        let streamed = package.with_text_blocks(|blocks| blocks.join("\n"))?;
        assert_eq!(streamed, plain);
        let merges = package.inline_table_merges()?;
        assert_eq!(merges.len(), count as usize + 1);
        assert_eq!(package.body_attachments()?.len(), merges.len());
        let Some((_, litchi_pages::body::Attachment::Table(last))) =
            package.body_attachments()?.last()
        else {
            panic!("missing final table")
        };
        assert_eq!(last.name(), format!("T{}", count - 1));
        assert_eq!(last.cell_count(), 3);
        assert_eq!(package.text()?.matches("=(1/0)").count(), count as usize);
    }
    Ok(())
}

#[test]
fn shared_segments_leave_only_their_owners_as_body_markers() -> TestResult {
    use litchi_iwa_core::ArchiveObject;
    use litchi_iwa_protos::tsp;

    const LIST: &str = "Index/Tables/DataList-1734577.iwa";
    for count in [1, 2, 64] {
        let source = shared_body_tables(count)?;
        let catalog = Catalog::from_bytes(&source, Default::default())?;
        let component = catalog.iter().find(|entry| entry.name() == LIST).unwrap();
        let data = SnappyStream::decompress(component.data(), Default::default())?;
        let mut lists = Archive::parse(data.as_bytes(), Default::default())?;
        let root = lists.object_mut(1_734_577).unwrap();
        let mut list = tst::TableDataList::decode_from_slice(root.messages[0].data.as_slice())?;
        let segment = tst::TableDataListSegment {
            list_type: list.list_type,
            key_range: tsp::Range {
                location: 0,
                length: u32::MAX,
            },
            entries: std::mem::take(&mut list.entries),
        };
        list.segments.push(tsp::Reference {
            identifier: 8_100_000,
            ..Default::default()
        });
        root.replace_message_preserving_header(
            0,
            RawMessage {
                type_: 6005,
                data: list.encode_to_vec(),
            },
            Default::default(),
        )?;
        root.archive_info.message_infos[0]
            .object_references
            .push(8_100_000);
        lists.objects.push(ArchiveObject::new(
            8_100_000,
            vec![RawMessage {
                type_: 6011,
                data: segment.encode_to_vec(),
            }],
            Default::default(),
        )?);
        let bytes =
            SnappyStream::compress(&lists.to_bytes(Default::default())?, Default::default())?;
        let input =
            catalog.reassemble_to_bytes(&[EntryEdit::new(LIST, &bytes)], Limits::default())?;
        let package = Package::from_bytes(&input)?;
        let text = package.text()?;
        assert_eq!(text.matches('\u{fffc}').count(), count as usize + 1);
        assert_eq!(text.matches("=(1/0)").count(), usize::from(count == 1));
        assert!(text.contains("Alpha\t12.5"));
        let expected = 1 + usize::from(count == 1);
        assert_eq!(package.body_attachments()?.len(), expected);
        assert_eq!(package.inline_table_merges()?.len(), expected);
        assert_eq!(exact_bytes(&package)?, input);
    }
    Ok(())
}
