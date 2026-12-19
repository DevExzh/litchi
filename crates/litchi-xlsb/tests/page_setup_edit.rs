//! Typed page setup edits of existing Excel binary workbooks.

use litchi_opc::{OpcPackage, PackURI, SourceLimits};
use litchi_xlsb::package::PackageError;
use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};
use litchi_xlsb::sheet::FeatureSet;
use litchi_xlsb::{Margins, Package, PageSetup, Workbook};
use std::io::Cursor;

const INTERACTION: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb");
const SHEET: &str = "/xl/worksheets/sheet1.bin";

fn features(bytes: &[u8]) -> litchi_xlsb::sheet::Features {
    Workbook::new(Cursor::new(bytes.to_vec()))
        .unwrap()
        .sheet_features(0, FeatureSet::PAGE_SETUP)
        .unwrap()
}

fn records(bytes: &[u8]) -> Vec<(Kind, Vec<u8>)> {
    let package = OpcPackage::from_bytes(bytes, SourceLimits::default()).unwrap();
    let part = package.get_part(&PackURI::new(SHEET).unwrap()).unwrap();
    Records::new(part.blob(), Limits::DEFAULT)
        .map(|record| {
            let record = record.unwrap();
            (record.kind(), record.payload().to_vec())
        })
        .collect()
}

fn rewrite(source: &[u8], change: impl FnOnce(&mut Vec<(Kind, Vec<u8>)>)) -> Vec<u8> {
    let mut package = OpcPackage::from_bytes(source, SourceLimits::default()).unwrap();
    let uri = PackURI::new(SHEET).unwrap();
    let mut list = records(source);
    change(&mut list);
    let mut data = Vec::new();
    let mut encoder = Encoder::new(&mut data, Limits::DEFAULT);
    for (kind, payload) in list {
        encoder.write_record(kind, &payload).unwrap();
    }
    package.get_part_mut(&uri).unwrap().set_blob(data);
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    bytes
}

fn edit(bytes: &[u8], setup: &PageSetup) -> Result<(Vec<u8>, usize), PackageError> {
    let package = Package::from_bytes(bytes)?;
    let mut edit = package.edit_worksheet_settings_with_options(Default::default())?;
    edit.set_page_setup(0, setup)?;
    let commit = edit.commit()?;
    let parts = commit.diagnostics().parts();
    Ok((commit.into_package().to_bytes()?, parts))
}

fn parts(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    let package = OpcPackage::from_bytes(bytes, SourceLimits::default()).unwrap();
    let mut parts: Vec<_> = package
        .try_iter_parts()
        .map(|part| {
            let part = part.unwrap();
            (part.partname().as_str().to_owned(), part.blob().to_vec())
        })
        .collect();
    parts.sort();
    parts
}

#[test]
fn native_page_setup_round_trips_through_an_edit() {
    let before = features(INTERACTION);
    let stored = before.page_setup.clone().unwrap();

    // The setup as read keeps every byte of the workbook.
    let (same, changed) = edit(INTERACTION, &stored).unwrap();
    assert_eq!(changed, 0);
    assert_eq!(same, INTERACTION);

    let mut setup = stored.clone();
    setup.paper_size = Some(9);
    setup.scale = Some(85);
    setup.landscape = Some(!stored.landscape.unwrap_or(false));
    setup.margins = Some(Margins {
        left: 0.5,
        right: 0.5,
        top: 1.0,
        bottom: 1.0,
        header: 0.25,
        footer: 0.25,
    });
    setup.center_horizontally = !stored.center_horizontally;
    setup.print_gridlines = !stored.print_gridlines;
    setup.fit_to_page = true;
    setup.fit_width = Some(1);
    setup.fit_height = Some(0);
    let (bytes, changed) = edit(INTERACTION, &setup).unwrap();
    assert_eq!(changed, 1);
    let after = features(&bytes);
    assert_eq!(after.page_setup.as_ref(), Some(&setup));
    assert_eq!(after.starting_page_number, before.starting_page_number);

    // Only the edited worksheet changes; the stored printer data and
    // untouched page-setup flags keep their bytes.
    for ((name, old), (new_name, new)) in parts(INTERACTION).iter().zip(parts(&bytes).iter()) {
        assert_eq!(name, new_name);
        if name != SHEET {
            assert_eq!(old, new, "{name} changed");
        }
    }
    let page = |bytes: &[u8]| {
        records(bytes)
            .into_iter()
            .find(|(k, _)| *k == kind::PAGE_SETUP)
            .unwrap()
            .1
    };
    let (old, new) = (page(INTERACTION), page(&bytes));
    assert_eq!(old[8..24], new[8..24]);
    assert_eq!(old[33..], new[33..]);
    assert_eq!(old[32] & !0x42, new[32] & !0x42);

    // Restoring the stored setup restores the original worksheet stream.
    let (restored, _) = edit(&bytes, &stored).unwrap();
    assert_eq!(records(&restored), records(INTERACTION));
}

#[test]
fn absent_print_records_are_inserted_in_stream_order() {
    let bare = rewrite(INTERACTION, |list| {
        list.retain(|(k, _)| ![kind::PRINT_OPTIONS, kind::MARGINS, kind::PAGE_SETUP].contains(k));
        for (k, payload) in list.iter_mut() {
            if *k == kind::WS_PROP {
                payload[1] &= !1;
            }
        }
    });
    assert!(features(&bare).page_setup.is_none());
    let (same, changed) = edit(&bare, &PageSetup::default()).unwrap();
    assert_eq!((changed, same.as_slice()), (0, bare.as_slice()));

    let setup = PageSetup {
        paper_size: Some(9),
        scale: Some(120),
        landscape: Some(true),
        margins: Some(Margins {
            left: 0.7,
            right: 0.7,
            top: 0.75,
            bottom: 0.75,
            header: 0.3,
            footer: 0.3,
        }),
        print_headings: true,
        center_vertically: true,
        ..PageSetup::default()
    };
    let (bytes, _) = edit(&bare, &setup).unwrap();
    assert_eq!(features(&bytes).page_setup, Some(setup));
    let order: Vec<_> = records(&bytes)
        .into_iter()
        .map(|(k, _)| k)
        .filter(|k| [kind::PRINT_OPTIONS, kind::MARGINS, kind::PAGE_SETUP].contains(k))
        .collect();
    assert_eq!(
        order,
        [kind::PRINT_OPTIONS, kind::MARGINS, kind::PAGE_SETUP]
    );
}

#[test]
fn malformed_print_records_are_typed_errors() {
    let cases: [(Kind, usize); 3] = [
        (kind::PRINT_OPTIONS, 1),
        (kind::MARGINS, 40),
        (kind::PAGE_SETUP, 30),
    ];
    let stored = features(INTERACTION).page_setup.unwrap();
    for (target, length) in cases {
        let bytes = rewrite(INTERACTION, |list| {
            let found = list.iter_mut().find(|(k, _)| *k == target);
            match found {
                Some((_, payload)) => payload.resize(length, 0),
                None => {
                    let end = list
                        .iter()
                        .position(|(k, _)| *k == kind::END_SHEET)
                        .unwrap();
                    list.insert(end, (target, vec![0; length]));
                },
            }
        });
        let error = edit(&bytes, &stored).unwrap_err();
        assert!(
            matches!(error, PackageError::InvalidLength { found, .. } if found == length),
            "{target:?}: {error:?}"
        );
    }
    let duplicate = rewrite(INTERACTION, |list| {
        let at = list
            .iter()
            .position(|(k, _)| *k == kind::PAGE_SETUP)
            .unwrap();
        let copy = list[at].clone();
        list.insert(at, copy);
    });
    assert!(matches!(
        edit(&duplicate, &stored),
        Err(PackageError::InvalidFormat(_))
    ));
}

#[test]
fn clearing_fit_to_page_and_automatic_scale_keep_stored_counts() {
    let stored = features(INTERACTION).page_setup.unwrap();
    assert!(stored.fit_to_page);
    let mut setup = stored.clone();
    setup.fit_to_page = false;
    setup.scale = Some(0);
    let (bytes, _) = edit(INTERACTION, &setup).unwrap();
    let after = features(&bytes).page_setup.unwrap();
    assert!(!after.fit_to_page);
    assert_eq!(
        (after.scale, after.fit_width, after.fit_height),
        (None, None, None)
    );
    let find = |bytes: &[u8], wanted: Kind| {
        records(bytes)
            .into_iter()
            .find(|(k, _)| *k == wanted)
            .unwrap()
            .1
    };
    let (old, new) = (
        find(INTERACTION, kind::PAGE_SETUP),
        find(&bytes, kind::PAGE_SETUP),
    );
    assert_eq!(new[4..8], [0; 4]);
    assert_eq!(old[24..32], new[24..32]);
    let (old, new) = (
        find(INTERACTION, kind::WS_PROP),
        find(&bytes, kind::WS_PROP),
    );
    assert_eq!((old[1] & 1, new[1] & 1), (1, 0));
    assert_eq!(old[2..], new[2..]);
    let (restored, _) = edit(&bytes, &stored).unwrap();
    assert_eq!(records(&restored), records(INTERACTION));
}

#[test]
fn only_alternate_page_records_block_the_edit() {
    let branch = |inner: Vec<(Kind, Vec<u8>)>| {
        rewrite(INTERACTION, move |list| {
            let end = list
                .iter()
                .position(|(k, _)| *k == kind::END_SHEET)
                .unwrap();
            let mut block = vec![(kind::FRT_BEGIN, vec![0; 4])];
            block.extend(inner);
            block.push((kind::FRT_END, Vec::new()));
            list.splice(end..end, block);
        })
    };
    let mut setup = features(INTERACTION).page_setup.unwrap();
    setup.scale = Some(90);
    let mut sections = vec![0x0C, 0x00];
    sections.extend([0xFF; 24]);
    let headers = branch(vec![
        (kind::BEGIN_HEADER_FOOTER, sections),
        (kind::END_HEADER_FOOTER, Vec::new()),
    ]);
    let (bytes, _) = edit(&headers, &setup).unwrap();
    assert_eq!(features(&bytes).page_setup.unwrap().scale, Some(90));
    let margins = branch(vec![(kind::MARGINS, vec![0; 48])]);
    assert!(matches!(
        edit(&margins, &setup),
        Err(PackageError::UnsupportedFeature(_))
    ));
}

#[test]
fn out_of_domain_values_leave_the_workbook_unchanged() {
    let package = Package::from_bytes(INTERACTION).unwrap();
    let mut edit = package
        .edit_worksheet_settings_with_options(Default::default())
        .unwrap();
    for setup in [
        PageSetup {
            scale: Some(5),
            ..PageSetup::default()
        },
        PageSetup {
            fit_height: Some(40_000),
            ..PageSetup::default()
        },
        PageSetup {
            margins: Some(Margins {
                left: f64::NAN,
                right: 0.0,
                top: 0.0,
                bottom: 0.0,
                header: 0.0,
                footer: 0.0,
            }),
            ..PageSetup::default()
        },
    ] {
        assert!(edit.set_page_setup(0, &setup).is_err());
    }
    let commit = edit.commit().unwrap();
    assert_eq!(commit.diagnostics().parts(), 0);
    assert_eq!(commit.into_package().to_bytes().unwrap(), INTERACTION);
}
