//! Typed page setup edits of existing Excel binary workbooks.

use litchi_opc::{OpcPackage, PackURI, SourceLimits};
use litchi_xlsb::package::PackageError;
use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};
use litchi_xlsb::sheet::FeatureSet;
use litchi_xlsb::sheet::settings::{HeaderFooter, HeaderFooterSettings};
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

    let mut setup = PageSetup::default();
    setup.paper_size = Some(9);
    setup.scale = Some(120);
    setup.landscape = Some(true);
    setup.margins = Some(Margins {
        left: 0.7,
        right: 0.7,
        top: 0.75,
        bottom: 0.75,
        header: 0.3,
        footer: 0.3,
    });
    setup.print_headings = true;
    setup.center_vertically = true;
    let (bytes, _) = edit(&bare, &setup).unwrap();
    // The inserted record reports the authored defaults of the other fields.
    let mut expected = setup.clone();
    expected.over_then_down = Some(false);
    expected.black_and_white = Some(false);
    expected.draft = Some(false);
    expected.copies = Some(0);
    expected.horizontal_dpi = Some(0);
    expected.vertical_dpi = Some(0);
    expected.first_page_number = Some(0);
    expected.use_first_page_number = Some(false);
    assert_eq!(features(&bytes).page_setup, Some(expected));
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
fn new_print_records_precede_the_worksheet_uid_or_end() {
    let excel =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-visual-analytics.xlsb");
    let plain = include_bytes!("../../../test-data/ooxml/xlsb/date.xlsb");
    for (source, tail) in [
        (excel.as_slice(), &[37, 3072, 38, 130][..]),
        (plain.as_slice(), &[130][..]),
    ] {
        let mut setup = features(source).page_setup.unwrap();
        setup.paper_size = Some(9);
        setup.print_gridlines = true;
        let bare = rewrite(source, |list| {
            list.retain(|(k, _)| !matches!(*k, kind::PRINT_OPTIONS | kind::MARGINS));
        });
        let before = records(&bare);
        let at = before.len() - tail.len();
        assert!(
            before[at..]
                .iter()
                .map(|(k, _)| k.get())
                .eq(tail.iter().copied())
        );
        let (edited, _) = edit(&bare, &setup).unwrap();
        let mut after = records(&edited);
        let inserted: Vec<_> = after.drain(at..at + 3).map(|(k, _)| k).collect();
        assert_eq!(
            inserted,
            [kind::PRINT_OPTIONS, kind::MARGINS, kind::PAGE_SETUP]
        );
        assert_eq!(after, before);
    }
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
    let with = |change: fn(&mut PageSetup)| {
        let mut setup = PageSetup::default();
        change(&mut setup);
        setup
    };
    for setup in [
        with(|setup| setup.scale = Some(5)),
        with(|setup| setup.fit_height = Some(40_000)),
        with(|setup| {
            setup.margins = Some(Margins {
                left: f64::NAN,
                right: 0.0,
                top: 0.0,
                bottom: 0.0,
                header: 0.0,
                footer: 0.0,
            });
        }),
        with(|setup| setup.copies = Some(32_768)),
        with(|setup| setup.first_page_number = Some(-32_766)),
    ] {
        assert!(edit.set_page_setup(0, &setup).is_err());
    }
    let commit = edit.commit().unwrap();
    assert_eq!(commit.diagnostics().parts(), 0);
    assert_eq!(commit.into_package().to_bytes().unwrap(), INTERACTION);
}

fn page_record(bytes: &[u8]) -> Vec<u8> {
    records(bytes)
        .into_iter()
        .find(|(k, _)| *k == kind::PAGE_SETUP)
        .unwrap()
        .1
}

#[test]
fn printer_fields_round_trip_one_at_a_time() {
    let stored = features(INTERACTION).page_setup.unwrap();
    let old = page_record(INTERACTION);
    // Each change and the payload bytes it may touch.
    let changes: [(fn(&mut PageSetup, &PageSetup), std::ops::Range<usize>); 8] = [
        (
            |s, o| s.over_then_down = Some(!o.over_then_down.unwrap()),
            32..33,
        ),
        (
            |s, o| s.black_and_white = Some(!o.black_and_white.unwrap()),
            32..33,
        ),
        (|s, o| s.draft = Some(!o.draft.unwrap()), 32..33),
        (|s, o| s.copies = Some(o.copies.unwrap() + 2), 16..20),
        (|s, _| s.horizontal_dpi = Some(1200), 8..12),
        (|s, _| s.vertical_dpi = Some(300), 12..16),
        (
            |s, o| s.first_page_number = Some(o.first_page_number.unwrap() - 7),
            20..24,
        ),
        (
            |s, o| s.use_first_page_number = Some(!o.use_first_page_number.unwrap()),
            32..33,
        ),
    ];
    for (index, (change, touched)) in changes.into_iter().enumerate() {
        let mut setup = stored.clone();
        change(&mut setup, &stored);
        assert_ne!(setup, stored, "change {index}");
        let (bytes, changed) = edit(INTERACTION, &setup).unwrap();
        assert_eq!(changed, 1, "change {index}");
        assert_eq!(features(&bytes).page_setup, Some(setup), "change {index}");
        let new = page_record(&bytes);
        assert_eq!(old.len(), new.len());
        for at in 0..old.len() {
            if !touched.contains(&at) {
                assert_eq!(old[at], new[at], "change {index} byte {at}");
            }
        }
        if touched.start == 32 {
            // A flag edit changes exactly one bit.
            assert_eq!((old[32] ^ new[32]).count_ones(), 1, "change {index}");
        }
        // Every other worksheet record and every other part is unchanged.
        let others = |bytes: &[u8]| {
            records(bytes)
                .into_iter()
                .filter(|(k, _)| *k != kind::PAGE_SETUP)
                .collect::<Vec<_>>()
        };
        assert_eq!(others(&bytes), others(INTERACTION), "change {index}");
        for ((name, a), (_, b)) in parts(INTERACTION).iter().zip(parts(&bytes).iter()) {
            if name != SHEET {
                assert_eq!(a, b, "{name} changed by change {index}");
            }
        }
        let (restored, _) = edit(&bytes, &stored).unwrap();
        assert_eq!(records(&restored), records(INTERACTION), "change {index}");
    }
}

#[test]
fn starting_page_number_is_shared_with_the_feature_read() {
    let mut setup = features(INTERACTION).page_setup.unwrap();
    setup.first_page_number = Some(-12);
    setup.use_first_page_number = Some(true);
    let (bytes, _) = edit(INTERACTION, &setup).unwrap();
    let after = features(&bytes);
    assert_eq!(after.starting_page_number, Some(-12));
    setup.use_first_page_number = Some(false);
    let (bytes, _) = edit(&bytes, &setup).unwrap();
    let after = features(&bytes);
    assert_eq!(after.starting_page_number, None);
    // The ignored number keeps its bytes.
    assert_eq!(after.page_setup.unwrap().first_page_number, Some(-12));
}

#[test]
fn stored_values_outside_the_authoring_domain_write_back_unchanged() {
    let odd = rewrite(INTERACTION, |list| {
        for (k, payload) in list.iter_mut() {
            if *k == kind::PAGE_SETUP {
                payload[4..8].copy_from_slice(&5u32.to_le_bytes());
                payload[16..20].copy_from_slice(&40_000u32.to_le_bytes());
                payload[20..24].copy_from_slice(&(-32_767i32).to_le_bytes());
                payload[24..28].copy_from_slice(&40_000u32.to_le_bytes());
                payload[0..4].copy_from_slice(&u32::MAX.to_le_bytes());
            }
            if *k == kind::MARGINS {
                payload[0..8].copy_from_slice(&49.5f64.to_le_bytes());
            }
        }
    });
    let stored = features(&odd).page_setup.unwrap();
    assert!(stored.fit_to_page);
    assert_eq!(stored.scale, Some(5));
    assert_eq!(stored.paper_size, Some(u32::MAX));
    assert_eq!(stored.copies, Some(40_000));
    assert_eq!(stored.first_page_number, Some(-32_767));
    assert_eq!(stored.fit_width, Some(40_000));
    assert_eq!(stored.margins.unwrap().left, 49.5);

    // Passed back unchanged, the workbook keeps every byte.
    let (same, changed) = edit(&odd, &stored).unwrap();
    assert_eq!((changed, same.as_slice()), (0, odd.as_slice()));

    // An unrelated change edits only its own bytes.
    let mut setup = stored.clone();
    setup.draft = Some(!stored.draft.unwrap());
    setup.print_gridlines = !stored.print_gridlines;
    let (bytes, changed) = edit(&odd, &setup).unwrap();
    assert_eq!(changed, 1);
    assert_eq!(features(&bytes).page_setup, Some(setup.clone()));
    let (old, new) = (page_record(&odd), page_record(&bytes));
    assert_eq!(old[..32], new[..32]);
    assert_eq!(old[33..], new[33..]);
    assert_eq!(old[32] ^ new[32], 0x10);
    let margins = |bytes: &[u8]| {
        records(bytes)
            .into_iter()
            .find(|(k, _)| *k == kind::MARGINS)
            .unwrap()
            .1
    };
    assert_eq!(margins(&odd), margins(&bytes));

    // A changed value is still checked.
    let mut setup = stored.clone();
    setup.scale = Some(6);
    assert!(matches!(
        edit(&odd, &setup),
        Err(PackageError::InvalidFormat(_))
    ));
    let mut setup = stored.clone();
    setup.margins.as_mut().unwrap().right = 49.0;
    assert!(matches!(
        edit(&odd, &setup),
        Err(PackageError::InvalidFormat(_))
    ));

    // Changing one margin leaves the stored out-of-domain margin alone.
    let mut setup = stored;
    setup.margins.as_mut().unwrap().right = 0.5;
    let (bytes, changed) = edit(&odd, &setup).unwrap();
    assert_eq!(changed, 1);
    let (old, new) = (margins(&odd), margins(&bytes));
    assert_eq!(old[..8], new[..8]);
    assert_eq!(new[8..16], 0.5f64.to_le_bytes());
    assert_eq!(old[16..], new[16..]);
}

#[test]
fn a_stored_nan_margin_writes_back_unchanged() {
    let nan = f64::from_bits(0x7FF8_0000_0000_0001);
    let odd = rewrite(INTERACTION, |list| {
        for (k, payload) in list.iter_mut() {
            if *k == kind::MARGINS {
                payload[0..8].copy_from_slice(&nan.to_le_bytes());
            }
        }
    });
    let stored = features(&odd).page_setup.unwrap();
    assert!(stored.margins.unwrap().left.is_nan());
    let (same, changed) = edit(&odd, &stored).unwrap();
    assert_eq!((changed, same.as_slice()), (0, odd.as_slice()));

    let mut setup = stored;
    setup.margins.as_mut().unwrap().top = 1.25;
    let (bytes, changed) = edit(&odd, &setup).unwrap();
    assert_eq!(changed, 1);
    let margins = features(&bytes).page_setup.unwrap().margins.unwrap();
    assert_eq!(margins.left.to_bits(), nan.to_bits());
    assert_eq!(margins.top, 1.25);
}

fn headers(bytes: &[u8]) -> HeaderFooter {
    Workbook::new(Cursor::new(bytes.to_vec()))
        .unwrap()
        .sheet_header_footer(0)
        .unwrap()
        .unwrap()
}

fn edit_headers(bytes: &[u8], change: &HeaderFooterSettings<'_>) -> Result<Vec<u8>, PackageError> {
    let package = Package::from_bytes(bytes)?;
    let mut edit = package.edit_worksheet_settings_with_options(Default::default())?;
    edit.set_header_footer_settings(0, change)?;
    edit.commit()?.into_package().to_bytes()
}

#[test]
fn excel_header_footer_slots_keep_their_order_and_bytes() {
    let all = include_bytes!("../../../test-data/poi/test-data/spreadsheet/testVarious.xlsb");
    let source = headers(all);
    let book = litchi_xlsb::SourceBackedWorkbook::from_reader(all.as_slice()).unwrap();
    let sheet = book.worksheet_by_index(0).unwrap().unwrap();
    assert_eq!(sheet.header_footer().unwrap().as_ref(), Some(&source));
    let settings = source.settings();
    assert_eq!(
        settings.odd_header,
        Some("&LOddLeftHeader&COddCenterHeader&ROddRightHeader")
    );
    assert_eq!(
        settings.odd_footer,
        Some("&LOddLeftFooter&COddCenterFooter&ROddRightFooter")
    );
    assert_eq!(
        settings.even_header,
        Some("&LEvenLeftHeader&CEvenCenterHeader&REvenRightHeader\n")
    );
    assert_eq!(
        settings.even_footer,
        Some("&LEvenLeftFooter&CEvenCenterFooter&REvenRightFooter")
    );
    assert_eq!(
        settings.first_header,
        Some("&LFirstPageLeftHeader&CFirstPageCenterHeader&RFirstPageRightHeader")
    );
    assert_eq!(
        settings.first_footer,
        Some("&LFirstPageLeftFooter&CFirstPageCenterFooter&RFirstPageRightFooter")
    );
    assert_eq!(edit_headers(all, &settings).unwrap(), all.as_slice());
    let odd = headers(INTERACTION);
    assert_eq!(odd.settings().even_header, None);
    assert_eq!(odd.settings().first_footer, None);
    assert_eq!(
        edit_headers(INTERACTION, &odd.settings()).unwrap(),
        INTERACTION
    );

    // Turn off one switch at a time. Inactive text remains stored.
    let flags: [(u8, fn(&mut HeaderFooterSettings<'_>)); 4] = [
        (1, |s| s.different_odd_even = Some(false)),
        (2, |s| s.different_first = Some(false)),
        (4, |s| s.scale_with_document = Some(false)),
        (8, |s| s.align_with_margins = Some(false)),
    ];
    for (bit, disable) in flags {
        let mut change = HeaderFooterSettings::default();
        disable(&mut change);
        let mut expected_settings = settings;
        disable(&mut expected_settings);
        assert_ne!(expected_settings, settings);
        let bytes = edit_headers(all, &change).unwrap();
        assert_eq!(headers(&bytes).settings(), expected_settings);
        let expected = rewrite(all, |list| {
            list.iter_mut()
                .find(|(k, _)| *k == kind::BEGIN_HEADER_FOOTER)
                .unwrap()
                .1[0] ^= bit;
        });
        assert_eq!(parts(&bytes), parts(&expected));
    }
}

#[test]
fn author_and_insert_six_sections_with_layout_and_unicode() {
    use litchi_xlsb::{Builder, Validation, builder::Worksheet};

    let longest = format!("{}字", "🧮".repeat(127));
    let mut fields = HeaderFooterSettings::default();
    fields.odd_header = Some("&C日期 &D");
    fields.odd_footer = Some("&P");
    fields.even_header = Some(&longest);
    fields.even_footer = Some("☃");
    fields.first_header = Some("First");
    fields.first_footer = Some("Page &P of &N");
    fields.different_odd_even = Some(true);
    fields.different_first = Some(true);
    fields.scale_with_document = Some(false);
    fields.align_with_margins = Some(false);
    let mut sheet = Worksheet::new("Print");
    sheet.set_cell(0, 0, "Header test");
    let mut rule = Validation::new(1, "A2:A4".into());
    rule.formula1 = Some("1".into());
    rule.formula2 = Some("4".into());
    sheet.add_data_validation(rule);
    sheet.set_header_footer_settings(&fields).unwrap();
    let too_long = format!("{longest}!");
    let mut bad = fields;
    bad.first_footer = Some(&too_long);
    assert!(sheet.set_header_footer_settings(&bad).is_err());
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    assert_eq!(headers(&bytes).settings(), fields);
    assert!(
        records(&bytes)
            .windows(3)
            .any(|w| w[0].0 == kind::END_D_VALS
                && w[1].0 == kind::BEGIN_HEADER_FOOTER
                && w[2].0 == kind::END_HEADER_FOOTER)
    );

    let bare = rewrite(INTERACTION, |list| {
        list.retain(|(k, _)| !matches!(*k, kind::BEGIN_HEADER_FOOTER | kind::END_HEADER_FOOTER))
    });
    let inserted = edit_headers(&bare, &fields).unwrap();
    assert_eq!(headers(&inserted).settings(), fields);
    assert!(
        records(&inserted)
            .windows(3)
            .any(|w| w[0].0 == kind::PAGE_SETUP
                && w[1].0 == kind::BEGIN_HEADER_FOOTER
                && w[2].0 == kind::END_HEADER_FOOTER)
    );
    assert!(edit_headers(&inserted, &bad).is_err());
    let mut clear = HeaderFooterSettings::default();
    clear.first_header = Some("");
    let cleared = edit_headers(&inserted, &clear).unwrap();
    fields.first_header = None;
    assert_eq!(headers(&cleared).settings(), fields);
    assert_eq!(edit_headers(&cleared, &clear).unwrap(), cleared);
}

#[test]
fn only_changed_sections_must_be_authorable() {
    let long = "x".repeat(256);
    let unusual = rewrite(INTERACTION, |list| {
        let (_, payload) = list
            .iter_mut()
            .find(|(k, _)| *k == kind::BEGIN_HEADER_FOOTER)
            .unwrap();
        payload.clear();
        let mut writer = Encoder::new(payload, Limits::DEFAULT);
        writer.write_u16(0x800f).unwrap();
        for text in ["&G", "", &long, "_x0041_", "title"] {
            writer.write_wide_string(text).unwrap();
        }
        writer.write_u32(u32::MAX).unwrap();
    });
    let stored = headers(&unusual);
    let mut fields = stored.settings();
    assert_eq!(fields.odd_footer, Some(""));
    assert_eq!(fields.even_header, Some(long.as_str()));
    assert_eq!(edit_headers(&unusual, &fields).unwrap(), unusual);

    fields.first_footer = Some("changed");
    let changed = edit_headers(&unusual, &fields).unwrap();
    assert_eq!(headers(&changed).settings(), fields);
    fields.first_footer = Some("");
    assert_eq!(
        parts(&edit_headers(&changed, &fields).unwrap()),
        parts(&unusual)
    );
    fields.even_footer = Some("_x0042_");
    assert!(edit_headers(&unusual, &fields).is_err());
    fields.even_footer = None;
    fields.odd_header = Some("");
    assert!(edit_headers(&unusual, &fields).is_err());
}
