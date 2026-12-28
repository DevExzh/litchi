//! Reports with the records that Excel adds when it saves them.
use super::*;
use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};

const VIEW: &str = "/xl/pivotTables/pivotTable1.bin";
const CACHE: &str = "/xl/pivotCache/pivotCacheDefinition1.bin";

type Parts = Vec<(Kind, Vec<u8>)>;

/// Write a part again with other records in the place of each record.
pub(super) fn rewrite(file: &File, part: &str, mut edit: impl FnMut(Kind, &[u8]) -> Parts) -> File {
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new(part).unwrap())
        .unwrap();
    let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
    for record in Records::new(part.blob(), Limits::DEFAULT) {
        let record = record.unwrap();
        for (kind, payload) in edit(record.kind(), record.payload()) {
            out.write_record(kind, &payload).unwrap();
        }
    }
    part.set_blob(out.finish());
    litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap()
}

fn records(file: &File, part: &str) -> Parts {
    let package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package
        .get_part(&litchi_opc::PackURI::new(part).unwrap())
        .unwrap();
    Records::new(part.blob(), Limits::DEFAULT)
        .map(|record| record.unwrap())
        .map(|record| (record.kind(), record.payload().to_vec()))
        .collect()
}

fn revision() -> Parts {
    vec![
        (kind::AC_BEGIN, vec![1, 0, 0, 16, 0, 128]),
        (kind::REVISION_PTR, vec![7; 16]),
        (kind::AC_END, Vec::new()),
    ]
}

fn extension(id: [u8; 4], first: (Kind, Vec<u8>), last: Kind) -> Parts {
    vec![
        (kind::FRT_BEGIN, id.to_vec()),
        first,
        (last, Vec::new()),
        (kind::FRT_END, Vec::new()),
    ]
}

/// The first report and its cache in the form in which Excel saves them.
fn saved() -> File {
    let file = rewrite(&reports(), CACHE, |kind, b| match kind {
        kind::BEGIN_PIVOT_CACHE_DEF => {
            // Version 8 refreshed the cache at a known time for a user.
            let mut b = b.to_vec();
            b[2] = 8;
            b[8..16].copy_from_slice(&46_000.5f64.to_le_bytes());
            b[16] = 3;
            b.truncate(21);
            for text in ["User", "rId1"] {
                Encoder::new(&mut b, Limits::DEFAULT)
                    .write_wide_string(text)
                    .unwrap();
            }
            let mut out = revision();
            out.insert(0, (kind, b));
            out
        },
        kind::END_PIVOT_CACHE_DEF => {
            let mut out = extension(
                [2, 14, 0, 0],
                (kind::BEGIN_PCD14, vec![0; 9]),
                kind::END_PCD14,
            );
            out.push((kind, b.to_vec()));
            out
        },
        _ => vec![(kind, b.to_vec())],
    });
    // Excel joins the numbers of a field into one record.
    let mut run: Option<Vec<u8>> = None;
    let file = rewrite(&file, CACHE, |kind, b| {
        if kind == kind::PCDI_NUMBER {
            run.get_or_insert_default().extend_from_slice(b);
            return Vec::new();
        }
        let mut out = Vec::new();
        if let Some(numbers) = run.take() {
            let mut b = vec![1, 0];
            b.extend_from_slice(&(numbers.len() as u32 / 8).to_le_bytes());
            b.extend_from_slice(&numbers);
            out.push((kind::BEGIN_PCDI_RUN, b));
            out.push((kind::END_PCDI_RUN, Vec::new()));
        }
        out.push((kind, b.to_vec()));
        out
    });
    rewrite(&file, VIEW, |kind, b| match kind {
        kind::BEGIN_SX_VIEW => {
            let mut out = revision();
            let mut b = b.to_vec();
            // The indent, a filter per field and custom lists.
            b[3] = 2;
            b[9] = 2;
            out.push((kind, b));
            out
        },
        kind::END_SX_VIEW => {
            let mut out = extension(
                [2, 14, 0, 0],
                (kind::BEGIN_SX_VIEW14, [vec![0; 9], vec![255; 12]].concat()),
                kind::END_SX_VIEW14,
            );
            out.extend(extension(
                [3, 17, 0, 0],
                (kind::BEGIN_SX_VIEW_DEFAULTS, vec![1, 0, 1]),
                kind::END_SX_VIEW_DEFAULTS,
            ));
            out.push((kind, b.to_vec()));
            out
        },
        _ => vec![(kind, b.to_vec())],
    })
}

#[test]
fn a_report_that_excel_saved_can_be_rebuilt() {
    let file = saved();
    let plain = reports();
    for (key, value) in [
        ("values", "Amount:max"),
        ("rows", "Channel"),
        ("aggregate", "max"),
        ("source", "Sheet1!A1:D3"),
        ("position", "L20"),
    ] {
        let change = |file: &File| {
            let file = if key == "rows" {
                file.set(FIRST, props! {Key::wire("filters")=>""}).unwrap()
            } else {
                file.clone()
            };
            let edit = file
                .edit(|tx| tx.set(FIRST, props! {Key::wire(key)=>value}))
                .unwrap_or_else(|e| panic!("{key}: {e}"));
            let undone = edit.patch().inverse().apply(edit.file()).unwrap();
            assert!(
                undone.to_bytes().unwrap() == file.to_bytes().unwrap(),
                "{key}"
            );
            edit.into_file()
        };
        let (after, want) = (change(&file), change(&plain));
        for key in [
            "rows", "cols", "filters", "values", "source", "ref", "style",
        ] {
            assert_eq!(prop(&after, FIRST, key), prop(&want, FIRST, key), "{key}");
        }
        for row in 1..30 {
            for column in 'F'..='P' {
                let path = format!("/Sheet1/{column}{row}");
                let display = |file: &File| {
                    file.get(path.as_str())
                        .ok()
                        .and_then(|node| node.view().text().unwrap().map(|text| text.into_owned()))
                };
                assert_eq!(display(&after), display(&want), "{key} {path}");
            }
        }
        // The settings of the user and the defaults for new fields remain.
        let view = records(&after, VIEW);
        assert_eq!((view[0].1[3], view[0].1[9]), (2, 2), "{key}");
        for kept in [kind::BEGIN_SX_VIEW14, kind::BEGIN_SX_VIEW_DEFAULTS] {
            assert_eq!(
                view.iter().find(|r| r.0 == kept),
                records(&file, VIEW).iter().find(|r| r.0 == kept)
            );
        }
    }
}

#[test]
fn a_rebuild_drops_items_that_left_the_source() {
    // The cache and the report still have a region without data.
    let file = rewrite(&saved(), CACHE, |kind, b| match kind {
        kind::PCDI_STRING if b.ends_with(&[b'W', 0, b'e', 0, b's', 0, b't', 0]) => {
            let mut gone = Vec::new();
            Encoder::new(&mut gone, Limits::DEFAULT)
                .write_wide_string("Gone")
                .unwrap();
            gone.extend_from_slice(&[1, 0, 0, 0, 0, 0]);
            vec![(kind, b.to_vec()), (kind::PCDIA_STRING, gone)]
        },
        _ => vec![(kind, b.to_vec())],
    });
    let regions = records(&file, CACHE)
        .iter()
        .skip_while(|r| r.0 != kind::BEGIN_PCDF_ATBL)
        .take_while(|r| r.0 != kind::END_PCDF_ATBL)
        .filter(|r| matches!(r.0, kind::PCDI_STRING | kind::PCDIA_STRING))
        .map(|r| r.0 == kind::PCDIA_STRING)
        .collect::<Vec<_>>();
    let gone = regions.iter().position(|gone| *gone).unwrap() as u32;
    let mut first = true;
    let file = rewrite(&file, VIEW, |kind, b| {
        let mut b = b.to_vec();
        let mut out = Vec::new();
        if first && kind == kind::BEGIN_SXVIS {
            b[0] += 1;
        }
        if first && kind == kind::BEGIN_SXVI && b[0] == 0 {
            let index = u32::from_le_bytes(b[3..].try_into().unwrap());
            if index >= gone {
                b[3..].copy_from_slice(&(index + 1).to_le_bytes());
            }
        }
        out.push((kind, b.clone()));
        if first && kind == kind::BEGIN_SXVIS {
            let mut item = vec![0, 8, 0];
            item.extend_from_slice(&gone.to_le_bytes());
            out.push((kind::BEGIN_SXVI, item));
            out.push((kind::END_SXVI, Vec::new()));
        }
        first &= kind != kind::END_SXVIS;
        out
    });
    let after = file
        .set(FIRST, props! {Key::wire("values")=>"Amount:max"})
        .unwrap();
    assert_eq!(prop(&after, FIRST, "values"), "Amount:max");
    let cache = records(&after, "/xl/pivotCache/pivotCacheDefinition2.bin");
    assert!(cache.iter().all(|r| r.0 != kind::PCDIA_STRING));
}

#[test]
fn a_refused_rebuild_names_what_it_would_lose() {
    // Change a byte of the first record of a kind.
    let byte = |part: &'static str, wanted: Kind, at: usize, value: u8| {
        let mut done = false;
        rewrite(&saved(), part, |kind, b| {
            let mut b = b.to_vec();
            if kind == wanted && !std::mem::replace(&mut done, true) {
                b[at] = value;
            }
            vec![(kind, b)]
        })
    };
    let before = |part: &'static str, wanted: Kind, extra: Parts| {
        let mut extra = Some(extra);
        rewrite(&saved(), part, |kind, b| {
            let mut out = Vec::new();
            if kind == wanted {
                out.extend(extra.take().unwrap_or_default());
            }
            out.push((kind, b.to_vec()));
            out
        })
    };
    for (file, reason) in [
        (byte(VIEW, kind::BEGIN_SXVI, 1, 1), "hidden items"),
        (byte(VIEW, kind::BEGIN_SXVI, 1, 2), "collapsed items"),
        (
            byte(VIEW, kind::BEGIN_SXVD, 3, 0x12),
            "hidden filter button",
        ),
        (byte(VIEW, kind::BEGIN_SXVD, 9, 0x91), "automatic sorting"),
        (byte(VIEW, kind::BEGIN_SX_VIEW, 6, 0x0f), "mergeLabels"),
        (
            byte(VIEW, kind::BEGIN_SXPI, 4, 0),
            "selection of a report filter",
        ),
        (byte(VIEW, kind::BEGIN_SXDI, 8, 3), "showDataAs"),
        (
            byte(CACHE, kind::BEGIN_PCD_FIELD, 0, 0),
            "calculated field \"Region\"",
        ),
        (
            byte(CACHE, kind::BEGIN_PIVOT_CACHE_DEF, 4, 0),
            "deleted items to retain",
        ),
        (
            before(
                CACHE,
                kind::END_PCD_FIELD,
                vec![
                    (kind::BEGIN_PCDF_GROUP, vec![255; 8]),
                    (kind::END_PCDF_GROUP, Vec::new()),
                ],
            ),
            "grouping of the field \"Region\"",
        ),
        (
            before(
                CACHE,
                kind::END_PIVOT_CACHE_DEF,
                extension(
                    [2, 14, 0, 0],
                    (kind::BEGIN_SX_VIEW14, vec![0; 9]),
                    kind::END_SX_VIEW14,
                ),
            ),
            "extension of the pivot cache",
        ),
        (
            before(
                VIEW,
                kind::END_SX_VIEW,
                extension(
                    [3, 15, 0, 0],
                    (Kind::new(2079).unwrap(), vec![0; 4]),
                    Kind::new(2080).unwrap(),
                ),
            ),
            "extension of the pivot table",
        ),
        // Without the end of a record the fields cannot be read.
        (
            before(VIEW, kind::END_SX_VIEW, vec![(kind::END_SXVD, Vec::new())]),
            "field records",
        ),
        (
            before(
                VIEW,
                kind::END_SX_VIEW,
                vec![(Kind::new(4000).unwrap(), Vec::new())],
            ),
            "record 4000",
        ),
    ] {
        let error = file
            .set(FIRST, props! {Key::wire("aggregate")=>"max"})
            .err()
            .unwrap_or_else(|| panic!("accepted {reason}"));
        assert_eq!(error.code(), Code::UnsupportedProperty, "{reason}");
        assert_eq!(error.property_wire(), Some("aggregate"), "{reason}");
        assert!(error.message().contains(reason), "{error}, not {reason}");
        // Only a rebuild would lose it.
        file.set(FIRST, props! {Key::wire("style")=>"PivotStyleMedium9"})
            .unwrap_or_else(|e| panic!("{reason}: {e}"));
    }
}

#[test]
fn one_sort_direction_remains() {
    let sorted = |all: bool| {
        rewrite(&saved(), VIEW, |kind, b| {
            let mut b = b.to_vec();
            if kind == kind::BEGIN_SXVD && (b[0] & 1 != 0 || (all && b[0] & 2 != 0)) {
                b[9] = 0x91;
            }
            vec![(kind, b)]
        })
    };
    let after = sorted(true)
        .set(FIRST, props! {Key::wire("values")=>"Amount:max"})
        .unwrap();
    assert_eq!(prop(&after, "/Sheet1/F5", "display"), "West");
    assert_eq!(prop(&after, "/Sheet1/F6", "display"), "East");
    assert!(
        records(&after, VIEW)
            .iter()
            .filter(|r| r.0 == kind::BEGIN_SXVD && r.1[0] & 3 != 0)
            .all(|r| r.1[9] == 0x91)
    );
    let error = sorted(false)
        .set(FIRST, props! {Key::wire("values")=>"Amount:max"})
        .err()
        .unwrap();
    assert!(error.message().contains("sorting"), "{error}");
}

#[test]
fn a_classic_report_can_change_its_layout_and_values_together() {
    let classic = reports()
        .set(FIRST, props! {Key::wire("layout")=>"classic"})
        .unwrap();
    let error = classic
        .set(FIRST, props! {Key::wire("values")=>"Amount:min"})
        .err()
        .unwrap();
    assert!(error.message().contains("layout"), "{error}");
    let after = classic
        .set(
            FIRST,
            props! {Key::wire("layout")=>"tabular",Key::wire("values")=>"Amount:min"},
        )
        .unwrap();
    assert_eq!(prop(&after, FIRST, "layout"), "tabular");
    assert_eq!(prop(&after, FIRST, "values"), "Amount:min");
}

#[test]
fn field_names_in_another_case_are_no_change() {
    let file = saved();
    let bytes = file.to_bytes().unwrap();
    for (key, value) in [
        ("rows", "REGION"),
        ("cols", "year"),
        ("filters", "channel"),
        ("values", "AMOUNT:sum"),
    ] {
        let after = file.set(FIRST, props! {Key::wire(key)=>value}).unwrap();
        assert!(after.to_bytes().unwrap() == bytes, "{key}");
    }
}

#[test]
fn a_name_of_one_sheet_remains_the_source() {
    let file = source()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("scope"), "Sheet1")
                .prop(Key::wire("name"), "Local")
                .prop(Key::wire("ref"), "Sheet1!$A$1:$D$4"),
        )
        .unwrap()
        .file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Out"))
        .unwrap()
        .file
        .add(
            "/Out",
            NewNode::wire("pivottable")
                .prop(Key::wire("source"), "Sheet1!Local")
                .prop(Key::wire("rows"), "Region")
                .prop(Key::wire("values"), "Amount"),
        )
        .unwrap()
        .file;
    let path = "/Out/pivottable[1]";
    let after = file
        .set(path, props! {Key::wire("values")=>"Amount:max"})
        .unwrap();
    assert_eq!(prop(&after, path, "source"), prop(&file, path, "source"));
    assert_eq!(prop(&after, path, "values"), "Amount:max");
}

#[test]
fn times_keep_the_order_of_the_user() {
    let mut file = source();
    for (at, time) in [("B2", 0.25), ("B3", 0.5), ("B4", 0.75)] {
        file = file
            .set(
                format!("/Sheet1/{at}").as_str(),
                props! {Key::wire("value")=>time,Key::wire("numberformat")=>"hh:mm"},
            )
            .unwrap();
    }
    let file = file
        .add(
            "/Sheet1",
            NewNode::wire("pivottable")
                .prop(Key::wire("source"), "A1:D4")
                .prop(Key::wire("rows"), "Year")
                .prop(Key::wire("values"), "Amount"),
        )
        .unwrap()
        .file;
    // Somebody moved the last item to the top.
    let mut place = 0;
    let file = rewrite(&file, VIEW, |kind, b| {
        let mut b = b.to_vec();
        if kind == kind::BEGIN_SXVI && b[0] == 0 {
            b[3] = [2, 0, 1][place];
            place += 1;
        }
        vec![(kind, b)]
    });
    let after = file
        .set(FIRST, props! {Key::wire("values")=>"Amount:max"})
        .unwrap();
    let start = prop(&after, FIRST, "ref");
    let column = &start[..1];
    let amounts: Vec<_> = (2..=4)
        .map(|row| {
            let next = (column.as_bytes()[0] + 1) as char;
            let first: u32 = start[1..start.find(':').unwrap()].parse().unwrap();
            prop(
                &after,
                &format!("/Sheet1/{next}{}", first + row - 1),
                "display",
            )
        })
        .collect();
    assert_eq!(amounts, ["20", "10", "40"]);
}

#[test]
fn a_control_can_name_the_cache_by_its_own_number() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, PackageWriter};
    let file = rewrite(&saved().remove(SECOND).unwrap(), CACHE, |kind, b| {
        let mut b = b.to_vec();
        if kind == kind::BEGIN_PCD14 {
            b[5..].copy_from_slice(&1_234_567u32.to_le_bytes());
        }
        vec![(kind, b)]
    });
    // The number of a control that is gone prevents nothing.
    file.set(FIRST, props! {Key::wire("source")=>"A1:D3"})
        .unwrap();
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    package.add_part(Box::new(BlobPart::new(
        PackURI::new("/xl/timelineCaches/timelineCache1.xml").unwrap(),
        "application/vnd.ms-excel.timelineCache+xml".into(),
        br#"<timelineCacheDefinition><state pivotCacheId="1234567"/></timelineCacheDefinition>"#
            .to_vec(),
    )));
    let file = litchi_ops::open_bytes(PackageWriter::to_bytes(&package).unwrap()).unwrap();
    for result in [
        file.remove(FIRST),
        file.set(FIRST, props! {Key::wire("source")=>"A1:D3"}),
    ] {
        let error = result.err().unwrap();
        assert!(error.message().contains("timeline"), "{error}");
    }
}
