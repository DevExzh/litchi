//! The inputs of a new chart, compared between Excel and both Calc hosts.
use super::{Code, File, FileFormat, Key, Must, ROOT, prop, props, reopen};
use litchi_ops::{
    BatchItem, BatchMode, ItemResult, NewNode, Props,
    batch::{Options, Unsupported},
};

const ROWS: [[&str; 3]; 4] = [
    ["Month", "East", "West"],
    ["Jan", "10", "4"],
    ["Feb", "12", "5"],
    ["Mar", "9", "3"],
];

const FLAT: &str = r#"<?xml version="1.0" encoding="UTF-8"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet><table:table table:name="Sheet1"><table:table-column table:number-columns-repeated="3"/><table:table-row><table:table-cell table:number-columns-repeated="3"/></table:table-row></table:table></office:spreadsheet></office:body></office:document>"#;

fn fill(mut file: File) -> File {
    for (row, cells) in ROWS.iter().enumerate() {
        for (column, value) in ["A", "B", "C"].iter().zip(cells) {
            file = file
                .set(
                    &format!("/Sheet1/{column}{}", row + 1),
                    props! {Key::wire("value")=>*value},
                )
                .must();
        }
    }
    file
}

fn calc() -> [File; 2] {
    [
        fill(litchi_ops::create(FileFormat::Ods).must()),
        fill(litchi_ops::open_bytes(FLAT.as_bytes().to_vec()).must()),
    ]
}

fn item(pairs: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Sheet1".into());
    item.kind = Some("chart".into());
    item.props = Some(Props::from_wire(pairs.iter().copied()));
    item
}

#[test]
fn every_chart_key_works_while_adding_and_afterwards() {
    let keys = [
        ("title", "New"),
        ("title.font", "Arial"),
        ("title.size", "20pt"),
        ("title.bold", "true"),
        ("title.color", "#FF0000"),
        ("legend", "top"),
        ("catTitle", "Month"),
        ("axisTitle", "Units"),
        ("axisMin", "1"),
        ("axisMax", "50"),
        ("majorUnit", "5"),
        ("logBase", "10"),
        ("axisOrientation", "maxMin"),
        ("axisVisible", "false"),
        ("gridlines", "false"),
        ("minorGridlines", "true"),
        ("gapWidth", "30"),
        ("overlap", "20"),
    ];
    for file in calc() {
        let base = [("dataRange", "A1:C4"), ("title", "T")];
        let plain = file.apply(&item(&base)).must().into_file();
        for (key, value) in keys {
            let mut pairs: Vec<_> = base.into_iter().filter(|(k, _)| *k != key).collect();
            pairs.push((key, value));
            let added = file.apply(&item(&pairs)).must().into_file();
            let set = plain.set(ROOT, props! {Key::wire(key)=>value}).must();
            let read = |file: &File| {
                prop(file, ROOT, key)
                    .or_else(|| prop(file, "/Sheet1/chart[1]/axis[@role=value]", &key[4..]))
            };
            let found = read(&reopen(&added, true));
            assert!(found.is_some(), "{key}");
            assert_eq!(found, read(&reopen(&set, true)), "{key}");
        }
        // The minor unit needs the major unit beside it.
        let units = [("majorUnit", "5"), ("minorUnit", "1")];
        file.apply(&item(&[base[0], units[0], units[1]])).must();
        plain
            .apply(&{
                let mut set = BatchItem::new("set");
                set.path = Some(ROOT.into());
                set.props = Some(Props::from_wire(units));
                set
            })
            .must();
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn excel_and_calc_take_the_same_inputs() {
    /// What each format says to one call.
    enum Want {
        Taken,
        /// Excel takes it. ODF cannot hold the value of this key.
        NotInOdf(&'static str),
        Refused(Code, &'static str),
    }
    use Want::{NotInOdf, Refused, Taken};
    let calls: &[(&[(&str, &str)], Want)] = &[
        (&[("data", "A:1,2;B:3,4"), ("categories", "x,y")], Taken),
        (
            &[("data", "A:1,2,3;B:4,5"), ("categories", "p,q,r,s")],
            Taken,
        ),
        (&[("series1", "A:1,2"), ("series3", "C:3,4")], Taken),
        (
            &[
                ("series1.name", "A"),
                ("series1.values", "1,2"),
                ("series1.color", "#11223344"),
            ],
            Taken,
        ),
        (
            &[
                ("series1.name", "A \"x\""),
                ("series1.values", "sheet1!B2:B4"),
            ],
            Taken,
        ),
        (
            &[("series1.values", "B2:B4"), ("series2.values", "C2:C4")],
            Taken,
        ),
        (
            &[("dataRange", "sHeEt1!A1:C4"), ("series2.color", "00FF00")],
            Taken,
        ),
        (
            &[("dataRange", "A1:C4"), ("categories", "x,y,z")],
            NotInOdf("categories"),
        ),
        (
            &[("series1.values", "B2:B4"), ("series2.values", "1,2,3")],
            NotInOdf("series1.values"),
        ),
        (&[("data", "A:1,2"), ("name", "Sales & more")], Taken),
        (
            &[("data", "A:1,2"), ("anchor", "D2:J18"), ("x", "3")],
            Taken,
        ),
        (
            &[
                ("data", "A:1,2"),
                ("x", "2"),
                ("y", "3"),
                ("width", "4"),
                ("height", "9"),
            ],
            Taken,
        ),
        (&[("data", "A:1,2;B:3,4"), ("chartType", "pie")], Taken),
        (
            &[
                ("data", "A:1,2;B:3,4"),
                ("chartType", "scatter"),
                ("categories", "a,7"),
            ],
            Taken,
        ),
        (
            &[("data", "A:1,2"), ("dataRange", "A1:C4")],
            Refused(Code::InvalidArgument, "dataRange"),
        ),
        (&[("title", "T")], Refused(Code::MissingProperty, "data")),
        (
            &[("dataRange", "Nope!A1:C4")],
            Refused(Code::InvalidValue, "dataRange"),
        ),
        (&[("data", "A:1,x")], Refused(Code::InvalidValue, "data")),
        (
            &[("data", "A:1,2"), ("width", "0")],
            Refused(Code::InvalidValue, "width"),
        ),
        (
            &[("data", "A:1"), ("chartType", "combo")],
            Refused(Code::InvalidValue, "data"),
        ),
        (
            &[("data", "A:1,2"), ("bogus", "1")],
            Refused(Code::UnsupportedProperty, "bogus"),
        ),
    ];
    let warn = Options::new().unsupported(Unsupported::Warn);
    let excel = fill(litchi_ops::create(FileFormat::Xlsx).must());
    let [packaged, flat] = calc();
    for (format, file) in [("xlsx", excel), ("ods", packaged), ("fods", flat)] {
        for (pairs, want) in calls {
            let label = format!("{format} {pairs:?}");
            // A second valid key has to outlive a dropped one.
            let mut pairs = pairs.to_vec();
            if !pairs.iter().any(|(key, _)| *key == "title") {
                pairs.push(("title", "Kept"));
            }
            let item = item(&pairs);
            let refused = match want {
                Taken => None,
                NotInOdf(_) if format == "xlsx" => None,
                NotInOdf(key) => Some((Code::UnsupportedProperty, *key)),
                Refused(code, key) => Some((*code, *key)),
            };
            let strict = file.apply(&item);
            let Some((code, key)) = refused else {
                let after = reopen(strict.must().file(), true);
                assert_eq!(
                    prop(&after, ROOT, "title").as_deref(),
                    Some("Kept"),
                    "{label}"
                );
                continue;
            };
            let error = strict.err().expect(&label);
            assert_eq!(
                (error.code(), error.property_wire()),
                (code, Some(key)),
                "{label}"
            );
            let single = file.apply_with(&item, &warn);
            let atomic = file.batch_with([&item], &warn.clone().mode(BatchMode::Atomic));
            let best = file
                .batch_with([&item], &warn.clone().mode(BatchMode::BestEffort))
                .must();
            if code != Code::UnsupportedProperty {
                assert_eq!(single.err().expect(&label).code(), code, "{label}");
                assert_eq!(atomic.err().expect(&label).code(), code, "{label}");
                assert!(matches!(&best.value()[0], ItemResult::Failed(e) if e.code() == code));
                continue;
            }
            let single = single.must();
            assert_eq!(
                single.value().warnings[0].property_wire(),
                Some(key),
                "{label}"
            );
            for after in [single.file(), atomic.must().file(), best.file()] {
                assert_eq!(
                    prop(after, ROOT, "title").as_deref(),
                    Some("Kept"),
                    "{label}"
                );
            }
        }
    }
}

#[test]
fn literal_domains_and_names_have_the_layout_calc_reads() {
    let file = litchi_ops::create(FileFormat::Ods).must();
    let xml = |pairs: &[(&'static str, &'static str)]| {
        let after = file.apply(&item(pairs)).must().into_file();
        super::part(&after, "Object 1/content.xml")
    };
    // X values follow the label column. Bubble sizes have their own column.
    let scatter = xml(&[
        ("chartType", "scatter"),
        ("data", "A:1,2"),
        ("categories", "3,7"),
    ]);
    assert!(
        scatter.contains(".B2:&apos;local-table&apos;.B3\"/>"),
        "{scatter}"
    );
    assert!(scatter.contains("values-cell-range-address=\"&apos;local-table&apos;.C2:"));
    let bubble = xml(&[
        ("chartType", "bubble"),
        ("data", "A:1,2"),
        ("categories", "3,7"),
    ]);
    assert!(bubble.contains("values-cell-range-address=\"&apos;local-table&apos;.D2:"));
    assert!(
        bubble.contains("<chart:domain table:cell-range-address=\"&apos;local-table&apos;.C2:")
    );
    let named = xml(&[("series1.name", "A \"x\""), ("series1.values", "B2:B4")]);
    assert!(
        named.contains("label-string=\"&quot;A &quot;&quot;x&quot;&quot;&quot;\""),
        "{named}"
    );
}

#[test]
fn positions_are_exact_and_removal_leaves_nothing_behind() {
    for file in calc() {
        let source = file.to_bytes().must();
        for anchor in ["A1:J15", "B3:I17", "B1048000:I1048020"] {
            let node = NewNode::wire("chart")
                .prop(Key::wire("data"), "A:1,2")
                .prop(Key::wire("anchor"), anchor);
            let added = file.add("/Sheet1", node).must().file;
            let removed = added.remove(ROOT).must();
            if source.starts_with(b"<?xml") {
                let xml = String::from_utf8(added.to_bytes().must()).unwrap();
                let frame = &xml[xml.find("<draw:frame ").unwrap()..];
                let frame = &frame[..frame.find('>').unwrap()];
                assert!(
                    !frame.contains("-0cm") && !frame.contains("99999"),
                    "{frame}"
                );
                assert!(removed.to_bytes().must() == source, "{anchor}");
            } else {
                assert_eq!(
                    super::part(&removed, "content.xml"),
                    super::part(&file, "content.xml")
                );
            }
        }
    }
}
