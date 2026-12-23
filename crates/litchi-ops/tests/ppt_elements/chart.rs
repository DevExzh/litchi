//! Embedded Graph charts, frames and preview preservation.

use super::{Code, File, each_owner, eager, fixture, paths, prop, props, reopen};

/// A deck with a bar and a pie Microsoft Graph chart.
fn chart_builder() -> litchi_ppt::Builder {
    use litchi_ppt::builder::{Chart, ChartKind};
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    for kind in [ChartKind::Bar, ChartKind::Pie] {
        let mut chart = Chart::new(kind);
        chart.set_title("Quarterly sales");
        chart.set_categories(["Q1", "Q2", "Q3", "Q4"]);
        chart
            .add_series(Some("2024"), vec![1.5, 2.5, 3.5, 4.5])
            .unwrap();
        writer.add_chart(slide, 50, 50, 400, 240, chart).unwrap();
    }
    writer
}

pub(super) fn chart_deck() -> Vec<u8> {
    let mut writer = chart_builder();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

#[test]
fn embedded_graph_charts_read_like_pptx_charts() {
    let deck = eager(&chart_deck());
    assert_eq!(
        paths(&deck, "chart"),
        ["/slide[1]/chart[1]", "/slide[1]/chart[2]"]
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]", "chartType").as_deref(),
        Some("bar")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]", "title").as_deref(),
        Some("Quarterly sales")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[2]", "chartType").as_deref(),
        Some("pie")
    );
    assert!(prop(&deck, "/slide[1]/chart[1]", "width").is_some());
    assert_eq!(
        deck.get("/slide[1]/chart[3]").unwrap_err().code(),
        Code::PathNotFound
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]", "seriesCount").as_deref(),
        Some("1")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]/series[1]", "valueCount").as_deref(),
        Some("4")
    );
    assert_eq!(
        prop(&deck, "/slide[1]/chart[1]/series[1]", "categoryCount").as_deref(),
        Some("4")
    );
    assert_eq!(
        paths(&deck, "series"),
        [
            "/slide[1]/chart[1]/series[1]",
            "/slide[1]/chart[2]/series[1]"
        ]
    );
    assert!(
        prop(&deck, "/slide[1]/chart[1]", "progId")
            .unwrap()
            .starts_with("MSGraph")
    );
    assert!(
        deck.set(
            "/slide[1]/chart[1]/series[1]",
            props! {litchi_ops::Key::wire("name")=>"Sales"}
        )
        .is_err()
    );
}

#[test]
fn graph_data_and_settings_round_trip() {
    use litchi_ops::{BatchItem, props::wire_entries};
    let path = "/slide[1]/chart[1]";
    let series = "/slide[1]/chart[1]/series[1]";
    each_owner(&chart_deck(), |file| {
        assert_eq!(prop(&file, series, "name").as_deref(), Some("2024"));
        assert_eq!(
            prop(&file, path, "categories").as_deref(),
            Some("Q1,Q2,Q3,Q4")
        );
        assert_eq!(
            prop(&file, series, "categories").as_deref(),
            Some("Q1,Q2,Q3,Q4")
        );
        assert_eq!(
            prop(&file, series, "values").as_deref(),
            Some("1.5,2.5,3.5,4.5")
        );
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(
            props! {
                litchi_ops::Key::wire("title")=>"Profit Σ",
                litchi_ops::Key::wire("gapWidth")=>62,
                litchi_ops::Key::wire("overlap")=>-10,
                litchi_ops::Key::wire("varyColors")=>true
            }
            .into_iter()
            .collect(),
        );
        let edit = file.apply(&item).unwrap();
        assert!(edit.value().warnings[0].message().contains("preview"));
        let changed = reopen(edit.file());
        for (key, expected) in [
            ("title", "Profit Σ"),
            ("gapWidth", "62"),
            ("overlap", "-10"),
            ("varyColors", "true"),
        ] {
            assert_eq!(
                prop(&changed, path, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
        assert_eq!(
            prop(&changed, "/slide[1]/chart[2]", "title").as_deref(),
            Some("Quarterly sales")
        );
        assert_eq!(
            prop(&changed, series, "values"),
            prop(&file, series, "values")
        );
        let sibling = |deck: &File| {
            let id = prop(deck, "/slide[1]/chart[2]", "persistId")
                .unwrap()
                .parse()
                .unwrap();
            litchi_ppt::Package::from_bytes(&deck.to_bytes().unwrap())
                .unwrap()
                .presentation()
                .unwrap()
                .ole_storage(id)
                .unwrap()
                .unwrap()
        };
        assert_eq!(sibling(&file), sibling(&changed));
        let same = changed.apply(&item).unwrap();
        assert!(!same.value().changed && same.value().warnings.is_empty());
        assert_eq!(same.file().to_bytes().unwrap(), changed.to_bytes().unwrap());
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        for props in [
            &["title=New", "gapWidth=501"],
            &["gapWidth=501", "title=New"],
            &["title=A", "Title=B"],
            &["axisTitle=A", "vTitle=B"],
        ] {
            assert!(file.set(path, wire_entries(&props[..])).is_err());
        }
    });
}

#[test]
fn graph_with_preview_and_value_axis() {
    use litchi_ops::props::wire_entries;
    let file = eager(&fixture("poi/test-data/slideshow/bug61881.ppt"));
    assert!(!paths(&file, "*").iter().any(|p| p.contains("/chart[")));
    assert!(paths(&file, "*, chart").contains(&"/slide[27]/chart[1]".to_owned()));
    assert_eq!(paths(&file, "series").len(), 3);
    let paths = paths(&file, "chart");
    assert_eq!(paths.len(), 1);
    let path = paths[0].as_str();
    assert_eq!(
        prop(&file, path, "axisTitle").as_deref(),
        Some("Number of Cases")
    );
    let mut props = [
        "axisMax=350",
        "axisMin=10",
        "majorUnit=20",
        "minorUnit=5",
        "axisOrientation=maxMin",
        "axisTitle=Cases",
        "gridlines=true",
        "minorGridlines=true",
    ];
    for _ in 0..2 {
        props.reverse();
        let changed = reopen(&file.set(path, wire_entries(&props[..])).unwrap());
        let storage = |f: &File| {
            litchi_ppt::Package::from_bytes(&f.to_bytes().unwrap())
                .unwrap()
                .presentation()
                .unwrap()
                .ole_storage(52)
                .unwrap()
                .unwrap()
        };
        let (a, b) = (storage(&file), storage(&changed));
        assert_eq!(a.compression(), b.compression());
        let streams = |s: litchi_ppt::embedded::storage::Storage| {
            let mut ole = litchi_cfb::OleFile::open(
                std::io::Cursor::new(s.decompressed_bytes(1 << 20).unwrap()),
                litchi_cfb::OleFileLimits::default(),
            )
            .unwrap();
            ["\u{1}CompObj", "\u{1}Ole", "\u{2}OlePres000"]
                .map(|name| ole.open_stream(&[name]).unwrap())
        };
        assert_eq!(streams(a), streams(b));
        for pair in props {
            let (key, expected) = pair.split_once('=').unwrap();
            assert_eq!(
                prop(&changed, path, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
    }
}

#[test]
fn chart_storage_requires_exclusive_ownership() {
    use litchi_ops::props::wire_entries;
    let mut bytes = chart_deck();
    // Make the second frame point to the first chart.
    let original = eager(&bytes);
    let ids = paths(&original, "chart")
        .iter()
        .map(|path| {
            prop(&original, path, "objectId")
                .unwrap()
                .parse::<u32>()
                .unwrap()
        })
        .collect::<Vec<_>>();
    let mut reference = [0, 0, 0xc1, 0x0b, 4, 0, 0, 0, 0, 0, 0, 0];
    reference[8..].copy_from_slice(&ids[1].to_le_bytes());
    let at = bytes.windows(12).position(|w| w == reference).unwrap();
    bytes[at + 8..at + 12].copy_from_slice(&ids[0].to_le_bytes());
    for file in [
        eager(&bytes),
        eager(&fixture(
            "microsoft-office/powerpoint/powerpoint-visual-objects.ppt",
        )),
    ] {
        let path = paths(&file, "chart").remove(0);
        assert_eq!(
            file.set(path.as_str(), wire_entries(&["title=Test"][..]))
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
    }
}

#[test]
fn chart_query_compares_each_original_before_changing_any() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::{props::wire_entries, query::Query};
    let all = || {
        Query::parse("chart")
            .unwrap()
            .with_scope(Scope::Path(Box::new(Path::parse("/slide[1]").unwrap())))
    };
    let first = "/slide[1]/chart[1]";
    let second = "/slide[1]/chart[2]";
    let file = eager(&chart_deck())
        .set(first, wire_entries(&["title=First"][..]))
        .unwrap();
    let original = file.to_bytes().unwrap();
    for values in [
        ["title=First", "varyColors=true"],
        ["varyColors=true", "title=First"],
    ] {
        let after = reopen(&file.set(all(), wire_entries(&values[..])).unwrap());
        for path in [first, second] {
            assert_eq!(prop(&after, path, "title").as_deref(), Some("First"));
            assert_eq!(prop(&after, path, "varyColors").as_deref(), Some("true"));
        }
        let same = after.set(all(), wire_entries(&values[..])).unwrap();
        assert_eq!(same.to_bytes().unwrap(), after.to_bytes().unwrap());
    }
    // The pie cannot accept the bar's gap width.
    assert!(
        file.set(all(), wire_entries(&["title=Other", "gapWidth=75"][..]))
            .is_err()
    );
    assert_eq!(original, file.to_bytes().unwrap());
}

#[cfg(feature = "encryption")]
#[test]
fn unlocked_graph_deck_still_refuses_chart_writes() {
    let mut builder = chart_builder();
    builder
        .set_password(
            "test",
            litchi_ppt::EncryptionProfile::CryptoApiRc4 { key_bits: 128 },
        )
        .unwrap();
    builder.set_encryption_entropy(litchi_ppt::EncryptionEntropy::from_bytes([7; 16], [9; 16]));
    let bytes = builder.build().unwrap().to_encrypted_bytes().unwrap();
    let File::Locked(locked) = litchi_ops::open_bytes(bytes).unwrap() else {
        panic!("expected a locked deck");
    };
    let deck = locked
        .unlock(litchi_ops::Password::new("test".to_owned()))
        .unwrap();
    assert_eq!(
        deck.set(
            "/slide[1]/chart[1]",
            props! { litchi_ops::Key::wire("title")=>"New" }
        )
        .unwrap_err()
        .code(),
        Code::DocumentProtected
    );
}

#[test]
fn only_chart_content_warns_in_a_batch() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, Props};
    let item = |key: &'static str, value: &'static str| {
        let mut set = BatchItem::new("set");
        set.path = Some("/slide[1]/chart[1]".into());
        set.props = Some(Props::new().with(Key::wire(key), value));
        set
    };
    let deck = eager(&chart_deck());
    let commit = deck
        .batch(
            [
                item("name", "Sales"),
                item("title", "Updated"),
                item("alt", "Chart of sales"),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    for (index, item) in commit.value().iter().enumerate() {
        let ItemResult::Applied(applied) = item else {
            panic!("chart batch failed")
        };
        assert!(applied.changed);
        assert_eq!(applied.warnings.len(), usize::from(index == 1));
    }
    assert_eq!(
        prop(&reopen(commit.file()), "/slide[1]/chart[1]", "title").as_deref(),
        Some("Updated")
    );
}

#[test]
fn a_shared_frame_precedes_the_later_slides_own_chart() {
    use litchi_ppt::builder::{Chart, ChartKind};
    let mut deck = litchi_ppt::Builder::new();
    for names in [&["Shared"][..], &["Replace", "Local"][..]] {
        let slide = deck.add_slide().unwrap();
        for &name in names {
            let mut chart = Chart::new(ChartKind::Bar);
            chart.set_title(name);
            chart.set_categories(["A"]);
            chart.add_series(Some("One"), vec![1.0]).unwrap();
            deck.add_chart(slide, 10, 20, 100, 100, chart).unwrap();
        }
    }
    let mut bytes = deck.build().unwrap().to_bytes().unwrap();
    let before = eager(&bytes);
    let id = |slide| {
        prop(&before, &format!("/slide[{slide}]/chart[1]"), "objectId")
            .unwrap()
            .parse::<u32>()
            .unwrap()
            .to_le_bytes()
    };
    let mut atom = [0, 0, 0xc1, 0x0b, 4, 0, 0, 0, 0, 0, 0, 0];
    atom[8..].copy_from_slice(&id(2));
    let pos = bytes.windows(atom.len()).position(|b| b == atom).unwrap();
    bytes[pos + 8..pos + 12].copy_from_slice(&id(1));
    let shared = eager(&bytes);
    let inventory = litchi_ppt::Package::from_bytes(&bytes)
        .unwrap()
        .presentation()
        .unwrap()
        .charts()
        .unwrap();
    assert_eq!(inventory.on_slide(2).count(), 1);
    assert_eq!(
        prop(&shared, "/slide[2]/chart[1]", "title").as_deref(),
        Some("Shared")
    );
    assert_eq!(
        prop(&shared, "/slide[2]/chart[2]", "title").as_deref(),
        Some("Local")
    );
    assert!(
        shared
            .set(
                "/slide[2]/chart[1]",
                props! { litchi_ops::Key::wire("title")=>"Other" }
            )
            .is_err()
    );
}

#[test]
fn changed_literal_title_clears_automatic_text() {
    let file = eager(&fixture("ole/ppt/graph-freeform.ppt"));
    let flag = |deck: &File| {
        let package = litchi_ppt::Package::from_bytes(&deck.to_bytes().unwrap()).unwrap();
        let book = litchi_ppt::chart::graph_book(&package.presentation().unwrap(), 4).unwrap();
        let chart = book.charts().unwrap().next().unwrap().unwrap();
        let text = chart
            .records()
            .unwrap()
            .map(Result::unwrap)
            .find(|r| r.kind().get() == 0x1025)
            .unwrap();
        text.payload()[24] & 0x10
    };
    let set = |title: &str| {
        file.set(
            "/slide[1]/chart[1]",
            props! {litchi_ops::Key::wire("title")=>title},
        )
        .unwrap()
    };
    assert_eq!(flag(&file), 0x10);
    assert_eq!(
        set("Territory sales").to_bytes().unwrap(),
        file.to_bytes().unwrap()
    );
    assert_eq!(flag(&set("Revised")), 0);
}
