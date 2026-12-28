//! A preset is a shorthand for ordinary chart properties. It leaves no name behind.
use super::{
    Code, File, FileFormat, column, deck, document, extended_chart, ok, prop, reopen, workbook,
};
use litchi_ops::{BatchItem, BatchMode, Key, Props, keys, props};

fn hosts() -> Vec<(File, &'static str)> {
    vec![
        (deck(), "/slide[1]"),
        (workbook(), "/Sheet1"),
        (document(), "/body/p[2]"),
        #[cfg(feature = "xlsb")]
        (ok(litchi_ops::create(FileFormat::Xlsb)), "/Sheet1"),
    ]
}

#[test]
fn preset_changes_are_repeatable_and_reversible() {
    for (file, parent) in hosts() {
        let added = ok(file.add(parent, column().prop(keys::chart::PRESET, "minimal")));
        let path = added.path.to_string();
        let mut source = reopen(&added.file, false);
        assert_eq!(prop(&source, &path, "legend").as_deref(), Some("bottom"));
        assert_eq!(prop(&source, &path, "preset"), None);
        for name in [
            "minimal",
            "dark",
            "corporate",
            "magazine",
            "dashboard",
            "colorful",
            "mono",
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.clone().into());
            item.props = Some(Props::from_wire([("Style.Preset", name)]));
            let result = ok(source.apply(&item));
            assert_eq!(result.value().changed, name != "minimal", "{parent} {name}");
            let saved = result.file().to_bytes().unwrap();
            let restored = ok(result.patch().inverse().apply(result.file()));
            assert!(restored.to_bytes().unwrap() == source.to_bytes().unwrap());
            source = reopen(result.file(), true);
            assert_eq!(ok(source.query("chart")).count(), 1);
            assert_eq!(prop(&source, &path, "title").as_deref(), Some("Sales"));
            if name == "dark" {
                assert_eq!(
                    prop(&source, &path, "chartFill").as_deref(),
                    Some("#1E1E1E")
                );
                assert_eq!(
                    prop(&source, &path, "colors").as_deref(),
                    Some("5B9BD5,FF6B6B")
                );
            }
            let again = ok(source.set(
                &path,
                props! { Key::wire("theme") => if name == "mono" { "monochrome" } else { name } },
            ));
            assert!(again.to_bytes().unwrap() == saved, "{parent} {name}");
        }
        let removed = ok(source.remove(&path));
        assert_eq!(ok(removed.query("chart")).count(), 0);
    }
}

#[test]
fn preset_batches_use_the_staged_chart() {
    for (file, parent) in hosts() {
        let mut add = BatchItem::new("add");
        add.parent = Some(parent.into());
        add.kind = Some("chart".into());
        add.props = Some(Props::from_wire([("data", "A:1,2"), ("preset", "minimal")]));
        let path = format!("{parent}/chart[1]");
        let set = |name| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.clone().into());
            item.props = Some(Props::from_wire([("preset", name)]));
            item
        };
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let items = [add.clone(), set("minimal"), set("dark"), set("minimal")];
            let batch = ok(file.batch(items, mode));
            let read = reopen(batch.file(), false);
            assert_eq!(prop(&read, &path, "legend").as_deref(), Some("bottom"));
            assert_eq!(prop(&read, &path, "colors").as_deref(), Some("4472C4"));
            let dump = ok(read.dump());
            ok(ok(litchi_ops::create(read.format().unwrap())).batch(dump.into_items(), mode));
        }
    }
}

#[test]
fn explicit_properties_override_the_preset_in_either_order() {
    for (file, parent) in hosts() {
        for reverse in [false, true] {
            let fields = |preset| {
                let mut fields = [
                    ("theme", preset),
                    ("colors", "556677,8899AA"),
                    ("chartareafill", "112233"),
                    ("legend", "right"),
                    ("axisFont", "Consolas"),
                    ("series2.color", "ABCDEF"),
                    ("gridlines", "none"),
                ];
                if reverse {
                    fields.reverse();
                }
                fields
            };
            let mut chart = column();
            for (key, value) in fields("minimal") {
                chart = chart.prop(Key::wire(key), value);
            }
            let added = ok(file.add(parent, chart));
            let path = added.path.to_string();
            let edited = ok(added.file.set(&path, Props::from_wire(fields("corporate"))));
            for source in [&added.file, &edited] {
                let source = reopen(source, true);
                for (key, value) in [
                    ("chartFill", "#112233"),
                    ("colors", "556677,ABCDEF"),
                    ("legend", "right"),
                    ("axisFont", "Consolas"),
                ] {
                    assert_eq!(
                        prop(&source, &path, key).as_deref(),
                        Some(value),
                        "{parent} {key}"
                    );
                }
                assert_eq!(
                    prop(&source, &format!("{path}/series[2]"), "color").as_deref(),
                    Some("ABCDEF")
                );
            }
        }
    }
}

#[test]
fn preset_validates_names_and_does_not_create_missing_titles() {
    for (file, parent) in hosts() {
        let node = litchi_ops::NewNode::wire("chart").prop(Key::wire("data"), "A:1,2");
        let added = ok(file.add(parent, node.prop(Key::wire("preset"), "DARK")));
        let path = added.path.to_string();
        assert_eq!(prop(&added.file, &path, "title"), None);
        let err = added
            .file
            .set(
                &path,
                Props::from_wire([("ThEmE", "bogus"), ("title", "No")]),
            )
            .unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::InvalidValue, Some("ThEmE"))
        );
        let err = added
            .file
            .set(
                &path,
                Props::from_wire([("theme", "minimal"), ("style.preset", "dark")]),
            )
            .unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::InvalidArgument, Some("style.preset"))
        );
    }
}

#[test]
fn extended_charts_apply_their_supported_preset_fields() {
    for family in ["waterfall", "histogram", "funnel", "treemap"] {
        let added = ok(workbook().add(
            "/Sheet1",
            extended_chart(family).prop(Key::wire("preset"), "corporate"),
        ));
        let path = added.path.to_string();
        let read = reopen(&added.file, false);
        let mut fields = Props::from_wire([("preset", "corporate")]);
        if family == "histogram" {
            // The histogram fixture explicitly requests a bottom legend.
            fields.push(Key::wire("legend"), "bottom");
        }
        let again = ok(read.set(&path, fields));
        assert!(
            again.to_bytes().unwrap() == read.to_bytes().unwrap(),
            "{family}"
        );
        let changed = ok(read.set(&path, props! {keys::chart::PRESET=>"minimal"}));
        assert_eq!(prop(&changed, &path, "legend").as_deref(), Some("bottom"));
    }
}

#[test]
fn presets_color_single_series_pies_by_slice() {
    let solid = litchi_ops::NewNode::wire("chart")
        .prop(Key::wire("chartType"), "pie")
        .prop(Key::wire("data"), "A:2,3,4")
        .prop(Key::wire("series1.color"), "FF0000")
        .prop(keys::chart::PRESET, "corporate");
    let added = ok(workbook().add("/Sheet1", solid));
    assert_eq!(
        prop(&added.file, "/Sheet1/chart[1]", "colors").as_deref(),
        Some("FF0000,FF0000,FF0000")
    );
    for kind in ["pie", "pie3d", "doughnut"] {
        let chart = litchi_ops::NewNode::wire("chart")
            .prop(Key::wire("chartType"), kind)
            .prop(Key::wire("data"), "A:2,3,4")
            .prop(keys::chart::PRESET, "corporate");
        let added = ok(workbook().add("/Sheet1", chart));
        let path = added.path.to_string();
        let again = ok(added
            .file
            .set(&path, props! {keys::chart::PRESET=>"corporate"}));
        assert!(
            again.to_bytes().unwrap() == added.file.to_bytes().unwrap(),
            "{kind}"
        );
        let dark = ok(again.set(&path, props! {keys::chart::PRESET=>"dark"}));
        assert_eq!(
            prop(&dark, &path, "colors").as_deref(),
            Some("5B9BD5,FF6B6B,51CF66")
        );
    }
}

#[test]
fn stock_presets_leave_series_paint_alone() {
    let chart = litchi_ops::NewNode::wire("chart")
        .prop(Key::wire("chartType"), "stock")
        .prop(Key::wire("data"), "High:3,4;Low:1,2;Close:2,3")
        .prop(keys::chart::PRESET, "corporate");
    let added = ok(workbook().add("/Sheet1", chart));
    let path = added.path.to_string();
    let again = ok(added
        .file
        .set(&path, props! {keys::chart::PRESET => "corporate"}));
    assert!(again.to_bytes().unwrap() == added.file.to_bytes().unwrap());
    let dark = ok(again.set(&path, props! {keys::chart::PRESET => "dark"}));
    assert_eq!(prop(&dark, &path, "chartFill").as_deref(), Some("#1E1E1E"));
    assert_eq!(prop(&dark, &path, "colors"), None);
}

#[path = "preset/colors.rs"]
mod colors;
#[test]
fn unknown_preset_lists_choices() {
    let err = workbook()
        .add("/Sheet1", column().prop(keys::chart::PRESET, "pastel"))
        .unwrap_err();
    for choice in [
        "minimal",
        "dark",
        "corporate",
        "magazine",
        "dashboard",
        "colorful",
        "monochrome",
    ] {
        assert!(err.message().contains(choice), "{}", err.message());
    }
}

#[test]
fn preset_overrides_survive_reapplication() {
    for (file, parent) in hosts() {
        for (name, key, value) in [
            ("magazine", "dataLabels", "none"),
            ("magazine", "dataLabels", "category"),
            ("magazine", "dataLabels", "insideEnd"),
            ("magazine", "labelPos", "center"),
            ("dashboard", "gapWidth", "120"),
            ("dark", "gridlines", "CC0000:2"),
            ("dark", "minorGridlines", "00FF00:1"),
            ("dark", "varyColors", "true"),
        ] {
            let node = litchi_ops::NewNode::wire("chart").prop(Key::wire("data"), "A:1,2");
            let added = ok(file.add(parent, node));
            let path = added.path.to_string();
            let changes = Props::from_wire([("preset", name), (key, value)]);
            let one = ok(added.file.set(&path, &changes));
            let two = ok(one.set(&path, Props::from_wire([(key, value), ("theme", name)])));
            assert!(
                one.to_bytes().unwrap() == two.to_bytes().unwrap(),
                "{parent} {key}"
            );
            if value == "insideEnd" {
                assert_eq!(prop(&two, &path, "labelPos").as_deref(), Some(value));
            }
            if ["labelPos", "gapWidth", "varyColors"].contains(&key) {
                assert_eq!(
                    prop(&two, &path, key).as_deref(),
                    Some(value),
                    "{parent} {key}"
                );
            }
        }
    }
}

#[test]
fn magazine_respects_explicit_label_fonts_and_hidden_labels() {
    for (file, parent) in hosts() {
        for reverse in [false, true] {
            let mut fields = [
                ("preset", "magazine"),
                ("labelFont.size", "13"),
                ("labelFont.color", "123456"),
            ];
            if reverse {
                fields.reverse();
            }
            let mut node = column();
            for (key, value) in fields {
                node = node.prop(Key::wire(key), value);
            }
            let added = ok(file.add(parent, node));
            let path = added.path.to_string();
            for item in [
                &added.file,
                &ok(added.file.set(&path, Props::from_wire(fields))),
            ] {
                assert_eq!(
                    prop(item, &path, "labelFont.size").as_deref(),
                    Some("13pt"),
                    "{parent}"
                );
                assert_eq!(
                    prop(item, &path, "labelFont.color").as_deref(),
                    Some("#123456")
                );
            }
            let hidden = ok(file.add(
                parent,
                column()
                    .prop(Key::wire("preset"), "magazine")
                    .prop(Key::wire("dataLabels"), "none"),
            ));
            assert_ne!(
                prop(&hidden.file, &hidden.path.to_string(), "dataLabels").as_deref(),
                Some("value")
            );
        }
    }
}

#[test]
fn rejected_companions_name_the_explicit_assignment() {
    let added = ok(workbook().add("/Sheet1", column()));
    let path = added.path.to_string();
    for props in [
        [("theme", "dashboard"), ("GaPWidth", "700")],
        [("GaPWidth", "700"), ("theme", "dashboard")],
    ] {
        let err = added.file.set(&path, Props::from_wire(props)).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::InvalidValue, Some("GaPWidth"))
        );
    }
}

#[test]
fn preset_reapplication_keeps_explicit_label_deletion() {
    let node = column()
        .prop(Key::wire("dataLabels"), "none")
        .prop(keys::chart::PRESET, "magazine");
    let added = ok(workbook().add("/Sheet1", node));
    let path = added.path.to_string();
    let again = ok(added.file.set(
        &path,
        Props::from_wire([("preset", "magazine"), ("dataLabels", "none")]),
    ));
    assert_eq!(prop(&again, &path, "dataLabels").as_deref(), Some("none"));
    assert!(again.to_bytes().unwrap() == added.file.to_bytes().unwrap());
}
