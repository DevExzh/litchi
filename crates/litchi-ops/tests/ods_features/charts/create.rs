//! Chart creation, placement, resource ownership and exact undo.
use super::{
    Code, File, FileFormat, Key, Must, ROOT, chart_book, part, prop, props, reopen, with_member,
};
use litchi_ops::{BatchItem, BatchMode, NewNode, Props};

fn chart() -> NewNode<'static> {
    NewNode::wire("chart")
        .prop(Key::wire("title"), "Monthly & yearly")
        .prop(Key::wire("legend"), "right")
        .prop(Key::wire("axisTitle"), "Units")
        .prop(Key::wire("axisMin"), 0)
        .prop(Key::wire("axisMax"), 20)
        .prop(Key::wire("anchor"), "B3:I17")
        .prop(Key::wire("categories"), "April,May")
        .prop(Key::wire("series1"), "East:3,4")
        .prop(Key::wire("series2"), "West:8,13")
}

fn flat() -> File {
    litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/odf/ods/sheet-shapes.fods").to_vec(),
    )
    .must()
}

#[test]
fn both_hosts_preserve_the_sheet_and_undo_the_frame() {
    for file in [
        litchi_ops::create(FileFormat::Ods)
            .must()
            .set("/Sheet1/A1", props! {Key::wire("value")=>12})
            .must(),
        flat(),
    ] {
        let text = file.text().must();
        let source = file.to_bytes().must();
        let commit = file
            .edit(|tx| {
                tx.add("/sheet[1]", chart())?;
                tx.set(
                    "/sheet[1]/chart[1]",
                    props! {Key::wire("title")=>"Monthly & yearly"},
                )?;
                Ok(())
            })
            .must();
        let added = reopen(commit.file(), true);
        let path = "/sheet[1]/chart[1]";
        assert_eq!(added.text().must(), text);
        for (key, value) in [
            ("title", "Monthly & yearly"),
            ("legend", "right"),
            ("axisTitle", "Units"),
            ("axisMin", "0"),
            ("axisMax", "20"),
        ] {
            assert_eq!(prop(&added, path, key).as_deref(), Some(value), "{key}");
            assert_eq!(
                added
                    .set(path, props! {Key::wire(key)=>value})
                    .must()
                    .to_bytes()
                    .must(),
                added.to_bytes().must()
            );
        }
        let other = added
            .set("/sheet[1]/A1", props! {Key::wire("value")=>23})
            .must();
        assert_eq!(
            prop(&other, path, "title").as_deref(),
            Some("Monthly & yearly")
        );
        let changed = added.set(path, props! {Key::wire("title")=>"New"}).must();
        assert_eq!(prop(&changed, path, "title").as_deref(), Some("New"));
        let removed = changed.remove(path).must();
        assert_eq!(removed.query("chart").must().count(), 0);
        assert_eq!(removed.text().must(), text);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .must()
                .to_bytes()
                .must(),
            source
        );
    }
}

#[test]
fn sheet_binding_keeps_the_other_chart_and_removes_only_its_own_parts() {
    let file = chart_book();
    let old = part(&file, "content.xml");
    let node = NewNode::wire("chart")
        .prop(Key::wire("dataRange"), "'Sheet1'!$A$1:$C$4")
        .prop(Key::wire("chartType"), "stackedBar");
    let after = file.add("/Sheet1", node).must().file;
    let xml = part(&after, "Object 1/content.xml");
    for needle in [
        "draw:fill-color=\"#004586\"",
        "draw:fill-color=\"#ff420e\"",
        "chart:stacked=\"true\"",
        "chart:vertical=\"true\"",
        "Sheet1.B2:Sheet1.B4",
        "Sheet1.C2:Sheet1.C4",
        "Sheet1.A2:Sheet1.A4",
    ] {
        assert!(xml.contains(needle), "{needle} in {xml}");
    }
    assert_eq!(after.query("chart").must().count(), 2);
    let removed = after.remove("/Sheet1/chart[2]").must();
    assert_eq!(part(&removed, "content.xml"), old);
    assert_eq!(
        part(&removed, "META-INF/manifest.xml"),
        part(&file, "META-INF/manifest.xml")
    );
    let before = file.to_bytes().must();
    let removed = file
        .edit(|tx| {
            tx.remove(ROOT)?;
            Ok(())
        })
        .must();
    let names = part(removed.file(), "META-INF/manifest.xml");
    assert!(!names.contains("Sales/") && !names.contains("ObjectReplacements/Sales"));
    assert_eq!(
        removed
            .patch()
            .inverse()
            .apply(removed.file())
            .must()
            .to_bytes()
            .must(),
        before
    );
}

#[test]
fn shared_subdocuments_and_replacement_images_survive_until_the_last_use() {
    let xml = part(&chart_book(), "content.xml");
    let frame = &xml[xml.find("<draw:frame ").unwrap()
        ..xml.find("</draw:frame>").unwrap() + "</draw:frame>".len()];
    let two = xml.replace("</table:shapes>", &format!("{frame}</table:shapes>"));
    let file = with_member("content.xml", &two, false);
    let removed = file.remove(ROOT).must();
    assert_eq!(
        part(&removed, "META-INF/manifest.xml"),
        part(&file, "META-INF/manifest.xml")
    );
    assert_eq!(prop(&removed, ROOT, "title"), prop(&file, ROOT, "title"));
}

#[test]
fn duplicate_and_conflicting_chart_data_are_atomic() {
    let file = chart_book();
    for (a, b) in [("dataRange", "data"), ("data", "dataRange")] {
        let value = |key| if key == "data" { "East:3,4" } else { "A1:B3" };
        let err = file
            .add(
                "/Sheet1",
                NewNode::wire("chart")
                    .prop(Key::wire(a), value(a))
                    .prop(Key::wire(b), value(b)),
            )
            .err()
            .unwrap();
        assert_eq!(err.code(), Code::InvalidArgument);
    }
}

#[test]
fn batch_publishes_consecutive_charts_before_following_edits() {
    let file = litchi_ops::create(FileFormat::Ods).must();
    let mut add = BatchItem::new("add");
    add.parent = Some("/Sheet1".into());
    add.kind = Some("chart".into());
    add.props = Some(Props::from_wire([("data", "X:1,2"), ("title", "A")]));
    let mut items = vec![add; 200];
    for title in ["B", "A"] {
        let mut set = BatchItem::new("set");
        set.path = Some("/Sheet1/chart[200]".into());
        set.props = Some(Props::from_wire([("title", title)]));
        items.push(set);
    }
    let result = file.batch(items, BatchMode::Atomic).must().into_file();
    assert_eq!(result.query("chart").must().count(), 200);
    assert_eq!(
        prop(&result, "/Sheet1/chart[200]", "title").as_deref(),
        Some("A")
    );
}

#[test]
fn warning_mode_retries_with_the_supported_keys() {
    use litchi_ops::{
        ItemResult,
        batch::{Options, Unsupported},
    };
    let file = litchi_ops::create(FileFormat::Ods).must();
    let opts = Options::new().unsupported(Unsupported::Warn);
    let mut item = BatchItem::new("add");
    item.parent = Some("/Sheet1".into());
    item.kind = Some("chart".into());
    for (key, value) in [
        ("CHartType", "column3d"),
        ("DataLabels", "true"),
        ("NotAKey", "1"),
        ("loGBaSe", "2"),
    ] {
        item.props = Some(Props::from_wire([
            ("title", "Kept"),
            ("data", "X:1,2"),
            (key, value),
        ]));
        let applied = file.apply_with(&item, &opts).must();
        assert_eq!(prop(applied.file(), ROOT, "title").as_deref(), Some("Kept"));
        assert_eq!(applied.value().warnings[0].property_wire(), Some(key));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let applied = file.batch_with([&item], &opts.mode(mode)).must();
            let ItemResult::Applied(result) = &applied.value()[0] else {
                panic!("failed to apply the remaining keys for {key}")
            };
            assert_eq!(result.warnings[0].code(), Code::UnsupportedProperty);
            assert_eq!(result.warnings[0].property_wire(), Some(key));
            assert_eq!(prop(applied.file(), ROOT, "title").as_deref(), Some("Kept"));
        }
    }
    item.props = Some(Props::from_wire([
        ("data", "X:1,2"),
        ("title", "Kept"),
        ("chartType", "nonsense"),
    ]));
    assert_eq!(
        file.apply_with(&item, &opts).err().unwrap().code(),
        Code::InvalidValue
    );
    assert_eq!(
        file.batch_with([&item], &opts).err().unwrap().code(),
        Code::InvalidValue
    );
    let batch = file
        .batch_with([&item], &opts.mode(BatchMode::BestEffort))
        .must();
    assert!(matches!(&batch.value()[0],ItemResult::Failed(e) if e.code()==Code::InvalidValue));
}

#[test]
fn calc_inline_chart_is_separate_from_the_worksheet() {
    let file = litchi_ops::open(format!(
        "{}/../../test-data/libreoffice-core/chart2/qa/extras/data/fods/stacked-column-chart.fods",
        env!("CARGO_MANIFEST_DIR")
    ))
    .must();
    let path = "/Summary/chart[1]";
    assert_eq!(file.query("chart").must().count(), 1);
    let after = file.set(path, props! {Key::wire("title")=>"Review"}).must();
    assert_eq!(prop(&after, path, "title").as_deref(), Some("Review"));
    assert_eq!(file.text().must(), after.text().must());
}

#[test]
fn chart_families_keep_calc_domains_and_series_roles() {
    let file = litchi_ops::create(FileFormat::Ods).must();
    for family in [
        "area",
        "line",
        "percentStackedBar",
        "stackedColumn",
        "pie",
        "doughnut",
        "scatter",
        "bubble",
        "radar",
        "stock",
        "combo",
    ] {
        let data = match family {
            "pie" => "X:1,2",
            "stock" => "High:7,8;Low:1,2;Close:4,5",
            _ => "East:3,4;West:5,6",
        };
        let added = file
            .add(
                "/Sheet1",
                NewNode::wire("chart")
                    .prop(Key::wire("chartType"), family)
                    .prop(Key::wire("data"), data)
                    .prop(Key::wire("categories"), "10,40"),
            )
            .must()
            .file;
        let xml = part(&added, "Object 1/content.xml");
        assert!(xml.contains("<chart:series "));
        match family {
            "scatter" | "bubble" => {
                assert!(xml.contains("<table:table-header-columns>"));
                assert!(xml.contains("office:value=\"40\""));
                assert_eq!(
                    xml.matches("<chart:domain ").count(),
                    if family == "bubble" { 4 } else { 2 }
                );
            },
            "stock" => assert!(xml.find(">Low<").unwrap() < xml.find(">High<").unwrap()),
            "doughnut" => assert_eq!(xml.matches("chart:class=\"chart:circle\"").count(), 2),
            "combo" => assert_eq!(xml.matches("chart:class=\"chart:line\"").count(), 1),
            _ => {},
        }
    }
}

#[test]
fn area_series_follow_the_paint_order_of_each_grouping() {
    for (kind, first) in [
        ("area", "C1"),
        ("areaStacked", "B1"),
        ("percentStackedArea", "C1"),
    ] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("dataRange"), "Sheet1!A1:C4")
            .prop(Key::wire("chartType"), kind);
        let file = chart_book().add("/Sheet1", chart).must().file;
        let xml = part(&file, "Object 1/content.xml");
        let series = xml
            .split("<chart:series ")
            .nth(1)
            .unwrap()
            .split('>')
            .next()
            .unwrap();
        let (range, style) = if first == "C1" {
            ("Sheet1.C2:Sheet1.C4", "s1")
        } else {
            ("Sheet1.B2:Sheet1.B4", "s0")
        };
        assert!(
            series.contains(&format!(r#"chart:label-cell-address="Sheet1.{first}""#))
                && series.contains(range)
                && series.contains(&format!(r#"chart:style-name="{style}""#)),
            "{kind}: {series}"
        );
    }
}
