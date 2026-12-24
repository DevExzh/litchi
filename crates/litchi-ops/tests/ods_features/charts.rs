//! Embedded chart properties, style sharing, undo and replay.
#[path = "charts/create.rs"]
mod create;
#[path = "charts/inputs.rs"]
mod inputs;
#[path = "charts/owners.rs"]
mod owners;

use super::{Code, File, FileFormat, Must, part, prop, props, reopen};
use litchi_ops::Key;
use std::io::{Cursor, Write};

fn chart_book() -> File {
    litchi_ops::open(format!(
        "{}/../../test-data/odf/charts/shared-axis.ods",
        env!("CARGO_MANIFEST_DIR")
    ))
    .must()
}

#[test]
fn chart_edits_are_local_reversible_and_replayable() {
    use litchi_ops::BatchMode;
    let file = chart_book();
    let path = "/sheet[1]/chart[1]";
    let y = "/Sheet1/chart[1]/axis[@role=value]";
    let x = "/Sheet1/chart[1]/axis[1]";
    assert_eq!(prop(&file, x, "role").as_deref(), Some("category"));
    assert_eq!(prop(&file, y, "role").as_deref(), Some("value"));
    assert_eq!(file.query("axis").must().count(), 2);
    assert_eq!(file.get(path).must().view().child_count().must(), Some(2));
    assert_eq!(file.get(y).must().view().child_count().must(), Some(0));
    let commit = file
        .edit(|tx| {
            tx.set(
                path,
                props! {
                    Key::wire("title")=>"Sales & <units>",Key::wire("title.bold")=>true,
                    Key::wire("title.font")=>"Liberation Sans",Key::wire("title.size")=>"16pt",
                    Key::wire("title.color")=>"#2266AA",Key::wire("legend")=>"right",
                    Key::wire("catTitle")=>"Region",Key::wire("axisTitle")=>"Units",
                    Key::wire("axisMin")=>1, Key::wire("axisMax")=>50, Key::wire("majorUnit")=>10,
                    Key::wire("minorUnit")=>2,Key::wire("gapwidth")=>120,Key::wire("overlap")=>-25,
                    Key::wire("minorGridlines")=>true,Key::wire("axisOrientation")=>"maxMin"
                },
            )?;
            tx.set(y, props! {Key::wire("visible")=>false})?;
            Ok(())
        })
        .must();
    let after = reopen(commit.file(), true);
    for (key, value) in [
        ("title", "Sales & <units>"),
        ("legend", "right"),
        ("title.font", "Liberation Sans"),
        ("title.bold", "true"),
        ("title.color", "#2266AA"),
        ("gapWidth", "120"),
        ("overlap", "-25"),
        ("catTitle", "Region"),
    ] {
        assert_eq!(prop(&after, path, key).as_deref(), Some(value), "{key}");
    }
    for (key, value) in [
        ("title", "Units"),
        ("visible", "false"),
        ("min", "1"),
        ("max", "50"),
        ("majorUnit", "10"),
        ("minorUnit", "2"),
        ("minorGridlines", "true"),
        ("axisOrientation", "maxMin"),
    ] {
        assert_eq!(prop(&after, y, key).as_deref(), Some(value), "{key}");
    }
    assert_eq!(prop(&after, x, "visible").as_deref(), Some("true"));
    assert_eq!(prop(&after, x, "min"), None);
    let cleared = after
        .set(
            y,
            props! {Key::wire("majorGridlines") => false, Key::wire("minorGridlines") => false},
        )
        .must();
    assert_eq!(
        prop(&cleared, y, "majorGridlines").as_deref(),
        Some("false")
    );
    assert_eq!(
        prop(&cleared, y, "minorGridlines").as_deref(),
        Some("false")
    );
    let old = file.to_bytes().must();
    let new = after.to_bytes().must();
    let same = litchi_odf_common::package::edit::raw_identical_members(&old, &new).unwrap();
    let archive = zip::ZipArchive::new(Cursor::new(&old)).unwrap();
    for name in archive
        .file_names()
        .map(Result::unwrap)
        .filter(|n| !n.ends_with('/') && n != "Sales/content.xml")
    {
        assert!(same.contains(name.as_ref()), "{name}");
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        old
    );
    let dump = after.dump().must();
    let replay = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(replay.text().must(), after.text().must());
}

#[test]
fn chart_rejects_lossy_properties() {
    let file = chart_book();
    let path = "/Sheet1/chart[1]";
    for (key, value) in [
        ("logBase", "2"),
        ("minorUnit", "3"),
        ("legend.overlay", "true"),
        ("gapWidth", "501"),
        ("title.color", "accent1"),
    ] {
        let err = file.set(path, props! {Key::wire(key)=>value}).unwrap_err();
        assert!(
            matches!(
                err.code(),
                Code::UnsupportedCapability | Code::InvalidValue | Code::UnsupportedProperty
            ),
            "{key}: {err}"
        );
    }
    let file = file
        .set(
            path,
            props! {Key::wire("logBase")=>10,Key::wire("legend")=>"left"},
        )
        .must();
    assert_eq!(prop(&file, path, "logBase").as_deref(), Some("10"));
    let file = file
        .set(
            path,
            props! {Key::wire("legend")=>"none",Key::wire("logBase")=>"linear"},
        )
        .must();
    assert_eq!(prop(&file, path, "legend").as_deref(), Some("none"));
    assert_eq!(prop(&file, path, "logBase"), None);
}

const ROOT: &str = "/Sheet1/chart[1]";
const Y: &str = "/Sheet1/chart[1]/axis[@role=value]";
const XML: &str = include_str!("../../../../test-data/odf/charts/formatted-title.xml");
const PART: &str = "Sales/content.xml";

fn with_part(xml: &str, signed: bool) -> File {
    with_member(PART, xml, signed)
}

fn with_member(name: &str, xml: &str, signed: bool) -> File {
    let mut input = zip::ZipArchive::new(Cursor::new(chart_book().to_bytes().must())).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let entry = input.by_index(i).unwrap();
        if entry.name().unwrap() == name {
            output
                .start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            output.write_all(xml.as_bytes()).unwrap();
        } else {
            output.raw_copy_file(entry).unwrap();
        }
    }
    if signed {
        output
            .start_file(
                "META-INF/documentsignatures.xml",
                zip::write::SimpleFileOptions::default(),
            )
            .unwrap();
        output.write_all(b"<signatures/>").unwrap();
    }
    litchi_ops::open_bytes(output.finish().unwrap().into_inner()).must()
}

#[test]
fn title_properties_resolve_the_span_over_the_chart_and_isolate_shared_styles() {
    let f = with_part(XML, false);
    for (k, v) in [
        ("title.size", "14pt"),
        ("title.font", "Calibri"),
        ("title.color", "#595959"),
        ("title.bold", "false"),
    ] {
        let value = f
            .get(ROOT)
            .must()
            .view()
            .format()
            .must()
            .find(|p| p.key() == k)
            .unwrap()
            .to_string();
        assert_eq!(value, v, "{k}");
    }
    let f = f
        .set(
            ROOT,
            props! {
                Key::wire("title.size") => "30pt",
                Key::wire("title.color") => "#FF0000",
                Key::wire("title.font") => "Liberation Serif",
                Key::wire("title.bold") => true,
            },
        )
        .must();
    let xml = part(&f, PART);
    let name = xml
        .split_once("<text:span text:style-name=\"")
        .unwrap()
        .1
        .split('"')
        .next()
        .unwrap();
    let style = xml
        .split_once(&format!("style:name=\"{name}\""))
        .unwrap()
        .1
        .split("</style:style>")
        .next()
        .unwrap();
    for attr in [
        "fo:font-size=\"30pt\"",
        "fo:color=\"#FF0000\"",
        "fo:font-family=\"Liberation Serif\"",
        "fo:font-weight=\"bold\"",
    ] {
        assert!(style.contains(attr), "{style}");
    }
    assert!(xml.contains("<text:span text:style-name=\"T1\">Region</text:span>"));
    assert!(xml.contains("fo:font-family=\"Calibri\""));
    assert_eq!(prop(&f, ROOT, "title.color").as_deref(), Some("#FF0000"));
}

#[test]
fn same_style_runs_keep_their_boundaries_and_reuse_the_new_style() {
    let text = XML.replace(
        ">Sales</text:span>",
        ">North</text:span><text:span text:style-name=\"T1\">South</text:span>",
    );
    let file = with_part(&text, false);
    let xml = part(&file, PART);
    let count = xml.matches("<style:style ").count();
    let file = file
        .set(ROOT, props! {Key::wire("title.bold") => true})
        .must()
        .set(ROOT, props! {Key::wire("title.color") => "#112233"})
        .must();
    let xml = part(&file, PART);
    assert_eq!(xml.matches("<style:style ").count(), count + 1);
    assert_eq!(xml.matches("text:style-name=\"T1\"").count(), 1);
    assert!(xml.contains(">North</text:span>"));
    assert!(xml.contains(">South</text:span>"));
    assert_eq!(prop(&file, ROOT, "title").as_deref(), Some("NorthSouth"));
}

#[test]
fn text_edits_keep_the_first_run_of_chart_and_axis_titles() {
    let xml = XML.replace(
        ">Sales</text:span>",
        ">First</text:span><text:span text:style-name=\"T2\">Second</text:span>",
    );
    let f = with_part(&xml, false)
        .set(
            ROOT,
            props! {
                Key::wire("title") => "Total",
                Key::wire("axisTitle") => "Units",
                Key::wire("catTitle") => "Place",
            },
        )
        .must();
    let xml = part(&f, PART);
    for (style, text) in [("T1", "Total"), ("T1", "Place"), ("T2", "Units")] {
        assert!(xml.contains(&format!(
            "<text:span text:style-name=\"{style}\"><![CDATA[{text}]]></text:span>"
        )));
    }
    assert_eq!(prop(&f, ROOT, "title").as_deref(), Some("Total"));
    let f = f.set(Y, props! {Key::wire("title")=>"Count"}).must();
    assert!(part(&f, PART).contains("text:style-name=\"T2\"><![CDATA[Count]]>"));
}

#[test]
fn alternating_edits_stop_adding_styles_after_separation() {
    let mut f = chart_book();
    let initial = part(&f, PART).matches("<style:style ").count();
    for i in 1..=6 {
        f = f
            .set(
                ROOT,
                props! {Key::wire("title.bold")=> i%2==1,Key::wire("axisMin")=>i},
            )
            .must();
        assert_eq!(part(&f, PART).matches("<style:style ").count(), initial + 1);
    }
}

#[test]
fn reported_values_are_dropped_before_any_assignment() {
    let f = with_part(XML, false);
    let bytes = f.to_bytes().must();
    for path in [ROOT, Y] {
        let mut pairs: Vec<_> = f
            .get(path)
            .must()
            .view()
            .format()
            .must()
            .filter(|p| p.key() != "role")
            .map(|p| (p.key(), p.to_string()))
            .collect();
        let real = if path == ROOT { "gapWidth" } else { "max" };
        let expected = f
            .set(path, props! {Key::wire(real)=>50})
            .must()
            .to_bytes()
            .must();
        for first in [true, false] {
            let set = |pairs: Vec<_>| {
                f.set(path, litchi_ops::Props::from_wire(pairs))
                    .must()
                    .to_bytes()
                    .must()
            };
            assert!(
                set(pairs.clone()) == bytes,
                "{path} rewrote identical values"
            );
            let mut mixed = pairs.clone();
            mixed.insert(
                if first { 0 } else { mixed.len() },
                (real, "50".to_string()),
            );
            assert!(
                set(mixed) == expected,
                "{path} also changed unrelated fields"
            );
            pairs.reverse();
        }
    }
}

#[test]
fn major_unit_preserves_the_minor_interval_or_refuses() {
    let f = chart_book()
        .set(
            ROOT,
            props! {Key::wire("majorUnit")=>10,Key::wire("minorUnit")=>2},
        )
        .must();
    let updated = f.set(Y, props! {Key::wire("majorUnit")=>50}).must();
    assert_eq!(prop(&updated, ROOT, "minorUnit").as_deref(), Some("2"));
    for pairs in [
        [("majorUnit", 50), ("minorUnit", 2)],
        [("minorUnit", 2), ("majorUnit", 50)],
    ] {
        let same = f.set(ROOT, litchi_ops::Props::from_wire(pairs)).must();
        assert!(same.to_bytes().must() == updated.to_bytes().must());
    }
    let err = f
        .set(ROOT, props! {Key::wire("majorUnit")=>11})
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("majorUnit"));
    assert!(err.to_string().contains("minorUnit"));
}

#[test]
fn refusals_explain_the_property() {
    for (xml, k, reason) in [
        (XML.to_owned(), "minorUnit", "majorUnit"),
        (XML.replace("chart:bar", "chart:line"), "gapWidth", "bar"),
        (
            XML.replace(
                "Sales</text:span>",
                "Sales</text:span></text:p><text:p>More",
            ),
            "title",
            "paragraph",
        ),
    ] {
        let err = with_part(&xml, false)
            .set(ROOT, props! {Key::wire(k)=>"3"})
            .unwrap_err();
        assert_eq!(err.property_wire(), Some(k));
        assert!(err.to_string().contains(reason), "{err}");
    }
    let err = chart_book()
        .set("/Sheet1/chart[1]/axis[1]", props! {Key::wire("min") => 3})
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("min"));
    assert!(err.to_string().contains("category"));
    let err = with_part(XML, false)
        .set(
            ROOT,
            props! {Key::wire("title")=>"",Key::wire("title.bold")=>true},
        )
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("title.bold"));
    assert!(err.to_string().contains("title"));
}

#[test]
fn signed_package_refusal_mentions_the_signature() {
    let err = with_part(XML, true)
        .set(ROOT, props! {Key::wire("title")=>"New"})
        .unwrap_err();
    assert!(err.to_string().contains("sign"), "{err}");
}

#[test]
fn query_propagates_a_malformed_chart() {
    let file = with_part("<bad", false);
    assert_eq!(file.get(ROOT).unwrap_err().code(), Code::CorruptFile);
    let err = file.query("chart").and_then(|m| m.first()).unwrap_err();
    assert_eq!(err.code(), Code::CorruptFile);
}

#[test]
fn changing_one_title_splices_only_its_run_text() {
    let xml = XML
        .replacen("<text:p>", r#"<text:p xml:id="sales">"#, 1)
        .replacen(r#"text:style-name="T1""#, "text:style-name='T1'", 1);
    let file = with_part(&xml, false);
    let after = file
        .set(ROOT, props! { Key::wire("title") => "Profit & loss" })
        .must();
    assert_eq!(
        part(&after, PART),
        xml.replace(">Sales<", "><![CDATA[Profit & loss]]><")
    );
}

#[test]
fn different_run_styles_need_replacement_text_for_a_uniform_change() {
    let xml = XML.replace(
        ">Sales</text:span>",
        r#">East</text:span><text:span text:style-name="T2">West</text:span>"#,
    );
    let file = with_part(&xml, false);
    let err = file
        .set(ROOT, props! { Key::wire("title.bold") => true })
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("title.bold"));
    let after = file
        .set(
            ROOT,
            props! { Key::wire("title.bold") => true, Key::wire("title") => "Sales" },
        )
        .must();
    assert_eq!(prop(&after, ROOT, "title.font").as_deref(), Some("Calibri"));
    assert_eq!(prop(&after, ROOT, "title.bold").as_deref(), Some("true"));
}

#[test]
fn broad_queries_skip_chart_parts_but_explicit_axes_report_errors() {
    let file = with_part("<bad", false);
    for selector in [
        "*",
        "/Sheet1/*",
        "sheet *",
        "sheet > *",
        "[name=Sheet1]",
        ":contains(Sales)",
    ] {
        for item in file.query(selector).must() {
            item.must();
        }
    }
    for selector in ["chart", "axis", "sheet chart", "chart > axis"] {
        let err = file.query(selector).and_then(|m| m.first()).unwrap_err();
        assert_eq!(err.code(), Code::CorruptFile, "{selector}");
    }
}

#[test]
fn chart_dump_warning_does_not_need_a_readable_chart() {
    for xml in [XML, "<bad"] {
        let dump = with_part(xml, false).dump().must();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("charts on /sheet[1]"))
                .count(),
            1
        );
    }
}

#[test]
fn visibility_applies_to_both_axes_even_when_one_already_matches() {
    let x = "/Sheet1/chart[1]/axis[1]";
    for hidden in [x, Y] {
        let file = chart_book()
            .set(hidden, props! {Key::wire("visible") => false})
            .must();
        assert_eq!(prop(&file, ROOT, "axisVisible"), None);
        for flag in [true, false] {
            let updated = file
                .set(ROOT, props! {Key::wire("axisVisible")=>flag})
                .must();
            for path in [x, Y] {
                assert_eq!(prop(&updated, path, "visible"), Some(flag.to_string()));
            }
            let same = updated
                .set(ROOT, props! {Key::wire("axisVisible")=>flag})
                .must();
            assert!(same.to_bytes().must() == updated.to_bytes().must());
        }
    }
}

fn title_size(file: &File) -> String {
    file.get(ROOT)
        .must()
        .view()
        .format()
        .must()
        .find(|p| p.key() == "title.size")
        .unwrap()
        .to_string()
}

#[test]
fn first_plain_run_controls_formatting_before_and_after_replacement() {
    let xml = XML.replacen("<text:p>", "<text:p>plain ", 1);
    let file = with_part(&xml, false);
    assert_eq!(title_size(&file), "13pt");
    assert_eq!(prop(&file, ROOT, "title.font"), None);
    let renamed = file.set(ROOT, props! {Key::wire("title")=>"New"}).must();
    assert_eq!(title_size(&renamed), "13pt");
    for size in ["14pt", "30pt"] {
        let updated = file
            .set(
                ROOT,
                props! {Key::wire("title.size")=>size, Key::wire("title")=>"New"},
            )
            .must();
        assert_eq!(title_size(&updated), size);
        assert_eq!(prop(&updated, ROOT, "title").as_deref(), Some("New"));
    }
    let trailing = with_part(
        &XML.replacen("</text:span>", "</text:span> plain", 1),
        false,
    );
    assert_eq!(title_size(&trailing), "14pt");
}

#[test]
fn mixed_runs_refuse_formatting_even_for_the_first_runs_value() {
    let xml = XML.replacen(
        "</text:span>",
        r#"</text:span><text:span text:style-name="T2">more</text:span>"#,
        1,
    );
    let file = with_part(&xml, false);
    for size in ["14pt", "9pt", "20pt"] {
        let err = file
            .set(ROOT, props! {Key::wire("title.size")=>size})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert_eq!(err.property_wire(), Some("title.size"));
    }
}

#[test]
fn removing_and_restoring_formatted_titles_does_not_accumulate_styles() {
    let mut f = with_part(XML, false);
    let initial = part(&f, PART).matches("<style:style ").count();
    for _ in 0..5 {
        f = f.set(ROOT, props! {Key::wire("title")=>""}).must();
        let xml = part(&f, PART);
        assert_eq!(xml.matches("<style:style ").count(), initial);
        assert!(xml.contains(r#"style:name="T1""#));
        f = f
            .set(
                ROOT,
                props! {Key::wire("title")=>"Back", Key::wire("title.bold")=>true},
            )
            .must();
        assert_eq!(prop(&f, ROOT, "title.bold").as_deref(), Some("true"));
    }
}

#[test]
fn fractional_intervals_round_trip_the_decimal_value() {
    let f = chart_book()
        .set(
            ROOT,
            props! {Key::wire("majorUnit")=>0.3,Key::wire("minorUnit")=>0.1},
        )
        .must();
    assert_eq!(prop(&f, Y, "minorUnit").as_deref(), Some("0.1"));
    let same = f.set(Y, props! {Key::wire("minorUnit")=>0.1}).must();
    assert!(same.to_bytes().must() == f.to_bytes().must());
}

fn scripted_title(text: &str) -> File {
    let xml=XML.replacen("Sales",text,1).replace(r#"fo:font-size="14pt""#,r#"fo:font-size="14pt" style:font-size-asian="8pt" style:font-size-complex="10pt" style:font-weight-asian="bold" style:font-family-asian="IPAGothic" style:font-family-complex="Tahoma""#);
    with_part(&xml, false)
}

#[test]
fn visible_script_selects_the_title_properties() {
    for (text, size, name, bold) in [
        ("Sales", "14pt", "Calibri", "false"),
        ("日本語タイトル", "8pt", "IPAGothic", "true"),
        ("売上", "8pt", "IPAGothic", "true"),
        ("한국어", "8pt", "IPAGothic", "true"),
        ("العربية", "10pt", "Tahoma", "false"),
        ("עברית", "10pt", "Tahoma", "false"),
    ] {
        let file = scripted_title(text);
        assert_eq!(title_size(&file), size, "{text}");
        assert_eq!(prop(&file, ROOT, "title.font").as_deref(), Some(name));
        assert_eq!(prop(&file, ROOT, "title.bold").as_deref(), Some(bold));
    }
}

#[test]
fn title_writes_cover_all_scripts_in_a_single_style() {
    let file = scripted_title("Sales");
    let edited = file
        .set(
            ROOT,
            props! {
                Key::wire("title") => "日本語タイトル",
                Key::wire("title.size") => "30pt",
                Key::wire("title.bold") => true,
                Key::wire("title.font") => "IPAMincho"
            },
        )
        .must();
    let xml = part(&edited, PART);
    let style = xml
        .rsplit("<style:style ")
        .next()
        .unwrap()
        .split("</style:style>")
        .next()
        .unwrap();
    for (key, value) in [
        ("size", "30pt"),
        ("family", "IPAMincho"),
        ("weight", "bold"),
    ] {
        for (prefix, suffix) in [("fo", ""), ("style", "-asian"), ("style", "-complex")] {
            assert!(
                style.contains(&format!(r#"{prefix}:font-{key}{suffix}="{value}""#)),
                "{style}"
            );
        }
    }
    assert_eq!(title_size(&edited), "30pt");
    let same_size = file
        .set(
            ROOT,
            props! {Key::wire("title.size")=>"14pt",Key::wire("title")=>"日本語"},
        )
        .must();
    assert_eq!(title_size(&same_size), "14pt");
}

#[test]
fn title_replacement_keeps_equal_font_keys_in_the_same_script_a_noop() {
    let file = with_part(XML, false);
    let text_only = file.set(ROOT, props! {Key::wire("title")=>"Other"}).must();
    let mixed = file
        .set(
            ROOT,
            props! {
                Key::wire("title.color")=>"#595959",
                Key::wire("title.font")=>"Calibri",
                Key::wire("title.size")=>"14pt",
                Key::wire("title")=>"Other"
            },
        )
        .must();
    assert!(mixed.to_bytes().must() == text_only.to_bytes().must());
}

#[test]
fn damaged_object_links_do_not_hide_the_charts_of_their_sheet() {
    let content = part(&chart_book(), "content.xml");
    let objects = [
        "../../outside",
        "https://example.invalid/a",
        "Missing",
        "%zz",
    ]
    .map(|href| format!(r#"<draw:frame><draw:object xlink:href="{href}"/></draw:frame>"#))
    .concat();
    let content = content
        .replacen("<table:shapes>", &format!("<table:shapes>{objects}"), 1)
        .replacen(
            "</office:spreadsheet>",
            &format!(
                r#"<table:table table:name="Other"><table:shapes>{objects}</table:shapes><table:table-row><table:table-cell/></table:table-row></table:table></office:spreadsheet>"#
            ),
            1,
        );
    let file = with_member("content.xml", &content, false);
    assert_eq!(file.query("chart").must().count(), 1);
    assert_eq!(
        prop(&file, ROOT, "catTitle"),
        prop(&chart_book(), ROOT, "catTitle")
    );
    let dump = file.dump().must();
    let charts: Vec<_> = dump
        .warnings()
        .iter()
        .filter(|w| w.message().contains("skipped charts"))
        .map(|w| w.message())
        .collect();
    assert_eq!(charts, ["dump skipped charts on /sheet[1]"]);
}

#[test]
fn deleting_an_axis_title_keeps_a_conditional_style_target() {
    let xml = XML
        .replacen(
            "</style:style>",
            r#"<style:map style:condition="value()&gt;0" style:apply-style-name="axisTitle"/></style:style><style:style style:name="axisTitle" style:family="chart"/>"#,
            1,
        )
        .replace(
            r#"<chart:title chart:style-name="ch1"><text:p><text:span text:style-name="T2">"#,
            r#"<chart:title chart:style-name="axisTitle"><text:p><text:span text:style-name="T2">"#,
        );
    let file = with_part(&xml, false);
    let xml = part(&file.set(Y, props! {Key::wire("title")=>""}).must(), PART);
    assert!(!xml.contains("Amount"));
    assert!(xml.contains(r#"style:name="axisTitle""#));
    assert!(!xml.contains(r#"style:name="T2""#));
}

#[test]
fn the_reported_value_still_applies_to_the_other_scripts_of_a_title() {
    for title in ["Sales 日本", "Sales العربية", "日本 Sales", "العربية 日本"] {
        let file = scripted_title(title);
        let size = title_size(&file);
        let bold = prop(&file, ROOT, "title.bold").unwrap();
        let next = file
            .set(
                ROOT,
                props! {Key::wire("title.size")=>size.clone(), Key::wire("title.bold")=>bold.clone()},
            )
            .must();
        let xml = part(&next, PART);
        let style = xml.rsplit("<style:style ").next().unwrap();
        for attr in [
            "fo:font-size",
            "style:font-size-asian",
            "style:font-size-complex",
        ] {
            assert!(style.contains(&format!(r#"{attr}="{size}""#)), "{title}");
        }
        let same = next
            .set(
                ROOT,
                props! {Key::wire("title.size")=>size, Key::wire("title.bold")=>bold},
            )
            .must();
        assert!(next.to_bytes().must() == same.to_bytes().must());
    }
    // Replacement text decides which scripts count.
    let edited = scripted_title("Sales")
        .set(
            ROOT,
            props! {Key::wire("title.size")=>"14pt", Key::wire("title")=>"Sales 日本"},
        )
        .must();
    assert!(part(&edited, PART).contains(r#"style:font-size-asian="14pt""#));
}
