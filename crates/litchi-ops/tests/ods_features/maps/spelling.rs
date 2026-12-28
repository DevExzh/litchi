//! Lexical preservation across equivalent producer layouts.
use super::{
    File, Key, MAP, Must, input, mapped, namespaces::raw_parts, part, prop, props, reopen, xml,
};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};

fn source(styles: &str, rows: &str) -> File {
    let file = input("", "", "", "", "");
    let text = xml(&file)
        .replace(
            "</office:automatic-styles>",
            &format!("{styles}</office:automatic-styles>"),
        )
        .replacen("</table:table>", &format!("{rows}</table:table>"), 1);
    raw_parts(&text, &part(&file, "styles.xml"))
}

fn apply(file: &File, item: &BatchItem<'_>, mode: Option<BatchMode>) -> File {
    if let Some(mode) = mode {
        let result = file.batch([item], mode).must();
        assert!(
            matches!(&result.value()[0],ItemResult::Applied(ok) if ok.changed && ok.warnings.is_empty())
        );
        reopen(result.file(), false)
    } else {
        let result = file.apply(item).must();
        assert!(result.value().changed && result.value().warnings.is_empty());
        reopen(result.file(), false)
    }
}

fn commands() -> [BatchItem<'static>; 4] {
    let mut add = BatchItem::new("add");
    add.parent = Some("/S".into());
    add.kind = Some("cellIs".into());
    add.props = Some(
        Props::from_props(
            props! {Key::wire("ref")=>"A1",Key::wire("value")=>"1",Key::wire("fill")=>"#FF0000"},
        )
        .must(),
    );
    let mut change = BatchItem::new("set");
    change.path = Some("/S/cf[1]".into());
    change.props = Some(Props::from_props(props! {Key::wire("value")=>"8"}).must());
    let mut moved = change.clone();
    moved.props = Some(Props::from_props(props! {Key::wire("ref")=>"C1"}).must());
    let mut remove = BatchItem::new("remove");
    remove.path = change.path.clone();
    [add, change, moved, remove]
}

const MODES: [Option<BatchMode>; 3] = [None, Some(BatchMode::Atomic), Some(BatchMode::BestEffort)];

#[test]
fn rule_splices_leave_cell_payloads_and_neighbours_byte_identical() {
    let items = commands();
    for (entity, decoded) in [("&#10;", "\n"), ("&#9;", "\t"), ("&#xD;", "\r")] {
        let other = format!(
            r#"<table:table-cell office:value-type = "string" office:string-value="X{entity}Y" />"#
        );
        let row = format!(
            r#"<table:table-row>
  <table:table-cell office:value-type = 'float' office:value="5" table:formula="of:=2+3" />
  {other}
  <table:table-cell office:value-type="string" office:string-value="A{entity}B"/>
</table:table-row>"#
        );
        for mode in MODES {
            let mut f = source("", &row);
            let initial = xml(&f);
            for (step, item) in items.iter().enumerate() {
                f = apply(&f, item, mode);
                let text = xml(&f);
                assert_eq!(prop(&f, "/S/B1", "value"), Some(format!("X{decoded}Y")));
                assert_eq!(prop(&f, "/S/C1", "value"), Some(format!("A{decoded}B")));
                assert!(text.contains(&other));
                assert_eq!(prop(&f, "/S/A1", "formula").as_deref(), Some("of:=2+3"));
                assert_eq!(f.query("cf").must().count(), usize::from(step < 3));
            }
            assert_eq!(xml(&f), initial);
            let mapped_row = row.replacen(
                "<table:table-cell ",
                r#"<table:table-cell table:style-name="ce" "#,
                1,
            );
            let only = source(&mapped("ce", MAP), &mapped_row);
            let removed = apply(&only, &items[3], mode);
            assert!(xml(&removed).contains(&other));
            assert_eq!(
                prop(&removed, "/S/B1", "value"),
                Some(format!("X{decoded}Y"))
            );
            assert_eq!(removed.query("cf").must().count(), 0);
        }
    }
}

#[test]
fn copied_properties_keep_character_references_and_paired_children() {
    let row = r#"<table:table-row><table:table-cell table:style-name="Orig" office:value-type="float" office:value="5"/></table:table-row>"#;
    let [add, _, _, remove] = commands();
    for close in [
        "> </style:text-properties>",
        ">\n  </style:text-properties >",
        "/>",
    ] {
        let child = format!(
            r#"<style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-family = "X&#10;&#9;&#xD;Y" fo:font-weight="bold"{close}"#
        );
        let f = source(&mapped("Orig", &child), row);
        let added = apply(&f, &add, None);
        assert_eq!(xml(&added).matches(&child).count(), 2);
        let removed = apply(&added, &remove, None);
        assert_eq!(xml(&removed), xml(&f));
    }
}

#[test]
fn restoring_a_style_uses_the_meaning_of_its_property_events() {
    let row = r#"<table:table-row><table:table-cell table:style-name="Orig" office:value-type="float" office:value="5"/></table:table-row>"#;
    let simple = r#"<style:text-properties style:name="ABC" style:font-name="test"/>"#;
    let expanded = r#"
        <!-- keep --><?editor keep?>
        <style:text-properties style:font-name='test' style:name="A&#66;C" > </style:text-properties >
    "#;
    let original = mapped("Orig", expanded);
    let derived = mapped("LitchiMap1_Orig", &format!("{simple}{MAP}"));
    let f = source(
        &format!("{original}{derived}"),
        &row.replace("Orig", "LitchiMap1_Orig"),
    );
    let removed = apply(&f, &commands()[3], None);
    assert_eq!(xml(&removed), xml(&source(&original, row)));
}
#[test]
fn equivalent_producer_spellings_preserve_every_byte_outside_rule_edits() {
    let items = commands();
    let seed = input("", "", "", "", "");
    let common = part(&seed, "styles.xml");
    for (i, gap) in ["", "\n  ", "\n <!-- keep -->\n ", "\n <?mark keep?>\n "]
        .iter()
        .enumerate()
    {
        for (j, close) in [
            "/>",
            " />",
            "> </style:text-properties>",
            ">\n  </style:text-properties >",
        ]
        .iter()
        .enumerate()
        {
            for (k, sep) in ["=", " = "].iter().enumerate() {
                let reference = ["&#10;", "&#9;", "&#xD;"][(i + j + k) % 3];
                let mut attrs = [
                    format!("fo:font-style{sep}'italic'"),
                    format!("fo:font-family{sep}\"X{reference}Y\""),
                ];
                attrs.rotate_left((i + k) % 2);
                let child = format!("<style:text-properties {}{close}", attrs.join(" "));
                let style = format!(
                    r#"<style:style xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" style:name{sep}'Orig' style:family="table-cell" >{gap}{child}{gap}</style:style >"#
                );
                let cell = format!(
                    r#"<table:table-cell office:value-type="float" office:value="5" table:style-name{sep}'Orig' />"#
                );
                let row = format!(
                    r#"<table:table-row >{gap}{cell}{gap}<table:table-cell office:value-type{sep}"string" office:string-value="X{reference}Y"/>{gap}{cell}{gap}</table:table-row >"#
                );
                let start = xml(&source(&style, &row));
                for mode in MODES {
                    let mut f = raw_parts(&start, &common);
                    for (step, item) in items.iter().enumerate() {
                        f = apply(&f, item, mode);
                        let mut text = xml(&f);
                        if step == 3 {
                            assert_eq!(f.query("cf").must().count(), 0);
                            assert_eq!(text, start);
                            continue;
                        }
                        let target = if step == 2 { "C1" } else { "A1" };
                        let other = if step == 2 { "A1" } else { "C1" };
                        let path = format!("/S/{target}");
                        let name = f
                            .get(path.as_str())
                            .must()
                            .view()
                            .style()
                            .must()
                            .unwrap()
                            .to_string();
                        let ordinary = format!("/S/{other}");
                        assert_eq!(
                            f.get(ordinary.as_str())
                                .must()
                                .view()
                                .style()
                                .must()
                                .as_deref(),
                            Some("Orig")
                        );
                        assert_eq!(f.query("cf").must().count(), 1);
                        assert_eq!(prop(&f, "/S/cf[1]", "ref").as_deref(), Some(target));
                        let value = if step == 0 { "1" } else { "8" };
                        assert_eq!(prop(&f, "/S/cf[1]", "value").as_deref(), Some(value));
                        assert_eq!(text.matches(&format!("&gt;{value}")).count(), 2);
                        let map = text.find("<style:map ").unwrap();
                        let end = map + text[map..].find("/>").unwrap() + 2;
                        text.replace_range(map..end, "");
                        let copy = style.replace("'Orig'", &format!("'{name}'"));
                        assert!(text.contains(&copy));
                        text = text.replacen(&copy, "", 1);
                        let cat = text.find("<calcext:conditional-formats").unwrap();
                        let end = text.find("</calcext:conditional-formats>").unwrap()
                            + "</calcext:conditional-formats>".len();
                        text.replace_range(cat..end, "");
                        assert_eq!(text.replace(&format!("'{name}'"), "'Orig'"), start);
                    }
                }
            }
        }
    }
}

#[test]
fn removing_a_map_keeps_the_exact_default_reference() {
    let seed = source(
        &mapped("ce1", MAP),
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="5"/></table:table-row>"#,
    );
    for owner in ["<table:table-row", "<table:table-column"] {
        let text = xml(&seed).replacen(
            owner,
            &format!("{owner} table:default-cell-style-name = 'ce&#49;'"),
            1,
        );
        let f = raw_parts(&text, &part(&seed, "styles.xml"));
        let removed = apply(&f, &commands()[3], None);
        assert_eq!(xml(&removed), text.replace(MAP, ""));
    }
}

#[test]
fn a_style_name_is_not_a_value_in_the_publication_check() {
    let f = source(
        &mapped("LitchiMap1_value", MAP),
        r#"<table:table-row><table:table-cell table:style-name="LitchiMap1_value"/></table:table-row>"#,
    );
    let removed = apply(&f, &commands()[3], None);
    assert_eq!(removed.query("cf").must().count(), 0);
    assert_eq!(prop(&removed, "/S/A1", "value"), None);
}

#[test]
fn deleting_a_sheet_respects_the_other_view_of_a_shared_automatic_style() {
    let rule = MAP
        .replace(r#" style:base-cell-address="S.A1""#, "")
        .replace("of:", "");
    let styles = mapped("ce", &rule);
    let file = source(
        &styles,
        r#"<table:table-row><table:table-cell table:style-name="ce"/></table:table-row>"#,
    );
    let other = styles
        .replace("style:map ", "style:map  ")
        .replace("&gt;1", "&#62;1")
        .replace("/>", "></style:map>");
    let common = part(&file,"styles.xml").replace("</office:document-styles>", &format!("<office:automatic-styles>\n{other}\n</office:automatic-styles></office:document-styles>"));
    let shared = raw_parts(&xml(&file), &common);
    assert!(xml(&shared.remove("/S").must()).contains(&styles));
    assert!(!xml(&file.remove("/S").must()).contains(&rule));
}

#[test]
fn generated_references_protect_shared_styles_in_both_parts() {
    let [add, mut change, _, remove] = commands();
    change.props = Some(Props::from_props(props! {Key::wire("fill")=>"#0000FF"}).must());
    let seed = apply(
        &source(
            "",
            r#"<table:table-row><table:table-cell/><table:table-cell office:value-type="float" office:value="5"/></table:table-row>"#,
        ),
        &add,
        None,
    );
    let common = part(&seed, "styles.xml");
    let content = xml(&seed);
    for quote in ['\'', '"'] {
        for sep in ["=", " = ", "\t=\n"] {
            for name in ["Litchi_CF_1", "Litchi_CF_&#49;", "&#x4c;itchi_CF_1"] {
                let value = format!("{sep}{quote}{name}{quote}");
                let parent = format!(
                    r#"<style:style style:name="Child" style:family="table-cell" style:parent-style-name{value}/>"#
                );
                let map = mapped(
                    "other",
                    &MAP.replace(r#"="Good""#, &value).replace("of:", ""),
                );
                let second = super::EXT
                    .replace(r#"="Good""#, &value)
                    .replace("S.A", "Other.A");
                for (place,(before,after)) in [
                    (" office:value-type=",format!(" table:style-name{value} office:value-type=")),
                    ("<table:table-row>",format!("<table:table-row table:default-cell-style-name{value}>")),
                    ("<table:table-column ",format!("<table:table-column table:default-cell-style-name{value} ")),
                    ("<table:table-row/>",format!("<table:table-row><table:table-cell table:style-name{value}/></table:table-row>")),
                    ("</office:automatic-styles>",format!("{parent}</office:automatic-styles>")),
                    ("</office:automatic-styles>",format!("{map}</office:automatic-styles>")),
                    ("<table:table-row/>",format!("<table:table-row/>{second}")),
                    ("</office:styles>",format!("{parent}</office:styles>")),
                    ("</office:styles>",format!("{map}</office:styles>")),
                    ("<table:table-row/>",format!(r#"<table:table-row/><calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Other.A1:Other.A3"><calcext:date-is calcext:style{value} calcext:date="today"/></calcext:conditional-format></calcext:conditional-formats>"#)),
                ].into_iter().enumerate(){
                    let f=raw_parts(&content.replacen(before,&after,1),&common.replacen(before,&after,1));
                    for item in [&remove,&change] {
                        let out=apply(&f,item,MODES[place%3]);
                        assert!(part(&out,"styles.xml").contains(r#"style:name="Litchi_CF_1""#),"{place} {value}");
                        if place==0{assert_eq!(prop(&out,"/S/B1","fill").as_deref(),Some("#FF0000"));}
                        if place==6{assert_eq!(prop(&out,"/Other/cf[1]","fill").as_deref(),Some("#FF0000"));}
                    }
                }
            }
        }
    }
}

#[test]
fn generated_references_reserve_derived_names_outside_the_grid() {
    let [add, _, _, remove] = commands();
    let seed = apply(
        &source(
            "",
            r#"<table:table-row><table:table-cell/></table:table-row>"#,
        ),
        &add,
        None,
    );
    for number in ["1", "&#49;"] {
        for (part_name, end) in [
            ("content.xml", "</office:automatic-styles>"),
            ("styles.xml", "</office:styles>"),
        ] {
            let user = format!(
                r#"<style:style style:name="Child" style:family="table-cell" style:parent-style-name = 'LitchiMap{number}'/>"#
            );
            let build = |name| {
                if name == part_name {
                    part(&seed, name).replace(end, &format!("{user}{end}"))
                } else {
                    part(&seed, name)
                }
            };
            let f = raw_parts(&build("content.xml"), &build("styles.xml"));
            let removed = apply(&f, &remove, None);
            assert!(xml(&removed).contains(r#"style:name="LitchiMap1""#));
            assert!(part(&removed, "styles.xml").contains(r#"style:name="Litchi_CF_1""#));
            assert_eq!(removed.query("cf").must().count(), 0);
        }
    }
}

#[test]
fn generated_predicates_retain_source_characters_across_representations() {
    let [mut add, mut set, _, _] = commands();
    add.props = Some(
        Props::from_props(
            props! {Key::wire("ref")=>"C2",Key::wire("value")=>"4",Key::wire("fill")=>"#00AA11"},
        )
        .must(),
    );
    set.props = Some(Props::from_props(props! {Key::wire("fill")=>"#112233"}).must());
    for entity in [
        "&#10;", "&#9;", "&#xD;", "&#x0A;", "&#009;", "&#65;", "&amp;",
    ] {
        let payload = format!("[.B1]=&quot;X{entity}Y&quot;");
        let test = format!("is-true-formula({payload})");
        let rule = MAP.replace("cell-content()&gt;1", &test);
        let ext = super::EXT.replace("&gt;1", &format!("formula-is({payload})"));
        let row = format!(
            r#"<table:table-row><table:table-cell table:style-name="ce"/><table:table-cell office:value-type="string" office:string-value="X{entity}Y"/></table:table-row>"#
        );
        for catalog in ["", ext.as_str()] {
            let f = source(&mapped("ce", &rule), &format!("{row}{catalog}"));
            let expected = prop(&f, "/S/cf[1]", "formula").unwrap();
            for mode in MODES {
                for op in [&add, &set] {
                    let out = apply(&f, op, mode);
                    assert_eq!(prop(&out, "/S/cf[1]", "formula").unwrap(), expected);
                    assert_eq!(prop(&out, "/S/B1", "value"), prop(&f, "/S/B1", "value"));
                    let text = xml(&out);
                    assert!(text.contains(&format!("formula-is({payload})")), "{text}");
                    assert!(text.contains(&test), "{text}");
                }
            }
        }
    }
}

#[test]
fn generated_equal_conditions_keep_each_anchors_source_spelling() {
    let mut add = commands()[0].clone();
    add.props =
        Some(Props::from_props(props! {Key::wire("ref")=>"C2",Key::wire("value")=>"77"}).must());
    let row = r#"<table:table-row><table:table-cell table:style-name="first"/><table:table-cell table:style-name="second"/></table:table-row>"#;
    for (first, second) in [("&#10;", "&#xA;"), ("&#xD;", "&#13;"), ("&#9;", "&#x9;")] {
        let map = |name, cell, spelling| {
            mapped(
                name,
                &MAP.replace("S.A1", cell).replace(
                    "cell-content()&gt;1",
                    &format!("is-true-formula([.B1]=&quot;X{spelling}Y&quot;)"),
                ),
            )
        };
        let styles = map("first", "S.A1", first) + &map("second", "S.B1", second);
        let file = source(&styles, row);
        let out = apply(&file, &add, None);
        for spelling in [first, second] {
            assert_eq!(xml(&out).matches(&format!("X{spelling}Y")).count(), 2);
        }
    }
}

#[test]
fn generated_style_text_matches_across_xml_event_boundaries() {
    let [add, _, _, remove] = commands();
    let row = r#"<table:table-row><table:table-cell table:style-name="Orig"/></table:table-row>"#;
    let data = "iVBORw0KGgo=";
    let body = format!(
        "<style:table-cell-properties><style:background-image><office:binary-data>{data}</office:binary-data></style:background-image></style:table-cell-properties>"
    );
    let original = source(&mapped("Orig", &body), row);
    let added = apply(&original, &add, None);
    for value in [
        "&#105;VBORw0KGgo=",
        "<![CDATA[iVBORw0KGgo=]]>",
        "i<![CDATA[VB]]>O&#x52;w0KGgo=",
        "i<!-- keep -->V<?a b?>BORw0KGgo=",
        "zVBORw0KGgo=",
    ] {
        let same = !value.starts_with('z');
        let f = raw_parts(
            &xml(&added).replacen(data, value, 1),
            &part(&added, "styles.xml"),
        );
        let result = apply(&f, &remove, None);
        assert_eq!(
            result.get("/S/A1").must().view().style().must().as_deref() == Some("Orig"),
            same,
            "{value}"
        );
        let rule = MAP
            .replace(r#" style:base-cell-address="S.A1""#, "")
            .replace("of:", "");
        let shared = mapped("Orig", &format!("{body}{rule}"));
        let seed = source(&shared, row);
        let common = part(&seed, "styles.xml").replace(
            "</office:document-styles>",
            &format!(
                "<office:automatic-styles>{}</office:automatic-styles></office:document-styles>",
                shared.replace(data, value)
            ),
        );
        let mirrored = raw_parts(&xml(&seed), &common);
        assert_eq!(
            xml(&mirrored.remove("/S").must()).contains(&shared),
            same,
            "{value}"
        );
    }
}

#[test]
fn generated_named_styles_reuse_only_equal_family_parent_and_properties() {
    let [add, _, _, _] = commands();
    let file = source(
        "",
        r#"<table:table-row><table:table-cell/></table:table-row>"#,
    );
    let base = apply(&file, &add, None);
    let common = part(&base, "styles.xml");
    for (family, parent) in [
        ("table-cell", "Default"),
        ("paragraph", "Default"),
        ("table-cell", "Good"),
    ] {
        for (color, gap, close) in [
            ("#ff0000", "", "/>"),
            (
                "&#35;ff0000",
                "\n <!--note--> ",
                "></style:table-cell-properties>",
            ),
            ("#ff0000", "\n <?hint keep?>\n ", " />"),
        ] {
            let styles=common.replace(r#"style:family="table-cell" style:parent-style-name="Default""#,&format!(r#"style:family="{family}" style:parent-style-name="{parent}""#))
                .replace(r##"<style:table-cell-properties fo:background-color="#ff0000"/>"##,&format!(r#"{gap}<style:table-cell-properties fo:background-color="{color}"{close}{gap}"#));
            let input = raw_parts(&xml(&file), &styles);
            let out = apply(&input, &add, None);
            let reuse = family == "table-cell" && parent == "Default";
            assert_eq!(
                part(&out, "styles.xml") == styles,
                reuse,
                "{family} {parent} {color}"
            );
            assert_eq!(xml(&out).contains("Litchi_CF_2"), !reuse);
        }
    }
}

#[test]
fn generated_encoded_map_predicates_warn_on_dump() {
    for expression in [
        "cell&#45;content()&gt;1",
        "is-true-&#102;ormula([.B1]&gt;3)",
    ] {
        for quote in ["'", "\""] {
            let rule = MAP
                .replace("cell-content()&gt;1", expression)
                .replace('"', quote);
            let f = source(
                &mapped("ce", &rule),
                r#"<table:table-row><table:table-cell office:value-type="float" office:value="5" table:style-name="ce"/></table:table-row>"#,
            );
            assert_eq!(f.query("cf").must().count(), 1);
            assert!(
                f.dump()
                    .must()
                    .warnings()
                    .iter()
                    .any(|w| w.message().contains("conditional formatting"))
            );
        }
    }
}

#[test]
fn generated_spaced_merge_counts_charge_the_same_projection_budget() {
    for sep in ["=", " = ", "\t=\n"] {
        let rows = format!(
            r#"<table:table-row><table:table-cell table:number-columns-spanned{sep}"2" table:number-rows-spanned{sep}"1048576"/></table:table-row>"#
        );
        let f = source("", &rows);
        let mut add = commands()[0].clone();
        add.props = Some(
            Props::from_props(props! {Key::wire("ref")=>"C1:E1048576",Key::wire("value")=>"1"})
                .must(),
        );
        let out = f.apply(&add).must();
        assert_eq!(out.value().warnings.len(), 1);
        assert_eq!(out.file().query("cf").must().count(), 1);
        assert!(!xml(out.file()).contains("<style:map"));
    }
}

#[test]
fn generated_automatic_style_users_survive_explicit_removal_requests() {
    let seed = source(
        &mapped("ce1", ""),
        r#"<table:table-row><table:table-cell/></table:table-row>"#,
    );
    for sep in ["=", " = ", "\t=\n"] {
        for name in ["ce1", "ce&#49;"] {
            let attribute = format!("style:parent-style-name{sep}'{name}'");
            let user =
                mapped("Child", "").replace("style:family=", &format!("{attribute} style:family="));
            for target in [true, false] {
                let mut content = xml(&seed);
                let mut styles = part(&seed, "styles.xml");
                if target {
                    content = content.replace(
                        "</office:automatic-styles>",
                        &format!("{user}</office:automatic-styles>"),
                    );
                } else {
                    styles = styles.replace("</office:styles>", &format!("{user}</office:styles>"));
                }
                let f = raw_parts(&content, &styles);
                let package = litchi_ods::Package::from_bytes(&f.to_bytes().must()).unwrap();
                let mut edit = package.edit().unwrap();
                assert!(
                    edit.remove_automatic_styles(&["ce1".into()]).is_err(),
                    "{attribute} {target}"
                );
            }
        }
    }
}

#[test]
fn generated_default_style_users_on_other_sheets_survive_break_cleanup() {
    let seed = source(
        "",
        r#"<table:table-row><table:table-cell/></table:table-row><table:table-row><table:table-cell/></table:table-row>"#,
    );
    let added = seed
        .add(
            "/S",
            super::NewNode::wire("rowbreak").prop(Key::wire("row"), 2),
        )
        .must()
        .file;
    for sep in ["=", " = ", "\t=\n"] {
        for name in ["Litchi_Break_1", "Litchi_Break_&#49;"] {
            let row = format!("<table:table-row table:style-name{sep}'{name}'/>");
            let f = raw_parts(
                &xml(&added).replace("<table:table-row/>", &row),
                &part(&added, "styles.xml"),
            );
            let removed = f.remove("/S/rowbreak[1]").must();
            assert!(xml(&removed).contains(r#"style:name="Litchi_Break_1""#));
            assert!(xml(&removed).contains(&row));
        }
    }
}

#[test]
fn generated_cell_formula_references_survive_edits_beside_an_existing_rule() {
    for spelling in ["&#10;", "&#9;", "&#xD;"] {
        let row = format!(
            r#"<table:table-row><table:table-cell table:style-name="ce" office:value-type="float" office:value="5"/><table:table-cell table:formula="of:=&quot;X{spelling}Y&quot;" office:value-type="string"/></table:table-row>"#
        );
        let file = source(&mapped("ce", MAP), &format!("{row}{}", super::EXT));
        let expected = prop(&file, "/S/B1", "formula").unwrap();
        for mode in MODES {
            let mut change = BatchItem::new("set");
            change.path = Some("/S/B1".into());
            change.props = Some(Props::from_props(props! {Key::wire("font.bold")=>true}).must());
            let out = apply(&file, &change, mode);
            assert_eq!(
                prop(&out, "/S/B1", "formula").as_deref(),
                Some(expected.as_str())
            );
        }
    }
}

#[test]
fn generated_identical_map_occurrences_keep_independent_spellings() {
    let mut add = commands()[0].clone();
    add.props =
        Some(Props::from_props(props! {Key::wire("ref")=>"C2",Key::wire("value")=>"77"}).must());
    let cell =
        r#"<table:table-row><table:table-cell table:style-name="LitchiMap1"/></table:table-row>"#;
    for (first, second) in [("&#10;", "&#xA;"), ("&#xD;", "&#13;"), ("&#9;", "&#x9;")] {
        let formula = |raw| format!("[.B1]=&quot;X{raw}Y&quot;");
        let map = |raw| {
            MAP.replace(
                "cell-content()&gt;1",
                &format!("is-true-formula({})", formula(raw)),
            )
        };
        let style = mapped("LitchiMap1", &(map(first) + &map(second)));
        let group = |raw| {
            format!(
                r#"<calcext:conditional-format calcext:target-range-address="S.A1:S.A1"><calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is({})" calcext:base-cell-address="S.A1"/></calcext:conditional-format>"#,
                formula(raw)
            )
        };
        let catalog = format!(
            "<calcext:conditional-formats>{}{}</calcext:conditional-formats>",
            group(first),
            group(second)
        );
        for (style, ext) in [(&style[..], ""), (&style, &catalog), ("", &catalog)] {
            let row = if style.is_empty() {
                cell.replace(r#" table:style-name="LitchiMap1""#, "")
            } else {
                cell.to_owned()
            };
            let file = source(style, &format!("{row}{ext}"));
            for mode in MODES {
                let out = apply(&file, &add, mode);
                assert_eq!(out.query("cf").must().count(), 3);
                let text = xml(&out);
                for spelling in [first, second] {
                    assert_eq!(text.matches(&formula(spelling)).count(), 2, "{text}");
                }
            }
        }
    }
}

#[test]
fn explicit_style_removal_ignores_scalar_lookalikes_in_both_parts() {
    for (name, attrs, props) in [
        (
            "ce1",
            r#"office:value-type="string" office:string-value="ce1""#,
            "",
        ),
        (
            "ce1",
            r#"office:value-type="string" office:string-value="ce&#49;""#,
            "",
        ),
        ("float", r#"office:value-type="float" office:value="5""#, ""),
        (
            "float",
            r#"office:value-type="float" office:value="5" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" calcext:value-type="float""#,
            "",
        ),
        ("Sheet1", "", ""),
        ("ce1", "", r#"fo:font-family="ce1""#),
        ("ce1", "", r#"fo:font-family="ce&#x31;""#),
        ("ce1", r#"table:formula="ce1""#, ""),
        (
            "true",
            r#"office:value-type="boolean" office:boolean-value="true""#,
            "",
        ),
        ("ce1", "", r#"svg:font-family="ce&#49;""#),
    ] {
        let definition = mapped(name, "");
        let row = format!(
            r#"<table:table-row><table:table-cell {attrs}><text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">ce1</text:p></table:table-cell></table:table-row>"#
        );
        let seed = source(&definition, &row);
        let content = xml(&seed).replace(r#"table:name="S""#, r#"table:name="Sheet1""#);
        let styles = part(&seed, "styles.xml").replace(
            "</office:styles>",
            &format!(r#"<style:style style:name="Font" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" {props}/></style:style></office:styles>"#),
        );
        let f = raw_parts(&content, &styles);
        let package = litchi_ods::Package::from_bytes(&f.to_bytes().must()).unwrap();
        let mut edit = package.edit().unwrap();
        edit.remove_automatic_styles(&[name.to_owned()]).unwrap();
        let result = edit.commit().unwrap();
        let out = litchi_ops::open_bytes(result.package().as_bytes().to_vec()).must();
        assert_eq!(xml(&out), content.replace(&definition, ""));
        assert_eq!(part(&out, "styles.xml"), styles);
    }
}

#[test]
fn explicit_style_removal_respects_encoded_references_under_any_prefix() {
    for key in [
        "table:style-name",
        "table:default-cell-style-name",
        "fo:style-name",
    ] {
        let attrs =
            format!("xmlns:fo='urn:oasis:names:tc:opendocument:xmlns:table:1.0' {key} = 'ce&#49;'");
        let row = if key == "table:default-cell-style-name" {
            format!("<table:table-row {attrs}><table:table-cell/></table:table-row>")
        } else {
            format!("<table:table-row><table:table-cell {attrs}/></table:table-row>")
        };
        let f = source(&mapped("ce1", ""), &row);
        let package = litchi_ods::Package::from_bytes(&f.to_bytes().must()).unwrap();
        let mut edit = package.edit().unwrap();
        assert!(
            edit.remove_automatic_styles(&["ce1".into()]).is_err(),
            "{key}"
        );
        assert_eq!(edit.as_bytes(), package.as_bytes());
    }
}

#[test]
fn encoded_formula_wrappers_preserve_argument_bytes_in_both_directions() {
    let mut add = commands()[0].clone();
    add.props = Some(
        Props::from_props(props! {Key::wire("ref")=>"A1:A3", Key::wire("value")=>"77"}).must(),
    );
    let row = r#"<table:table-row table:number-rows-repeated="3"><table:table-cell table:style-name="LitchiMap1"/></table:table-row>"#;
    for (wrapper, open) in [
        ("of:&#105;s-true-formula", "("),
        ("of&#58;is-true-formul&#97;", "&#x28;"),
    ] {
        for entity in ["&#x0D;", "&#010;", "&#x09;"] {
            let arg = format!("[.B1]=&quot;A{entity}B&quot;");
            let map = MAP
                .replace("of:cell-content()&gt;1", &format!("{wrapper}{open}{arg})"))
                .replace('"', "'");
            let calc = super::EXT.replace("&gt;1", &format!("formul&#97;-is{open}{arg})"));
            for file in [
                source(&mapped("LitchiMap1", &map), row),
                source(
                    "",
                    &format!(
                        "{}{calc}",
                        row.replace(r#" table:style-name="LitchiMap1""#, "")
                    ),
                ),
            ] {
                let expected = prop(&file, "/S/cf[1]", "formula").unwrap();
                for mode in MODES {
                    let out = apply(&file, &add, mode);
                    assert_eq!(prop(&out, "/S/cf[1]", "formula").unwrap(), expected);
                    assert_eq!(xml(&out).matches(&arg).count(), 2);
                }
            }
        }
    }
}
