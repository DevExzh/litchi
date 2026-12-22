//! XLSX sparklines: ranges, group formatting, preserved markup and refused edits.

use super::*;

#[test]
fn sparkline_members_share_formatting_and_keep_individual_ranges() {
    use litchi_ops::Key;
    for bytes in [
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-visual-analytics.xlsx")
            .as_slice(),
        include_bytes!(
            "../../../../test-data/microsoft-office/excel/excel-visual-analytics-strict.xlsx"
        )
        .as_slice(),
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let first = "/Sheet3/sparkline[1]";
        let second = "/Sheet3/sparkline[2]";
        for eager in [false, true] {
            let file = reopen(&file, eager);
            let before = file.to_bytes().unwrap();
            let edit = file
                .edit(|tx| {
                    tx.set(second,props! {
                    Key::wire("location") => "H4", Key::wire("dataRange") => "'Sheet1'!$C$2:$C$4",
                    Key::wire("type") => "win-loss", Key::wire("color") => "accent2+tint-25",
                    Key::wire("lineWeight") => 1.5, Key::wire("highPoint") => true
                })?;
                    Ok::<_, litchi_ops::Error>(())
                })
                .unwrap();
            let changed = reopen(edit.file(), eager);
            for path in [first, second] {
                assert_eq!(prop(&changed, path, "type").as_deref(), Some("winloss"));
                assert_eq!(
                    prop(&changed, path, "color").as_deref(),
                    Some("accent2+tint-25")
                );
                assert_eq!(prop(&changed, path, "lineWeight").as_deref(), Some("1.5"));
            }
            assert_eq!(prop(&changed, first, "location").as_deref(), Some("G2"));
            assert_eq!(prop(&changed, second, "location").as_deref(), Some("H4"));
            assert_eq!(
                prop(&changed, first, "dataRange").as_deref(),
                Some("Sheet3!B2:E2")
            );
            assert_eq!(
                prop(&changed, second, "dataRange").as_deref(),
                Some("'Sheet1'!$C$2:$C$4")
            );
            assert_eq!(
                prop(&changed, "/Sheet3/sparkline[3]", "type").as_deref(),
                Some("line")
            );
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
            let one = changed.remove(first).unwrap();
            assert_eq!(prop(&one, first, "location").as_deref(), Some("H4"));
            let rest = one.remove(first).unwrap();
            assert_eq!(prop(&rest, first, "location").as_deref(), Some("F2"));
        }
    }
}

#[test]
fn sparkline_add_clear_and_remove() {
    use litchi_ops::{Key, PropValue};
    let file = workbook()
        .set("/Sheet1", props! {Key::wire("name") => "O'Brien & Co"})
        .unwrap();
    let mut node = NewNode::wire("sparkline")
        .prop(Key::wire("range"), "A1:A4")
        .prop(Key::wire("cell"), "B1")
        .prop(Key::wire("displayEmptyCellsAs"), "span");
    let flags = [
        "markers",
        "highPoint",
        "lowPoint",
        "firstPoint",
        "lastPoint",
        "negative",
        "displayXAxis",
        "rightToLeft",
        "dateAxis",
    ];
    let colors = [
        "negativeColor",
        "markersColor",
        "firstMarkerColor",
        "lastMarkerColor",
        "highMarkerColor",
        "lowMarkerColor",
    ];
    for name in flags {
        node = node.prop(Key::wire(name), true);
    }
    for name in colors {
        node = node.prop(Key::wire(name), "#AABBCC");
    }
    let add = file.add("/sheet[1]", node).unwrap();
    let path = "/sheet[1]/sparkline[1]";
    assert_eq!(add.path.to_string(), path);
    let file = reopen(&add.file, false);
    assert_eq!(
        prop(&file, path, "dataRange").as_deref(),
        Some("'O''Brien & Co'!A1:A4")
    );
    for name in flags {
        assert_eq!(prop(&file, path, name).as_deref(), Some("true"), "{name}");
    }
    for name in colors {
        assert_eq!(
            prop(&file, path, name).as_deref(),
            Some("#AABBCC"),
            "{name}"
        );
    }
    let add = |location| {
        file.add(
            "/sheet[1]",
            NewNode::wire("sparkline")
                .prop(Key::wire("location"), location)
                .prop(Key::wire("dataRange"), "A4:C4"),
        )
    };
    assert!(add("$b$1").is_err());
    let two = add("G2").unwrap().file;
    for eager in [false, true] {
        let dump = reopen(&two, eager).dump().unwrap();
        let warnings: Vec<_> = dump
            .warnings()
            .iter()
            .filter(|w| w.message().contains("sparkline"))
            .collect();
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].message().contains("/sheet[1]"));
    }
    let cleared = two
        .set(
            path,
            props! {Key::wire("color")=>PropValue::Null,Key::wire("markers")=>PropValue::Null},
        )
        .unwrap();
    assert_eq!(prop(&cleared, path, "markers").as_deref(), Some("false"));
    assert_eq!(prop(&cleared, path, "color"), None);
    assert_eq!(
        prop(&cleared, path, "markersColor").as_deref(),
        Some("#AABBCC")
    );
    assert_eq!(
        prop(&cleared, path, "displayEmptyCellsAs").as_deref(),
        Some("span")
    );
    let removed = cleared
        .remove("/sheet[1]/sparkline[last()]")
        .unwrap()
        .remove(path)
        .unwrap();
    assert!(!sparkline_xml(&removed).contains("extLst"));
    assert_eq!(
        reopen(&removed, true).query("sparkline").unwrap().count(),
        0
    );
    for (k, v) in [
        ("location", "G2"),
        ("location", "A1:B2"),
        ("dataRange", "A1:B2"),
        ("dataRange", "A1:XFE1"),
        ("dataRange", "'Unknown'!A1"),
        ("dataRange", "'O'Brien & Co'!A1"),
        ("dataRange", "A1:A0"),
        ("type", "pie"),
        ("lineWeight", "1585"),
        ("color", "accent1+tint200"),
    ] {
        let err = two.set(path, props! {Key::wire(k)=>v}).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue, "{k}={v}");
        assert_eq!(err.property_wire(), Some(k));
    }
}

fn sparkline_file(xml: &str) -> File {
    let mut opc = litchi_xlsx::Package::new().unwrap().into_plain_opc();
    let sheet = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    opc.get_part_mut(&sheet)
        .unwrap()
        .set_blob(xml.as_bytes().to_vec());
    let bytes = litchi_xlsx::Package::from_opc(opc)
        .unwrap()
        .to_plain_bytes()
        .unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

fn sparkline_xml(file: &File) -> String {
    let package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let sheet = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    String::from_utf8(package.get_part(&sheet).unwrap().blob().to_vec()).unwrap()
}

fn sparkline_sheet(inside: &str) -> File {
    sparkline_sheet_with_root("", inside)
}

fn sparkline_sheet_with_root(attrs: &str, inside: &str) -> File {
    sparkline_file(&format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
     xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
     xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" {attrs}>
     <sheetData/><extLst><ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}">
     <x14:sparklineGroups>{inside}</x14:sparklineGroups></ext></extLst></worksheet>"#
    ))
}

#[test]
fn cell_edits_keep_sparkline_date_ranges() {
    let group = concat!(
        r#"<x14:sparklineGroup dateAxis="1"><xm:f>Sheet1!A1:C1</xm:f>"#,
        "<x14:sparklines><x14:sparkline><xm:f>Sheet1!A2:C2</xm:f>",
        "<xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>",
    );
    let file = sparkline_sheet(group);
    let edited = file
        .set("/Sheet1/A2", props! {litchi_ops::Key::wire("value") => 9})
        .unwrap();
    let saved = sparkline_xml(&edited);
    assert!(saved.contains(group), "{saved}");
    assert_eq!(
        edited
            .get("/Sheet1/A2")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("9")
    );
}

#[test]
fn sparkline_splices_keep_prefixes_group_dates_and_other_extensions() {
    use litchi_ops::Key;
    let xml = r#"<s:worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:m="http://schemas.microsoft.com/office/excel/2006/main">
<s:sheetData/><s:extLst><s:ext uri="untouched"><m:f>Sheet1!A2</m:f></s:ext>
<s:ext uri="{05c60535-1f16-4fd2-b633-f4f36f0b64e0}" xmlns:g="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
<g:sparklineGroups><g:sparklineGroup  high = '1' displayHidden='true'>
<g:colorAxis theme="2"/><m:f>Sheet1!A2:A4</m:f>
<g:sparklines><g:sparkline><m:f>Sheet1!B2:B4</m:f><m:sqref>C1</m:sqref></g:sparkline></g:sparklines>
</g:sparklineGroup></g:sparklineGroups></s:ext><s:ext uri="after"><m:f>unchanged</m:f></s:ext></s:extLst></s:worksheet>"#;
    let file = sparkline_file(xml).set("/Sheet1/sparkline[1]",props!{
        Key::wire("highPoint")=>false, Key::wire("color")=>"#123ABC", Key::wire("firstMarkerColor")=>"#FF0000", Key::wire("location")=>"D3"
    }).unwrap();
    let expected=xml.replace("high = '1'", "high = '0'").replace("C1</m:sqref>", "D3</m:sqref>")
        .replace(r#"<g:colorAxis theme="2"/>"#,r#"<g:colorSeries rgb="FF123ABC"/><g:colorAxis theme="2"/><g:colorFirst rgb="FFFF0000"/>"#);
    assert_eq!(sparkline_xml(&file), expected);
    let removed = file.remove("/Sheet1/sparkline").unwrap();
    let after = sparkline_xml(&removed);
    assert!(after.contains(r#"<s:extLst><s:ext uri="untouched">"#));
    assert!(after.contains(r#"<s:ext uri="after">"#));
    assert!(!after.contains("sparklineGroups"));
}

#[test]
fn conditional_sparkline_colors_refuse_set_and_clear() {
    use litchi_ops::{Key, PropValue};
    let file = sparkline_sheet(
        r#"<x14:sparklineGroup>
      <alt:AlternateContent xmlns:alt="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <alt:Choice Requires="x14"><x14:colorSeries rgb="FF000001"/></alt:Choice>
        <alt:Fallback><x14:colorSeries rgb="FF000002"/></alt:Fallback>
      </alt:AlternateContent>
      <x14:sparklines><x14:sparkline><xm:f>Sheet1!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines>
    </x14:sparklineGroup>"#,
    );
    let path = "/Sheet1/sparkline[1]";
    assert_eq!(prop(&file, path, "color").as_deref(), Some("#000001"));
    let before = file.to_bytes().unwrap();
    for value in [PropValue::from("#112233"), PropValue::Null] {
        let err = file
            .set(path, props! { Key::wire("color") => value })
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[test]
fn sparkline_process_content_preserves_reads_and_refuses_member_edits() {
    use litchi_ops::{Key, PropValue};
    let attrs = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:z="urn:wrapper" mc:Ignorable="z" mc:ProcessContent="z:wrap""#;
    let path = "/Sheet1/sparkline[1]";
    for (markup, key) in [
        (
            r#"<z:wrap><x14:colorSeries rgb="FF000001"/></z:wrap>"#,
            "color",
        ),
        (
            r#"<x14:colorSeries rgb="FF000001"/><z:wrap><xm:f>Sheet1!A1:C1</xm:f></z:wrap>"#,
            "lowMarkerColor",
        ),
    ] {
        let group = format!(
            r#"<x14:sparklineGroup dateAxis="1">{markup}
            <x14:sparklines><x14:sparkline><xm:f>Sheet1!A2:C2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines>
            </x14:sparklineGroup>"#
        );
        let file = sparkline_sheet_with_root(attrs, &group);
        let before = file.to_bytes().unwrap();
        assert_eq!(prop(&file, path, "color").as_deref(), Some("#000001"));
        assert!(
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.message().contains("sparkline"))
        );
        let add = NewNode::wire("sparkline")
            .prop(Key::wire("location"), "D3")
            .prop(Key::wire("dataRange"), "A3:C3");
        for err in [
            file.set(path, props! {Key::wire(key) => "#112233"})
                .unwrap_err(),
            file.set(path, props! {Key::wire("color") => PropValue::Null})
                .unwrap_err(),
            file.add("/Sheet1", add).unwrap_err(),
            file.remove(path).unwrap_err(),
        ] {
            assert_eq!(err.code(), Code::UnsupportedCapability);
        }
        assert_eq!(file.to_bytes().unwrap(), before);
        let edited = file
            .set("/Sheet1/A1", props! { Key::wire("value") => 9 })
            .unwrap();
        assert_eq!(
            prop(&reopen(&edited, false), path, "color").as_deref(),
            Some("#000001")
        );
    }
}

#[test]
fn sparkline_range_split_by_a_wrapper_refuses_edits() {
    use litchi_ops::Key;
    let attrs = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:z="urn:wrapper" mc:Ignorable="z" mc:ProcessContent="z:wrap""#;
    let file = sparkline_sheet_with_root(
        attrs,
        r#"<x14:sparklineGroup><x14:sparklines><x14:sparkline>
        <xm:f>Sheet1!A2<z:wrap>:C2</z:wrap></xm:f><xm:sqref>D2</xm:sqref>
        </x14:sparkline></x14:sparklines></x14:sparklineGroup>"#,
    );
    let path = "/Sheet1/sparkline[1]";
    assert_eq!(
        prop(&file, path, "dataRange").as_deref(),
        Some("Sheet1!A2:C2")
    );
    let err = file
        .set(path, props! { Key::wire("dataRange") => "Sheet1!A2" })
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
}

#[test]
fn sparkline_add_refuses_a_wrapped_extension_list() {
    use litchi_ops::Key;
    let sheet = |tail: &str| {
        sparkline_file(&format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:z="urn:wrapper" mc:Ignorable="z" mc:ProcessContent="z:wrap"><sheetData/>{tail}</worksheet>"#
        ))
    };
    let add = |file: &File| {
        file.add(
            "/Sheet1",
            NewNode::wire("sparkline")
                .prop(Key::wire("location"), "D3")
                .prop(Key::wire("dataRange"), "A3:C3"),
        )
    };
    let list = r#"<extLst><ext uri="{11111111-1111-1111-1111-111111111111}"/></extLst>"#;
    let err = add(&sheet(&format!("<z:wrap>{list}</z:wrap>"))).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    // A wrapper elsewhere, or a list owned by another element, does not matter.
    let rule = r#"<conditionalFormatting sqref="A1"><cfRule type="containsBlanks" priority="1"/><extLst/></conditionalFormatting>"#;
    let file = sheet(&format!("<z:wrap>{rule}</z:wrap>{list}"));
    let xml = sparkline_xml(&add(&file).unwrap().file);
    assert_eq!(xml.matches("<extLst>").count(), 1);
}

#[test]
fn sparkline_many_groups_read_and_append() {
    use litchi_ops::Key;
    let mut groups = String::new();
    for row in 1..=256 {
        groups.push_str(&format!("<x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet1!A{row}:C{row}</xm:f><xm:sqref>D{row}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"));
    }
    let file = sparkline_sheet(&groups);
    assert_eq!(file.query("sparkline").unwrap().count(), 256);
    let added = file
        .add(
            "/Sheet1",
            NewNode::wire("sparkline")
                .prop(Key::wire("location"), "D257")
                .prop(Key::wire("dataRange"), "A257:C257"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/sheet[1]/sparkline[257]");
    assert_eq!(
        prop(
            &reopen(&added.file, false),
            "/Sheet1/sparkline[last()]",
            "location"
        )
        .as_deref(),
        Some("D257")
    );
}

#[test]
fn sparkline_reported_values_reapply_without_changing_bytes() {
    use litchi_ops::{Key, Props};
    let file = sparkline_sheet(
        r#"<x14:sparklineGroup markers="true" displayEmptyCellsAs="zero">
        <x14:colorSeries theme="4" tint="-0.249977111117893"/><x14:colorNegative rgb="ffaabbcc"/>
        <x14:colorMarkers rgb="ff00b050"/><x14:colorFirst theme="2"/><x14:colorLast theme="7"/>
        <x14:colorHigh theme="3" tint="0.001"/><x14:colorLow theme="6"/>
        <x14:sparklines>
        <x14:sparkline><xm:f>'Sheet1'!A1:C1</xm:f><xm:sqref> $d$1 </xm:sqref></x14:sparkline>
        <x14:sparkline><xm:f><![CDATA[Sheet1!A2:C2]]></xm:f><xm:sqref>D2</xm:sqref></x14:sparkline>
        </x14:sparklines></x14:sparklineGroup>"#,
    );
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let before = file.to_bytes().unwrap();
        for path in ["/Sheet1/sparkline[1]", "/Sheet1/sparkline[2]"] {
            let node = file.get(path).unwrap();
            let view = node.view();
            let mut all = Props::new();
            for p in view.format().unwrap() {
                let key = Key::wire(p.key());
                let value = p.value().to_string();
                let same = file.set(path, props! {key.clone()=>value.clone()}).unwrap();
                assert_eq!(same.to_bytes().unwrap(), before, "{}", p.key());
                all.push(key, value);
            }
            assert_eq!(all.len(), 21);
            assert_eq!(file.set(path, all).unwrap().to_bytes().unwrap(), before);
        }
        let changed = file
            .set(
                "/Sheet1/sparkline[1]",
                props! {
                    Key::wire("markers")=>true, Key::wire("color")=>"accent1+tint-25",
                    Key::wire("markersColor")=>"#112233", Key::wire("lineWeight")=>1.5
                },
            )
            .unwrap();
        let xml = sparkline_xml(&changed);
        assert!(xml.contains(r#"tint="-0.249977111117893""#));
        assert!(xml.contains(r#"markers="true""#));
        assert!(xml.contains(r#"rgb="FF112233""#));
        assert!(xml.contains(r#"lineWeight="1.5""#));
    }
}

#[test]
fn appended_sparkline_inherits_namespaces_and_gets_a_distinct_revision_id() {
    use litchi_ops::Key;
    let file = sparkline_sheet(
        r#"<x14:sparklineGroup xmlns:r2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2" r2:uid="{01234567-89AB-CDEF-0123-456789ABCDEF}">
    <x14:sparklines><x14:sparkline><xm:f>Sheet1!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines>
    </x14:sparklineGroup>"#,
    );
    let mut file = file;
    for location in ["D2", "D3"] {
        file = file
            .add(
                "/Sheet1",
                NewNode::wire("sparkline")
                    .prop(Key::wire("location"), location)
                    .prop(Key::wire("dataRange"), "A1:C1"),
            )
            .unwrap()
            .file;
    }
    let xml = sparkline_xml(&file);
    assert_eq!(xml.matches("xmlns:x14=").count(), 1);
    assert_eq!(xml.matches("xmlns:xm=").count(), 1);
    let groups = litchi_xlsx::sheet::sparklines::parse_groups(&xml).unwrap();
    let ids: std::collections::BTreeSet<_> = groups
        .iter()
        .flat_map(|g| &g.extra_attributes)
        .filter(|(k, _)| k == "xr2:uid")
        .map(|(_, v)| v)
        .collect();
    assert_eq!(ids.len(), 3);
    assert!(
        !sparkline_xml(&file.remove("/Sheet1/sparkline").unwrap()).contains("r2:uid=\"{01234567")
    );
}
