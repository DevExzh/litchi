//! Defined-name operands across sheet deletion.

use super::{
    Builder, CellValue, NamedRange, Records, builder, kind, named_range_scopes, sheet_part,
};

fn with_titles(
    source: litchi_xlsb::Package,
    names: &[&str],
) -> (litchi_xlsb::Package, litchi_opc::PackURI) {
    let mut opc = source.opc_package().clone();
    let app = litchi_opc::PackURI::new("/docProps/app.xml").unwrap();
    let part = opc.get_part_mut(&app).unwrap();
    let count = source.workbook().unwrap().sheets().len();
    let ranges = names
        .iter()
        .map(|name| format!("<vt:lpstr>{name}</vt:lpstr>"))
        .collect::<String>();
    let xml = std::str::from_utf8(part.blob()).unwrap()
        .replace(r#"size="2" baseType="variant""#, r#"size="4" baseType="variant""#)
        .replace(&format!(r#"size="{count}" baseType="lpstr""#), &format!(r#"size="{}" baseType="lpstr""#, count + names.len()))
        .replace("</vt:vector></HeadingPairs>", &format!("<vt:variant><vt:lpstr>Named Ranges</vt:lpstr></vt:variant><vt:variant><vt:i4>{}</vt:i4></vt:variant></vt:vector></HeadingPairs>", names.len()))
        .replace("</vt:vector></TitlesOfParts>", &format!("{ranges}</vt:vector></TitlesOfParts>"));
    part.set_blob(xml.into_bytes());
    (litchi_xlsb::Package::from_opc(opc).unwrap(), app)
}

#[test]
fn referenced_local_names_survive_unused_names_and_later_operands_shift_once() {
    let mut builder = Builder::new();
    builder.add_worksheet(builder::Worksheet::new("Old"));
    let mut keep = builder::Worksheet::new("Keep");
    for (col, index) in [(0, 2), (1, 4)] {
        keep.set_cell_formula_binary(
            0,
            col,
            CellValue::Float(42.0),
            litchi_xlsb::ParsedFormula {
                rgce: vec![0x43, index, 0, 0, 0],
                rgcb: Vec::new(),
            },
            false,
            0,
        );
    }
    let mut validation = litchi_xlsb::Validation::new(7, "C1".into());
    validation.formula1 = Some("Later".into());
    keep.add_data_validation(validation);
    builder.add_worksheet(keep);
    for (name, scope) in [
        ("Unused", Some(0)),
        ("Local", Some(0)),
        ("Another", Some(0)),
        ("Later", None),
    ] {
        let formula = NamedRange::area3d_formula(u32::from(name == "Local"), 0, 1, 2, 2).unwrap();
        builder.add_named_range(NamedRange::new(name.to_owned(), scope).with_formula(formula));
    }
    let (source, app) = with_titles(builder.build().unwrap(), &["Old!Unused", "Old!Local"]);
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Old").unwrap();
    let commit = edit.commit().unwrap();
    let after = commit.package();
    assert_eq!(
        named_range_scopes(after),
        [
            ("Local".to_owned(), u32::MAX),
            ("Later".to_owned(), u32::MAX)
        ]
    );
    let xml = std::str::from_utf8(after.opc_package().get_part(&app).unwrap().blob()).unwrap();
    assert!(xml.contains(r#"<TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>Keep</vt:lpstr><vt:lpstr>Local</vt:lpstr></vt:vector>"#), "{xml}");
    assert_eq!(xml.matches("<vt:i4>1</vt:i4>").count(), 2);
    let stream = after
        .opc_package()
        .get_part(&sheet_part(after, "Keep"))
        .unwrap()
        .blob();
    let mut operands = Vec::new();
    for record in Records::new(stream, litchi_xlsb::raw::Limits::DEFAULT) {
        let record = record.unwrap();
        let p = record.payload();
        let offset = match record.kind() {
            kind::FMLA_NUM => 22,
            kind::FMLA_STRING => {
                // Later now refers to the deleted tab. Only its result is empty.
                assert_eq!(&p[8..12], &[0; 4]);
                assert_ne!(p[12] & 2, 0);
                18
            },
            kind::D_VAL => 44,
            _ => continue,
        };
        operands.push(u32::from_le_bytes(
            p[offset + 1..offset + 5].try_into().unwrap(),
        ));
    }
    assert_eq!(operands, [1, 2, 2]);
    let undo = after.apply(&commit.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn promotion_preserves_the_same_sheet_link_across_later_deletions() {
    use super::{extern_sheet_entries, replace_workbook, rewrite_records};
    let mut builder = Builder::new();
    let mut keep = builder::Worksheet::new("Keep");
    keep.set_cell_formula_binary(
        0,
        0,
        CellValue::Float(0.0),
        litchi_xlsb::ParsedFormula {
            rgce: vec![0x43, 1, 0, 0, 0],
            rgcb: Vec::new(),
        },
        false,
        0,
    );
    builder.add_worksheet(keep);
    builder.add_worksheet(builder::Worksheet::new("Owner"));
    builder.add_worksheet(builder::Worksheet::new("Other"));
    builder.add_named_range(
        NamedRange::new("Local".to_owned(), Some(1))
            .with_formula(vec![0x3a, 5, 0, 7, 0, 0, 0, 5, 0]),
    );
    let source = replace_workbook(&builder.build().unwrap(), |bytes, output| {
        *output = rewrite_records(bytes, |k, p, writer| {
            if k == kind::EXTERN_SHEET {
                writer.write_record(kind::SUP_SAME, &[]).unwrap();
                let mut links = p.to_vec();
                links[..4].copy_from_slice(&6u32.to_le_bytes());
                for n in [1i32, -2, -2] {
                    links.extend(n.to_le_bytes());
                }
                writer.write_record(k, &links).unwrap();
            } else {
                writer.write_record(k, p).unwrap();
            }
        });
    });
    let (source, app) = with_titles(source, &["Owner!Local"]);
    let mut e = source.edit().unwrap();
    e.remove_sheet("Owner").unwrap();
    let after = e.commit().unwrap().into_package();
    assert_eq!(named_range_scopes(&after), [("Local".to_owned(), u32::MAX)]);
    // Excel lists only resolved ranges here, even when it retains the declaration.
    let xml = std::str::from_utf8(after.opc_package().get_part(&app).unwrap().blob()).unwrap();
    assert!(
        !xml.contains("Local") && xml.contains("<vt:i4>0</vt:i4>"),
        "{xml}"
    );
    assert_eq!(extern_sheet_entries(&after)[5], (1, -2, -2));
    let mut e = after.edit().unwrap();
    e.remove_sheet("Other").unwrap();
    assert_eq!(
        extern_sheet_entries(e.commit().unwrap().package())[5],
        (1, -2, -2)
    );
}

#[test]
fn a_live_local_name_rebinds_to_the_workbook_declaration_in_either_order() {
    for local_first in [true, false] {
        let mut builder = Builder::new();
        builder.add_worksheet(builder::Worksheet::new("Old"));
        let mut keep = builder::Worksheet::new("Keep");
        let local = if local_first { 1 } else { 3 };
        keep.set_cell_formula_binary(
            0,
            0,
            CellValue::Float(42.0),
            litchi_xlsb::ParsedFormula {
                rgce: vec![0x43, local, 0, 0, 0],
                rgcb: Vec::new(),
            },
            false,
            0,
        );
        builder.add_worksheet(keep);
        let mut declarations = [
            ("SALES", Some(0), vec![0x43, 2, 0, 0, 0]),
            ("OnlyLocal", Some(0), vec![0x1e, 42, 0]),
            ("Sales", None, vec![0x1e, 7, 0]),
        ];
        if !local_first {
            declarations.swap(0, 2);
        }
        for (name, scope, formula) in declarations {
            builder.add_named_range(NamedRange::new(name.into(), scope).with_formula(formula));
        }
        let (source, app) = with_titles(builder.build().unwrap(), &["Old!SALES", "Sales"]);
        let mut edit = source.edit().unwrap();
        edit.remove_sheet("Old").unwrap();
        let commit = edit.commit().unwrap();
        let after = commit.package();
        assert_eq!(named_range_scopes(after), [("Sales".to_owned(), u32::MAX)]);
        let book = after.workbook().unwrap();
        assert!(book.calc().has(litchi_xlsb::calc::Opts::FULL_ON_LOAD));
        assert_eq!(
            book.defined_name_entries().unwrap()[0].formula.as_deref(),
            Some("7")
        );
        let CellValue::Formula { formula, .. } = super::cell_by_name(after, "Keep") else {
            panic!("expected the surviving formula");
        };
        assert_eq!(formula, "Sales");
        let xml = std::str::from_utf8(after.opc_package().get_part(&app).unwrap().blob()).unwrap();
        assert!(
            !xml.contains("Old!") && xml.matches("Sales").count() == 1,
            "{xml}"
        );
        let undo = after.apply(&commit.patch().inverse()).unwrap();
        assert_eq!(
            undo.package().to_bytes().unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn cross_sheet_local_name_in_a_cell_and_a_name_follows_the_workbook_binding() {
    let mut builder = Builder::new();
    builder.add_worksheet(builder::Worksheet::new("Data"));
    let mut keep = builder::Worksheet::new("Keep");
    let operand = vec![0x59, 0, 0, 2, 0, 0, 0];
    keep.set_cell_formula_binary(
        0,
        0,
        CellValue::Int(42),
        litchi_xlsb::ParsedFormula {
            rgce: operand.clone(),
            rgcb: Vec::new(),
        },
        false,
        0,
    );
    builder.add_worksheet(keep);
    for (name, scope, tokens) in [
        ("Unused", Some(0), vec![0x1e, 1, 0]),
        ("Sales", Some(0), vec![0x1e, 42, 0]),
        ("Sales", None, vec![0x1e, 7, 0]),
        ("Total", None, operand),
    ] {
        builder.add_named_range(NamedRange::new(name.into(), scope).with_formula(tokens));
    }
    let source = builder.build().unwrap();
    let value = |p| match super::cell_by_name(p, "Keep") {
        CellValue::Formula { formula, .. } => formula,
        _ => panic!("missing formula"),
    };
    assert_eq!(value(&source), "Data!Sales");
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Data").unwrap();
    let commit = edit.commit().unwrap();
    let after = commit.package();
    assert_eq!(value(after), "Sales");
    let names = after.workbook().unwrap().defined_name_entries().unwrap();
    assert_eq!(names.len(), 2);
    assert_eq!(names[1].formula.as_deref(), Some("Sales"));
    assert_eq!(
        after
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn deletion_keeps_an_admitted_name_without_a_shortcut() {
    let source = litchi_xlsb::Package::from_bytes(include_bytes!(
        "../../../../test-data/ooxml/xlsb/line-edit-formulas.xlsb"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet(3usize).unwrap();
    let after = edit.commit().unwrap();
    assert_eq!(after.package().workbook().unwrap().sheets().len(), 3);
}
