use super::{binary, book};
use litchi_opc::{OpcPackage, PackURI};
use litchi_ops::{File, Key, NewNode, props};
use litchi_xlsb::raw::{Encoder, Limits, Records, kind};

fn source() -> File {
    let mut data = String::from(
        r#"<row r="1"><c r="A1" t="str"><v>Reg</v></c><c r="B1" t="str"><v>Amt</v></c></row>"#,
    );
    for i in 2..=7 {
        let label = ["a", "b", "c"][i % 3];
        data.push_str(&format!(
            r#"<row r="{i}"><c r="A{i}" t="str"><v>{label}</v></c><c r="B{i}"><v>{i}</v></c></row>"#
        ));
    }
    binary(&book(
        &data,
        r#"<row r="21"><c r="H21"><f>SUM(A1:F20)</f><v>0</v></c><c r="I21"><f>B7*2</f><v>0</v></c><c r="J21"><f>H21+1</f><v>1</v></c><c r="K21"><f>1+1</f><v>2</v></c></row>"#,
        "",
    ))
}
fn add() -> NewNode<'static> {
    NewNode::wire("pivottable")
        .prop(Key::wire("source"), "Sheet1!A1:B7")
        .prop(Key::wire("position"), "A3")
        .prop(Key::wire("rows"), "Reg")
        .prop(Key::wire("values"), "Amt:sum")
}
// Populate the values Excel saves after the first calculation of the report.
fn calculated(file: &File) -> File {
    let mut opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let ws = opc
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet2.bin").unwrap())
        .unwrap();
    let mut data = Vec::new();
    let mut out = Encoder::new(&mut data, Limits::DEFAULT);
    for r in Records::new(ws.blob(), Limits::DEFAULT) {
        let r = r.unwrap();
        let p = r.payload();
        if matches!(r.kind(), kind::FMLA_NUM | kind::FMLA_STRING) && (7..=9).contains(&p[0]) {
            let value = if p[0] == 9 { 55f64 } else { 54f64 };
            let tail = if r.kind() == kind::FMLA_NUM { 18 } else { 14 };
            let rec = [&p[..8], &value.to_le_bytes(), &[0, 0], &p[tail..]].concat();
            out.write_record(kind::FMLA_NUM, &rec).unwrap();
        } else {
            out.write_record(r.kind(), p).unwrap();
        }
    }
    ws.set_blob(data);
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

#[test]
fn pivot_writes_reach_their_readers_and_undo_exactly() {
    let empty = source();
    let full = calculated(&empty.add("/Other", add()).unwrap().file);
    for verb in ["set", "remove", "add"] {
        let file = if verb == "add" { &empty } else { &full };
        let path = "/Other/pivottable[1]";
        let out = file
            .edit(|edit| match verb {
                "set" => edit.set(path, props! {Key::wire("values")=>"Amt:count"}),
                "remove" => edit.remove(path),
                _ => edit.add("/Other", add()).map(drop),
            })
            .unwrap_or_else(|err| panic!("{verb} {err}"));
        // A pivot can own the worksheet projection. Inspect the actual
        // formula records, including the recalculation flag on empty results.
        for (image, changed) in [(file, false), (out.file(), true)] {
            let pkg =
                OpcPackage::from_bytes(&image.to_bytes().unwrap(), Default::default()).unwrap();
            let uri = PackURI::new("/xl/worksheets/sheet2.bin").unwrap();
            let mut formulas = 0;
            for rec in Records::new(pkg.get_part(&uri).unwrap().blob(), Limits::DEFAULT) {
                let rec = rec.unwrap();
                if matches!(rec.kind(), kind::FMLA_NUM | kind::FMLA_STRING) {
                    let p = rec.payload();
                    let cleared =
                        rec.kind() == kind::FMLA_STRING && p[8..12] == [0; 4] && p[12] & 2 != 0;
                    assert_eq!(cleared, changed && p[0] != 10, "{verb} {}", p[0]);
                    formulas += 1;
                }
            }
            assert_eq!(formulas, 4);
        }
        assert_eq!(
            out.patch()
                .inverse()
                .apply(out.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}
