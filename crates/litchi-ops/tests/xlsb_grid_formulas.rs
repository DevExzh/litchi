//! One formula at a time in a workbook written by Excel: after a worksheet
//! edit its stored result is what Excel calculates, or the edit is refused.
#![cfg(all(feature = "xlsb", feature = "eval"))]

use litchi_opc::{OpcPackage, PackURI, PackageWriter};
use litchi_ops::{Code, File, NewNode, Placement};
use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};

const BOOK: &[u8] = include_bytes!("../../../test-data/ooxml/xlsb/line-edit-formulas.xlsb");

/// The formulas are in column B of this sheet, with their text beside them.
const CALC: &str = "/xl/worksheets/sheet4.bin";

#[derive(Debug, Clone, Copy)]
enum Edit {
    /// Add a row or column to a sheet before a zero-based position.
    Row(&'static str, usize),
    Column(&'static str, usize),
    Remove(&'static str),
    /// Move to a zero-based position.
    Move(&'static str, usize),
}
use Edit::{Column, Move, Remove, Row};

fn word(p: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(p[at..at + 4].try_into().unwrap())
}

fn is_formula(k: Kind) -> bool {
    matches!(
        k,
        kind::FMLA_NUM | kind::FMLA_STRING | kind::FMLA_BOOL | kind::FMLA_ERROR
    )
}

/// The workbook with only the formula in this row of `Calc`.
fn book(row: u32) -> File {
    let mut opc = OpcPackage::from_bytes(BOOK, Default::default()).unwrap();
    let part = opc.get_part_mut(&PackURI::new(CALC).unwrap()).unwrap();
    let mut out = Vec::new();
    let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
    let mut at = 0;
    let mut skip = false;
    for record in Records::new(part.blob(), Limits::DEFAULT) {
        let r = record.unwrap();
        let k = r.kind();
        if k == kind::ROW_HDR {
            at = word(r.payload(), 0);
        }
        // The definition of an array formula follows its cell.
        skip = at != row && (is_formula(k) || skip && k == kind::ARR_FMLA);
        let detached = at != row && matches!(k, kind::CELL_META | kind::VALUE_META);
        if !skip && !detached {
            writer.write_record(k, r.payload()).unwrap();
        }
    }
    part.set_blob(out);
    litchi_ops::open_bytes(PackageWriter::to_bytes(&opc).unwrap()).unwrap()
}

/// The zero-based row of `Calc` with this text in column A.
fn find(text: &str) -> u32 {
    let file = litchi_ops::open_bytes(BOOK.to_vec()).unwrap();
    (0..240)
        .find(|row| {
            let path = format!("/Calc/A{}", row + 1);
            file.get(path.as_str())
                .is_ok_and(|cell| cell.view().text().unwrap().as_deref() == Some(text))
        })
        .unwrap_or_else(|| panic!("{text} is not in the workbook"))
}

/// The result stored with the only formula of `Calc`.
fn stored(file: &File) -> String {
    let opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = opc.get_part(&PackURI::new(CALC).unwrap()).unwrap();
    for record in Records::new(part.blob(), Limits::DEFAULT) {
        let r = record.unwrap();
        let p = r.payload();
        match r.kind() {
            kind::FMLA_NUM => {
                let number = f64::from_le_bytes(p[8..16].try_into().unwrap());
                return ((number * 1e4).round() / 1e4).to_string();
            },
            kind::FMLA_ERROR => {
                return match p[8] {
                    0x17 => "#REF!".to_owned(),
                    0x2a => "#N/A".to_owned(),
                    code => format!("error {code}"),
                };
            },
            kind::FMLA_STRING => {
                let text: Vec<u16> = p[12..12 + 2 * word(p, 8) as usize]
                    .chunks_exact(2)
                    .map(|c| u16::from_le_bytes([c[0], c[1]]))
                    .collect();
                return String::from_utf16(&text).unwrap();
            },
            _ => {},
        }
    }
    panic!("no formula is left");
}

fn apply(file: &File, edit: Edit) -> litchi_ops::Result<File> {
    let add = |sheet: &str, what: &'static str, at: usize| {
        let node = NewNode::wire(what).at(Placement::Position(at.into()));
        file.add(format!("/{sheet}").as_str(), node)
            .map(|edited| edited.into_file())
    };
    match edit {
        Row(sheet, at) => add(sheet, "row", at),
        Column(sheet, at) => add(sheet, "column", at),
        Remove(path) => file.remove(path),
        Move(path, to) => file.move_to(path, to),
    }
}

#[test]
fn a_result_is_right_after_an_edit_or_the_edit_is_refused() {
    let row_3 = Remove("/Data/row[3]");
    let row_5 = Remove("/Data/row[5]");
    let row_8 = Remove("/Data/row[8]");
    let row_4_down = Move("/Data/row[4]", 5);
    // The result in Excel after the edit; none where the edit is refused.
    let refused = None;
    for (formula, edit, want) in [
        // Functions that are newer than Excel 2007.
        ("XLOOKUP(9,Data!$A$1:$A$12,Data!$B$1:$B$12)", row_5, refused),
        (
            "XLOOKUP(9,Data!$A$1:$A$12,Data!$B$1:$B$12)",
            Row("Data", 0),
            Some("50"),
        ),
        ("XMATCH(9,Data!$A$1:$A$12)", row_5, refused),
        ("STDEV.S(Data!$A$1:$A$12)", row_5, refused),
        ("STDEV.S(Data!$A$1:$A$12)", Row("Data", 5), Some("3.7779")),
        ("AGGREGATE(9,4,Data!$A$1:$A$12)", row_5, refused),
        ("AGGREGATE(9,4,Data!$A$1:$A$12)", row_4_down, Some("71")),
        ("RANK.EQ(9,Data!$A$1:$A$12)", row_5, refused),
        (
            "CONCAT(Data!$C$1:$C$12)",
            Row("Data", 5),
            Some("bacaxbqcbzy"),
        ),
        ("CONCAT(Data!$C$1:$C$12)", row_4_down, refused),
        ("TEXTJOIN(\"-\",TRUE,Data!$C$1:$C$12)", row_5, refused),
        ("LET(x,Data!$A$1:$A$12,ROWS(x))", Row("Data", 5), refused),
        ("FORMULATEXT(Data!H1)", Row("Data", 4), refused),
        ("FORMULATEXT(Data!H1)", Row("Data", 5), Some("=$A$5*2")),
        // Names of cells and areas.
        ("SUM(NFirst:NLast)", row_5, refused),
        ("SUM(NFirst:NLast)", row_8, refused),
        ("ROWS(NFirst:NLast)", Row("Data", 5), refused),
        ("SUM(NArea)", Row("Data", 5), Some("30")),
        ("SUM(NArea)", row_5, refused),
        ("ROW(NCell)", row_4_down, refused),
        ("ROW(NCell)", Row("Data", 5), Some("5")),
        ("COLUMN(NCell)", Column("Data", 0), refused),
        ("CELL(\"row\",NCell)", row_4_down, refused),
        ("CELL(\"address\",NCell)", row_3, refused),
        ("OFFSET(NCell,1,0)", Row("Data", 5), refused),
        ("OFFSET(NCell,1,0)", Row("Mid", 0), Some("2")),
        // Tables that move as a whole.
        ("ROW(Tbl[a])", Row("Tab", 0), refused),
        ("ROW(Tbl[a])", Row("Data", 0), Some("4")),
        ("ROW(Tbl[[#Headers],[a]])", Row("Tab", 0), refused),
        ("ROW(NTab)", Row("Tab", 0), refused),
        ("COLUMN(Tbl[b])", Column("Tab", 0), refused),
        ("COLUMN(Tbl[b])", Row("Tab", 0), refused),
        ("SUM(Tbl[a])", Row("Tab", 0), Some("21")),
        ("SUMIF(Tbl[b],\">15\",Tbl[a])", Row("Tab", 0), Some("19")),
        // A third area that gets the size of the first one.
        (
            "SUMIF(Data!$C$1:$C$5,\"a\",Data!$B$3)",
            Row("Data", 5),
            Some("40"),
        ),
        ("SUMIF(Data!$C$1:$C$5,\"a\",Data!$B$3)", row_5, Some("40")),
        (
            "AVERAGEIF(Data!$C$1:$C$4,\"a\",Data!$B$4)",
            row_5,
            Some("70"),
        ),
        (
            "AVERAGEIF(Data!$C$1:$C$4,\"a\",Data!$B$4)",
            Row("Data", 5),
            Some("55"),
        ),
        // Areas that lose a line at the end of the sheet.
        (
            "COLUMNS(Data!$B$2:$XFD$2)",
            Column("Data", 1),
            Some("16382"),
        ),
        (
            "ROWS(Data!$A$2:$A$1048576)",
            Row("Data", 0),
            Some("1048574"),
        ),
        // Areas and addresses given in other ways.
        (
            "SUMPRODUCT(Data!$A$1:$A$5,Data!$B$1:$B$5)",
            Remove("/Data/col[A]"),
            Some("#REF!"),
        ),
        ("INDIRECT(\"Data!A5\")", Row("Data", 0), refused),
        ("INDIRECT(\"Data!A5\")", Row("Mid", 0), Some("9")),
        ("CELL(\"contents\",Data!$A$5)", row_5, refused),
        ("CELL(\"contents\",Data!$A$5)", Row("Data", 5), Some("9")),
    ] {
        let row = find(formula);
        let file = book(row);
        match (apply(&file, edit), want) {
            (Ok(after), Some(want)) => assert_eq!(stored(&after), want, "{formula} {edit:?}"),
            (Err(error), None) => {
                assert_eq!(
                    error.code(),
                    Code::UnsupportedCapability,
                    "{formula}: {error}"
                );
                let cell = format!("Calc!B{},", row + 1);
                assert!(error.message().contains(&cell), "{formula}: {error}");
            },
            (Ok(after), None) => panic!("{formula} {edit:?}: accepted with {}", stored(&after)),
            (Err(error), Some(_)) => panic!("{formula} {edit:?}: {error}"),
        }
    }
}
