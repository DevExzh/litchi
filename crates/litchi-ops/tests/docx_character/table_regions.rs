//! Table styles with a distinct color for each region, read back from Word.
use super::{assert_value, document};
use std::fmt::Write as _;

fn check(look: u16, size: u8, headers: &str, width: usize, expected: &str) {
    let mut styles = format!(
        r#"<w:style w:type="table" w:styleId="Grid"><w:tblPr>
        <w:tblStyleRowBandSize w:val="{size}"/><w:tblStyleColBandSize w:val="{size}"/>
        </w:tblPr>"#
    );
    // Each digit in the expected grid identifies the region by its red channel.
    for (digit, region) in "123456789ABC".chars().zip([
        "band1Vert",
        "band2Vert",
        "band1Horz",
        "band2Horz",
        "firstCol",
        "lastCol",
        "firstRow",
        "lastRow",
        "nwCell",
        "neCell",
        "swCell",
        "seCell",
    ]) {
        write!(styles,r#"<w:tblStylePr w:type="{region}"><w:rPr><w:color w:val="{digit}{digit}0000"/></w:rPr></w:tblStylePr>"#).unwrap();
    }
    styles.push_str("</w:style>");
    let mut body = format!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblLook w:val="{look:04X}"/></w:tblPr>"#
    );
    let mut paths = Vec::new();
    for (i, line) in expected.as_bytes().chunks(width).enumerate() {
        let row = i + 1;
        body.push_str("<w:tr>");
        if headers.contains(&row.to_string()) {
            body.push_str("<w:trPr><w:tblHeader/></w:trPr>");
        }
        for (j, &digit) in line.iter().enumerate() {
            let digit = char::from(digit);
            body.push_str("<w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc>");
            let path = format!("/body/tbl[1]/tr[{row}]/tc[{}]/p[1]", j + 1);
            paths.push((path, format!("#{digit}{digit}0000")));
        }
        body.push_str("</w:tr>");
    }
    body.push_str("</w:tbl>");
    let file = document(&body, &styles);
    for (path, color) in paths {
        assert_value(&file, &path, "effective.color", &color);
    }
}

#[test]
fn header_groups_and_body_bands() {
    // Five rows. Columns of the matrix vary which rows have tblHeader.
    for (look, size, expected) in [
        (0x0400, 1, ["34343", "43434", "44343", "44434", "34343"]),
        (0x0420, 1, ["73434", "73434", "77343", "77734", "77734"]),
        (0x0440, 1, ["34348", "43438", "44348", "44438", "34348"]),
        (0x0460, 1, ["73438", "73438", "77348", "77738", "77738"]),
        (0x0400, 2, ["33443", "43344", "44334", "44433", "33443"]),
        (0x0420, 2, ["73344", "73344", "77334", "77733", "77733"]),
        (0x0440, 2, ["33448", "43348", "44338", "44438", "33448"]),
        (0x0460, 2, ["73348", "73348", "77338", "77738", "77738"]),
    ] {
        for (headers, rows) in ["", "1", "12", "123", "23"].into_iter().zip(expected) {
            check(look, size, headers, 1, rows);
        }
    }
}

#[test]
fn single_row_all_headers_and_interrupted_headers() {
    for (look, expected) in [
        (0x0400, ["3", "4", "44", "444", "4343", "3434", "3434"]),
        (0x0420, ["7", "7", "77", "777", "7343", "7343", "7734"]),
        (0x0440, ["8", "8", "48", "448", "4348", "3438", "3438"]),
        (0x0460, ["7", "7", "77", "777", "7348", "7348", "7738"]),
    ] {
        for (headers, rows) in ["", "1", "12", "123", "13", "3", "2"]
            .into_iter()
            .zip(expected)
        {
            check(look, 1, headers, 1, rows);
        }
    }
}

#[test]
fn single_column_and_vertical_bands() {
    for (look, expected) in [
        (0x0200, ["1", "12121", "1", "11221"]),
        (0x0280, ["5", "51212", "5", "51122"]),
        (0x0300, ["6", "12126", "6", "11226"]),
        (0x0380, ["5", "51216", "5", "51126"]),
    ] {
        for (size, cols) in [1, 1, 2, 2].into_iter().zip(expected) {
            check(look, size, "", cols.len(), cols);
        }
    }
}

#[test]
fn corners_when_edges_coincide() {
    check(0x01E0, 1, "", 3, "97A");
    check(0x01E0, 1, "", 1, "95B");
    check(0x01E0, 1, "", 1, "9");
    check(0x01E0, 1, "12", 2, "9A9A");
    check(0x01E0, 1, "", 2, "9ABC");
    check(0x01E0, 1, "23", 2, "9A9A9A");
    check(0x01E0, 1, "123", 2, "9A9A9A56BC");
    check(0x0140, 1, "", 3, "12612688C");
    check(0x05E0, 1, "12", 2, "9A9A56BC");
}
