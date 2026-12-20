//! Cell formatting on worksheets created in the same edit session.
//!
//! Property-level requests on a new worksheet go through the same stylesheet
//! lowering as requests on existing worksheets, so equal formats share one
//! `cellXfs` record and the stylesheet stays byte-identical when nothing new
//! is needed.

use litchi_opc::{PackURI, SourceLimits};
use litchi_xlsx::style::{
    AlignmentChange, BorderChange, FillChange, FillColor, FillPattern, Format, Horizontal, Line,
    ProtectionChange,
};
use litchi_xlsx::workbook::EditOptions;
use litchi_xlsx::{Error, FontChange, JoinFailure, OpenOptions, Package};

const STYLES_URI: &str = "/xl/styles.xml";
const SHEET1_URI: &str = "/xl/worksheets/sheet1.xml";
const SHEET2_URI: &str = "/xl/worksheets/sheet2.xml";

fn reopen(workbook: &Package) -> Package {
    Package::from_bytes(&workbook.to_plain_bytes().expect("serialize workbook"))
        .expect("reopen workbook")
}

fn part(workbook: &Package, uri: &str) -> Vec<u8> {
    reopen(workbook)
        .into_plain_opc()
        .get_part(&PackURI::new(uri).expect("part URI"))
        .expect("part exists")
        .blob()
        .to_vec()
}

fn cell_xf_count(workbook: &Package) -> usize {
    let styles = String::from_utf8(part(workbook, STYLES_URI)).expect("styles XML");
    let start = styles.find("<cellXfs").expect("cellXfs");
    let end = styles[start..].find("</cellXfs>").expect("cellXfs end") + start;
    styles[start..end].matches("<xf").count()
}

fn format(workbook: &Package, sheet: &str, cell: &str) -> Format {
    workbook
        .workbook_ref()
        .sheet(sheet)
        .expect("find sheet")
        .expect("worksheet")
        .style(cell)
        .expect("read cell style")
        .expect("cell has a style")
        .format()
        .expect("read cell format")
}

fn bold() -> FontChange {
    FontChange::new().bold(Some(true))
}

#[test]
fn every_formatting_kind_round_trips_on_a_new_sheet() {
    let workbook = Package::new().expect("create workbook");
    let mut edit = workbook.edit().expect("begin edit");
    let mut sheet = edit.add("Formats").expect("add worksheet");
    for (cell, value) in [
        ("A1", "font"),
        ("B1", "alignment"),
        ("C1", "fill"),
        ("D1", "border"),
        ("E1", "protection"),
        ("F1", "quote"),
    ] {
        sheet.set(cell, value).expect("seed cell");
    }
    sheet.set("G1", 25_i32).expect("seed number");
    sheet
        .font(
            "A1",
            &FontChange::new()
                .italic(Some(true))
                .size(Some(14.0))
                .expect("font size")
                .name(Some("Arial"))
                .expect("font name"),
        )
        .and_then(|sheet| sheet.font("A1", &bold()))
        .and_then(|sheet| {
            sheet.alignment(
                "B1",
                &AlignmentChange::new()
                    .horizontal(Some(Horizontal::Center))
                    .wrap_text(Some(true)),
            )
        })
        .and_then(|sheet| {
            sheet.fill(
                "C1",
                &FillChange::new()
                    .pattern(Some(FillPattern::Solid))
                    .foreground(Some(FillColor::rgb(0xFF, 0xC0, 0x00))),
            )
        })
        .and_then(|sheet| {
            sheet.border(
                "D1",
                &BorderChange::new()
                    .left_line(Some(Line::Thin))
                    .bottom_line(Some(Line::Double)),
            )
        })
        .and_then(|sheet| {
            sheet.protection(
                "E1",
                &ProtectionChange::new()
                    .locked(Some(false))
                    .hidden(Some(true)),
            )
        })
        .and_then(|sheet| sheet.quote_prefix("F1", Some(true)))
        .and_then(|sheet| sheet.number_format("G1", Some("0.00%")))
        .and_then(|sheet| sheet.font("H1", &bold()))
        .expect("stage formatting");
    let committed = reopen(&edit.commit().expect("commit").into_package());

    let font = format(&committed, "Formats", "A1");
    let font = font.font().expect("font");
    assert_eq!(font.bold(), Some(true));
    assert_eq!(font.italic(), Some(true));
    assert_eq!(font.size(), Some(14.0));
    assert_eq!(font.name(), Some("Arial"));

    let alignment = format(&committed, "Formats", "B1");
    let alignment = alignment.alignment().expect("alignment");
    assert_eq!(alignment.horizontal, Some(Horizontal::Center));
    assert!(alignment.wrap_text);

    let fill = format(&committed, "Formats", "C1");
    let pattern = fill
        .fill()
        .and_then(|fill| fill.pattern())
        .expect("pattern");
    assert_eq!(pattern.pattern(), Some(FillPattern::Solid));
    assert_eq!(pattern.foreground(), Some(FillColor::rgb(0xFF, 0xC0, 0x00)));

    let border = format(&committed, "Formats", "D1");
    let border = border.border().expect("border");
    assert_eq!(border.left.as_ref().map(|side| side.line), Some(Line::Thin));
    assert_eq!(
        border.bottom.as_ref().map(|side| side.line),
        Some(Line::Double)
    );

    let protection = format(&committed, "Formats", "E1")
        .protection()
        .expect("protection");
    assert_eq!(protection.locked(), Some(false));
    assert_eq!(protection.hidden(), Some(true));

    assert!(format(&committed, "Formats", "F1").quote_prefix());
    assert_eq!(
        format(&committed, "Formats", "G1").number_format().code(),
        Some("0.00%")
    );

    // Formatting an untouched cell creates an empty styled cell, as it does
    // on an existing worksheet.
    assert_eq!(
        format(&committed, "Formats", "H1")
            .font()
            .and_then(|font| font.bold()),
        Some(true)
    );
    // The base format plus one record per distinct format.
    assert_eq!(cell_xf_count(&committed), 9);
}

#[test]
fn properties_for_one_cell_compose_into_one_format() {
    let workbook = Package::new().expect("create workbook");
    let mut edit = workbook.edit().expect("begin edit");
    edit.add("Composed")
        .expect("add worksheet")
        .set("A1", "value")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .and_then(|sheet| sheet.fill("A1", &FillChange::new().pattern(Some(FillPattern::Solid))))
        .and_then(|sheet| sheet.border("A1", &BorderChange::new().top_line(Some(Line::Thick))))
        .and_then(|sheet| sheet.number_format("A1", Some("#,##0")))
        .expect("stage formatting");
    let committed = reopen(&edit.commit().expect("commit").into_package());
    let format = format(&committed, "Composed", "A1");
    assert_eq!(format.font().and_then(|font| font.bold()), Some(true));
    assert_eq!(
        format
            .fill()
            .and_then(|fill| fill.pattern())
            .and_then(|pattern| pattern.pattern()),
        Some(FillPattern::Solid)
    );
    assert_eq!(
        format
            .border()
            .and_then(|border| border.top.as_ref())
            .map(|side| side.line),
        Some(Line::Thick)
    );
    assert_eq!(format.number_format().code(), Some("#,##0"));
    assert_eq!(cell_xf_count(&committed), 2);
}

#[test]
fn new_and_existing_sheets_share_one_format_record() {
    let workbook = Package::new().expect("create workbook");
    let mut edit = workbook.edit().expect("begin edit");
    edit.sheet("Sheet1")
        .expect("find sheet")
        .expect("worksheet")
        .set("A1", "existing")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .expect("format existing sheet");
    edit.add("Created")
        .expect("add worksheet")
        .set("A1", "created")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .and_then(|sheet| sheet.font("B2", &bold()))
        .expect("format new sheet");
    let committed = reopen(&edit.commit().expect("commit").into_package());

    assert_eq!(cell_xf_count(&committed), 2);
    let book = committed.workbook_ref();
    let existing = book
        .sheet("Sheet1")
        .expect("find sheet")
        .expect("worksheet")
        .style("A1")
        .expect("read style")
        .expect("styled");
    let created = book
        .sheet("Created")
        .expect("find sheet")
        .expect("worksheet");
    for cell in ["A1", "B2"] {
        let style = created.style(cell).expect("read style").expect("styled");
        assert!(style.same(&existing), "{cell} reuses the existing format");
    }
}

#[test]
fn an_existing_equal_format_keeps_unrelated_parts_byte_identical() {
    let workbook = Package::new().expect("create workbook");
    let mut edit = workbook.edit().expect("begin seed edit");
    edit.sheet("Sheet1")
        .expect("find sheet")
        .expect("worksheet")
        .set("A1", "seed")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .expect("seed bold format");
    let seeded = reopen(&edit.commit().expect("commit seed").into_package());
    let styles_before = part(&seeded, STYLES_URI);
    let sheet1_before = part(&seeded, SHEET1_URI);

    let mut edit = seeded.edit().expect("begin edit");
    edit.add("Later")
        .expect("add worksheet")
        .set("A1", "later")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .expect("format new sheet");
    let committed = reopen(&edit.commit().expect("commit").into_package());

    assert_eq!(part(&committed, STYLES_URI), styles_before);
    assert_eq!(part(&committed, SHEET1_URI), sheet1_before);
    assert_eq!(
        format(&committed, "Later", "A1")
            .font()
            .and_then(|font| font.bold()),
        Some(true)
    );
}

#[test]
fn superseded_formatting_leaves_the_same_bytes_as_none() {
    let plain = {
        let workbook = Package::new().expect("create workbook");
        let mut edit = workbook.edit().expect("begin edit");
        edit.add("Plain")
            .expect("add worksheet")
            .set("A1", "value")
            .expect("seed cell");
        reopen(&edit.commit().expect("commit").into_package())
    };

    let workbook = Package::new().expect("create workbook");
    let base = workbook
        .workbook_ref()
        .styles()
        .expect("read styles")
        .base()
        .expect("base style");
    let mut edit = workbook.edit().expect("begin edit");
    edit.add("Plain")
        .expect("add worksheet")
        .set("A1", "value")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .and_then(|sheet| sheet.reset_style("A1"))
        .and_then(|sheet| sheet.fill("B1", &FillChange::new().pattern(Some(FillPattern::Solid))))
        .and_then(|sheet| sheet.remove("B1"))
        .and_then(|sheet| sheet.border("C1", &BorderChange::new().top_line(Some(Line::Thin))))
        .and_then(|sheet| sheet.style("C1", &base))
        .and_then(|sheet| sheet.remove("C1"))
        .expect("stage and supersede formatting");
    let committed = reopen(&edit.commit().expect("commit").into_package());

    assert_eq!(part(&committed, STYLES_URI), part(&plain, STYLES_URI));
    assert_eq!(part(&committed, SHEET2_URI), part(&plain, SHEET2_URI));
}

#[test]
fn a_complete_style_after_formatting_wins() {
    let workbook = Package::new().expect("create workbook");
    let base = workbook
        .workbook_ref()
        .styles()
        .expect("read styles")
        .base()
        .expect("base style");
    let mut edit = workbook.edit().expect("begin edit");
    edit.add("Styled")
        .expect("add worksheet")
        .set("A1", "value")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .and_then(|sheet| sheet.style("A1", &base))
        .and_then(|sheet| sheet.set("B1", "value"))
        .and_then(|sheet| sheet.style("B1", &base))
        .and_then(|sheet| sheet.font("B1", &bold()))
        .expect("stage formatting");
    let committed = reopen(&edit.commit().expect("commit").into_package());

    assert_eq!(cell_xf_count(&committed), 2);
    let a1 = format(&committed, "Styled", "A1");
    assert_ne!(a1.font().and_then(|font| font.bold()), Some(true));
    let b1 = format(&committed, "Styled", "B1");
    assert_eq!(b1.font().and_then(|font| font.bold()), Some(true));
}

#[test]
fn unicode_sheet_names_keep_their_formatting() {
    let name = "Résumé 数据 ✓";
    let workbook = Package::new().expect("create workbook");
    let mut edit = workbook.edit().expect("begin edit");
    edit.add(name)
        .expect("add worksheet")
        .set("A1", 1234_i32)
        .and_then(|sheet| sheet.number_format("A1", Some("#,##0.00 \"€\"")))
        .and_then(|sheet| {
            sheet.fill(
                "A1",
                &FillChange::new()
                    .pattern(Some(FillPattern::Solid))
                    .foreground(Some(FillColor::rgb(0x00, 0x80, 0x00))),
            )
        })
        .expect("stage formatting");
    let committed = reopen(&edit.commit().expect("commit").into_package());

    let format = format(&committed, name, "A1");
    assert_eq!(format.number_format().code(), Some("#,##0.00 \"€\""));
    assert_eq!(
        format
            .fill()
            .and_then(|fill| fill.pattern())
            .and_then(|pattern| pattern.foreground()),
        Some(FillColor::rgb(0x00, 0x80, 0x00))
    );
}

#[test]
fn budgeted_edits_admit_and_release_new_sheet_formatting() {
    let workbook = Package::new().expect("create workbook");
    let options = EditOptions::default().with_max_retained_bytes(64 * 1024 * 1024);
    let mut edit = workbook.edit_with_options(options).expect("begin edit");
    edit.add("Budgeted")
        .expect("add worksheet")
        .set("A1", "value")
        .and_then(|sheet| sheet.font("A1", &bold()))
        .and_then(|sheet| sheet.border("A1", &BorderChange::new().top_line(Some(Line::Thin))))
        .and_then(|sheet| sheet.fill("B1", &FillChange::new().pattern(Some(FillPattern::Solid))))
        .and_then(|sheet| sheet.remove("B1"))
        .expect("stage formatting");
    let committed = reopen(&edit.commit().expect("commit").into_package());
    let format = format(&committed, "Budgeted", "A1");
    assert_eq!(format.font().and_then(|font| font.bold()), Some(true));
    assert_eq!(
        format
            .border()
            .and_then(|border| border.top.as_ref())
            .map(|side| side.line),
        Some(Line::Thin)
    );
    assert_eq!(cell_xf_count(&committed), 2);
}

/// A minimal workbook whose part limit caps staged fill and border bytes at
/// 8192, room for only a handful of staged borders.
fn small_style_ceiling() -> Package {
    let bytes = Package::new()
        .expect("create workbook")
        .to_plain_bytes()
        .expect("serialize workbook");
    let limits = SourceLimits::builder()
        .max_part_bytes(8192)
        .expect("part limit")
        .build()
        .expect("source limits");
    Package::from_bytes_with_options(&bytes, OpenOptions::new().source_limits(limits))
        .expect("open with a small part limit")
}

fn thin_top() -> BorderChange {
    BorderChange::new().top_line(Some(Line::Thin))
}

/// Number of borders one edit admits on a single worksheet.
fn border_capacity(workbook: &Package) -> usize {
    let mut edit = workbook.edit().expect("begin edit");
    let mut sheet = edit.add("Probe").expect("add worksheet");
    (1..=1000)
        .take_while(|row| {
            sheet
                .border(format!("A{row}").as_str(), &thin_top())
                .is_ok()
        })
        .count()
}

fn is_style_ceiling(error: &Error) -> bool {
    matches!(error, Error::ResourceLimit(limit) if limit.scope.as_ref() == "worksheet style staged bytes")
}

#[test]
fn new_sheet_borders_count_against_existing_sheet_staging() {
    let workbook = small_style_ceiling();
    let capacity = border_capacity(&workbook);
    assert!((2..1000).contains(&capacity), "capacity {capacity}");

    let mut edit = workbook.edit().expect("begin edit");
    let mut created = edit.add("Created").expect("add worksheet");
    for row in 1..=capacity {
        created
            .border(format!("A{row}").as_str(), &thin_top())
            .expect("stage border within the ceiling");
    }
    let mut existing = edit
        .sheet("Sheet1")
        .expect("find sheet")
        .expect("worksheet");
    let error = existing
        .border("A1", &thin_top())
        .expect_err("existing-sheet border beyond the ceiling");
    assert!(is_style_ceiling(&error), "{error:?}");
}

#[test]
fn existing_sheet_borders_count_against_new_sheet_staging() {
    let workbook = small_style_ceiling();
    let capacity = border_capacity(&workbook);

    let mut edit = workbook.edit().expect("begin edit");
    let mut existing = edit
        .sheet("Sheet1")
        .expect("find sheet")
        .expect("worksheet");
    for row in 1..=capacity {
        existing
            .border(format!("A{row}").as_str(), &thin_top())
            .expect("stage border within the ceiling");
    }
    let mut created = edit.add("Created").expect("add worksheet");
    let error = created
        .border("A1", &thin_top())
        .expect_err("new-sheet border beyond the ceiling");
    assert!(is_style_ceiling(&error), "{error:?}");
}

#[test]
fn joining_edits_bounds_new_sheet_style_bytes() {
    let workbook = small_style_ceiling();
    let capacity = border_capacity(&workbook);
    let stage = |name: &str| {
        let mut edit = workbook.edit().expect("begin edit");
        let mut sheet = edit.add(name).expect("add worksheet");
        for row in 1..=capacity {
            sheet
                .border(format!("A{row}").as_str(), &thin_top())
                .expect("stage border within the ceiling");
        }
        edit
    };
    let mut left = stage("Left");
    let error = left
        .join(stage("Right"))
        .expect_err("join beyond the ceiling");
    assert!(
        matches!(error.failure(), JoinFailure::ResourceLimit(_)),
        "{error:?}"
    );

    let mut existing = workbook.edit().expect("begin edit");
    existing
        .sheet("Sheet1")
        .expect("find sheet")
        .expect("worksheet")
        .border("A1", &thin_top())
        .expect("stage one border");
    let error = existing
        .join(stage("Created"))
        .expect_err("join beyond the ceiling");
    assert!(
        matches!(error.failure(), JoinFailure::ResourceLimit(_)),
        "{error:?}"
    );
}

#[test]
fn requests_equal_to_the_effective_format_keep_bytes() {
    let workbook = Package::new().expect("create workbook");
    let base = workbook
        .workbook_ref()
        .styles()
        .expect("read styles")
        .base()
        .expect("base style");
    let build = |stage: &dyn Fn(&mut litchi_xlsx::NewSheet<'_>)| {
        let mut edit = workbook.edit().expect("begin edit");
        let mut sheet = edit.add("Equal").expect("add worksheet");
        sheet
            .set("A1", "value")
            .and_then(|sheet| sheet.set("B1", "styled"))
            .and_then(|sheet| sheet.style("B1", &base))
            .expect("seed cells");
        stage(&mut sheet);
        reopen(&edit.commit().expect("commit").into_package())
    };
    let plain = build(&|_| {});
    let equal = build(&|sheet| {
        sheet
            .number_format("A1", None)
            .and_then(|sheet| sheet.number_format("C1", None))
            .and_then(|sheet| sheet.quote_prefix("D1", None))
            .and_then(|sheet| sheet.font("B1", &FontChange::new().name(None).expect("font name")))
            .and_then(|sheet| sheet.number_format("E1", Some("0.00")))
            .and_then(|sheet| sheet.reset_style("E1"))
            .expect("stage equal formatting");
    });
    assert_eq!(part(&equal, STYLES_URI), part(&plain, STYLES_URI));
    assert_eq!(part(&equal, SHEET2_URI), part(&plain, SHEET2_URI));
}
