//! Stable names for the native layout hints. Layout names are display
//! strings, while layoutType uses the MS-PPT SlideLayoutType names without
//! their SL_ prefix.
use litchi_ppt::writer::spec::SlideLayoutType as Layout;

pub(super) const fn names(layout: Layout) -> (&'static str, &'static str) {
    match layout {
        Layout::TitleSlide => ("Title Slide", "titleSlide"),
        Layout::TitleBody => ("Title and Content", "titleBody"),
        Layout::MasterTitle => ("Master Title", "masterTitle"),
        Layout::TitleOnly => ("Title Only", "titleOnly"),
        Layout::TwoColumns => ("Two Content", "twoColumns"),
        Layout::TwoRows => ("Two Rows", "twoRows"),
        Layout::ColumnTwoRows => ("Column and Two Rows", "columnTwoRows"),
        Layout::TwoRowsColumn => ("Two Rows and Column", "twoRowsColumn"),
        Layout::TwoColumnsRow => ("Two Columns and Row", "twoColumnsRow"),
        Layout::FourObjects => ("Four Objects", "fourObjects"),
        Layout::BigObject => ("Big Object", "bigObject"),
        Layout::Blank => ("Blank", "blank"),
        Layout::VerticalTitleBody => ("Vertical Title and Text", "verticalTitleBody"),
        Layout::VerticalTwoRows => ("Vertical Two Rows", "verticalTwoRows"),
    }
}

pub(super) fn parse(value: &str) -> Option<Layout> {
    [
        Layout::TitleSlide,
        Layout::TitleBody,
        Layout::TitleOnly,
        Layout::TwoColumns,
        Layout::TwoRows,
        Layout::ColumnTwoRows,
        Layout::TwoRowsColumn,
        Layout::TwoColumnsRow,
        Layout::FourObjects,
        Layout::BigObject,
        Layout::Blank,
        Layout::VerticalTitleBody,
        Layout::VerticalTwoRows,
    ]
    .into_iter()
    .find(|&layout| {
        let (name, kind) = names(layout);
        value.eq_ignore_ascii_case(name) || value.eq_ignore_ascii_case(kind)
    })
}
