//! Grid dependencies by BIFF12 part and record kind.
//!
//! [MS-XLSB] sections 2.1.7.51, 2.1.7.61 and 2.1.7.62 give the three
//! grammars. Alternate content and future collections do not change the
//! owning stream. Their framing is not itself an FRTHeader (2.1.6).

use crate::raw::{Kind, kind};

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Stream {
    Book,
    Sheet,
    Data,
    Table,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Role {
    Metadata,
    Address,
    Unsupported,
    Unknown,
}

pub(super) fn role(stream: Stream, k: Kind) -> Role {
    use Role::{Address, Metadata, Unknown, Unsupported};
    use Stream::{Book, Data, Sheet, Table};
    if stream == Data && crate::binary_index::is_cell_kind(k) {
        return Address;
    }
    match (stream, k) {
        (_, kind::AC_BEGIN | kind::AC_END | kind::FRT_BEGIN | kind::FRT_END) => Metadata,
        // Excel writes BrtUid (2.4.857) as 0x0C00 in all three streams.
        (_, k) if k.get() == 3072 => Metadata,
        (Data, kind::ROW_HDR | kind::ARR_FMLA | kind::SHR_FMLA) => Address,
        (Data, kind::CELL_META | kind::VALUE_META | kind::RW_DESCENT | kind::END_SHEET_DATA) => {
            Metadata
        },
        (Book, kind::NAME) => Address,
        (
            Book,
            kind::BEGIN_BOOK
            | kind::END_BOOK
            | kind::FILE_VERSION
            | kind::FILE_SHARING
            | kind::WORKBOOK_PROP
            | kind::ABS_PATH15
            | kind::BOOK_PROTECTION
            | kind::BOOK_PROTECTION_ISO
            | kind::BEGIN_BOOK_VIEWS
            | kind::END_BOOK_VIEWS
            | kind::BOOK_VIEW
            | kind::BEGIN_BUNDLE_SHS
            | kind::BUNDLE_SH
            | kind::END_BUNDLE_SHS
            | kind::BEGIN_EXTERNALS
            | kind::END_EXTERNALS
            | kind::SUP_SELF
            | kind::SUP_ADDIN
            | kind::SUP_SAME
            | kind::SUP_BOOK_SRC
            | kind::EXTERN_SHEET
            | kind::PLACEHOLDER_NAME
            | kind::CALC_PROP
            | kind::WEB_OPT
            | kind::BEGIN_PIVOT_CACHE_IDS
            | kind::END_PIVOT_CACHE_IDS
            | kind::BEGIN_PIVOT_CACHE_ID
            | kind::END_PIVOT_CACHE_ID
            | kind::BEGIN_SLICER_CACHE_IDS
            | kind::END_SLICER_CACHE_IDS
            | kind::BEGIN_SLICER_CACHE_ID
            | kind::END_SLICER_CACHE_ID
            | kind::BEGIN_TIMELINE_CACHE_IDS
            | kind::END_TIMELINE_CACHE_IDS
            | kind::BEGIN_TIMELINE_CACHE_ID
            | kind::END_TIMELINE_CACHE_ID,
        ) => Metadata,
        // WbFactoid, FileRecover, UserBookView, function groups, WbProp14,
        // WorkBookPr15, RevisionPtr and the calculation feature directory.
        (Book, k) if matches!(k.get(), 154 | 155 | 397 | 664..=666 | 1117 | 2091 | 3073 | 5095..=5097) => {
            Metadata
        },
        (Sheet | Table, kind::BEGIN_A_FILTER) => Address,
        (
            Sheet | Table,
            kind::END_A_FILTER
            | kind::BEGIN_FILTER_COLUMN
            | kind::END_FILTER_COLUMN
            | kind::BEGIN_FILTERS
            | kind::END_FILTERS
            | kind::FILTER
            | kind::COLOR_FILTER
            | kind::ICON_FILTER
            | kind::TOP10_FILTER
            | kind::DYNAMIC_FILTER
            | kind::BEGIN_CUSTOM_FILTERS
            | kind::END_CUSTOM_FILTERS
            | kind::CUSTOM_FILTER
            | kind::A_FILTER_DATE_GROUP_ITEM
            | kind::END_SORT_COND
            | kind::END_SORT_STATE,
        ) => Metadata,
        (Sheet | Table, kind::BEGIN_SORT_STATE | kind::BEGIN_SORT_COND) => Address,
        (Table, kind::BEGIN_LIST | kind::LIST_CC_FMLA | kind::LIST_TR_FMLA) => Address,
        (
            Table,
            kind::END_LIST
            | kind::BEGIN_LIST_COLS
            | kind::END_LIST_COLS
            | kind::BEGIN_LIST_COL
            | kind::END_LIST_COL
            | kind::BEGIN_LIST_XML_CPR
            | kind::END_LIST_XML_CPR
            | kind::TABLE_STYLE_CLIENT
            | kind::LIST14,
        ) => Metadata,
        (
            Sheet,
            kind::WS_PROP
            | kind::WS_DIM
            | kind::BEGIN_WS_VIEW
            | kind::PANE
            | kind::SEL
            | kind::COL_INFO
            | kind::MERGE_CELL
            | kind::BEGIN_COND_FORMATTING
            | kind::BEGIN_CF_RULE
            | kind::CFVO
            | kind::D_VAL
            | kind::H_LINK
            | kind::BRK
            | kind::CELL_WATCH
            | kind::BEGIN_SPARKLINE_GROUP
            | kind::SPARKLINE
            | kind::RANGE_PROTECTION
            | kind::RANGE_PROTECTION_ISO
            | kind::RANGE_PROTECTION14
            | kind::RANGE_PROTECTION_ISO14
            | kind::BEGIN_SCEN_MAN
            | kind::BEGIN_USER_SH_VIEWS
            | kind::BEGIN_CELL_IGNORE_ECS
            | kind::BEGIN_CELL_IGNORE_ECS14
            | kind::BEGIN_SMART_TAGS,
        ) => Address,
        (
            Sheet,
            kind::BEGIN_SHEET
            | kind::END_SHEET
            | kind::BEGIN_SHEET_DATA
            | kind::BEGIN_WS_VIEWS
            | kind::END_WS_VIEWS
            | kind::END_WS_VIEW
            | kind::WS_FMT_INFO
            | kind::BEGIN_COL_INFOS
            | kind::END_COL_INFOS
            | kind::SHEET_CALC_PROP
            | kind::SHEET_PROTECTION
            | kind::SHEET_PROTECTION_ISO
            | kind::BEGIN_MERGE_CELLS
            | kind::END_MERGE_CELLS
            | kind::PHONETIC_INFO
            | kind::END_COND_FORMATTING
            | kind::END_CF_RULE
            | kind::BEGIN_DATABAR
            | kind::END_DATABAR
            | kind::BEGIN_COLOR_SCALE
            | kind::END_COLOR_SCALE
            | kind::BEGIN_ICON_SET
            | kind::END_ICON_SET
            | kind::COLOR
            | kind::BEGIN_D_VALS
            | kind::END_D_VALS
            | kind::D_VAL_LIST
            | kind::PRINT_OPTIONS
            | kind::MARGINS
            | kind::PAGE_SETUP
            | kind::BEGIN_HEADER_FOOTER
            | kind::END_HEADER_FOOTER
            | kind::BEGIN_RW_BRK
            | kind::END_RW_BRK
            | kind::BEGIN_COL_BRK
            | kind::END_COL_BRK
            | kind::BIG_NAME
            | kind::BEGIN_CELL_WATCHES
            | kind::END_CELL_WATCHES
            | kind::END_CELL_IGNORE_ECS
            | kind::END_SCEN_MAN
            | kind::END_USER_SH_VIEWS
            | kind::DRAWING
            | kind::LEGACY_DRAWING
            | kind::LEGACY_DRAWING_HF
            | kind::BK_HIM
            | kind::BEGIN_LIST_PARTS
            | kind::END_LIST_PARTS
            | kind::LIST_PART
            | kind::BEGIN_SPARKLINE_GROUPS
            | kind::END_SPARKLINE_GROUPS
            | kind::BEGIN_SPARKLINES
            | kind::END_SPARKLINES
            | kind::END_SPARKLINE_GROUP,
        ) => Metadata,
        // BrtWsFmtInfoEx14.
        (Sheet, k) if k.get() == 1045 => Metadata,
        // BrtBeginSxSelect, BrtBeginUserShView, BrtDRef, BrtSlc,
        // BrtOleObject and BrtCellIgnoreEC cannot be relocated here.
        (Sheet, k) if matches!(k.get(), 307 | 423 | 499 | 504 | 639 | 649) => Unsupported,
        (Sheet, k) if matches!(k.get(), 308 | 424 | 497 | 498 | 502 | 503) => Metadata,
        (
            Sheet,
            kind::BEGIN_DXFS
            | kind::DXF
            | kind::END_DXFS
            | kind::END_D_CON
            | kind::END_OLE_OBJECTS
            | kind::BEGIN_PRULE
            | kind::END_PRULE
            | kind::BEGIN_PRF_ITEM
            | kind::END_PRF_ITEM
            | kind::BEGIN_PR_FILTERS
            | kind::END_PR_FILTERS
            | kind::BEGIN_PR_FILTER
            | kind::END_PR_FILTER
            | kind::BEGIN_COND_FORMATTINGS
            | kind::END_COND_FORMATTINGS
            | kind::END_COND_FORMATTING14
            | kind::END_CF_RULE14
            | kind::BEGIN_DATABAR14
            | kind::END_DATABAR14
            | kind::COLOR14
            | kind::CF_RULE_EXT
            | kind::BEGIN_SLICERS_EX
            | kind::END_SLICERS_EX
            | kind::BEGIN_SLICER_EX
            | kind::END_SLICER_EX
            | kind::BEGIN_TIMELINES_EX
            | kind::END_TIMELINES_EX
            | kind::BEGIN_TIMELINE_EX
            | kind::END_TIMELINE_EX,
        ) => Metadata,
        (Data, kind::TABLE)
        | (
            Sheet,
            kind::D_VAL14
            | kind::BEGIN_COND_FORMATTING14
            | kind::BEGIN_CF_RULE14
            | kind::CFVO14
            | kind::BEGIN_D_CON
            | kind::BEGIN_OLE_OBJECTS
            | kind::BEGIN_ACTIVE_X_CONTROLS,
        ) => Unsupported,
        _ => Unknown,
    }
}
