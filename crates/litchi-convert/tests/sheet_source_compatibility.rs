//! Downstream source compatibility for the workbook authoring and BIFF projections.
#![cfg(feature = "sheet")]

use litchi_xls::sheet_features as xls;
use litchi_xlsx::authoring as xlsx;

// Exhaustive destructuring checks for added fields and the literal checks the
// visibility of each field, just as an external caller would construct it.
macro_rules! literal {
    ($path:path; $($field:ident),+ $(,)?) => {{
        use $path as Model;
        fn rebuild(model:Model)->Model {
            let Model {$($field),+}=model;
            Model {$($field),+}
        }
        let _:fn(Model)->Model=rebuild;
    }};
}

#[test]
fn existing_literals_and_rules_stay_exhaustive() {
    literal!(xlsx::Sheet; name, kind, visibility, tab_color, cells, rows, columns, merges, default_row_height, default_column_width, outline_below, outline_right, view, hyperlinks, comments, page_setup, protection, autofilter, validations, conditional_formats);
    literal!(xlsx::Workbook; sheets, active_sheet, first_visible_sheet, date1904, names, styles, strings, external_books, properties, protection, palette, theme_colors);
    literal!(litchi_xls::builder::Chart; x, y, width, height, sheet_properties, plot_area_present, title, series, groups, axes, legend, cached_values, formatting, data_labels, unknown_records);
    literal!(xls::Features; notes, hyperlinks, drawings, formats, validations, auto_filter, row_breaks, column_breaks);
    literal!(xls::Drawing; kind, object_id, shape_id, shape_type, name, description, text, anchor, rotation, flip_h, flip_v, fill, line, image);
    literal!(xls::ColorScale; points);
    literal!(xls::DataBar; color, min, max, min_length, max_length, show_value);
    literal!(xls::IconSet; icon_set, reverse, show_value, thresholds);

    fn tag(rule: &xlsx::CfRule) -> u8 {
        match rule {
            xlsx::CfRule::CellIs { .. } => 0,
            xlsx::CfRule::Expression(_) => 1,
            xlsx::CfRule::Top { .. } => 2,
        }
    }
    assert_eq!(
        tag(&xlsx::CfRule::Top {
            top: true,
            percent: false,
            rank: 10
        }),
        2
    );
}

#[test]
fn all_still_selects_every_feature_of_the_legacy_projection() {
    use xls::FeatureSet as F;
    assert_eq!(
        F::ALL,
        F::NOTES
            | F::HYPERLINKS
            | F::DRAWINGS
            | F::FORMATS
            | F::VALIDATIONS
            | F::AUTO_FILTER
            | F::PAGE_BREAKS
    );
    let bytes = include_bytes!("../../../test-data/spreadsheet-drawings/freeform.xls");
    let book = litchi_xls::Package::from_bytes(bytes).unwrap();
    let reader = book.sheet_feature_reader().unwrap();
    let records = reader.worksheet(0).unwrap();
    assert!(
        records
            .features(F::ALL)
            .unwrap()
            .drawings
            .iter()
            .any(|d| d.image.is_some())
    );
    assert!(
        records
            .drawing_content()
            .drawings
            .iter()
            .any(|d| d.geometry.is_some())
    );
}
