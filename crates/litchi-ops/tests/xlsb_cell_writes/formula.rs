//! Setting the printed formula must not store the renderer's extra grouping.

use super::{A1, SECOND_A1, cell_property, fixture, open_owner};
use litchi_ops::{Key, props};

#[test]
fn setting_the_printed_formula_preserves_the_original_tokens() {
    for eager in [false, true] {
        let file = open_owner(&fixture(), eager);
        let written = file
            .set(A1, props! {Key::wire("formula") => "2^-3^2"})
            .unwrap();
        let bytes = written.to_bytes().unwrap();
        let book = open_owner(&bytes, eager);
        let displayed = cell_property(&book, A1, "formula").unwrap();
        let props = || props! {Key::wire("formula") => displayed.as_str()};
        let once = book.set(A1, props()).unwrap();
        let twice = once.set(A1, props()).unwrap();
        assert_eq!(bytes, twice.to_bytes().unwrap());
        assert_eq!(cell_property(&twice, SECOND_A1, "formula"), None);
    }
}
