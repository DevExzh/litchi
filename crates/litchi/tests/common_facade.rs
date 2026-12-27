//! Common exports coexist with downstream sorting utilities.

mod utilities {
    pub mod sort {
        pub const ORDER: [usize; 2] = [0, 1];
    }
}

#[test]
fn glob_import_leaves_sort_to_the_caller() {
    use litchi::common::*;
    use utilities::*;

    let formats = [FileFormat::Doc, FileFormat::Docx];
    assert_eq!(formats[sort::ORDER[0]], FileFormat::Doc);
}
