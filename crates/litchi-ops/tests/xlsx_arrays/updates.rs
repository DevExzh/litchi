//! Array ownership and cache consistency across cell edit paths.
use super::*;
use litchi_ops::import::Options;

#[test]
fn delimited_import_checks_even_equal_followers_before_formatting() {
    let book = inputs()
        .set("/Sheet1/A2", props! { Key::wire("value") => 22646 })
        .unwrap()
        .set(
            "/Sheet1/B1:B2",
            props! { Key::wire("arrayformula") => "A1:A2*2" },
        )
        .unwrap();
    let before = book.to_bytes().unwrap();
    for (options, separator) in [(Options::csv(), ","), (Options::tsv(), "\t")] {
        for field in ["2024-01-01", "2024-01-01T00:00:00", "45292", "12"] {
            let data = format!("99{separator}{field}\n");
            let err = book
                .import("/Sheet1/A2", data.as_bytes(), &options)
                .err()
                .expect("partial array");
            assert!(
                err.message().contains("range-scoped formula"),
                "{}",
                err.message()
            );
            assert_eq!(book.to_bytes().unwrap(), before);
        }
    }
}
