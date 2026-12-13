#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_codepage::Page;

fuzz_target!(|data: &[u8]| {
    let Some((&choice, bytes)) = data.split_first() else {
        return;
    };
    if bytes.len() > 4096 {
        return;
    }
    let pages = [437, 932, 936, 950, 1251, 1252, 65001];
    let id = pages[usize::from(choice) % pages.len()];
    let page = match Page::require(id) {
        Ok(page) => page,
        Err(error) => {
            assert_eq!(error, litchi_codepage::Error::Unsupported(id));
            return;
        },
    };
    let (recovered, had_errors) = page.recover(bytes);
    assert_eq!(page.decode_lossy(bytes), recovered);
    if !had_errors {
        assert_eq!(page.decode(bytes).unwrap(), recovered);
    }
});
