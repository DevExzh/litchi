//! The package used by the media replacement and lifecycle targets.

use std::sync::OnceLock;

pub(super) fn bytes() -> &'static [u8] {
    static PACKAGE: OnceLock<Vec<u8>> = OnceLock::new();
    PACKAGE.get_or_init(|| super::fixture::synthetic_package().expect("shared media fixture"))
}
