//! Drawing click targets are independent of an image's resource URL.
use super::Odp;
use litchi_odp::scene::{Object, parts::shape_click};

pub(super) fn link(file: &Odp, object: &Object) -> Option<String> {
    let click = shape_click(file.content_xml().ok()?, object)?;
    super::parts::click_link(file.scene().ok()?, &click)
}
