//! Transaction commit and incremental package emission.

mod finish;

pub(super) use finish::finish;
pub(crate) use finish::write_bounded;
