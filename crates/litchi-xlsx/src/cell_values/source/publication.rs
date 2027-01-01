//! The source-backed splice audits both endpoints of each changed XML part
//! as UTF-8. Give it the decoded original for a transcoded worksheet, while
//! keeping the actual source archive on the patch for exact undo.

use super::{Result, Snapshot, SourceBackedPackage};
use crate::raw::worksheet::encoding;
use std::borrow::Cow;
use std::sync::Arc;

pub(super) fn source(
    package: &SourceBackedPackage,
    before: &[Snapshot],
    after: &[Snapshot],
) -> Result<SourceBackedPackage> {
    let mut normalized = None;
    for (old, new) in before.iter().zip(after) {
        let xml = old.source_xml();
        if std::ptr::eq(xml, new.source_xml()) {
            continue;
        }
        let Cow::Owned(decoded) = encoding::utf8(xml)? else {
            continue;
        };
        let owner = match &mut normalized {
            Some(owner) => owner,
            None => normalized.insert(package.to_opc_package_preserving_source()?),
        };
        owner.try_replace_owned_xml_part_bytes(
            old.worksheet_part_name(),
            xml,
            Arc::new(decoded),
        )?;
    }
    let Some(owner) = normalized else {
        return Ok(package.clone());
    };
    let mut bytes = Vec::new();
    owner.write_to(&mut bytes)?;
    drop(owner);
    package.check_execution()?;
    package.source_version()?;
    Ok(SourceBackedPackage::from_vec(
        bytes,
        package.read_limits(),
        package.cache_limits(),
        package.execution_context(),
    )?)
}
