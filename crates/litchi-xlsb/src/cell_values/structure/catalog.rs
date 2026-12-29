//! Dependencies of the complete workbook tab catalog.

use super::{Result, Workbook};
use litchi_opc::OpcPackage;

pub(super) fn candidate(workbook: &Workbook, chain: bool) -> Result<OpcPackage> {
    let mut package = workbook.package.clone();
    if chain {
        crate::calculation_chain::invalidate(
            &mut package,
            workbook.semantic_limits().calculation_chain_value(),
        )?;
    }
    Ok(package)
}
