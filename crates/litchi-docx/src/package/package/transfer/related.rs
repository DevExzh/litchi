//! Same-document copies reuse image parts. Editable objects and hyperlinks
//! get independent targets, even when another relationship is equivalent.
use super::{Package, TransactionError, TransferRefusal, copy_relationship_closure};
use litchi_opc::{OpcPackage, TargetMode};

impl Package {
    /// Copy the main relationship of a chart, embedded file or link into
    /// this package's staged OPC graph.
    ///
    /// # Errors
    /// Refuses a missing relationship, an unsupported target or an
    /// incomplete or oversized dependency graph.
    #[doc(hidden)]
    pub fn copy_main_relationship(
        &self,
        candidate: &mut OpcPackage,
        id: &str,
    ) -> Result<String, TransactionError> {
        let main = self.opc.main_document_part().map_err(crate::Error::from)?;
        let edge = main.rels().get(id).ok_or_else(|| {
            TransactionError::Transfer(TransferRefusal::MissingDonorRelationship(id.to_owned()))
        })?;
        let kind = edge.reltype().rsplit('/').next().unwrap_or_default();
        if kind == "hyperlink" || (kind == "oleObject" && edge.is_external()) {
            let rels = candidate
                .get_part_mut(main.partname())
                .map_err(crate::Error::from)?
                .rels_mut();
            let mut n = rels.len() + 1;
            while rels.get(&format!("rId{n}")).is_some() {
                n += 1;
            }
            let fresh = format!("rId{n}");
            rels.try_add_relationship(
                edge.reltype().to_owned(),
                edge.target_ref().to_owned(),
                fresh.clone(),
                if edge.is_external() {
                    TargetMode::External
                } else {
                    TargetMode::Internal
                },
            )
            .map_err(crate::Error::from)?;
            return Ok(fresh);
        }
        if edge.is_external() || !matches!(kind, "chart" | "chartEx" | "package" | "oleObject") {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "copy relationship",
                "copy this drawing in Word to preserve its related parts",
            )
            .into());
        }
        copy_relationship_closure(&self.opc, candidate, main.partname(), edge)
    }
}
