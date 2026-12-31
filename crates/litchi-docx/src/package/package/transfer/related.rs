//! Same-document copies reuse image parts. Editable objects and hyperlinks
//! get independent targets, even when another relationship is equivalent.
use super::{Package, TransactionError, TransferRefusal, copy_internal_target};
use litchi_opc::{OpcPackage, PackURI};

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
        self.copy_relationship(candidate, None, None, id)
    }

    /// Resolve a story to the part that owns its relationships.
    ///
    /// # Errors
    /// Refuses missing or malformed part names.
    #[doc(hidden)]
    pub fn copy_part_name(&self, story: crate::image::Story<'_>) -> crate::Result<PackURI> {
        let main = self.opc.main_document_part()?;
        story
            .read(main.rels(), |part| {
                Ok(Some(part.unwrap_or(main.partname()).clone()))
            })?
            .ok_or_else(|| crate::Error::PartNotFound("story".to_owned()))
    }

    /// Copy a relationship between stories of this document. An omitted
    /// part name selects the main document.
    ///
    /// # Errors
    /// Refuses missing parts and unsupported or incomplete dependencies.
    #[doc(hidden)]
    pub fn copy_relationship(
        &self,
        candidate: &mut OpcPackage,
        from: Option<&PackURI>,
        to: Option<&PackURI>,
        id: &str,
    ) -> Result<String, TransactionError> {
        let main = self.opc.main_document_part().map_err(crate::Error::from)?;
        let donor = match from {
            Some(name) => self.opc.get_part(name).map_err(crate::Error::from)?,
            None => main,
        };
        let destination = to.unwrap_or(main.partname());
        let edge = donor.rels().get(id).ok_or_else(|| {
            TransactionError::Transfer(TransferRefusal::MissingDonorRelationship(id.to_owned()))
        })?;
        let kind = edge.reltype().rsplit('/').next().unwrap_or_default();
        // A link points at an existing resource. Never open or copy its target.
        let target = if edge.is_external() || matches!(kind, "hyperlink" | "subDocument" | "image")
        {
            if edge.is_external() || donor.partname() == destination {
                edge.target_ref().to_owned()
            } else {
                let part = edge.target_partname().map_err(crate::Error::from)?;
                let mut target = part.relative_ref(destination.base_uri());
                target.push_str(&edge.target_ref()[edge.target_path().len()..]);
                target
            }
        } else if matches!(kind, "chart" | "chartEx" | "package" | "oleObject") {
            copy_internal_target(&self.opc, candidate, destination, edge)?
        } else {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "copy relationship",
                "copy this content in Word to preserve its related parts",
            )
            .into());
        };
        let rels = candidate
            .get_part_mut(destination)
            .map_err(crate::Error::from)?
            .rels_mut();
        let mut n = rels.len() + 1;
        while rels.get(&format!("rId{n}")).is_some() {
            n += 1;
        }
        let fresh = format!("rId{n}");
        rels.try_add_relationship(
            edge.reltype().to_owned(),
            target,
            fresh.clone(),
            edge.target_mode(),
        )
        .map_err(crate::Error::from)?;
        Ok(fresh)
    }
}
