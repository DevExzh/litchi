impl super::node::Node<'_> {
    pub(crate) fn content(&self) -> crate::Result<Option<crate::extract::Content>> {
        use super::{XlsbOwner, features::Data, node::Item};
        use crate::extract::Content;
        let Item::Feature(feature) = self.item() else {
            return Ok(None);
        };
        let Data::Drawing(drawing) = &feature.data else {
            return Ok(None);
        };
        let Some(image) = drawing.original_image_part() else {
            return Ok(None);
        };
        let uri = litchi_opc::PackURI::new(image).map_err(litchi_opc::OpcError::from)?;
        let owner = &self.file().0.owner;
        owner.finish(|| {
            match owner {
                XlsbOwner::Eager(p) => Content::eager(p.opc_package(), &uri),
                XlsbOwner::Source(p) => Content::source(p.workbook().source_backed_package(), &uri),
            }
            .map(Some)
        })
    }
}
