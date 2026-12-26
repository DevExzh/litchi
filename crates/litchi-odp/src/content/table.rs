//! Default frame and track sizes for typed tables.
use super::{
    StyleDependency, Table, add_object, inject_automatic_styles, plan_style_names, replace_object,
};
use litchi_core::Result;
use litchi_odf_common::core::OwnedPackage;

impl Table {
    pub(super) fn place(
        &self,
        source: &OwnedPackage,
        content: &str,
        page: Option<usize>,
        name: &str,
    ) -> Result<String> {
        // The drawing frame and its tracks are independent sizes in Impress.
        let sizes = [("column", "width", 5), ("row", "height", 2)];
        let requests = sizes.map(|(axis, _, _)| StyleDependency {
            name: format!("Grid-{axis}"),
            xml: String::new(),
        });
        let names = plan_style_names(source, content, &requests)?;
        let mut defs = String::new();
        for ((axis, measure, cm), (_, style)) in sizes.iter().zip(&names) {
            defs.push_str(&format!(r#"<style:style xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" style:name="{style}" style:family="table-{axis}"><style:table-{axis}-properties style:{axis}-{measure}="{cm}cm"/></style:style>"#));
        }
        let xml = self.grid_xml(
            &names[0].1,
            &names[1].1,
            self.rows[0].len() * sizes[0].2,
            self.rows.len() * sizes[1].2,
        )?;
        let styled = inject_automatic_styles(content, &defs)?;
        match page {
            Some(index) => add_object(&styled, index, super::ObjectKind::Table, name, &xml),
            None => replace_object(&styled, super::ObjectKind::Table, name, self.name(), &xml),
        }
    }
}
