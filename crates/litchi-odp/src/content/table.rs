//! Default frame and track sizes for typed tables.
use super::{
    OFFICE_NS, StyleDependency, Table, add_object, locate_matching_elements, plan_style_names,
    replace_object, splice,
};
use litchi_core::Result;
use litchi_odf_common::{core::OwnedPackage, drawing::style::StartTag};

// Re-resolve style names in the destination on replay. Keep the renderer with
// the typed edit, so unrelated scene edits need no rich table serializer.
pub(crate) type Placement = dyn Fn(&OwnedPackage, &str) -> Result<String>
    + Send
    + Sync
    + std::panic::UnwindSafe
    + std::panic::RefUnwindSafe;

impl Table {
    pub(crate) fn placement(&self, page: Option<usize>, name: &str) -> super::Operation {
        let table = self.clone();
        let name = name.to_owned();
        super::Operation::PutTable(std::sync::Arc::new(move |source, content| {
            table.place(source, content, page, &name)
        }))
    }

    fn place(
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
        let styled = add_grid_styles(content, &defs)?;
        match page {
            Some(index) => add_object(&styled, index, super::ObjectKind::Table, name, &xml),
            None => replace_object(&styled, super::ObjectKind::Table, name, self.name(), &xml),
        }
    }
}

// Automatic styles are optional. Insert before the body when the source has none.
fn add_grid_styles(xml: &str, defs: &str) -> Result<String> {
    let styles = locate_matching_elements(xml, OFFICE_NS, &[b"automatic-styles"])?;
    if let Some(owner) = styles.first() {
        if let Some(end) = xml[owner.start..owner.end].rfind("</") {
            let at = owner.start + end;
            return splice(xml, at, at, defs);
        }
        let tag = StartTag::parse(&xml[owner.start..owner.end])?;
        let open = tag.write(&[], false, false);
        return splice(
            xml,
            owner.start,
            owner.end,
            &format!("{open}{defs}</{}>", tag.name),
        );
    }
    let bodies = locate_matching_elements(xml, OFFICE_NS, &[b"body"])?;
    let Some(body) = bodies.first() else {
        return super::invalid("ODP content has no office body");
    };
    splice(
        xml,
        body.start,
        body.start,
        &format!(
            r#"<office:automatic-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0">{defs}</office:automatic-styles>"#
        ),
    )
}
