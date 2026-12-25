//! Opacity of the fill and bevel of a table cell.
use super::shape_3d::Bevel;
use super::shape_style::{opacity, unsupported};
use super::{ChildChange, Result, Splices, child, drawing_children, qualified, root};
use quick_xml::name::NamespaceResolver;

/// Changes to the look of a table cell. An absent field leaves the property
/// alone, an inner `None` removes it.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct CellStyle {
    /// Opacity of the fill in thousandths of a percent.
    pub opacity: Option<Option<u32>>,
    /// Bevel of the cell. Removing it removes the whole `a:cell3D` element,
    /// whose light and material have no use without a bevel.
    pub bevel: Option<Option<Bevel>>,
}

impl CellStyle {
    /// Rewrite the `a:tcPr` element `xml`.
    pub(super) fn apply(
        &self,
        xml: Vec<u8>,
        prefix: &[u8],
        scope: &NamespaceResolver,
        strict: bool,
    ) -> Result<Vec<u8>> {
        let mut xml = xml;
        if let Some(bevel) = self.bevel {
            let node = root(&xml)?;
            let kids = drawing_children(&xml, &node, Some(scope))?;
            let cell = child(&xml, &kids, b"cell3D").map(|kid| &xml[kid.span.clone()]);
            let bytes = match (bevel, cell) {
                (None, _) => None,
                (Some(bevel), None) => {
                    let name = qualified(prefix, "cell3D");
                    let bevel = bevel.xml(prefix, "bevel");
                    Some([b"<", name.as_slice(), b">", &bevel, b"</", &name, b">"].concat())
                },
                (Some(bevel), Some(cell)) => {
                    let node = root(cell)?;
                    let inner = super::element_scope(&xml, &root(&xml)?, scope)?;
                    let kids = drawing_children(cell, &node, Some(&inner))?;
                    let old = child(cell, &kids, b"bevel").map(|kid| &cell[kid.span.clone()]);
                    let new = (node.prefix(cell), "bevel");
                    Some(super::rewrite_scoped_properties(
                        cell,
                        &[],
                        &[ChildChange {
                            rank: 0,
                            bytes: Bevel::replace(Some(bevel), old, new),
                        }],
                        |name| u8::from(name != b"bevel"),
                        Some(&inner),
                    )?)
                },
            };
            let change = [ChildChange { rank: 6, bytes }];
            xml = super::rewrite_scoped_properties(
                &xml,
                &[],
                &change,
                super::tcpr_rank,
                Some(scope),
            )?;
        }
        if let Some(alpha) = self.opacity {
            let node = root(&xml)?;
            let mut splices = Splices::new();
            opacity(&xml, &node, scope, alpha, strict, &mut splices)?;
            if splices.0.is_empty() && alpha.is_some() {
                return Err(unsupported(
                    "opacity",
                    "opacity requires a cell with a color or gradient fill",
                ));
            }
            xml = splices.apply(&xml)?;
        }
        Ok(xml)
    }
}
