//! Unbind every connector end that loses its target in one slide rewrite.
use super::{Edit, invalid};
use crate::Result;
use crate::opened::{geometry, mixed, property_guard};
use crate::shape::{Scene, Shape};
use litchi_core::Position;

impl Edit {
    /// Detach the indicated start and end bindings in scene order. Leave
    /// connector geometry and the bindings at the other ends untouched.
    ///
    /// # Errors
    /// Returns an error for a missing connector or ambiguous markup.
    #[doc(hidden)]
    pub fn detach_connectors(
        &mut self,
        slide: usize,
        ends: &[(Position, [bool; 2])],
    ) -> Result<()> {
        let part = self.resolve_slide(slide.into())?.part_name;
        let xml = self.working.get_part(&part)?.blob();
        let limits = self.semantic_limits().shape();
        let scene = Scene::read(xml, limits)?;
        let targets = mixed::Targets::new(&scene, xml)?;
        let mut edits = Vec::with_capacity(ends.len());
        for &(position, removed) in ends {
            let target = targets.direct(scene.at(position.get())?, "detach_connectors")?;
            if !matches!(target, Shape::Connector(_)) {
                return Err(invalid("expected a connector to detach"));
            }
            let sites = removed.map(|end| end.then_some(None));
            targets.connector(target, sites)?;
            edits.push(property_guard::connection_edit(
                xml,
                target.span()?.range(xml.len())?,
                sites,
                "",
            )?);
        }
        let next = geometry::emit_replacements(xml, &edits, limits.output_bytes())?;
        Scene::read(&next, limits)?;
        self.working.get_part_mut(&part)?.set_blob(next);
        self.preserve_timing(&part);
        Ok(())
    }
}
