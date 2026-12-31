//! Native equations use a display group when they occupy a whole paragraph.
use super::{Category, Location, Reason, Result, Write, Writer, io_error};

impl Writer<'_, '_, '_> {
    pub(super) fn math(&mut self, latex: &str, display: bool) -> Result<()> {
        let limits = &self.rec.options().equation_limits;
        let native = crate::rtf_equation::encode(latex, display, limits, &mut |c| {
            u16::try_from(*self.res.colors.get(&[c.r, c.g, c.b])?).ok()
        });
        if let Some((bytes, approximate)) = native {
            if approximate {
                self.rec.degraded(
                    Category::Equations,
                    Location::Document,
                    Reason::Approximated,
                )?;
            }
            self.out.write_all(&bytes).map_err(io_error)
        } else {
            self.rec.degraded(
                Category::Equations,
                Location::Document,
                Reason::FlattenedToText,
            )?;
            self.text(latex)
        }
    }
}
