//! Fresh legacy Word package authoring.
//!
//! [`Builder`] stages semantic DOC content and [`Builder::build`] publishes a
//! validated [`crate::Package`].  Publication and byte output belong to the
//! package owner; the builder deliberately has no save or stream methods.

//! ```
//! let mut builder = litchi_doc::Builder::new();
//! builder.add_paragraph("Hello from DOC")?;
//! let mut package = builder.build()?;
//! let bytes = package.to_bytes()?;
//! assert!(!bytes.is_empty());
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

pub use crate::writer::Builder;

use crate::{
    Package, body_text,
    package::edit::{EditOptions, Result},
};
use litchi_core::Position;

/// Final layout edits to a freshly authored DOC, before publishing its package.
#[doc(hidden)]
pub struct Finalizer {
    state: FinalizerState,
    options: EditOptions,
    pending_sections: bool,
}

enum FinalizerState {
    Built(Package),
    Editing(Box<body_text::Edit>),
}

impl Builder {
    /// Assemble a fresh DOC whose equations and page setup will be finalized together.
    #[doc(hidden)]
    pub fn into_finalizer(mut self) -> std::result::Result<Finalizer, crate::writer::WriteError> {
        let package = self.build()?;
        Ok(Finalizer {
            options: package.retained_edit_options(),
            state: FinalizerState::Built(package),
            pending_sections: false,
        })
    }
}

impl Finalizer {
    fn edit(state: FinalizerState) -> Result<Box<body_text::Edit>> {
        match state {
            FinalizerState::Built(package) => Ok(Box::new(package.into_authored_edit()?)),
            FinalizerState::Editing(edit) => Ok(edit),
        }
    }

    /// Insert an embedded equation at the paragraph's UTF-16 offset, retaining
    /// its CFB layout as the base of subsequent insertions.
    pub fn insert_equation(
        mut self,
        position: Position,
        offset: u32,
        kind: crate::EquationKind,
        content: &crate::EquationContent,
    ) -> Result<Self> {
        let mut edit = Self::edit(self.state)?;
        if self.pending_sections {
            edit.publish_authored_sections()?;
            self.pending_sections = false;
        }
        edit.insert_equation(position, offset, kind, content)?;
        edit.continue_after_authored_equation()?;
        self.state = FinalizerState::Editing(edit);
        Ok(self)
    }

    /// Append the section's updated layout to the staged native streams.
    pub fn set_section_values(
        mut self,
        section: Position,
        values: &[body_text::SectionValue],
    ) -> Result<Self> {
        let mut edit = Self::edit(self.state)?;
        self.pending_sections |= edit.stage_authored_section(section, values)?;
        self.state = FinalizerState::Editing(edit);
        Ok(self)
    }

    /// Publish and validate the completed Word document.
    pub fn finish(self) -> Result<Package> {
        match self.state {
            FinalizerState::Built(package) => Ok(package),
            FinalizerState::Editing(edit) => {
                let validated = edit.finish_authored(self.pending_sections)?;
                let package = Package::from_validated_ole(
                    validated.ole,
                    validated.document,
                    Default::default(),
                    Default::default(),
                    true,
                )?;
                Ok(package.with_edit_options(&self.options))
            },
        }
    }
}
