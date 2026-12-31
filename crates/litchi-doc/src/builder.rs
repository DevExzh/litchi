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
    Assembled(Assembled),
    Editing(Box<body_text::Edit>),
}

/// The writer's original physical layout, before final section and object edits.
pub(crate) struct Assembled {
    bytes: Vec<u8>,
    open_options: crate::OpenOptions,
    authored_protection: Option<crate::parts::protection::ProtectionPolicy>,
}

impl Assembled {
    pub(crate) fn new(
        bytes: Vec<u8>,
        open_options: crate::OpenOptions,
        protected: bool,
    ) -> crate::Result<Self> {
        let authored_protection = if protected {
            let authorization = crate::parts::protection::ProtectionAuthorization::audited(
                "litchi-doc writer",
                "authored protection metadata",
            )
            .map_err(|error| crate::Error::InvalidFormat(error.to_string()))?;
            Some(crate::parts::protection::ProtectionPolicy::allow_protected(
                authorization,
            ))
        } else {
            None
        };
        Ok(Self {
            bytes,
            open_options,
            authored_protection,
        })
    }

    pub(crate) fn open(self) -> crate::Result<Package> {
        let package = Package::from_owned_bytes(self.bytes, self.open_options)?;
        Ok(match self.authored_protection {
            Some(policy) => {
                package.with_edit_options(&EditOptions::new().protection_policy(policy))
            },
            None => package,
        })
    }
}

impl Builder {
    /// Assemble a fresh DOC whose equations and page setup will be finalized together.
    #[doc(hidden)]
    pub fn into_finalizer(mut self) -> std::result::Result<Finalizer, crate::writer::WriteError> {
        let assembled = self.assemble()?;
        Ok(Finalizer {
            options: EditOptions::new()
                .protection_policy(assembled.authored_protection.clone().unwrap_or_default()),
            state: FinalizerState::Assembled(assembled),
            pending_sections: false,
        })
    }
}

impl Finalizer {
    fn edit(state: FinalizerState) -> Result<Box<body_text::Edit>> {
        match state {
            FinalizerState::Assembled(assembled) => {
                // Use the normal credential-aware open for password-encrypted writer output.
                if assembled.open_options.credential().is_some() {
                    let package = assembled.open()?;
                    return Ok(Box::new(
                        package
                            .body_snapshot(&package.retained_edit_options())?
                            .edit()?,
                    ));
                }
                let options = body_text::OpenOptions::default()
                    .source_limits(assembled.open_options.source_limits_value())
                    .protection_policy(assembled.authored_protection.unwrap_or_default());
                Ok(Box::new(body_text::Edit::open_authored(
                    assembled.bytes,
                    options,
                )?))
            },
            FinalizerState::Editing(edit) => Ok(edit),
        }
    }

    /// Insert an embedded equation at the paragraph's UTF-16 offset, retaining
    /// its CFB layout as the base of subsequent insertions. `false` means that
    /// the place takes no equation, and the document is as before.
    pub fn insert_equation(
        mut self,
        position: Position,
        offset: u32,
        kind: crate::EquationKind,
        content: &crate::EquationContent,
    ) -> Result<(Self, bool)> {
        let mut edit = Self::edit(self.state)?;
        if self.pending_sections {
            edit.publish_authored_sections()?;
            self.pending_sections = false;
        }
        // Every refusal comes before the first change to the document.
        let inserted = match edit.insert_equation_field(position, offset, kind, content, true) {
            Ok(_) => {
                edit.continue_after_authored_equation()?;
                true
            },
            Err(body_text::Error::Refused(_)) => false,
            Err(error) => return Err(error.into()),
        };
        self.state = FinalizerState::Editing(edit);
        Ok((self, inserted))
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
            FinalizerState::Assembled(assembled) => Ok(assembled.open()?),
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
