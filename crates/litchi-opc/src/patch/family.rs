//! Format-local patch wrappers and edit results.

/// Declare the reversible patch of a package edit family.
///
/// Format crates provide the inner patch and package types, which own
/// validation, retention accounting and publication.
#[macro_export]
macro_rules! graph_family {
    ($what:literal, $patch:ty $(, #[$attr:meta])*) => {
        #[doc = concat!("The exact, reversible part-level change of a ", $what, " edit.")]
        #[derive(Clone, Default, PartialEq)]
        $(#[$attr])*
        pub struct Patch(pub(crate) $patch);

        impl Patch {
            /// Whether the patch changes nothing.
            #[must_use]
            pub fn is_noop(&self) -> bool {
                self.0.is_noop()
            }

            /// The reverse patch.
            #[must_use]
            pub fn inverse(&self) -> Self {
                Self(self.0.inverse())
            }

        }
    };
    ($what:literal, $patch:ty, $package:ty, $staged:ty, $error:ty) => {
        $crate::graph_family!($what, $patch);
        impl std::fmt::Debug for Patch {
            fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
                formatter.debug_tuple("Patch").field(&self.0).finish()
            }
        }

        #[doc = concat!("A published ", $what, " change: the new package, its patch and diagnostics.")]
        pub type Commit = litchi_core::edit::Commit<$package, Patch>;

        pub use litchi_core::edit::Diagnostics;

        #[doc = concat!("The error of the ", $what, " family: the crate's error.")]
        pub type Error = $error;

        #[doc = concat!("Result of the ", $what, " family.")]
        pub(crate) type Result<T> = std::result::Result<T, Error>;

        #[allow(dead_code, reason = "a family with its own publication path commits without staging")]
        fn commit_staged(staged: $staged) -> Result<Commit> {
            let (package, patch, diagnostics) = staged.commit()?;
            Ok(Commit::new(package, Patch(patch), diagnostics))
        }

        fn apply_patch(
            package: &$package,
            patch: &Patch,
            operation: &'static str,
        ) -> Result<Commit> {
            let (package, diagnostics) = package.apply_graph_patch(&patch.0, operation)?;
            Ok(Commit::new(package, patch.clone(), diagnostics))
        }
    };
    ($what:literal, $patch:ty, $package:ty) => {
        $crate::graph_family!($what, $patch, #[derive(Debug, Eq)]);
        impl Patch {
            /// The semantic payload retained by this reversible patch.
            #[must_use]
            pub fn retained_bytes(&self) -> usize {
                self.0.retained_bytes()
            }
        }

        #[doc = concat!("What a committed ", $what, " edit changed.")]
        #[derive(Debug, Clone, Copy, PartialEq, Eq)]
        pub struct Diagnostics {
            parts: usize,
        }

        impl Diagnostics {
            /// Whether the edit changed the package.
            #[must_use]
            pub const fn changed(&self) -> bool {
                self.parts > 0
            }

            /// The number of package parts the edit added, changed or
            /// removed.
            #[must_use]
            pub const fn parts(&self) -> usize {
                self.parts
            }
        }

        #[doc = concat!("The result of a ", $what, " edit's `commit`.")]
        #[derive(Debug)]
        pub struct Commit {
            package: $package,
            patch: Patch,
            diagnostics: Diagnostics,
        }

        impl Commit {
            pub(crate) fn new(
                (package, patch): ($package, $patch),
            ) -> Self {
                let diagnostics = Diagnostics {
                    parts: patch.parts(),
                };
                Self {
                    package,
                    patch: Patch(patch),
                    diagnostics,
                }
            }

            /// The package after the edit.
            #[must_use]
            pub const fn package(&self) -> &$package {
                &self.package
            }

            /// Consume the commit into the package after the edit.
            #[must_use]
            pub fn into_package(self) -> $package {
                self.package
            }

            /// The exact, reversible patch.
            #[must_use]
            pub const fn patch(&self) -> &Patch {
                &self.patch
            }

            /// What the edit changed.
            #[must_use]
            pub const fn diagnostics(&self) -> &Diagnostics {
                &self.diagnostics
            }

            /// Consume the commit into the package and the patch.
            #[must_use]
            pub fn into_parts(self) -> ($package, Patch) {
                (self.package, self.patch)
            }
        }
    };
}
