//! Copy-on-write staging for edits that record either a write set or the whole graph.

use std::collections::BTreeSet;

use crate::{OpcPackage, PackURI};

/// Detached graph and physical part names touched by an edit.
///
/// The caller owns the immutable source. Pass the same source throughout one
/// edit so removed parts can still be identified by their stored names.
#[derive(Clone, Debug, Default)]
pub struct Staged {
    graph: Option<OpcPackage>,
    touched: BTreeSet<String>,
    all: bool,
}

impl Staged {
    /// Borrow the working graph or, before the first change, the source.
    pub fn opc<'a>(&'a self, source: &'a OpcPackage) -> &'a OpcPackage {
        self.graph.as_ref().unwrap_or(source)
    }

    /// Check the working graph's signature policy before detaching it.
    /// Record changed part names with [`Self::touch`].
    ///
    /// # Errors
    /// Propagates a refusal from the format's signature check.
    pub fn opc_mut<E>(
        &mut self,
        source: &OpcPackage,
        ensure_unsigned: fn(&OpcPackage) -> Result<(), E>,
    ) -> Result<&mut OpcPackage, E> {
        ensure_unsigned(self.opc(source))?;
        Ok(self.graph.get_or_insert_with(|| source.clone()))
    }

    /// Remember the physical member name even for an alias or a removal.
    pub fn touch(&mut self, source: &OpcPackage, name: &PackURI) {
        let stored = self
            .opc(source)
            .part_metadata(name)
            .or_else(|| source.part_metadata(name))
            .map_or(name, |part| part.partname())
            .as_str()
            .to_owned();
        self.touched.insert(stored);
    }

    /// Keep a candidate only on success. The operation checks signatures
    /// when it changes the graph. Supply the sole affected part if known,
    /// otherwise commit will compare the whole graph.
    ///
    /// # Errors
    /// Returns the operation's error, leaving the staged state unchanged.
    pub fn update<T, E>(
        &mut self,
        source: &OpcPackage,
        part: Option<&PackURI>,
        operation: impl FnOnce(&mut OpcPackage) -> Result<T, E>,
    ) -> Result<T, E> {
        let mut candidate = self.opc(source).clone();
        let value = operation(&mut candidate)?;
        self.graph = Some(candidate);
        if let Some(name) = part {
            self.touch(source, name);
        } else {
            self.all = true;
        }
        Ok(value)
    }

    /// Whether the working graph still shares the original package.
    #[must_use]
    pub const fn is_shared(&self) -> bool {
        self.graph.is_none()
    }

    /// Return the detached graph, if any, and its write set. A missing
    /// write set means a whole-graph operation ran.
    #[must_use]
    pub fn finish(self) -> Option<(OpcPackage, Option<BTreeSet<String>>)> {
        self.graph
            .map(|graph| (graph, (!self.all).then_some(self.touched)))
    }
}
