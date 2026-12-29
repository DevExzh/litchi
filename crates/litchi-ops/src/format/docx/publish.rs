//! Publication through the existing leaf owners.

use super::{Docx, DocxOwner};
use crate::format::signature::Signature;
use crate::save::{Overwrite, SaveOptions};
use crate::{Error, Result};
use litchi_core::ExecutionContext;
use std::io::{self, Write};
use std::path::Path;

impl Docx {
    /// Publish a DOCX snapshot through the leaf's atomic writer.
    ///
    /// The unified layer supplies only destination and overwrite policy.  The
    /// package owner remains responsible for source preservation, encryption
    /// policy and its final source fence; no filesystem rename or
    /// synchronization is implemented here.
    pub(crate) fn save_to(&self, path: &Path, options: &SaveOptions) -> Result<u64> {
        let fence = || -> Result<()> {
            self.owner().ensure_current()?;
            if let Some(revision) = &self.0.one_shot
                && let Some(path) = self.origin()
            {
                revision.check(&path)?;
            }
            Ok(())
        };
        fence()?;
        let result = (|| {
            if self.signature() == Signature::RemovalAuthorized {
                let mut package = self.unsigned_package()?;
                let context = source_context(self.owner());
                publish_owned(&mut package, path, options, context.as_ref(), fence)
            } else {
                match self.owner() {
                    DocxOwner::Source(package) => publish_source(package, path, options, fence),
                    DocxOwner::Eager(package) => {
                        let mut package = package.clone();
                        publish_owned(&mut package, path, options, None, fence)
                    },
                }
            }
        })();
        self.owner().finish(result)
    }

    pub(crate) fn write_to<W: Write>(&self, sink: W) -> Result<()> {
        self.owner().check_source()?;
        let result = (|| {
            if self.signature() == Signature::RemovalAuthorized {
                self.unsigned_package()?.write_to(sink).map_err(Into::into)
            } else {
                match self.owner() {
                    DocxOwner::Source(package) => package.write_to(sink).map_err(Into::into),
                    DocxOwner::Eager(package) => package.clone().write_to(sink).map_err(Into::into),
                }
            }
        })();
        self.owner().finish(result)
    }
}

/// Publish a retained source-backed package.  The source fence is run after
/// staging and immediately before the leaf atomic operation, including for
/// `Overwrite::Refuse`.
fn publish_source(
    package: &litchi_docx::source_backed::Package,
    path: &Path,
    options: &SaveOptions,
    fence: impl FnOnce() -> Result<()>,
) -> Result<u64> {
    let mut bytes = 0_u64;
    let context = package.execution_context();
    let write = |sink: &mut litchi_opc::atomic::AtomicSink<'_>| {
        let mut counted = Counted::new(sink);
        package.write_to(&mut counted).map_err(Error::from)?;
        bytes = counted.written;
        Ok(())
    };
    publish_atomic(path, options, context.as_ref(), write, fence)?;
    Ok(bytes)
}

/// Publish an owning package.  Cloning the package at the publication
/// boundary keeps the immutable unified handle unchanged even when the leaf
/// writer updates internal publication bookkeeping.
fn publish_owned(
    package: &mut litchi_docx::Package,
    path: &Path,
    options: &SaveOptions,
    context: Option<&ExecutionContext>,
    fence: impl FnOnce() -> Result<()>,
) -> Result<u64> {
    let mut bytes = 0_u64;
    let write = |sink: &mut litchi_opc::atomic::AtomicSink<'_>| {
        let mut counted = Counted::new(sink);
        package.write_to(&mut counted).map_err(Error::from)?;
        bytes = counted.written;
        Ok(())
    };
    publish_atomic(path, options, context, write, fence)?;
    Ok(bytes)
}

fn source_context(owner: &DocxOwner) -> Option<ExecutionContext> {
    match owner {
        DocxOwner::Source(package) => package.execution_context(),
        DocxOwner::Eager(_) => None,
    }
}

fn publish_atomic<W, F>(
    path: &Path,
    options: &SaveOptions,
    context: Option<&ExecutionContext>,
    write: W,
    fence: F,
) -> Result<()>
where
    W: FnOnce(&mut litchi_opc::atomic::AtomicSink<'_>) -> std::result::Result<(), Error>,
    F: FnOnce() -> Result<()>,
{
    match options.overwrite {
        Overwrite::Replace => litchi_opc::atomic::replace_guarded_with_durability(
            path,
            options.durability,
            context,
            write,
            fence,
        ),
        Overwrite::Refuse => litchi_opc::atomic::replace_guarded_with_durability_noclobber(
            path,
            options.durability,
            context,
            write,
            fence,
        ),
    }
}

struct Counted<W> {
    inner: W,
    written: u64,
}

impl<W> Counted<W> {
    const fn new(inner: W) -> Self {
        Self { inner, written: 0 }
    }
}

impl<W: Write> Write for Counted<W> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let accepted = self.inner.write(bytes)?;
        self.written = self
            .written
            .checked_add(
                u64::try_from(accepted)
                    .map_err(|_error| io::Error::other("output byte count exceeds u64"))?,
            )
            .ok_or_else(|| io::Error::other("output byte count exceeds u64"))?;
        Ok(accepted)
    }

    fn flush(&mut self) -> io::Result<()> {
        self.inner.flush()
    }
}
