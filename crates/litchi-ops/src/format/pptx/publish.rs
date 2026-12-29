//! Guarded atomic publication through native PPTX owners.
use super::{Pptx, PptxOwner};
use crate::Result;
use crate::save::{Overwrite, SaveOptions};
use std::io::{self, Write};
use std::path::Path;
impl Pptx {
    pub(crate) fn save_to(&self, path: &Path, options: &SaveOptions) -> Result<u64> {
        let fence = || -> Result<()> {
            self.check_owner()?;
            if let Some(revision) = &self.0.one_shot
                && let Some(path) = self.origin()
            {
                revision.check(&path)?;
            }
            Ok(())
        };
        fence()?;
        let context = match &self.0.owner {
            PptxOwner::Source(source) => source.source_backed_package().execution_context(),
            PptxOwner::Eager(_) => self
                .0
                .source_guard
                .as_ref()
                .and_then(|source| source.source_backed_package().execution_context()),
        };
        self.finish(|| {
            let mut bytes = 0;
            let write = |sink: &mut litchi_opc::atomic::AtomicSink<'_>| -> Result<()> {
                let mut counted = Counted { sink, bytes: 0 };
                self.write_to(&mut counted)?;
                bytes = counted.bytes;
                Ok(())
            };
            match options.overwrite {
                Overwrite::Replace => litchi_opc::atomic::replace_guarded_with_durability(
                    path,
                    options.durability,
                    context.as_ref(),
                    write,
                    fence,
                )?,
                Overwrite::Refuse => litchi_opc::atomic::replace_guarded_with_durability_noclobber(
                    path,
                    options.durability,
                    context.as_ref(),
                    write,
                    fence,
                )?,
            }
            Ok(bytes)
        })
    }
}
struct Counted<W> {
    sink: W,
    bytes: u64,
}
impl<W: Write> Write for Counted<W> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let count = self.sink.write(bytes)?;
        self.bytes = self
            .bytes
            .checked_add(count as u64)
            .ok_or_else(|| io::Error::other("output byte count exceeds u64"))?;
        Ok(count)
    }
    fn flush(&mut self) -> io::Result<()> {
        self.sink.flush()
    }
}
