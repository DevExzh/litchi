//! Hold a JSON read until its last node has serialized successfully. Small
//! results stay in the writer's buffer. Larger results spill to a private
//! file so they need neither a second tree walk nor a second copy in memory.

use std::fs::File;
use std::io::{self, BufWriter, Read, Seek, Write};

#[derive(Default)]
pub(super) struct Spill {
    file: Option<File>,
    fallback: Vec<u8>,
}

pub(super) fn start() -> BufWriter<Spill> {
    BufWriter::with_capacity(32 * 1024, Spill::default())
}

pub(super) fn publish(
    mut pending: BufWriter<Spill>,
    out: &mut dyn Write,
) -> litchi_ops::Result<()> {
    writeln!(pending).map_err(|error| super::io(&error))?;
    let (spill, tail) = pending.into_parts();
    let tail = tail.map_err(|_| super::io(&io::Error::other("JSON writer panicked")))?;
    spill
        .copy_to(out)
        .and_then(|()| out.write_all(&tail))
        .map_err(|error| super::io(&error))
}

impl Spill {
    fn copy_to(self, out: &mut dyn Write) -> io::Result<()> {
        if let Some(mut file) = self.file {
            file.rewind()?;
            io::copy(&mut file, out)?;
        } else {
            out.write_all(&self.fallback)?;
        }
        Ok(())
    }
}

impl Write for Spill {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        // A read must still work when there is no writable temp directory.
        if self.file.is_none() && self.fallback.is_empty() {
            self.file = temporary_file().ok();
        }
        if let Some(file) = &mut self.file {
            match file.write(bytes) {
                Err(error) if error.kind() != io::ErrorKind::Interrupted => {
                    // The temp directory is full: continue in memory.
                    file.rewind()?;
                    file.read_to_end(&mut self.fallback)?;
                    self.file = None;
                },
                result => return result,
            }
        }
        self.fallback.write(bytes)
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[cfg(any(unix, windows))]
fn temporary_file() -> io::Result<File> {
    let path = std::env::temp_dir().join(format!(".litchi-json-{}", std::process::id()));
    let mut options = File::options();
    options.create_new(true).read(true).write(true);
    #[cfg(unix)]
    std::os::unix::fs::OpenOptionsExt::mode(&mut options, 0o600);
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        const FILE_FLAG_DELETE_ON_CLOSE: u32 = 0x0400_0000;
        options
            .share_mode(0)
            .custom_flags(FILE_FLAG_DELETE_ON_CLOSE);
    }
    let file = options.open(&path)?;
    // Unlink before writing any document content.
    #[cfg(unix)]
    std::fs::remove_file(path)?;
    Ok(file)
}

#[cfg(not(any(unix, windows)))]
fn temporary_file() -> io::Result<File> {
    Err(io::ErrorKind::Unsupported.into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_result_continues_in_memory_when_the_temp_file_takes_no_more() {
        // A file opened for reading refuses the write, like a full disk.
        let path = std::env::temp_dir().join(format!("litchi-full-{}", std::process::id()));
        std::fs::write(&path, b"first ").unwrap();
        let mut spill = Spill {
            file: Some(File::open(&path).unwrap()),
            fallback: Vec::new(),
        };
        let written = spill
            .write_all(b"second ")
            .and_then(|()| spill.write_all(b"third"));
        std::fs::remove_file(&path).unwrap();
        written.unwrap();
        let mut out = Vec::new();
        spill.copy_to(&mut out).unwrap();
        assert_eq!(out, b"first second third");
    }
}
