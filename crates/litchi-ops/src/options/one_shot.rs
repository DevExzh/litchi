//! One-shot commands publish by atomic replacement, so their edits need no
//! recovery copy. Recheck the input after staging and before the rename.

use std::path::Path;
use std::sync::Arc;

use crate::{Code, Error, OpenOptions, Result};

#[derive(Debug, PartialEq)]
pub(crate) struct Revision {
    length: u64,
    modified: Option<std::time::SystemTime>,
    // An overwrite can restore the modification time. Check the inode and
    // change time too, before our own rename changes the old link count.
    #[cfg(unix)]
    identity: (u64, u64, i64, i64),
}

impl Revision {
    fn read(path: &Path) -> std::io::Result<Self> {
        #[cfg(unix)]
        use std::os::unix::fs::MetadataExt;
        let meta = path.metadata()?;
        Ok(Self {
            length: meta.len(),
            modified: meta.modified().ok(),
            #[cfg(unix)]
            identity: (meta.dev(), meta.ino(), meta.ctime(), meta.ctime_nsec()),
        })
    }

    pub(crate) fn check(&self, path: &Path) -> Result<()> {
        if Self::read(path).is_ok_and(|current| current == *self) {
            Ok(())
        } else {
            Err(Error::new(
                Code::IoError,
                "the source changed before publication",
            ))
        }
    }
}

impl OpenOptions {
    /// For the CLI's single open, edit and atomic save of this path.
    #[doc(hidden)]
    #[must_use]
    pub fn for_one_shot(mut self, path: &Path) -> Self {
        // Leave open errors and stream detection to the normal opener.
        self.one_shot = Revision::read(path).ok().map(Arc::new);
        self
    }
}
