//! Bounded probes on the retained ZIP index.
use super::OwnedPackage;

impl OwnedPackage {
    /// Read at most one buffer from an embedded member for header inspection.
    /// A prefix does not establish the integrity of the complete member.
    #[doc(hidden)]
    pub fn member_prefix<'a>(&self, path: &str, buffer: &'a mut [u8]) -> Option<&'a [u8]> {
        let mut tail = &mut *buffer;
        // A slice sink stops the ZIP reader when the prefix is full.
        let result = self.index.read_to(path, &mut tail);
        let remaining = tail.len();
        if remaining != 0 && result.is_err() {
            return None;
        }
        Some(&buffer[..buffer.len() - remaining])
    }
}
