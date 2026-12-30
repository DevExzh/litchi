//! Windows Package objects with a named native file ([MS-OLEDS] 2.3.6).

use crate::{OleError, OleWriter};

const PACKAGE_CLASS: [u8; 16] = [
    0x0C, 0x00, 0x03, 0x00, 0, 0, 0, 0, 0xC0, 0, 0, 0, 0, 0, 0, 0x46,
];

impl OleWriter {
    /// The compound file in which Windows packages the file `name`.
    ///
    /// The `Ole10Native` stream carries a base file name and the original
    /// bytes, including the UTF-16 file name Windows uses for non-ASCII text.
    ///
    /// # Errors
    ///
    /// Returns an error if the stream is too large or the compound file
    /// cannot be written.
    pub fn package_file(name: &str, bytes: &[u8]) -> Result<Vec<u8>, OleError> {
        // The first names are in the code page of the system; the full ones
        // follow the file as UTF-16.
        let name: String = name.chars().filter(|c| !c.is_control()).collect();
        let plain: String = name
            .chars()
            .map(|c| if c.is_ascii() { c } else { '_' })
            .collect();
        let too_large = || OleError::InvalidData("the file to embed is too large".into());
        let length = |length: usize| {
            u32::try_from(length)
                .map(u32::to_le_bytes)
                .map_err(|_| too_large())
        };
        let mut body = Vec::with_capacity(bytes.len() + 6 * name.len() + 64);
        body.extend_from_slice(&2_u16.to_le_bytes());
        for _ in 0..2 {
            body.extend_from_slice(plain.as_bytes());
            body.push(0);
        }
        // The object holds a copy of the file, not a link to it.
        body.extend_from_slice(&[0, 0, 3, 0]);
        body.extend_from_slice(&length(plain.len() + 1)?);
        body.extend_from_slice(plain.as_bytes());
        body.push(0);
        body.extend_from_slice(&length(bytes.len())?);
        body.extend_from_slice(bytes);
        let wide: Vec<u16> = name.encode_utf16().collect();
        for _ in 0..3 {
            body.extend_from_slice(&length(wide.len())?);
            body.extend(wide.iter().flat_map(|unit| unit.to_le_bytes()));
        }
        let mut stream = length(body.len())?.to_vec();
        stream.append(&mut body);
        let mut writer = Self::new();
        writer.set_root_clsid(PACKAGE_CLASS);
        writer.create_stream_owned(&["\u{1}Ole10Native"], stream)?;
        let mut out = std::io::Cursor::new(Vec::new());
        writer.write_to(&mut out)?;
        Ok(out.into_inner())
    }
}
