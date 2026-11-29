//! Named cell styles (`Style` records, [MS-XLS] 2.4.269) as the workbook
//! reader keeps them.

/// The `Style` record type.
pub(crate) const STYLE_RECORD_TYPE: u16 = 0x0293;

/// What a named cell style is.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum CellStyleKind {
    /// A built-in style ([MS-XLS] 2.5.11 `BuiltInStyle`).
    BuiltIn {
        /// The built-in style identifier (0 Normal, 1 `RowLevel_n`,
        /// 2 `ColLevel_n`, 3 Comma, 4 Currency, 5 Percent, ...).
        id: u8,
        /// The outline level of a `RowLevel_n` or `ColLevel_n` style
        /// (zero-based); `0xFF` for other styles.
        outline_level: u8,
    },
    /// A user-defined style with its name.
    User(String),
}

/// One named cell style and the style XF it formats with.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct CellStyle {
    xf: u16,
    kind: CellStyleKind,
}

impl CellStyle {
    /// The index of the style XF (`ixfe`).
    #[must_use]
    pub const fn xf(&self) -> u16 {
        self.xf
    }

    /// Whether the style is built-in or user-defined, and its identity.
    #[must_use]
    pub const fn kind(&self) -> &CellStyleKind {
        &self.kind
    }

    /// Parses a `Style` payload; `None` when it is truncated or its name is
    /// malformed, which leaves the style out without failing the workbook.
    pub(crate) fn parse(payload: &[u8]) -> Option<Self> {
        let field = u16::from_le_bytes([*payload.first()?, *payload.get(1)?]);
        let xf = field & 0x0FFF;
        if field & 0x8000 != 0 {
            return Some(Self {
                xf,
                kind: CellStyleKind::BuiltIn {
                    id: *payload.get(2)?,
                    outline_level: *payload.get(3)?,
                },
            });
        }
        let count = usize::from(u16::from_le_bytes([*payload.get(2)?, *payload.get(3)?]));
        let wide = payload.get(4)? & 0x01 != 0;
        let body = payload.get(5..)?;
        let name = if wide {
            let units: Vec<u16> = body
                .get(..count.checked_mul(2)?)?
                .chunks_exact(2)
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect();
            String::from_utf16_lossy(&units)
        } else {
            body.get(..count)?
                .iter()
                .map(|byte| char::from(*byte))
                .collect()
        };
        Some(Self {
            xf,
            kind: CellStyleKind::User(name),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::{CellStyle, CellStyleKind};

    #[test]
    fn parses_built_in_and_user_styles() {
        let normal = CellStyle::parse(&[0x00, 0x80, 0x00, 0xFF]).unwrap();
        assert_eq!(normal.xf(), 0);
        assert_eq!(
            normal.kind(),
            &CellStyleKind::BuiltIn {
                id: 0,
                outline_level: 0xFF
            }
        );
        let user = CellStyle::parse(&[0x10, 0x00, 2, 0, 0, b'H', b'i']).unwrap();
        assert_eq!(user.xf(), 16);
        assert_eq!(user.kind(), &CellStyleKind::User("Hi".to_owned()));
        let wide = CellStyle::parse(&[0x11, 0x00, 1, 0, 1, 0x3A, 0x04]).unwrap();
        assert_eq!(wide.kind(), &CellStyleKind::User("\u{43A}".to_owned()));
        assert_eq!(CellStyle::parse(&[0x10, 0x00, 5, 0, 0, b'H']), None);
        assert_eq!(CellStyle::parse(&[0x10]), None);
    }
}
