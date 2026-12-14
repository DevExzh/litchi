//! Piece Table generation for DOC files
//!
//! The Piece Table (Clx structure) maps character positions in the document
//! to actual file locations in the text stream. This allows for efficient
//! editing without rewriting the entire file.
//!
//! Based on Microsoft's "[MS-DOC]" specification and Apache POI's PieceDescriptor.

/// I/O error returned while generating the piece table.
pub type IoError = std::io::Error;

/// Piece descriptor - maps a range of characters to a file location
#[derive(Debug, Clone)]
pub struct Piece {
    /// Character position start in document
    pub cp_start: u32,
    /// Character position end in document
    pub cp_end: u32,
    /// File character position in text stream
    pub fc: u32,
    /// Is Unicode text (true) or ANSI (false)
    pub is_unicode: bool,
}

impl Piece {
    /// Create a new piece
    #[must_use]
    pub fn new(cp_start: u32, cp_end: u32, fc: u32, is_unicode: bool) -> Self {
        Self {
            cp_start,
            cp_end,
            fc,
            is_unicode,
        }
    }

    /// Get the length of this piece in characters
    #[must_use]
    pub fn len(&self) -> u32 {
        self.cp_end - self.cp_start
    }

    /// Check if piece is empty
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.cp_end <= self.cp_start
    }
}

/// Piece Table builder
#[derive(Debug)]
pub struct PieceTableBuilder {
    pieces: Vec<Piece>,
}

impl PieceTableBuilder {
    /// Create a new piece table builder
    #[must_use]
    pub fn new() -> Self {
        Self { pieces: Vec::new() }
    }

    /// Add a piece to the table
    pub fn add_piece(&mut self, piece: Piece) {
        self.pieces.push(piece);
    }

    /// Generate the piece table (Clx structure) as bytes
    ///
    /// # Returns
    ///
    /// Clx structure containing piece descriptors
    ///
    /// Based on Apache POI's `ComplexFileTable.writeTo()` (line 96-106)
    pub fn generate(&self) -> Result<Vec<u8>, IoError> {
        // Preserve the original piece boundaries in smaller documents; edits
        // may use them as anchors. Large authored tables can have a piece per
        // cell even when all of their characters are physically contiguous.
        const MAX_PIECES: usize = 65_536;
        let mut compact: Vec<Piece> = Vec::new();
        let pieces = if self.pieces.len() > MAX_PIECES {
            for piece in &self.pieces {
                if let Some(last) = compact.last_mut()
                    && last.cp_end == piece.cp_start
                    && last.is_unicode == piece.is_unicode
                    && last
                        .cp_end
                        .checked_sub(last.cp_start)
                        .and_then(|len| len.checked_mul(if last.is_unicode { 2 } else { 1 }))
                        .and_then(|bytes| last.fc.checked_add(bytes))
                        == Some(piece.fc)
                {
                    last.cp_end = piece.cp_end;
                } else {
                    if compact.len() == MAX_PIECES {
                        return Err(IoError::new(
                            std::io::ErrorKind::InvalidInput,
                            "DOC text exceeds the piece-table limit",
                        ));
                    }
                    compact.push(piece.clone());
                }
            }
            compact.as_slice()
        } else {
            self.pieces.as_slice()
        };
        let mut clx = Vec::new();

        // Prc (piece table header) - POI line 98
        // Apache POI uses TEXT_PIECE_TABLE_TYPE = 2 (ComplexFileTable.java line 38-39, 98)
        clx.push(0x02); // TEXT_PIECE_TABLE_TYPE

        // Calculate size
        let piece_count = pieces.len();
        let piece_table_size = (piece_count + 1) * 4 + piece_count * 8;

        // CRITICAL FIX: POI writes size as 4-byte INT (line 102-104), not 2-byte short!
        clx.extend_from_slice(&(piece_table_size as u32).to_le_bytes());

        // PlcPcd (piece table)
        // First, write CP positions
        for piece in pieces {
            clx.extend_from_slice(&piece.cp_start.to_le_bytes());
        }
        // Write final CP
        if let Some(last) = pieces.last() {
            clx.extend_from_slice(&last.cp_end.to_le_bytes());
        } else {
            clx.extend_from_slice(&0u32.to_le_bytes());
        }

        // Write piece descriptors (PCD)
        // Based on Apache POI's PieceDescriptor.toByteArray() lines 118-133
        for piece in pieces {
            // Encode FC position according to POI logic
            let mut fc_encoded = piece.fc;
            if !piece.is_unicode {
                // CRITICAL: For ANSI text, multiply FC by 2 (POI line 122)
                fc_encoded *= 2;
                fc_encoded |= 0x40000000; // Bit 30: compressed (ANSI) text
            }

            // PCD structure (8 bytes): descriptor(2) + fc(4) + prm(2)
            clx.extend_from_slice(&0u16.to_le_bytes()); // descriptor (unused)
            clx.extend_from_slice(&fc_encoded.to_le_bytes()); // fcCompressed
            clx.extend_from_slice(&0u16.to_le_bytes()); // prm (unused)
        }

        Ok(clx)
    }

    /// Get the number of pieces
    #[must_use]
    pub fn piece_count(&self) -> usize {
        self.pieces.len()
    }
}

impl Default for PieceTableBuilder {
    fn default() -> Self {
        Self::new()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_piece_creation() {
        let piece = Piece::new(0, 100, 0, true);
        assert_eq!(piece.len(), 100);
        assert!(!piece.is_empty());
    }

    #[test]
    fn test_piece_empty() {
        let piece = Piece::new(0, 0, 0, true);
        assert_eq!(piece.len(), 0);
        assert!(piece.is_empty());
    }

    #[test]
    fn test_piece_unicode() {
        let piece = Piece::new(0, 100, 0, true);
        assert!(piece.is_unicode);
    }

    #[test]
    fn test_piece_non_unicode() {
        let piece = Piece::new(0, 100, 0, false);
        assert!(!piece.is_unicode);
    }

    #[test]
    fn test_piece_table_generation() {
        let mut builder = PieceTableBuilder::new();
        builder.add_piece(Piece::new(0, 50, 0, true));
        builder.add_piece(Piece::new(50, 100, 100, true));

        let clx = builder.generate().unwrap();
        assert!(!clx.is_empty());
        assert_eq!(clx[0], 0x02); // Type: TEXT_PIECE_TABLE_TYPE (Apache POI)
    }

    #[test]
    fn test_piece_table_empty() {
        let builder = PieceTableBuilder::new();
        let clx = builder.generate().unwrap();
        assert!(!clx.is_empty());
        assert_eq!(clx[0], 0x02);
    }

    #[test]
    fn test_piece_table_single_piece() {
        let mut builder = PieceTableBuilder::new();
        builder.add_piece(Piece::new(0, 1000, 0, true));

        let clx = builder.generate().unwrap();
        assert!(!clx.is_empty());
        assert_eq!(clx[0], 0x02);
    }

    #[test]
    fn test_piece_table_multiple_pieces() {
        let mut builder = PieceTableBuilder::new();
        builder.add_piece(Piece::new(0, 100, 0, true));
        builder.add_piece(Piece::new(100, 200, 200, true));
        builder.add_piece(Piece::new(300, 150, 600, true));

        let clx = builder.generate().unwrap();
        assert!(!clx.is_empty());
        assert_eq!(clx[0], 0x02);
    }

    #[test]
    fn test_piece_table_builder_default() {
        let builder: PieceTableBuilder = Default::default();
        let clx = builder.generate().unwrap();
        assert!(!clx.is_empty());
    }
}
