//! Word for Windows 2.0 paragraph and cell marks.
//!
//! Word 2.0 ends a paragraph with a carriage return and a line feed, and a
//! table cell with a carriage return and the cell mark (0x07); Word 6 and
//! Word 97 end them with the carriage return and the cell mark alone. The
//! translation leaves the bytes in place and lists the text in pieces that
//! skip the line feed of each paragraph end and the carriage return of each
//! cell end, then moves every character position the tables hold onto the
//! shortened text.

use super::super::fib::Fib;
use super::super::lower::{Budget, pointer};
use super::super::text::PieceTable;
use super::tables::Image;
use crate::package::Result;

const CR: u8 = 0x0D;
const LF: u8 = 0x0A;
const CELL: u8 = 0x07;

/// One translated text piece: its first character position, `Pcd` flags,
/// first byte, length and property modifier.
struct Piece {
    cp: u32,
    flags: u16,
    fc: u32,
    len: u32,
    prm: u16,
}

/// The character-position tables, the story each is relative to (by
/// [`Fib::character_counts`] index) and the size of the data each entry
/// carries after the positions.
const POSITION_TABLES: [(usize, usize, usize); 13] = [
    (pointer::PLCFFND_REF, 0, 2),
    (pointer::PLCFFND_TXT, 1, 0),
    (pointer::PLCFAND_REF, 0, 20),
    (pointer::PLCFAND_TXT, 4, 0),
    (pointer::PLCFSED, 0, 12),
    (pointer::PLCFHDD, 2, 0),
    (pointer::PLCFFLD_MOM, 0, 2),
    (pointer::PLCFFLD_HDR, 2, 2),
    (pointer::PLCFFLD_FTN, 1, 2),
    (pointer::PLCFFLD_ATN, 4, 2),
    (pointer::PLCFFLD_MCR, 3, 2),
    (pointer::PLCFBKF, 0, 4),
    (pointer::PLCFBKL, 0, 0),
];

/// Translate the text pieces of `fib`'s image and every character position
/// that addresses them, so paragraph and cell marks are single characters.
///
/// # Errors
///
/// Returns [`crate::Error::Corrupted`] for a piece table that cannot be
/// read.
pub(super) fn normalise_marks(fib: &mut Fib, image: &mut Image, budget: &mut Budget) -> Result<()> {
    let table = PieceTable::parse(fib, &image.bytes)?;
    let byte = |fc: u32| image.bytes.get(fc as usize).copied();
    // Whether the character at `fc`, after `previous` and before
    // `following`, is the second byte of a paragraph end or the first of a
    // cell end.
    let skipped = |previous: Option<u8>, current: Option<u8>, following: Option<u8>| {
        (current == Some(LF) && previous == Some(CR))
            || (current == Some(CR) && following == Some(CELL))
    };
    let following = |index: usize, offset: u32| {
        let piece = &table.pieces[index];
        if offset + 1 < piece.len() {
            byte(piece.fc + offset + 1)
        } else {
            table.pieces.get(index + 1).and_then(|next| byte(next.fc))
        }
    };
    // Count first, so the lists are charged before they are built.
    let mut count = 0usize;
    let mut previous = None;
    for (index, piece) in table.pieces.iter().enumerate() {
        for offset in 0..piece.len() {
            let current = byte(piece.fc + offset);
            count += usize::from(skipped(previous, current, following(index, offset)));
            previous = current;
        }
    }
    if count == 0 {
        return Ok(());
    }
    let pieces_bound = table.pieces.len() + count;
    if !budget.charge(
        count * size_of::<u32>()
            + pieces_bound * (size_of::<Piece>() + 12)
            + table.groups.iter().map(Vec::len).sum::<usize>(),
    ) {
        return Ok(());
    }
    let mut dropped: Vec<u32> = Vec::with_capacity(count);
    let mut pieces: Vec<Piece> = Vec::with_capacity(pieces_bound);
    let mut previous = None;
    let mut next_cp = 0u32;
    for (index, piece) in table.pieces.iter().enumerate() {
        for offset in 0..piece.len() {
            let fc = piece.fc + offset;
            let current = byte(fc);
            let drop = skipped(previous, current, following(index, offset));
            previous = current;
            if drop {
                dropped.push(piece.cp_start + offset);
                continue;
            }
            match pieces.last_mut() {
                Some(last)
                    if last.fc + last.len == fc
                        && last.prm == piece.prm
                        && last.flags == piece.flags =>
                {
                    last.len += 1;
                },
                _ => pieces.push(Piece {
                    cp: next_cp,
                    flags: piece.flags,
                    fc,
                    len: 1,
                    prm: piece.prm,
                }),
            }
            next_cp += 1;
        }
    }
    let map = |cp: u32| cp - u32::try_from(dropped.partition_point(|&at| at < cp)).unwrap_or(cp);

    // The CLX: the property groups unchanged, then the new pieces.
    let mut clx = Vec::new();
    for group in &table.groups {
        clx.push(0x01);
        clx.extend_from_slice(&u16::try_from(group.len()).unwrap_or(0).to_le_bytes());
        clx.extend_from_slice(group);
    }
    clx.push(0x02);
    let plc_len = pieces.len() * 12 + 4;
    clx.extend_from_slice(&u32::try_from(plc_len).unwrap_or(0).to_le_bytes());
    for piece in &pieces {
        clx.extend_from_slice(&piece.cp.to_le_bytes());
    }
    clx.extend_from_slice(&next_cp.to_le_bytes());
    for piece in &pieces {
        clx.extend_from_slice(&piece.flags.to_le_bytes());
        clx.extend_from_slice(&piece.fc.to_le_bytes());
        clx.extend_from_slice(&piece.prm.to_le_bytes());
    }
    let origin = image.origin(fib.pairs[pointer::CLX].0);
    put(fib, pointer::CLX, &clx, origin, image, budget);

    // Each story starts where the ones before it end.
    let counts = fib.character_counts();
    let mut bases = [0u32; 8];
    for index in 1..8 {
        bases[index] = bases[index - 1].saturating_add(counts[index - 1]);
    }
    for (index, (&base, &count)) in bases.iter().zip(&counts).enumerate() {
        fib.ccp[index] = map(base.saturating_add(count)) - map(base);
    }
    for (index, story, data) in POSITION_TABLES {
        let Some(plc) = fib.table(&image.bytes, index) else {
            continue;
        };
        if plc.len() < 4 || (plc.len() - 4) % (4 + data) != 0 {
            continue;
        }
        let entries = (plc.len() - 4) / (4 + data);
        let mut moved = plc.to_vec();
        let (old_base, new_base) = (bases[story], map(bases[story]));
        for at in (0..=entries).map(|entry| entry * 4) {
            let cp = u32::from_le_bytes([moved[at], moved[at + 1], moved[at + 2], moved[at + 3]]);
            let lowered = map(old_base.saturating_add(cp)).saturating_sub(new_base);
            moved[at..at + 4].copy_from_slice(&lowered.to_le_bytes());
        }
        let origin = fib.pairs[index].0;
        let origin = image.origin(origin);
        put(fib, index, &moved, origin, image, budget);
    }
    Ok(())
}

/// Append `bytes`, translated from the file offset `origin`, and point
/// pair `index` at them.
fn put(
    fib: &mut Fib,
    index: usize,
    bytes: &[u8],
    origin: u32,
    image: &mut Image,
    budget: &mut Budget,
) {
    if let Some(at) = image.append(bytes, origin, budget) {
        fib.pairs[index] = (at, u32::try_from(bytes.len()).unwrap_or(0));
    }
}
