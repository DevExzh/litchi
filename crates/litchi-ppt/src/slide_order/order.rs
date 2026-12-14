//! Write admission for records which readers can find by type but importers
//! consume in order. Check the physical siblings before using any offsets.
//! These checks deliberately do not participate in read projection.

use super::{Error, Refusal, Result};
use crate::{RecordType as T, record_wire as wire};

fn misplaced() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "drawing",
        reason: "the PPT records are not in the expected order for editing",
    })
}

// The containers below have short, fixed grammars. Bound the scratch space
// even when an input contains arbitrarily many additional records.
fn fields<const N: usize>(record: &[u8]) -> Result<[u16; N]> {
    let mut types = [0; N];
    for (index, child) in wire::children(record)?.enumerate() {
        let child = child?;
        let kind = wire::record_type(child)?;
        match (kind, wire::record_version(child)?) {
            (0, _) => return Err(misplaced()),
            (0xf000..=0xf005, v) if v != 15 => return Err(misplaced()),
            (0xf009, v) if v != 1 => return Err(misplaced()),
            (0xf00a, v) if v != 2 => return Err(misplaced()),
            (0xf00b | 0xf121 | 0xf122, v) if v != 3 => return Err(misplaced()),
            _ => {},
        }
        *types.get_mut(index).ok_or_else(misplaced)? = kind;
    }
    Ok(types)
}

fn ordered(mut allowed: &[u16], types: &[u16]) -> Result<()> {
    for &kind in types {
        if kind == 0 {
            break;
        }
        let index = allowed
            .iter()
            .position(|&t| t == kind)
            .ok_or_else(misplaced)?;
        allowed = &allowed[index + 1..];
    }
    Ok(())
}

/// Check the physical directory used to locate pages and allocate drawings.
pub(super) fn document(record: &[u8]) -> Result<()> {
    let mut last = 0;
    for (index, child) in wire::children(record)?.enumerate() {
        let child = child?;
        let rank = match T::from(wire::record_type(child)?) {
            T::DocumentAtom if index == 0 => 1,
            T::DocumentAtom => return Err(misplaced()),
            T::Environment => 2,
            T::PPDrawingGroup => 3,
            T::SlideListWithText => match wire::record_instance(child)? {
                1 => 4,
                0 => 5,
                2 => 6,
                _ => return Err(misplaced()),
            },
            T::EndDocument => 7,
            _ => continue,
        };
        // An empty deck may omit both the slide and notes lists.
        if rank != last + 1 && !(matches!(last, 4 | 5) && rank == 7) {
            return Err(misplaced());
        }
        last = rank;
    }
    if last != 7 {
        return Err(misplaced());
    }
    Ok(())
}

pub(super) fn drawing_group(group: &[u8]) -> Result<()> {
    let [0xf000] = fields(group)? else {
        return Err(misplaced());
    };
    let container = wire::payload(group)?;
    let [0xf006, tail @ ..] = fields::<7>(container)? else {
        return Err(misplaced());
    };
    ordered(&[0xf001, 0xf00b, 0xf121, 0xf122, 0xf11a, 0xf11e], &tail)
}

/// The page atom precedes the drawing. The active scheme immediately follows
/// it. A main master may have a separate palette and text styles up front.
pub(crate) fn page(record: &[u8]) -> Result<()> {
    let kind = T::from(wire::record_type(record)?);
    let master = kind == T::MainMaster;
    let mut children = wire::children(record)?;
    if kind != T::Handout {
        let first = children.next().transpose()?.ok_or_else(misplaced)?;
        let expected = match kind {
            T::Notes => T::NotesAtom,
            T::MainMaster | T::Slide => T::SlideAtom,
            _ => return Err(misplaced()),
        };
        if wire::record_type(first)? != expected.as_u16() {
            return Err(misplaced());
        }
    }
    let mut timing = false;
    let mut headers = false;
    let mut styles = false;
    loop {
        let child = children.next().transpose()?.ok_or_else(misplaced)?;
        match wire::record_type(child)? {
            2032 if master && !styles && !headers && wire::record_instance(child)? == 6 => {},
            4003 | 1059 if master && !headers => styles = true,
            1017 if (master || kind == T::Slide) && !timing && !headers => timing = true,
            4057 if kind != T::Handout && !headers => headers = true,
            1036 => {
                drawing(child)?;
                break;
            },
            _ => return Err(misplaced()),
        }
    }
    let scheme = children.next().transpose()?.ok_or_else(misplaced)?;
    if wire::record_type(scheme)? != 2032 || wire::record_instance(scheme)? != 1 {
        return Err(misplaced());
    }
    for child in children {
        if matches!(
            wire::record_type(child?)?,
            1007 | 1009 | 1017 | 1036 | 2032 | 4003 | 4057
        ) {
            return Err(misplaced());
        }
    }
    Ok(())
}

fn drawing(pp: &[u8]) -> Result<()> {
    if fields(pp)? != [0xf002] {
        return Err(misplaced());
    }
    let dg = wire::payload(pp)?;
    let tail = match fields::<5>(dg)? {
        [0xf008, 0xf118, 0xf003, bg, solver] | [0xf008, 0xf003, bg, solver, 0] => [bg, solver],
        _ => return Err(misplaced()),
    };
    ordered(&[0xf004, 0xf005], &tail)?;
    for child in wire::children(dg)? {
        let child = child?;
        match wire::record_type(child)? {
            0xf003 => group(child, 0)?,
            0xf004 => {
                // Only this direct sibling of the patriarch is a background.
                // In particular a property table before FSP is ignored.
                let [0xf00a, 0xf00b, rest @ ..] = fields::<4>(child)? else {
                    return Err(misplaced());
                };
                ordered(&[0xf121, 0xf122], &rest)?;
            },
            _ => {},
        }
    }
    Ok(())
}

fn group(record: &[u8], depth: usize) -> Result<()> {
    if depth >= 64 {
        return Err(misplaced());
    }
    let mut children = wire::children(record)?;
    let header = children.next().transpose()?.ok_or_else(misplaced)?;
    if wire::record_type(header)? != 0xf004 || wire::record_version(header)? != 15 {
        return Err(misplaced());
    }
    let [0xf009, 0xf00a, rest @ ..] = fields::<8>(header)? else {
        return Err(misplaced());
    };
    if depth == 0 && rest[0] != 0 {
        return Err(misplaced());
    }
    shape_tail(header, &rest)?;
    // Native table cells use a ChildAnchor before their property table.
    // Recognize this layout only under the table's own group properties.
    let table = rest == [0xf122, 0xf010, 0, 0, 0, 0]
        && wire::children(header)?
            .nth(2)
            .transpose()?
            .is_some_and(|opt| opt.get(8..16) == Some(&[0x9f, 3, 1, 0, 0, 0, 0xa0, 0x83]));
    for child in children {
        let child = child?;
        if wire::record_version(child)? != 15 {
            return Err(misplaced());
        }
        match wire::record_type(child)? {
            0xf003 => group(child, depth + 1)?,
            0xf004 => {
                let [0xf00a, mut tail @ ..] = fields::<7>(child)? else {
                    return Err(misplaced());
                };
                if table && tail == [0xf00f, 0xf00b, 0xf00d, 0, 0, 0] {
                    tail.swap(0, 1);
                }
                shape_tail(child, &tail)?;
            },
            _ => return Err(misplaced()),
        }
    }
    Ok(())
}

fn shape_tail(record: &[u8], tail: &[u16]) -> Result<()> {
    if tail.contains(&0xf010) && tail.contains(&0xf00f) {
        return Err(misplaced());
    }
    ordered(
        &[0xf00b, 0xf121, 0xf122, 0xf00f, 0xf010, 0xf011, 0xf00d],
        tail,
    )?;
    for field in wire::children(record)? {
        let field = field?;
        match wire::record_type(field)? {
            0xf011 => client_data(field)?,
            0xf00d => text(wire::payload(field)?)?,
            _ => {},
        }
    }
    Ok(())
}

// The placeholder follows object and interaction records and precedes any
// embedded text and programmable tags.
fn client_data(field: &[u8]) -> Result<()> {
    let mut last = 0;
    for item in wire::children(field)? {
        let rank = match T::from(wire::record_type(item?)?) {
            T::ExternalObjectRefAtom => 1,
            T::AnimationInfo => 2,
            T::InteractiveInfo => 3,
            T::OEPlaceholderAtom => 4,
            _ => 5,
        };
        if rank < last || (last == rank && rank == 4) {
            return Err(misplaced());
        }
        last = rank;
    }
    Ok(())
}

/// Check the leading record and text atom before any optional formatting.
/// An outline reference stands alone except for an optional ruler.
fn text(mut bytes: &[u8]) -> Result<()> {
    let first = T::from(wire::record_type(bytes)?);
    if !matches!(first, T::OutlineTextRefAtom | T::TextHeaderAtom) {
        return Err(misplaced());
    }
    bytes = &bytes[wire::HEADER_LEN + wire::payload(bytes)?.len()..];
    let mut rank = 0;
    while !bytes.is_empty() {
        let kind = T::from(wire::record_type(bytes)?);
        if first == T::OutlineTextRefAtom && kind != T::TextRulerAtom {
            return Err(misplaced());
        }
        rank = text_order(rank, kind)?;
        bytes = &bytes[wire::HEADER_LEN + wire::payload(bytes)?.len()..];
    }
    Ok(())
}

fn text_order(rank: u8, kind: T) -> Result<u8> {
    let next = match kind {
        T::OutlineTextRefAtom | T::TextHeaderAtom => return Err(misplaced()),
        T::TextCharsAtom | T::TextBytesAtom => 1,
        T::StyleTextPropAtom => 2,
        T::MasterTextPropAtom => 3,
        T::TextRulerAtom => 5,
        _ => 4,
    };
    if next < rank || (rank == next && rank != 4) {
        return Err(misplaced());
    }
    Ok(next)
}

/// Work from the physical slide list: text before its header can be
/// discarded while projecting the individual outline bodies.
pub(super) fn outline(snapshot: &super::Snapshot, index: usize) -> Result<()> {
    let doc = &snapshot.document;
    let list = doc
        .structure()
        .slide_list_child_index()
        .ok_or_else(misplaced)?;
    let slide = doc.slides().get(index).ok_or_else(misplaced)?;
    let list = doc.record().children.get(list).ok_or_else(misplaced)?;
    let mut records = list.children.iter().skip(slide.child_index());
    if records.next().map(|r| r.record_type) != Some(T::SlidePersistAtom) {
        return Err(misplaced());
    }
    let mut rank = None;
    let mut ordinal = 0;
    for r in records {
        match r.record_type {
            T::SlidePersistAtom => break,
            T::TextHeaderAtom => {
                if u32::from(r.instance) != ordinal {
                    return Err(misplaced());
                }
                ordinal += 1;
                rank = Some(0);
            },
            kind => rank = Some(text_order(rank.ok_or_else(misplaced)?, kind)?),
        }
    }
    if slide.text_count() != ordinal {
        return Err(misplaced());
    }
    Ok(())
}

/// Existing timing edits only use these two records. A slideshow atom
/// cannot be moved past a header, drawing or extension.
pub(super) fn timing(slide: &[u8]) -> Result<()> {
    let mut children = wire::children(slide)?;
    let first = children.next().transpose()?.ok_or_else(misplaced)?;
    if wire::record_type(first)? != T::SlideAtom.as_u16() {
        return Err(misplaced());
    }
    for (index, child) in children.enumerate() {
        match T::from(wire::record_type(child?)?) {
            T::SlideAtom => return Err(misplaced()),
            T::SSSlideInfoAtom if index != 0 => return Err(misplaced()),
            _ => {},
        }
    }
    Ok(())
}
