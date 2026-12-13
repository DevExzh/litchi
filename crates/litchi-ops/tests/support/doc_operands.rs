//! Direct-operand oracle for the first CHPX of HeaderFooterUnicode.doc.
//! Inspect the fixture's bytes independently of the formatting resolvers.
pub(super) fn can_skip(bytes: &[u8], index: usize) -> bool {
    let opcode = [0x0835, 0x0836, 0x083c, 0x2a53][index];
    let page = &bytes[3584..4096];
    assert_eq!(page[511], 33);
    let start = 2 * usize::from(page[136]);
    let group = &page[start + 1..][..usize::from(page[start])];
    let mut wall = false;
    for sprm in litchi_doc::sprm::parse_sprms(group).unwrap().iter().rev() {
        if sprm.opcode == opcode {
            return !wall && matches!(sprm.operand_byte(), Some(0 | 1));
        }
        match sprm.opcode {
            0x4a30 | 0x2a33 | 0x2a32 => return false,
            0x0837 if index == 3 => return false,
            0x2a83 => wall = true,
            _ => {},
        }
    }
    true
}
