//! Direct-operand oracle for the first CHPX of HeaderFooterUnicode.doc.
//! Inspect the fixture's bytes independently of the formatting resolvers.
pub(super) fn can_skip(bytes: &[u8], index: usize, value: bool) -> bool {
    let opcode = [0x0835, 0x0836, 0x083c, 0x2a53][index];
    let page = &bytes[3584..4096];
    assert_eq!(page[511], 33);
    let start = 2 * usize::from(page[136]);
    let group = &page[start + 1..][..usize::from(page[start])];
    let mut wall = false;
    let mut single_on = false;
    for sprm in litchi_doc::sprm::parse_sprms(group).unwrap().iter().rev() {
        if sprm.opcode == opcode {
            return !wall
                && matches!(sprm.operand_byte(), Some(0 | 1))
                && (!single_on || sprm.operand_byte() == Some(0));
        }
        match sprm.opcode {
            0x4a30 | 0x2a33 | 0x2a32 => return false,
            0x0837 if index == 3 && single_on => continue,
            0x0837 if index == 3 && sprm.operand_byte() == Some(1) => single_on = true,
            0x0837 if index == 3 => return false,
            0x2a83 => wall = true,
            _ => {},
        }
    }
    if single_on {
        return false;
    }
    // The visible value must also survive a compatibility read.
    let document = litchi_doc::Package::from_bytes(bytes).unwrap().document();
    let paragraphs = document.paragraphs().unwrap();
    let run = paragraphs[0].iter_runs().next().unwrap();
    let p = run.properties();
    [
        p.is_bold,
        p.is_italic,
        p.is_vanish,
        p.is_double_strikethrough,
    ][index]
        .unwrap_or(false)
        == value
}

/// Inspect the native style model independently of the inline projection.
pub(super) fn resolved(file: &litchi_ops::File) -> [bool; 4] {
    let document = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap())
        .unwrap()
        .document();
    let paragraphs = document.paragraphs().unwrap();
    let run = paragraphs[0].iter_runs().next().unwrap();
    let spans = document.formatting_spans(run).unwrap();
    let p = spans[0].properties();
    [
        p.is_bold,
        p.is_italic,
        p.is_vanish,
        p.is_double_strikethrough,
    ]
    .map(Option::unwrap_or_default)
}

pub(super) fn check_display(file: &litchi_ops::File, key: &str, value: bool) {
    let n = file.get("/body/p[1]/r[1]").unwrap();
    let actual = n
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .is_some_and(|p| p.to_string() == "true");
    assert_eq!(actual, value, "{key}");
}
