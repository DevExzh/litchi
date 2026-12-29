//! Paired RTF bookmark edits and replay.
use super::*;

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn paired_markers_follow_the_parser_even_with_nested_duplicate_names() {
    let start = r"{\*\bkmkstart\bkmkpub T\u97?rget}";
    let end = r"{\*\bkmkend Target}";
    let input = format!(r"{{\rtf1\ansi\pard {start}L{start}M{end}R{end}\par}}");
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    let path = "/bookmark[1]";
    let same = file.set(path, wire_props! {"name"=>"Target"}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), input.as_bytes());
    let edited = file.set(path, wire_props! {"name"=>"Outer"}).unwrap();
    let expected = format!(
        r"{{\rtf1\ansi\pard {{\*\bkmkstart\bkmkpub Outer}}L{start}M{end}R{{\*\bkmkend Outer}}\par}}"
    );
    assert_eq!(edited.to_bytes().unwrap(), expected.as_bytes());
    assert_eq!(text(&edited, "/bookmark[@name=Outer]"), "LMR");
    assert_eq!(text(&edited, "/bookmark[2]"), "M");
    assert_eq!(text(&file.remove(path).unwrap(), "/bookmark[1]"), "M");
}
