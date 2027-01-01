//! Legacy form fields in the shapes Word writes around and outside body text.
#![cfg(feature = "rtf")]
use litchi_ops::{File, Key, Props, open_bytes};

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view().text().unwrap().unwrap().into_owned()
}

fn undone(source: &[u8], path: &str, props: Props<'static>) -> File {
    let file = open_bytes(source).unwrap();
    let edit = file.set(path, props).unwrap();
    let bytes = edit.to_bytes().unwrap();
    open_bytes(bytes).unwrap()
}

#[test]
fn a_bookmark_in_the_preceding_run_follows_its_field() {
    let source = br"{\rtf1\ansi {\b City {\*\bkmkstart T}}{\field{\*\fldinst {FORMTEXT }{{\*\formfield{\fftype0{\*\ffname T}}}}}{\fldrslt {\b A}}}{{\*\bkmkend T} end}\par}";
    let renamed = undone(
        source,
        "/formfield[1]",
        Props::new().with(Key::wire("name"), "New"),
    );
    assert_eq!(text(&renamed, "/bookmark[@name=New]"), "A");
    assert!(renamed.get("/bookmark[@name=T]").is_err());
    let removed = open_bytes(source).unwrap().remove("/formfield[T]").unwrap();
    assert_eq!(removed.query("bookmark").unwrap().count(), 0);

    // A bookmark with text before the field is not the field's own.
    let apart = std::str::from_utf8(source)
        .unwrap()
        .replace(r"{\*\bkmkstart T}}", r"{\*\bkmkstart T}more}");
    let file = open_bytes(apart.into_bytes()).unwrap();
    let removed = file.remove("/formfield[1]").unwrap();
    assert_eq!(text(&removed, "/bookmark[@name=T]"), "more");
}

#[test]
fn texts_outside_the_code_page_are_read_and_replaced() {
    let source = br"{\rtf1\ansi {\field{\*\fldinst FORMDROPDOWN {\*\formfield{\fftype2\ffres1\ffhaslistbox{\upr{\*\ffname ?}{\*\ud{\*\ffname \u1046 ?}}}{\*\ffl A}{\upr{\*\ffl ??}{\*\ud{\*\ffl \u1041 ?\u1042 ?}}}}}}{\fldrslt }}\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let field = "/formfield[@name=\u{416}]";
    assert_eq!(text(&file, field), "\u{411}\u{412}");
    let changed = undone(
        source,
        field,
        Props::new()
            .with(Key::wire("items"), "C,D,E")
            .with(Key::wire("result"), 2)
            .with(Key::wire("name"), "N"),
    );
    assert_eq!(text(&changed, "/formfield[@name=N]"), "E");
    let bytes = changed.to_bytes().unwrap();
    assert!(!bytes.windows(4).any(|w| w == br"\upr"));
}

#[test]
fn fields_in_headers_and_notes_open_and_can_be_filled() {
    let form = |name: &str| {
        format!(
            r"{{\field{{\*\fldinst FORMTEXT {{\*\formfield{{\fftype0{{\*\ffname {name}}}}}}}}}{{\fldrslt old}}}}"
        )
    };
    let source = format!(
        r"{{\rtf1\ansi {{\header\pard H {} h\par}}Body text {{\footnote\pard N {} n}} {} end\par}}",
        form("Head"),
        form("Note"),
        form("Body")
    );
    for name in ["Head", "Note", "Body"] {
        let path = format!("/formfield[@name={name}]");
        let file = open_bytes(source.clone().into_bytes()).unwrap();
        assert_eq!(text(&file, &path), "old");
        let filled = file
            .set(path.as_str(), Props::new().with(Key::wire("text"), "new"))
            .unwrap();
        let expected = source.replacen(&form(name), &form(name).replace("old", r"{\uc1 new}"), 1);
        assert_eq!(filled.to_bytes().unwrap(), expected.into_bytes());
    }
}
