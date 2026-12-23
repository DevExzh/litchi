//! The paragraph mark stays with its paragraph across reads, writes and replay.
use super::{P, get, value};
use litchi_ops::{BatchMode, Key, create, open_bytes, props};

#[test]
fn a_later_property_never_reaches_the_preceding_mark() {
    let second = "/body/p[2]";
    for (word, key, expected) in [
        (r"\s1", "style", "Head"),
        (r"\tx700", "tabs", "700"),
        (r"\rtlpar", "direction", "rtl"),
        (r"\ltrpar", "direction", "ltr"),
        (r"\cbpat1", "fill", "#FF0000"),
        (r"\shading2500\cbpat1", "shd", "pct25;FF0000"),
        (r"\brdrt\brdrs\brdrw10", "border.top", "single;4;;0"),
        (r"\brdrl\brdrs\brdrw10", "border.left", "single;4;;0"),
        (r"\brdrb\brdrs\brdrw10", "border.bottom", "single;4;;0"),
        (r"\brdrr\brdrs\brdrw10", "border.right", "single;4;;0"),
        (r"\brdrbtw\brdrs\brdrw10", "border.between", "single;4;;0"),
        (r"\brdrbar\brdrs\brdrw10", "border.bar", "single;4;;0"),
        (r"\sl-300", "lineSpacing", "15pt"),
        (r"\sl-300", "lineRule", "exact"),
    ] {
        let bytes = format!(r"{{\rtf1\ansi{{\colortbl;\red255;}}{{\stylesheet{{\s1 Head;}}}}\pard one\par {word} two\par}}").into_bytes();
        let file = open_bytes(bytes.as_slice()).unwrap();
        assert_eq!(get(&file, P, key), None, "{word}");
        assert_eq!(value(&file, second, key), expected, "{word}");
        let set = |path| file.set(path, props! {Key::wire(key)=>expected}).unwrap();
        assert_eq!(set(second).to_bytes().unwrap(), bytes, "{key}");
        let edited = set(P);
        assert_ne!(edited.to_bytes().unwrap(), bytes, "{key}");
        for path in [P, second] {
            assert_eq!(value(&edited, path, key), expected);
        }
        let again = edited.set(P, props! {Key::wire(key)=>expected}).unwrap();
        assert_eq!(
            again.to_bytes().unwrap(),
            edited.to_bytes().unwrap(),
            "{key}"
        );
        for source in [&file, &edited] {
            let dump = source.dump().unwrap();
            let rebuilt = create(litchi_core::FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), BatchMode::Atomic)
                .unwrap()
                .into_file();
            assert_eq!(source.text().unwrap(), rebuilt.text().unwrap());
            if key == "style" {
                assert_eq!(dump.warnings().len(), 1);
                assert_eq!(get(&rebuilt, P, key), None);
                assert_eq!(get(&rebuilt, second, key), None);
            } else {
                for path in [P, second] {
                    assert_eq!(
                        get(&rebuilt, path, key),
                        get(source, path, key),
                        "{word} {path}"
                    );
                }
            }
        }
    }
}
#[test]
fn an_edit_at_the_end_of_a_group_stays_inside_it() {
    for (key, val) in [
        ("tabs", "700"),
        ("direction", "rtl"),
        ("border.top", "single;4;;0"),
    ] {
        let file = open_bytes(br"{\rtf1{\pard one\par two\par}\pard z\par}".to_vec()).unwrap();
        let changed = file
            .set("/body/p[2]", props! {Key::wire(key)=>val})
            .unwrap();
        assert_eq!(value(&changed, "/body/p[2]", key), val);
        for path in [P, "/body/p[3]"] {
            assert_eq!(get(&changed, path, key), None);
        }
    }
}

#[test]
fn repeated_tabs_share_the_buffer_only_when_the_whole_stop_matches() {
    let file = litchi_ops::open_bytes(
        br"{\rtf1\pard\tqr\tldot\tx720 A\par\tqr\tldot\tx720 B\par\tx720 C\par}".as_slice(),
    )
    .unwrap();
    let tabs = |i| super::value(&file, &format!("/body/p[{i}]"), "tabs");
    assert_eq!(tabs(1), tabs(2));
    assert_ne!(tabs(2), tabs(3));
}
