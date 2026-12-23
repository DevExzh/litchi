#![cfg(feature = "rtf")]

use litchi_ops::{BatchItem, BatchMode, Key, Props, open_bytes};

fn set(
    path: impl Into<std::borrow::Cow<'static, str>>,
    key: &'static str,
    value: &'static str,
) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::new().with(Key::wire(key), value));
    item
}

#[test]
fn late_picture_validation_blames_the_command_and_rolls_back() {
    let body = r"\pard X{\pict\pngblip\picwgoal1440\pichgoal1440 00}\par ".repeat(2000);
    let input = format!(r"{{\rtf1\ansi {body}}}");
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    for (key, value) in [
        ("src", "data:image/png;base64,AA=="),
        ("alt", " leading"),
        ("alt", "a\tb"),
        ("crop", "60"),
    ] {
        let commands = (0..2000)
            .map(|i| {
                let path = format!("/body/p[{}]/picture[1]", i + 1);
                if i == 1500 {
                    set(path, key, value)
                } else {
                    set(path, "width", "2in")
                }
            })
            .collect::<Vec<_>>();
        let e = file.batch(commands, BatchMode::Atomic).unwrap_err();
        assert_eq!(e.item(), Some(1500), "{key} {e}");
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn failure_in_an_ambiguous_picture_group_names_its_own_command() {
    let input=br"{\rtf1\ansi\pard A{\pict\pngblip 00}B{\pict{\*\picprop{\sp{\sn wzDescription}{\sv first}}{\sp{\sn wzDescription}{\sv second}}}\pngblip 00}\par}";
    let file = open_bytes(input.to_vec()).unwrap();
    let e = file
        .batch(
            [
                set("/body/p[1]/picture[1]", "alt", "ok"),
                set("/body/p[1]/picture[2]", "alt", "ambiguous"),
            ],
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(e.item(), Some(1));
    assert_eq!(file.to_bytes().unwrap(), input);
}

#[test]
fn inherited_section_readback_reports_the_cause_even_after_a_noop() {
    let input =
        br"{\rtf1\ansi\sectd\pard A\par\sect\sectd\linemod2\pard B\par\sect\sbknone\pard C\par}";
    let file = open_bytes(input.to_vec()).unwrap();
    for fmt in ["upperRoman", "decimal"] {
        let commands = [
            set("/section[1]", "pageNumFmt", fmt),
            set("/section[2]", "lineNumberCountBy", "5"),
        ];
        let error = file.batch(commands, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(1), "{error}");
        assert_eq!(file.to_bytes().unwrap(), input);
    }
}

#[test]
fn oversized_alt_text_keeps_the_item_index() {
    let file =
        open_bytes(br"{\rtf1\ansi\pard A{\pict\pngblip 00}B{\pict\pngblip 00}\par}".to_vec())
            .unwrap();
    let mut long = BatchItem::new("set");
    long.path = Some("/body/p[1]/picture[2]".into());
    long.props = Some(Props::new().with(Key::wire("alt"), "x".repeat(65_537)));
    let error = file
        .batch(
            [set("/body/p[1]/picture[1]", "alt", "short"), long],
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), litchi_ops::Code::LimitExceeded);
}

#[test]
fn warning_mode_skips_unknown_and_read_only_keys_in_either_order() {
    use litchi_ops::batch::{Options, Unsupported};
    let raw = br"{\rtf1\ansi\sectd\pard A{\pict\pngblip\picwgoal6000 00}\par}";
    let file = open_bytes(raw.to_vec()).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (path, key, value, read_only) in [
        ("/body/p[1]/picture[1]", "width", "2in", "type"),
        ("/section[1]", "pageStart", "7", "columns.separator"),
    ] {
        let expected = file.apply(&set(path, key, value)).unwrap();
        for skipped in [read_only, "unknown"] {
            for props in [
                litchi_ops::wire_props! {key=>value,skipped=>"true"},
                litchi_ops::wire_props! {skipped=>"true",key=>value},
            ] {
                let mut item = set(path, key, value);
                item.props = Some(props.into_iter().collect());
                assert_eq!(
                    file.apply(&item).unwrap_err().code(),
                    litchi_ops::Code::UnsupportedProperty
                );
                let applied = file.apply_with(&item, &warn).unwrap();
                assert_eq!(applied.value().warnings.len(), 1);
                assert_eq!(applied.value().warnings[0].property_wire(), Some(skipped));
                assert_eq!(
                    applied.file().to_bytes().unwrap(),
                    expected.file().to_bytes().unwrap()
                );
            }
        }
    }
}
