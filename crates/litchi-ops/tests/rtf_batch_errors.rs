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
