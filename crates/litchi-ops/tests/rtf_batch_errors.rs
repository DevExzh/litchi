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
        let expected = file.apply(set(path, key, value)).unwrap();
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

fn warned(
    input: &[u8],
    path: &'static str,
    props: Props<'static>,
    skipped: &[&str],
    kept: Props<'static>,
) {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{Code, ItemResult};
    let file = open_bytes(input.to_vec()).unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    let strict = file.apply(&item).unwrap_err();
    assert_eq!(strict.code(), Code::UnsupportedProperty, "{strict:?}");
    assert_eq!(strict.property_wire(), Some(skipped[0]));
    assert_eq!(file.to_bytes().unwrap(), input);
    let options = Options::new().unsupported(Unsupported::Warn);
    let expected = file.set(path, kept).unwrap().to_bytes().unwrap();
    let applied = file.apply_with(&item, &options).unwrap();
    let check = |warnings: &[litchi_ops::Error], index| {
        assert_eq!(warnings.len(), skipped.len());
        for (warning, name) in warnings.iter().zip(skipped) {
            assert_eq!(warning.code(), Code::UnsupportedProperty);
            assert_eq!(warning.property_wire(), Some(*name));
            assert_eq!(warning.item(), Some(index));
        }
    };
    check(&applied.value().warnings, 0);
    assert_eq!(applied.file().to_bytes().unwrap(), expected);
    let neighbor = if path.starts_with("/section") {
        set("/section[1]", "pageNumFmt", "lowerRoman")
    } else {
        set("/body/p[1]/picture[1]", "alt", "first")
    };
    let expected = applied
        .file()
        .apply(&neighbor)
        .unwrap()
        .file()
        .to_bytes()
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file
            .batch_with([&neighbor, &item], &options.mode(mode))
            .unwrap();
        let ItemResult::Applied(result) = &commit.value()[1] else {
            panic!("supported keys must apply")
        };
        check(&result.warnings, 1);
        assert_eq!(commit.file().to_bytes().unwrap(), expected);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            input
        );
    }
}

#[test]
fn crop_warnings_keep_the_other_axis_and_the_caller_spelling() {
    use litchi_ops::wire_props;
    let input = br"{\rtf1\ansi\pard A{\pict\pngblip 00}B{\pict\pngblip\picwgoal6000 00}\par}";
    let target = "/body/p[1]/picture[2]";
    let props = |p: [(_, _); 3]| p.into_iter().collect();
    warned(
        input,
        target,
        props(wire_props! {"cropLeft"=>10,"CrOpTop"=>5,"alt"=>"saved"}),
        &["CrOpTop"],
        wire_props! {"cropLeft"=>10,"alt"=>"saved"}
            .into_iter()
            .collect(),
    );
    warned(
        input,
        target,
        props(wire_props! {"width"=>"2in","cropRIGHT"=>"99.999","alt"=>"saved"}),
        &["cropRIGHT"],
        wire_props! {"width"=>"2in","alt"=>"saved"}
            .into_iter()
            .collect(),
    );
    for (first, last) in [("Crop", "cropLEFT"), ("cropLEFT", "Crop")] {
        warned(
            input,
            target,
            props(wire_props! {first=>10,last=>5,"height"=>"1in"}),
            &[last],
            wire_props! {first=>10,"height"=>"1in"}
                .into_iter()
                .collect(),
        );
    }
}

#[test]
fn inherited_settings_warn_before_a_section_batch_is_published() {
    use litchi_ops::wire_props;
    let input =
        br"{\rtf1\ansi\sectd\pard A\par\sect\sectd\pard B\par\sect\sbknone\pgnucrm\pard C\par}";
    warned(input, "/section[2]", wire_props! {"pageNumStart"=>7,"LiNeNumbers"=>"page","BIDI"=>true,"pageNumFmt"=>"upperLetter"}.into_iter().collect(),
        &["pageNumStart","LiNeNumbers","BIDI"], wire_props! {"pageNumFmt"=>"upperLetter"}.into_iter().collect());
    let implicit = br"{\rtf1\ansi\sectd\pard A\par\sect\sectd\pard B\par\sect C\par}";
    for (key, value) in [
        ("pageStart", "7"),
        ("direction", "rtl"),
        ("lineNumbers", "page"),
    ] {
        warned(
            implicit,
            "/section[2]",
            wire_props! {key=>value,"pageWidth"=>"9in"}
                .into_iter()
                .collect(),
            &[key],
            wire_props! {"pageWidth"=>"9in"}.into_iter().collect(),
        );
    }
}

#[test]
fn invalid_values_are_never_skipped_as_unsupported() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{Code, ItemResult};
    let input = br"{\rtf1\ansi\sectd\pard A{\pict\pngblip 00}\par\sect B\par}";
    let file = open_bytes(input.to_vec()).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    for (path, key, value) in [
        ("/section[1]", "pageStart", "xx"),
        ("/section[1]", "pageStart", "-2"),
        ("/body/p[1]/picture[1]", "crop", "xx"),
        ("/body/p[1]/picture[1]", "cropLeft", "101"),
    ] {
        let item = set(path, key, value);
        let err = file.apply_with(&item, &options).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue, "{err}");
        assert_eq!(err.property_wire(), Some(key));
        assert_eq!(
            file.batch_with([&item], &options).unwrap_err().code(),
            Code::InvalidValue
        );
        let best = file
            .batch_with([&item], &options.mode(BatchMode::BestEffort))
            .unwrap();
        assert!(matches!(&best.value()[0], ItemResult::Failed(e) if e.code()==Code::InvalidValue));
        assert_eq!(best.file().to_bytes().unwrap(), input);
    }
}

#[test]
fn conflicting_aliases_skip_the_later_spelling() {
    let input = br"{\rtf1\ansi\sectd\pard A{\pict\pngblip 00}B{\pict\pngblip 00}\par\sect\sectd\pard C\par}";
    for (path, a, b, value, other, kept, extra) in [
        (
            "/body/p[1]/picture[2]",
            "width",
            "W",
            "2in",
            "1in",
            "alt",
            "ok",
        ),
        (
            "/section[2]",
            "pageStart",
            "PageNumStart",
            "7",
            "1",
            "pageWidth",
            "9in",
        ),
    ] {
        for (first, last) in [(a, b), (b, a)] {
            warned(
                input,
                path,
                litchi_ops::wire_props! {first=>value,last=>other,kept=>extra}
                    .into_iter()
                    .collect(),
                &[last],
                litchi_ops::wire_props! {first=>value,kept=>extra}
                    .into_iter()
                    .collect(),
            );
        }
    }
}

#[test]
fn a_tracked_insertion_blocks_only_the_cell_text_key() {
    use litchi_ops::wire_props;
    let input = br"{\rtf1\ansi\pard A{\pict\pngblip\picwgoal6000 00}\par\trowd\cellx1400\pard\intbl Long{\deleted Old}{\revised New}\cell\row}";
    for props in [
        wire_props! {"TeXt"=>"X","nowrap"=>true},
        wire_props! {"nowrap"=>true,"TeXt"=>"X"},
    ] {
        warned(
            input,
            "/body/tbl[1]/tr[1]/tc[1]",
            props.into_iter().collect(),
            &["TeXt"],
            wire_props! {"nowrap"=>true}.into_iter().collect(),
        );
    }
}

#[test]
fn a_cell_insertion_refused_at_commit_still_names_the_callers_key() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{Code, ItemResult};
    let input = br"{\rtf1\trowd\cellx1400\pard\intbl Long{\deleted Old}{\revised New}\cell\row}";
    let file = open_bytes(input.as_slice()).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    for replacement in ["X", "much-longer-text"] {
        let item = set("/body/tbl[1]/tr[1]/tc[1]", "TeXt", replacement);
        let single = file.apply_with(&item, &options).unwrap();
        assert_eq!(single.value().warnings[0].property_wire(), Some("TeXt"));
        assert_eq!(single.file().to_bytes().unwrap(), input);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch_with([&item], &options.mode(mode)).unwrap();
            let ItemResult::Applied(done) = &result.value()[0] else {
                panic!("a refused text change should warn")
            };
            assert_eq!(done.warnings[0].code(), Code::UnsupportedProperty);
            assert_eq!(done.warnings[0].property_wire(), Some("TeXt"));
            assert_eq!(result.file().to_bytes().unwrap(), input);
        }
    }
}
