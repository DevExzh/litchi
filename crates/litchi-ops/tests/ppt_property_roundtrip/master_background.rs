use super::{open, props, same, set};

#[test]
fn solid_background_changes_only_the_selected_main_or_title_master() {
    let mut deck = open("poi/test-data/slideshow/slide_master.ppt");
    for (path, color) in [
        ("/slideMaster[1]", "#334455"),
        ("/slideMaster[3]", "#558899"),
    ] {
        let other = props(&deck, "/slideMaster[2]");
        let edit = [format!("background={color}")];
        deck = set(&deck, path, &[&edit[0]]);
        assert_eq!(props(&deck, path)["background"], color);
        assert_eq!(props(&deck, "/slideMaster[2]"), other);
        same(&deck, path, &[&edit[0]]);
    }
}

const DECK: &str = "poi/test-data/slideshow/slide_master.ppt";

#[test]
fn page_fills_reopen_repeat_and_undo() {
    use litchi_ops::props::wire_entries;
    let source = open(DECK);
    let image = picture_fill();
    for path in ["/slide[1]", "/slideMaster[1]", "/slideMaster[3]"] {
        let mut file = open(DECK);
        for paint in [
            "linear;123456;AACCDD;135",
            "pattern:diagCross:#1144CC:#BBBBBB",
            &image,
            "FF0000@0,00FF00@25,0000FF@100,angle=45deg",
            "#654321",
        ] {
            let name = format!("background={paint}");
            let args = [name.as_str(), "background.alpha=37"];
            let edit = file
                .edit(|tx| tx.set(path, wire_entries(&args[..])))
                .unwrap();
            let after = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
            let values = props(&after, path);
            assert_eq!(
                values["background"],
                if paint == image { "image" } else { paint }
            );
            same(
                &after,
                path,
                &[&format!("background={}", values["background"])],
            );
            assert_eq!(values["background.alpha"], "37");
            assert_eq!(
                props(&after, "/slideMaster[2]"),
                props(&source, "/slideMaster[2]")
            );
            same(&after, path, &args);
            same(&after, path, &[args[1], args[0]]);
            same(&after, path, &[args[0]]);
            assert!(
                edit.patch()
                    .inverse()
                    .apply(&after)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == file.to_bytes().unwrap()
            );
            file = after;
        }
        let cleared = set(&file, path, &["background=none"]);
        assert_eq!(props(&cleared, path)["background"], "none");
        same(&cleared, path, &["background=clear"]);
        if path == "/slide[1]" {
            let bytes = cleared.to_bytes().unwrap();
            let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
            assert!(
                package
                    .presentation()
                    .unwrap()
                    .slide_at(0)
                    .unwrap()
                    .unwrap()
                    .layout()
                    .unwrap()
                    .master_background
            );
        }
    }
}

#[test]
fn master_name_and_picture_placement_do_not_depend_on_key_order() {
    let file = open(DECK);
    let image = format!(
        "background=image:{}/../../test-data/equations/x-squared.png",
        env!("CARGO_MANIFEST_DIR")
    );
    for path in ["/slideMaster[1]", "/slideMaster[3]"] {
        let mut args = ["name=海 🌊", image.as_str(), "background.mode=tile"];
        let a = set(&file, path, &args);
        args.reverse();
        let b = set(&file, path, &args);
        assert!(a.to_bytes().unwrap() == b.to_bytes().unwrap());
        let values = props(&a, path);
        assert_eq!(values["name"], "海 🌊");
        assert_eq!(values["background.mode"], "tile");
        same(&a, path, &args);
        let stretched = set(&a, path, &["background.mode=stretch"]);
        assert_eq!(props(&stretched, path)["background.mode"], "stretch");
    }
}

#[test]
fn invalid_and_unsupported_background_keys_are_distinct() {
    use litchi_ops::{Code, props::wire_entries};
    let file = open(DECK);
    for (field, code) in [
        ("BackGround=garbage", Code::InvalidValue),
        ("BackGround.alpha=101", Code::InvalidValue),
        ("BackGround.mode=center", Code::UnsupportedProperty),
        ("BackGround.mode=tile", Code::UnsupportedProperty),
        ("BackGround.scale=120", Code::UnsupportedProperty),
        ("BackGround.scale=999", Code::InvalidValue),
    ] {
        let err = file
            .set("/slide[1]", wire_entries(&["name=new", field][..]))
            .unwrap_err();
        assert_eq!(err.code(), code, "{field}");
        assert_eq!(err.property_wire(), Some(field.split_once('=').unwrap().0));
    }
    for mut pair in [
        ["background=11223380", "background.alpha=33"],
        ["background=#234567", "background.mode=tile"],
        ["background=none", "background.alpha=1"],
        ["background=123456", "BACKGROUND=999999"],
    ] {
        for _ in 0..2 {
            assert!(
                file.set("/slide[1]", wire_entries(&pair[..])).is_err(),
                "{pair:?}"
            );
            pair.reverse();
        }
    }
}

#[test]
fn office_pictures_are_markers_and_masters_share_the_store() {
    let deck = open("microsoft-office/powerpoint/powerpoint-master-motion.ppt");
    let path = "/slideMaster[1]";
    let values = props(&deck, path);
    assert_eq!(values["background"], "image");
    assert_eq!(values["background.mode"], "stretch");
    same(
        &deck,
        path,
        &["background=image", "background.mode=stretch"],
    );
    let edited = set(&deck, path, &["background=336699"]);
    assert_eq!(props(&edited, path)["background"], "#336699");
    for i in 2..=5 {
        assert_eq!(
            props(&edited, &format!("/slideMaster[{i}]"))["background"],
            "image"
        );
    }
}

#[test]
fn native_shades_include_scheme_derived_and_reflected_colors() {
    for name in [
        "govdocs1/ppt/213579.ppt",
        "poi/test-data/slideshow/45543.ppt",
    ] {
        let file = open(name);
        for (i, paint) in [
            (1, "linear;0066CC;002F5E;90"),
            (2, "linear;002F5E;0066CC;002F5E;90"),
        ] {
            let path = format!("/slideMaster[{i}]");
            assert_eq!(props(&file, &path)["background"], paint);
            same(&file, &path, &[&format!("background={paint}")]);
        }
    }
}

#[test]
fn an_inherited_shade_hides_the_local_texture_and_its_placement() {
    use litchi_ops::{Code, props::wire_entries};
    let file = open("govdocs1/ppt/498968.ppt");
    let path = "/slide[1]";
    let before = file.to_bytes().unwrap();
    assert!(
        !props(&file, path)
            .keys()
            .any(|key| key.starts_with("background"))
    );
    for setting in [
        "background=image",
        "background.mode=stretch",
        "background.mode=tile",
    ] {
        let err = file.set(path, wire_entries([setting])).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
    }
    let changed = set(&file, path, &["background.alpha=40"]);
    let values = props(&changed, path);
    assert_eq!(
        values["background"],
        props(&file, "/slideMaster[1]")["background"]
    );
    assert_eq!(values["background.alpha"], "40");
    assert!(!values.contains_key("background.mode"));
    same(&changed, path, &["background.alpha=40"]);
    assert!(file.to_bytes().unwrap() == before);
}

#[test]
fn a_cleared_title_master_does_not_show_the_main_masters_color() {
    let cleared = set(&open(DECK), "/slideMaster[3]", &["background=none"]);
    let paint = &props(&cleared, "/slideMaster[2]")["background"];
    let change = format!("background={paint}");
    let slide = "/slide[3]";
    let restored = set(&cleared, slide, &[&change]);
    assert_eq!(&props(&restored, slide)["background"], paint);
    same(&restored, slide, &[&change]);
}

#[test]
fn rgba_conflict_skips_only_the_separate_alpha_in_both_orders() {
    use litchi_ops::{
        BatchItem, Code, Props,
        batch::{Options, Unsupported},
    };
    let options = Options::new().unsupported(Unsupported::Warn);
    let check = |deck: &litchi_ops::File, path: &str, color: &'static str| {
        let mut fields = [
            ("background", color),
            ("BackGround.Alpha", "40"),
            ("name", "Updated"),
        ];
        for _ in 0..2 {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(fields));
            let err = deck.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("BackGround.Alpha"));
            let changed = deck.apply_with(&item, &options).unwrap();
            let warnings = &changed.value().warnings;
            assert_eq!(warnings.len(), 1);
            assert_eq!(warnings[0].property_wire(), Some("BackGround.Alpha"));
            let values = props(changed.file(), path);
            assert_eq!(values["name"], "Updated");
            assert!(values["background"].starts_with("#FF0000"), "{color}");
            assert_eq!(values["background.alpha"], "50");
            fields.reverse();
        }
    };
    let deck = open(DECK);
    for path in ["/slide[1]", "/slideMaster[1]", "/slideMaster[3]"] {
        for color in ["#FF000080", "80FF0000", "rgba(255,0,0,0.5)"] {
            check(&deck, path, color);
        }
        for color in ["FFFF0000", "#FF0000FF"] {
            let values = props(&set(&deck, path, &[&format!("background={color}")]), path);
            assert_eq!(values["background"], "#FF0000", "{color}");
        }
    }
    #[cfg(feature = "pptx")]
    {
        let xml = open("ooxml/pptx/shapes.pptx");
        for path in ["/slide[1]", "/slideMaster[1]", "/slideLayout[1]"] {
            for color in ["#FF000080", "80FF0000", "#F008", "hsla(0,100%,50%,0.5)"] {
                if color != "#F008" {
                    check(&xml, path, color);
                }
                let values = props(&set(&xml, path, &[&format!("background={color}")]), path);
                assert!(values["background"].starts_with("#FF0000"), "{color}");
            }
            let values = props(&set(&xml, path, &["background=FFFF0000"]), path);
            assert_eq!(values["background"], "#FF0000");
        }
    }
}

fn check_background(
    file: &litchi_ops::File,
    check: impl FnOnce(&litchi_ppt::odraw::prop::Props<'_>, &[u8]),
) {
    use litchi_ppt::odraw::{Container, Flags, RecordKind, Shape, prop::Id};
    let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = pkg.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let root = drawing
        .records()
        .iter()
        .find(|r| r.kind() == RecordKind::DgContainer)
        .unwrap();
    let dg = Container::try_new(root.clone()).unwrap();
    let shape = dg
        .find_all(RecordKind::SpContainer)
        .unwrap()
        .into_iter()
        .map(|r| Shape::from_record(r, root.limits()).unwrap())
        .find(|s| s.flags().contains(Flags::BACKGROUND))
        .unwrap();
    let props = shape.props();
    let slot = props.get_int(Id::FillBlip).unwrap();
    let picture = reader.image_at(slot as u32).unwrap().unwrap();
    check(props, picture.data().unwrap());
}

const PNG: &[u8] = include_bytes!("../../../../test-data/equations/x-squared.png");
fn picture_fill() -> String {
    use base64::{Engine as _, engine::general_purpose::STANDARD};
    format!("image:data:image/png;base64,{}", STANDARD.encode(PNG))
}

#[test]
fn tiled_background_aligns_picture_and_page_corners() {
    use litchi_ppt::odraw::prop::Id;
    let path = "/slide[1]";
    let image = format!("background={}", picture_fill());
    let tiled = set(&open(DECK), path, &[&image, "background.mode=tile"]);
    let origins = [
        Id::FillOriginX,
        Id::FillOriginY,
        Id::FillShapeOriginX,
        Id::FillShapeOriginY,
    ];
    check_background(&tiled, |p, data| {
        assert_eq!(data, PNG);
        for id in origins {
            assert_eq!(p.get_int(id), Some(-32768));
        }
    });
    same(&tiled, path, &["background.mode=tile", &image]);
    let stretch = set(&tiled, path, &["background.mode=stretch"]);
    check_background(&stretch, |p, data| {
        assert_eq!(data, PNG);
        for id in origins {
            assert!(!p.has(id));
        }
    });
}

#[test]
fn changing_the_opacity_of_an_inherited_tile_keeps_its_origin() {
    use litchi_ppt::odraw::prop::Id;
    let ids = [
        Id::FillOriginX,
        Id::FillOriginY,
        Id::FillShapeOriginX,
        Id::FillShapeOriginY,
    ];
    let encode = |values: [i32; 4]| {
        ids.iter()
            .zip(values)
            .flat_map(|(id, value)| [&id.raw().to_le_bytes()[..], &value.to_le_bytes()].concat())
            .collect::<Vec<_>>()
    };
    let image = format!("background={}", picture_fill());
    let tile = [image.as_str(), "background.mode=tile"];
    let slide = "/slide[1]";

    // The slide follows a tiled master and keeps a hidden tile of its own.
    let local = set(&open(DECK), slide, &tile);
    let hidden = set(&local, slide, &["background=none"]);
    let tiled = set(&hidden, "/slideMaster[1]", &tile);
    // Give the master an origin that differs from the one of new tiles.
    let mut bytes = tiled.to_bytes().unwrap();
    let origin = [1000, -2000, 3000, -4000];
    let (old, new) = (encode([-32768; 4]), encode(origin));
    let at = bytes.windows(old.len()).rposition(|w| w == old).unwrap();
    bytes[at..at + new.len()].copy_from_slice(&new);
    let file = litchi_ops::open_bytes(bytes).unwrap();

    let expect = |file: &litchi_ops::File, values: [i32; 4]| {
        check_background(file, |p, data| {
            assert_eq!(data, PNG);
            assert_eq!(ids.map(|id| p.get_int(id)), values.map(Some));
        });
    };
    for fields in [
        &["background.alpha=60"][..],
        &["background=image", "background.alpha=60"],
        &["background.mode=tile", "background.alpha=60"],
    ] {
        let copy = set(&file, slide, fields);
        assert_eq!(props(&copy, slide)["background.alpha"], "60");
        expect(&copy, origin);
        same(&copy, slide, fields);
        let again = set(&copy, slide, &["background.alpha=30"]);
        expect(&again, origin);
    }
    // A tile that the edit itself introduces starts in the corner.
    let stretched = set(&file, slide, &["background.mode=stretch"]);
    let new = set(&stretched, slide, &["background.mode=tile"]);
    expect(&new, [-32768; 4]);
}

#[test]
fn warning_mode_validates_numeric_colors_and_repeated_alpha_before_skipping() {
    use litchi_ops::{
        Code,
        batch::{self, Options, Unsupported},
    };
    let file = open(DECK);
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (extra, valid) in [
        ("", true),
        (r#","Background.Alpha":50"#, true),
        (r#","Background.Alpha":101"#, false),
    ] {
        let json = format!(
            r#"[{{"command":"set","path":"/slide[1]","props":{{"background":11442200,"background.alpha":30,"name":"Updated"{extra}}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let result = file.batch_with(&items, &warn);
        if !valid {
            assert_eq!(result.unwrap_err().code(), Code::InvalidValue);
            continue;
        }
        let changed = result.unwrap();
        let values = props(changed.file(), "/slide[1]");
        assert_eq!(values["background"], "#442200");
        assert_eq!(values["background.alpha"], "7");
        assert_eq!(values["name"], "Updated");
    }
}

#[test]
fn libreoffice_background_reopens_with_its_new_picture_or_pattern() {
    let source = open("office-interop/libreoffice-resaved/45543-transition-litchi.ppt");
    let path = "/slide[1]";
    let image = format!("background={}", picture_fill());
    let pattern = "background=pattern:pct50:FF0000:00FF00";
    for (field, expected) in [
        (image.as_str(), "image"),
        (pattern, "pattern:pct50:#FF0000:#00FF00"),
    ] {
        let result = set(&source, path, &[field]);
        assert_eq!(props(&result, path)["background"], expected);
        check_background(&result, |_, data| {
            if field == pattern {
                assert_eq!(&data[40..48], &[255, 255, 255, 0, 0, 0, 0, 0]);
                assert_eq!(
                    data[48..80].iter().step_by(4).copied().collect::<Vec<_>>(),
                    [0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55, 0xaa, 0x55]
                );
            } else {
                assert_eq!(data, PNG);
            }
        });
        same(&result, path, &[field]);
        same(&result, path, &[&format!("background={expected}")]);
    }
}

#[test]
fn slide_fill_creates_only_the_missing_background_and_preserves_other_drawings() {
    use litchi_ops::props::wire_entries;
    let visual = "microsoft-office/powerpoint/powerpoint-visual-objects.ppt";
    for (name, path) in [
        ("ole/ppt/text-margins.ppt", "/slide[1]"),
        ("ole/ppt/SampleShow.ppt", "/slide[1]"),
        (visual, "/slide[5]"),
    ] {
        let deck = open(name);
        assert!(!props(&deck, path).contains_key("background"));
        same(&deck, path, &["background=none"]);
        same(&deck, path, &["background=#FFFFFF"]);
        let before = deck.to_bytes().unwrap();
        let image = picture_fill();
        for paint in ["#345678", "pattern:diagCross:#1144CC:#BBBBBB", &image] {
            let fill = format!("background={paint}");
            let mut args = [fill.as_str(), "background.alpha=40"];
            let commit = deck
                .edit(|tx| tx.set(path, wire_entries(&args[..])))
                .unwrap();
            let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            let values = props(&reopened, path);
            assert_eq!(
                values["background"],
                if paint == image { "image" } else { paint }
            );
            assert_eq!(values["background.alpha"], "40");
            args.reverse();
            same(&reopened, path, &args);
            assert_eq!(deck.text().unwrap(), reopened.text().unwrap());
            assert_eq!(
                props(&deck, "/slideMaster[1]"),
                props(&reopened, "/slideMaster[1]")
            );
            if paint == image && path == "/slide[1]" {
                check_background(&reopened, |_, bytes| assert_eq!(bytes, PNG));
            }
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(&reopened)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
        }
    }
}
