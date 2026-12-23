//! Missing or partial RTF picture goals.

use super::{FIRST, property};
use litchi_ops::{Code, File, open_bytes, wire_props};

fn source(kind: &str, data: &[u8], goals: &str) -> File {
    let size = if kind.contains("metafile") || kind.contains("emf") {
        r"\picw10583\pich5292"
    } else {
        r"\picw600\pich300"
    };
    let hex = data.iter().map(|b| format!("{b:02x}")).collect::<String>();
    let input = format!(
        r"{{\rtf1\ansi\pard A{{\pict\picscalex50\picscaley40{size}{goals}{kind} {hex}}}B\par}}"
    );
    open_bytes(input.into_bytes()).unwrap()
}

fn dimensions(file: &File) -> [Option<i32>; 2] {
    let package = litchi_rtf::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let picture = &package.pictures()[0];
    let size = picture.display_twips();
    assert_eq!(size, [picture.computed_width(), picture.computed_height()]);
    size
}

#[test]
fn each_axis_uses_its_explicit_goal_or_the_image_units() {
    // 600 x 300 pixels at 144 dpi (5669 pixels/metre), or the same frame in 0.01 mm.
    let png = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\x02X\0\0\x01,\x08\x02\0\0\0\0\0\0\0\0\0\0\x09pHYs\0\0\x16%\0\0\x16%\x01\0\0\0\0";
    let jpeg = b"\xff\xd8\xff\xe0\0\x10JFIF\0\x01\x01\x01\0\x90\0\x90\0\0\xff\xc0\0\x07\x08\x01,\x02X\xff\xd9";
    let mut dib = [0u8; 40];
    for (i, n) in [(0, 40_i32), (4, 600), (8, -300), (24, 5669), (28, 5669)] {
        dib[i..i + 4].copy_from_slice(&n.to_le_bytes());
    }
    for (kind, bytes) in [
        (r"\pngblip", png.as_slice()),
        (r"\jpegblip", jpeg),
        (r"\emfblip", &[1, 2]),
        (r"\wmetafile8", &[1, 2]),
        (r"\wmetafile3", &[1, 2]),
        (r"\dibitmap0", &dib),
    ] {
        for (goals, w, h) in [
            ("", 3000, 1200),
            (r"\picwgoal0\pichgoal0", 3000, 1200),
            (r"\picwgoal4000", 2000, 1200),
            (r"\pichgoal2000", 3000, 800),
            (r"\picwgoal4000\pichgoal2000", 2000, 800),
        ] {
            let file = source(kind, bytes, goals);
            assert_eq!(dimensions(&file), [Some(w), Some(h)], "{kind} {goals}");
            let changed = file.set(FIRST, wire_props! {"crop"=>"10,0,20,5"}).unwrap();
            assert_eq!(dimensions(&changed), dimensions(&file), "{kind} {goals}");
            let repeated = changed
                .set(FIRST, wire_props! {"crop"=>"10,0,20,5"})
                .unwrap();
            assert_eq!(changed.to_bytes().unwrap(), repeated.to_bytes().unwrap());
            for key in ["width", "height"] {
                assert_eq!(property(&file, key), property(&changed, key));
            }
        }
    }
}

#[test]
fn unknown_units_need_explicit_extents_only_on_cropped_axes() {
    for kind in [
        r"\wmetafile1",
        r"\wmetafile6",
        r"\pngblip",
        r"\jpegblip",
        r"\dibitmap0",
    ] {
        for (goals, w, h) in [
            ("", None, None),
            (r"\picwgoal0\pichgoal0", None, None),
            (r"\picwgoal4000", Some(2000), None),
            (r"\pichgoal2000", None, Some(800)),
            (r"\picwgoal4000\pichgoal2000", Some(2000), Some(800)),
        ] {
            let file = source(kind, &[1, 2], goals);
            assert_eq!(dimensions(&file), [w, h]);
            for (key, axis) in [("cropLeft", w), ("cropBottom", h)] {
                let result = file.set(FIRST, wire_props! {key=>10});
                if axis.is_some() {
                    assert_eq!(dimensions(&result.unwrap()), [w, h]);
                } else {
                    let err = result.unwrap_err();
                    assert_eq!(err.code(), Code::UnsupportedCapability);
                    assert!(err.message().contains("width and height"));
                }
            }
            let sized = file
                .set(
                    FIRST,
                    wire_props! {"width"=>"2in","height"=>"1in","crop"=>"10,0,20,5"},
                )
                .unwrap();
            assert_eq!(dimensions(&sized), [Some(2880), Some(1440)]);
        }
    }
}

#[test]
fn a_crop_or_resize_preserves_the_original_goal_as_closely_as_possible() {
    let raw = br"{\rtf1\ansi\pard A{\pict\picwgoal6000\pichgoal3000\picscalex100\picscaley100\pngblip 00}\par}";
    let file = open_bytes(raw.to_vec()).unwrap();
    let resized = file
        .set(FIRST, wire_props! {"width"=>"2in","height"=>"1in"})
        .unwrap();
    let crop = || wire_props! {"crop"=>"10,0,20,5"};
    for (before, size) in [(&file, [6000, 3000]), (&resized, [2880, 1440])] {
        let edited = before.set(FIRST, crop()).unwrap();
        let bytes = edited.to_bytes().unwrap();
        let native = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        let picture = &native.pictures()[0];
        assert_eq!(picture.display_twips(), size.map(Some));
        assert!(picture.goal_width.unwrap().abs_diff(6000) < 120);
        assert!(picture.goal_height.unwrap().abs_diff(3000) < 60);
        if size[0] == 6000 {
            assert_eq!(picture.goal_width, Some(5995));
            assert_eq!(picture.scale_x, Some(143));
        }
        super::assert_crop(&edited, [10., 0., 20., 5.]);
        assert_eq!(
            edited.set(FIRST, crop()).unwrap().to_bytes().unwrap(),
            bytes
        );
        let props = wire_props! {"crop"=>property(&edited,"crop"),"height"=>property(&edited,"height"),"width"=>property(&edited,"width")};
        assert_eq!(edited.set(FIRST, props).unwrap().to_bytes().unwrap(), bytes);
    }
    for v in ["99.999,0,0,0", "0,0,0,99.999"] {
        assert!(file.set(FIRST, wire_props! {"crop"=>v}).is_err());
    }
}

#[test]
fn replacing_an_image_keeps_its_density_based_size_in_either_order() {
    let file = source(r"\emfblip", &[1, 2], "");
    let src = "data:image/jpeg;base64,/9j/2Q==";
    let w = property(&file, "width");
    for props in [
        wire_props! {"width"=>w.clone(),"src"=>src},
        wire_props! {"src"=>src,"width"=>w.clone()},
    ] {
        let edited = file.set(FIRST, props).unwrap();
        assert_eq!(dimensions(&edited), [Some(3000), Some(1200)]);
        assert_eq!(
            edited
                .set(FIRST, wire_props! {"src"=>src})
                .unwrap()
                .to_bytes()
                .unwrap(),
            edited.to_bytes().unwrap()
        );
    }
}

#[test]
fn explicit_extents_can_replace_unknown_crop_references() {
    let file = source(r"\pngblip", &[1, 2], r"\piccropl50\piccropb150");
    assert!(file.set(FIRST, wire_props! {"crop"=>10}).is_err());
    let sized = file
        .set(
            FIRST,
            wire_props! {"width"=>"2in","height"=>"1in","crop"=>10},
        )
        .unwrap();
    assert_eq!(dimensions(&sized), [Some(2880), Some(1440)]);
    super::assert_crop(&sized, [10.; 4]);
}
