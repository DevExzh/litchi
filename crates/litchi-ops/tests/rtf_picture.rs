#![cfg(feature = "rtf")]

use litchi_ops::{File, open_bytes, wire_props};

#[path = "rtf_picture/size.rs"]
mod size;

const FIRST: &str = "/body/p[1]/picture[1]";
const PAIR: &str = r"{\rtf1\ansi\pard A{\*\shppict{\pict{\*\picprop\shplid9{\sp{\sn wzName}{\sv name}}{\sp{\sn wzDescription}{\sv old}}}\picscalex50\picwgoal2880\pichgoal1440\piccropl288\pngblip 89504e470d0a1a0a}}{\nonshppict{\pict\picscalex50\picwgoal2880\pichgoal1440\piccropl288\wmetafile8 01020304}}B{\pict\pngblip\picwgoal30 00}\par}";

fn property(file: &File, key: &str) -> String {
    file.get(FIRST)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn word_pair_is_one_picture_and_updates_both_copies() {
    let file = open_bytes(PAIR.as_bytes().to_vec()).unwrap();
    assert_eq!(file.query("picture").unwrap().count(), 2);
    assert_eq!(property(&file, "alt"), "old");
    assert_eq!(property(&file, "crop"), "10,0,0,0");
    let alt = r"new {δ}\";
    let commit = file
        .edit(|edit| {
            edit.set(
                FIRST,
                wire_props! {"w"=>"2in","height"=>"2in","altText"=>alt,"crop"=>"10,20,5,0"},
            )?;
            Ok(())
        })
        .unwrap();
    let next = commit.file();
    assert_eq!(property(next, "width"), "5.08cm");
    assert_eq!(property(next, "height"), "5.08cm");
    assert_crop(next, [10., 20., 5., 0.]);
    assert_eq!(property(next, "alt"), alt);
    let bytes = next.to_bytes().unwrap();
    let rtf = std::str::from_utf8(&bytes).unwrap();
    assert_eq!(rtf.matches(r"\sn wzDescription").count(), 2);
    let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    for copy in &package.pictures()[..2] {
        assert_eq!(copy.display_twips(), [Some(2880), Some(2880)]);
        assert_eq!(copy.crop, package.pictures()[0].crop);
    }
    assert!(rtf.ends_with(r"B{\pict\pngblip\picwgoal30 00}\par}"));
    assert!(rtf.contains(r"{\sp{\sn wzName}{\sv name}}"));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(next)
            .unwrap()
            .to_bytes()
            .unwrap(),
        PAIR.as_bytes()
    );
    let same = next
        .set(
            FIRST,
            wire_props! {"alt"=>alt,"width"=>"5.08cm","height"=>"5.08cm","crop"=>"10,20,5,0"},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
}

#[test]
fn resolve_equal_edges_against_the_final_extent_in_both_orders() {
    let file = open_bytes(PAIR.as_bytes().to_vec()).unwrap();
    let equal = file
        .set(
            FIRST,
            wire_props! {"width"=>property(&file,"width"),"crop"=>"10,0,0,0","alt"=>"old"},
        )
        .unwrap();
    assert_eq!(equal.to_bytes().unwrap(), PAIR.as_bytes());
    for p in [
        wire_props! {"cropLeft"=>"10%","width"=>"3in"},
        wire_props! {"width"=>"3in","cropLeft"=>"10%"},
    ] {
        let next = file.set(FIRST, p).unwrap();
        assert_crop(&next, [10., 0., 0., 0.]);
        assert_eq!(property(&next, "width"), "7.62cm");
        let native = litchi_rtf::Package::from_bytes(&next.to_bytes().unwrap()).unwrap();
        for copy in &native.pictures()[..2] {
            let goal = copy.goal_width.unwrap();
            assert!(goal.abs_diff(2880) < 58);
            assert_eq!(copy.crop.left, Some((goal + 5) / 10));
        }
    }
    for p in [
        wire_props! {"cropLeft"=>"10","crop"=>"0"},
        wire_props! {"crop"=>"10","cropRight"=>"0"},
        wire_props! {"w"=>"2in","width"=>"3in"},
        wire_props! {"alt"=>"x","description"=>"x"},
        wire_props! {"crop"=>"101","width"=>"1in"},
        wire_props! {"width"=>"1in","crop"=>"1,2"},
    ] {
        assert!(file.set(FIRST, p).is_err());
    }
    assert_eq!(file.to_bytes().unwrap(), PAIR.as_bytes());
}

#[test]
fn binary_data_and_nested_groups_stay_verbatim() {
    let mut bytes = br"{\rtf1\ansi\pard X{\b {\pict\pngblip\picwgoal1440\bin6 ".to_vec();
    bytes.extend_from_slice(b"\xff\\}{}\x00");
    bytes.extend_from_slice(br"}}Y\par}");
    let file = open_bytes(bytes.clone()).unwrap();
    let result = file.set(FIRST, wire_props! {"width"=>"2in"}).unwrap();
    let start = bytes.windows(5).position(|s| s == br"\pict").unwrap() + 5;
    bytes.splice(start..start, br"\picscalex200 ".iter().copied());
    assert_eq!(result.to_bytes().unwrap(), bytes);
}

#[test]
fn replace_source_and_keep_picture_paths_stable_in_one_commit() {
    let file = open_bytes(PAIR.as_bytes().to_vec()).unwrap();
    let commit = file
        .edit(|edit| {
            edit.set(
                FIRST,
                wire_props! {"src"=>"data:image/jpeg;base64,/9j/2Q==","cropBottom"=>"5%"},
            )?;
            edit.set("/body/p[1]/img[2]", wire_props! {"h"=>"12pt"})?;
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(property(commit.file(), "type"), "jpeg");
    let s = String::from_utf8(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(s.matches("ffd8ffd9").count(), 2);
    assert_eq!(s.matches(r"\jpegblip").count(), 2);
    assert!(s.contains(r"\pichgoal240"));
    assert!(
        file.set(FIRST, wire_props! {"src"=>"data:image/png;base64,AQ=="})
            .is_err()
    );
}

#[test]
fn dump_warns_once_and_replays_text() {
    let file = open_bytes(PAIR.as_bytes().to_vec()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("picture"))
            .count(),
        1
    );
    litchi_ops::create(litchi_core::FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap();
}

#[test]
fn selection_compares_each_picture_and_preserves_untouched_targets() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    let file = open_bytes(PAIR.as_bytes().to_vec()).unwrap();
    let all = Query::parse("picture")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse("/").unwrap())));
    let result = file
        .set(all, wire_props! {"width"=>property(&file,"width")})
        .unwrap();
    assert_eq!(
        String::from_utf8(result.to_bytes().unwrap()).unwrap(),
        PAIR.replace(r"\pict\pngblip", r"\pict\picscalex4320 \pngblip")
    );
}

fn assert_crop(file: &File, expected: [f64; 4]) {
    let crop = property(file, "crop");
    for (part, n) in crop.split(',').zip(expected) {
        assert!((part.parse::<f64>().unwrap() - n).abs() < 0.05, "{crop}");
    }
}

#[test]
fn word_crop_uses_the_unscaled_goal_even_after_resizing() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/word/word-visual-objects.rtf"
    );
    let file = open_bytes(std::fs::read(path).unwrap()).unwrap();
    let picture = "/body/p[3]/picture[1]";
    for props in [
        wire_props! {"crop"=>"10,0,10,0","width"=>"2in"},
        wire_props! {"width"=>"2in","crop"=>"10,0,10,0"},
    ] {
        let edited = file.set(picture, props).unwrap();
        let bytes = edited.to_bytes().unwrap();
        let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        for pic in &package.pictures()[..2] {
            let width = pic.goal_width.unwrap();
            let edge = (width + 5) / 10;
            assert_eq!(pic.crop.left, Some(edge));
            assert_eq!(pic.crop.right, Some(edge));
            assert_eq!((width - 2 * edge) * pic.scale_x.unwrap_or(100) / 100, 2880);
        }
    }
    let cropped = file.set(picture, wire_props! {"cropLeft"=>10}).unwrap();
    let package = litchi_rtf::Package::from_bytes(&cropped.to_bytes().unwrap()).unwrap();
    let pic = &package.pictures()[0];
    assert_eq!(pic.display_twips()[0], Some(4300));
    assert_eq!(pic.crop.left, Some((pic.goal_width.unwrap() + 5) / 10));
    assert_ne!(pic.scale_x.unwrap_or(100), 100);
}

#[test]
fn word_negative_crops_extend_the_drawn_image_to_match_the_docx_twin() {
    use std::io::Read;
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/word");
    let mut twin =
        zip::ZipArchive::new(std::fs::File::open(root.join("word-vector-diagram.docx")).unwrap())
            .unwrap();
    let mut xml = String::new();
    twin.by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    assert!(xml.contains(r#"<wp:extent cx="5486400" cy="3200400""#));
    let file = open_bytes(std::fs::read(root.join("word-vector-diagram.rtf")).unwrap()).unwrap();
    let target = "/body/p[7]/picture[1]";
    let prop = |name: &str| {
        file.get(target)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == name)
            .unwrap()
            .to_string()
    };
    assert_eq!(prop("crop"), "0,-126.735,0,-128.163");
    let original = file.to_bytes().unwrap();
    assert_eq!(
        file.set(
            target,
            wire_props! {"height"=>prop("height"),"crop"=>prop("crop")}
        )
        .unwrap()
        .to_bytes()
        .unwrap(),
        original
    );
    let native = litchi_rtf::Package::from_bytes(&original).unwrap();
    let (i, _) = native.inline_pictures_from(0, 0).nth(1).unwrap();
    for copy in &native.pictures()[i..i + 2] {
        // Word rounded the two RTF scale factors to 96% and 97%.
        let height = (1470 + 1863 + 1884) * copy.scale_y.unwrap() / 100;
        assert_eq!(copy.display_twips()[1], Some(height));
        assert!(height.abs_diff(3_200_400 / 635) < 53);
    }
    let resized = file.set(target, wire_props! {"height"=>"3in"}).unwrap();
    let native = litchi_rtf::Package::from_bytes(&resized.to_bytes().unwrap()).unwrap();
    for copy in &native.pictures()[i..i + 2] {
        assert_eq!(copy.display_twips()[1], Some(4320));
        assert_eq!(copy.crop, native.pictures()[i].crop);
    }
    file.set(target, wire_props! {"crop"=>10}).unwrap();
}

#[test]
fn png_density_cannot_change_goal_based_crop_or_drawn_width() {
    // A PNG header with a pHYs chunk and a 1440-twip RTF goal.
    let mut png =
        b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\x02X\0\0\x01,\x08\x02\0\0\0\0\0\0\0\0\0\0\x09pHYs"
            .to_vec();
    for density in [2835_u32, 5669, 5906, 11811] {
        let start = png.len();
        png.extend(density.to_be_bytes().repeat(2));
        png.extend([1, 0, 0, 0, 0]);
        let payload = png.iter().map(|b| format!("{b:02x}")).collect::<String>();
        let raw = format!(
            r"{{\rtf1\ansi\pard X{{\pict\picscalex50\picwgoal1440\pichgoal1440\pngblip {payload}}}\par}}"
        );
        let file = open_bytes(raw.into_bytes()).unwrap();
        let result = file.set(FIRST, wire_props! {"crop"=>"10,0,25,0"}).unwrap();
        assert_eq!(property(&result, "width"), property(&file, "width"));
        assert_eq!(property(&result, "crop"), "10,0,25,0");
        let native = litchi_rtf::Package::from_bytes(&result.to_bytes().unwrap()).unwrap();
        let pic = &native.pictures()[0];
        assert_eq!(pic.goal_width, Some(1440));
        assert_eq!(pic.crop.left, Some(144));
        assert_eq!(pic.crop.right, Some(360));
        assert_eq!(pic.scale_x, Some(77));
        png.truncate(start);
    }
}

#[test]
fn repeating_a_rounded_crop_is_a_noop_and_does_not_block_alt_text() {
    let file = open_bytes(
        br"{\rtf1\ansi\pard X{\pict\picscalex50\picwgoal1440\pichgoal1440\pngblip 00}\par}"
            .to_vec(),
    )
    .unwrap();
    let first = file.set(FIRST, wire_props! {"cropLeft"=>"12.345"}).unwrap();
    assert_ne!(property(&first, "crop"), "12.345,0,0,0");
    let same = first
        .set(FIRST, wire_props! {"cropLeft"=>"12.345"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), first.to_bytes().unwrap());
    let updated = first
        .set(FIRST, wire_props! {"cropLeft"=>"12.345","alt"=>"hi"})
        .unwrap();
    assert_eq!(property(&updated, "alt"), "hi");
    assert_eq!(property(&updated, "crop"), property(&first, "crop"));
    assert!(
        file.set(FIRST, wire_props! {"cropLeft"=>60,"cropRight"=>60})
            .is_err()
    );
}

#[test]
fn typed_crop_edges_use_percent_units() {
    use litchi_ops::{props, vocab::keys::picture};
    let file = open_bytes(PAIR.as_bytes().to_vec()).unwrap();
    let edited = file
        .set(
            FIRST,
            props! {picture::CROP_LEFT => 12.5, picture::CROP_TOP => 5.0},
        )
        .unwrap();
    assert_crop(&edited, [12.5, 5., 0., 0.]);
}

#[test]
fn aggregate_zero_edges_do_not_require_an_unrelated_dimension() {
    let file =
        open_bytes(br"{\rtf1\ansi\pard X{\pict\picwgoal1440\pngblip 00}\par}".to_vec()).unwrap();
    let edited = file.set(FIRST, wire_props! {"crop"=>"10,0,0,0"}).unwrap();
    assert_eq!(property(&file, "width"), property(&edited, "width"));
    assert_crop(&edited, [10., 0., 0., 0.]);
}

#[test]
fn fallback_can_be_selected_replaced_and_removed_as_one_picture() {
    let input = br"{\rtf1 A{\*\shppict{\pict\pngblip 00}}{\nonshppict{\pict\jpegblip ffd8ffd9}}B{\pict\pngblip 01}C}";
    let file = open_bytes(input.to_vec()).unwrap();
    assert_eq!(file.query("image").unwrap().count(), 2);
    assert_eq!(property(&file, "type"), "jpeg");
    let set = file
        .edit(|edit| {
            edit.set(
                FIRST,
                wire_props! {"src"=>"data:image/jpeg;base64,/9j/4P/Z"},
            )?;
            Ok(())
        })
        .unwrap();
    let bytes = set.file().to_bytes().unwrap();
    assert_eq!(
        String::from_utf8_lossy(&bytes)
            .matches("ffd8ffe0ffd9")
            .count(),
        2
    );
    let removed = file
        .edit(|edit| {
            edit.remove(FIRST)?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        removed.file().to_bytes().unwrap(),
        br"{\rtf1 AB{\pict\pngblip 01}C}"
    );
    for commit in [removed, set] {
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
fn matching_text_offsets_across_a_note_do_not_pair_two_pictures() {
    let input = br"{\rtf1 A{\*\shppict{\pict\pngblip 00}}{\footnote Test}{\nonshppict{\pict\jpegblip ffd8ffd9}}B}";
    let file = open_bytes(input.to_vec()).unwrap();
    assert_eq!(file.query("image").unwrap().count(), 2);
    let edited = file.set(FIRST, wire_props! {"alt"=>"First"}).unwrap();
    assert!(
        edited
            .to_bytes()
            .unwrap()
            .ends_with(br"{\footnote Test}{\nonshppict{\pict\jpegblip ffd8ffd9}}B}")
    );
}

#[test]
fn removing_grouped_picture_preserves_adjacent_revisions() {
    use litchi_ops::{BatchItem, BatchMode};
    let source = br"{\rtf1\ansi\pard First{\revised Lead}{\i {\pict\pngblip\picw10\pich10 89504e470d0a1a0a0000000d49484452}}{\deleted old} End\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let expected = br"{\rtf1\ansi\pard First{\revised Lead}{\i }{\deleted old} End\par}";
    assert_eq!(file.remove(FIRST).unwrap().to_bytes().unwrap(), expected);
    let mut remove = BatchItem::new("remove");
    remove.path = Some(FIRST.into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch([&remove], mode).unwrap();
        assert_eq!(result.file().to_bytes().unwrap(), expected);
        let reopened = open_bytes(expected.as_slice()).unwrap();
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
    }
}
