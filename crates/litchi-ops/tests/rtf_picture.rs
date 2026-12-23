#![cfg(feature = "rtf")]

use litchi_ops::{File, open_bytes, wire_props};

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
    assert_eq!(property(next, "crop"), "10,20,5,0");
    assert_eq!(property(next, "alt"), alt);
    let bytes = next.to_bytes().unwrap();
    let rtf = std::str::from_utf8(&bytes).unwrap();
    for control in [
        r"\picscalex100",
        r"\piccropl288",
        r"\piccropr144",
        r"\piccropt576",
        r"\pichgoal2880",
        r"\sn wzDescription",
    ] {
        assert_eq!(rtf.matches(control).count(), 2, "{control}");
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
            wire_props! {"width"=>"2.54cm","crop"=>"10,0,0,0","alt"=>"old"},
        )
        .unwrap();
    assert_eq!(equal.to_bytes().unwrap(), PAIR.as_bytes());
    for p in [
        wire_props! {"cropLeft"=>"10%","width"=>"3in"},
        wire_props! {"width"=>"3in","cropLeft"=>"10%"},
    ] {
        let next = file.set(FIRST, p).unwrap();
        assert_eq!(property(&next, "crop"), "10,0,0,0");
        assert_eq!(property(&next, "width"), "7.62cm");
        assert_eq!(
            String::from_utf8(next.to_bytes().unwrap())
                .unwrap()
                .matches(r"\piccropl432")
                .count(),
            2
        );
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
    let start = bytes.windows(4).position(|s| s == b"1440").unwrap();
    bytes[start..start + 4].copy_from_slice(b"2880");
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
    let result = file.set(all, wire_props! {"width"=>"1in"}).unwrap();
    assert_eq!(
        String::from_utf8(result.to_bytes().unwrap()).unwrap(),
        PAIR.replace("picwgoal30 ", "picwgoal1440 ")
    );
}

#[test]
fn word_crop_uses_the_source_image_even_after_resizing() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/word/word-visual-objects.rtf"
    );
    let file = open_bytes(std::fs::read(path).unwrap()).unwrap();
    let picture = "/body/p[3]/picture[1]";
    let edited = file
        .set(
            picture,
            wire_props! {"width"=>"2in","height"=>"1.5in","crop"=>"10,5,10,5"},
        )
        .unwrap();
    let bytes = edited.to_bytes().unwrap();
    // The 1024 by 768 JPEG has no specified density. Its displayed
    // width changes, but each copy still crops 10% of the source width.
    for control in [br"\piccropl1536".as_slice(), br"\piccropt576"] {
        assert_eq!(
            bytes
                .windows(control.len())
                .filter(|w| *w == control)
                .count(),
            2
        );
    }
    assert_eq!(
        bytes,
        edited
            .set(picture, wire_props! {"crop"=>"10,5,10,5"})
            .unwrap()
            .to_bytes()
            .unwrap()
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
    assert_eq!(property(&edited, "crop"), "12.5,5,0,0");
}
