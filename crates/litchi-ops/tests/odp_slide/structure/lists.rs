//! A paragraph's list style, level and restart belong to that paragraph.
use super::{BatchItem, FLAT, File, exercise, presentations, xml};

const BOX: &str = "/slide[1]/shape[1]";
const SECOND: &str = "/slide[2]/shape[1]";
const STORY: &str = r#"<text:p>Plain</text:p><text:list text:style-name="Bullet"><text:list-item><text:p>B</text:p><text:list><text:list-item><text:p>Sub</text:p></text:list-item></text:list></text:list-item><text:list-item><text:p>C</text:p></text:list-item></text:list><text:list text:style-name="Number"><text:list-item text:start-value="7"><text:p>N</text:p></text:list-item><text:list-item><text:p>M</text:p></text:list-item></text:list>"#;
fn source() -> String {
    FLAT.replace("<text:p>Title</text:p>",STORY).replace("d:name=\"Two\" d:style-name=\"dp\" d:master-page-name=\"Default\"/>","d:name=\"Two\" d:style-name=\"dp\" d:master-page-name=\"Default\"><d:frame><d:text-box><text:p>Other</text:p></d:text-box></d:frame></d:page>")
}
fn levels(file: &File, page: usize) -> Vec<(String, u8)> {
    let raw = xml(file);
    let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
    scene.pages()[page].objects()[0]
        .story()
        .unwrap()
        .paragraphs()
        .iter()
        .map(|p| (p.text().to_owned(), p.level()))
        .collect()
}

#[test]
fn levels_and_styles_move_between_bullets_and_plain_text() {
    for file in presentations(&source()) {
        for (cmd, index, expected) in [
            ("move", 2, "B Sub Plain C N M"),
            ("swap", 2, "Sub B Plain C N M"),
            ("swap", 4, "N B Sub C Plain M"),
        ] {
            let mut item = BatchItem::new(cmd);
            item.path = Some(format!("{BOX}/paragraph[1]").into());
            if cmd == "move" {
                item.index = Some(index);
            } else {
                item.path2 = Some(format!("{BOX}/paragraph[{}]", index + 1).into());
            }
            let after = exercise(&file, &[item]);
            assert_eq!(
                levels(&after, 0),
                expected
                    .split_whitespace()
                    .map(|s| (
                        s.to_owned(),
                        match s {
                            "Plain" => 0,
                            "Sub" => 2,
                            _ => 1,
                        }
                    ))
                    .collect::<Vec<_>>()
            );
            let raw = xml(&after);
            assert!(raw.contains(r#"text:start-value="7"><text:p>N</text:p>"#));
        }
    }
}

#[test]
fn a_transfer_to_another_frame_keeps_the_source_list() {
    for file in presentations(&source()) {
        for cmd in ["add", "move", "swap"] {
            let p = format!("{BOX}/paragraph[3]");
            let mut item = BatchItem::new(cmd);
            if cmd == "add" {
                item.from = Some(p.into());
                item.parent = Some(SECOND.into());
            } else {
                item.path = Some(p.into());
                if cmd == "move" {
                    item.to = Some(SECOND.into());
                } else {
                    item.path2 = Some(format!("{SECOND}/paragraph[1]").into());
                }
            }
            let after = exercise(&file, &[item]);
            let second = levels(&after, 1);
            assert_eq!(second.last().unwrap(), &("Sub".to_owned(), 2));
            assert!(
                xml(&after)
                    .split("d:name=\"Two\"")
                    .nth(1)
                    .unwrap()
                    .contains("text:style-name=\"Bullet\"")
            );
        }
    }
}
