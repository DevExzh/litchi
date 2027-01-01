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

#[test]
fn splits_keep_each_wrapper_id_once() {
    let raw = source()
        .replace(
            "text:style-name=\"Bullet\"",
            "xml:id=\"bullets\" text:style-name=\"Bullet\"",
        )
        .replace(
            "<text:list-item><text:p>B",
            "<text:list-item xml:id=\"parent\"><text:p>B",
        );
    for file in presentations(&raw) {
        let path = "/slide[1]/shape[1]/paragraph[2]";
        let child = "/slide[1]/shape[1]/paragraph[3]";
        for after in [
            file.move_to(path, litchi_ops::Placement::inside(SECOND).unwrap())
                .unwrap(),
            file.swap(path, "/slide[2]/shape[1]/paragraph[1]").unwrap(),
            file.move_to(child, litchi_ops::Placement::Start).unwrap(),
        ] {
            for id in ["bullets", "parent"] {
                assert_eq!(xml(&after).matches(&format!("xml:id=\"{id}\"")).count(), 1);
            }
        }
    }
}

#[test]
fn effects_on_a_moved_item_do_not_follow_it_to_another_slide() {
    let raw=source().replace("<text:list-item><text:p>C","<text:list-item xml:id=\"item\"><text:p>C").replace("<p:notes>",r#"<a:par xmlns:a="urn:oasis:names:tc:opendocument:xmlns:animation:1.0"><a:set m:targetElement="item" m:attributeName="visibility" m:to="visible"/></a:par><p:notes>"#);
    let mut item = BatchItem::new("move");
    item.path = Some(format!("{BOX}/paragraph[4]").into());
    item.to = Some(SECOND.into());
    for file in presentations(&raw) {
        let after = exercise(&file, std::slice::from_ref(&item));
        assert!(!xml(&after).contains("targetElement=\"item\""));
        assert_eq!(xml(&after).matches("xml:id=\"item\"").count(), 1);
        assert!(
            file.apply(&item)
                .unwrap()
                .value()
                .warnings
                .iter()
                .any(|w| w.message().contains("animation"))
        );
    }
}

#[test]
fn moving_a_run_leaves_intervening_plain_text_in_place() {
    let body = "<text:span>A</text:span>B<text:span>C</text:span>";
    for file in presentations(&FLAT.replace("Title", body)) {
        let moved = file
            .move_to(
                "/slide[1]/shape[1]/paragraph[1]/run[1]",
                litchi_ops::Placement::End,
            )
            .unwrap();
        assert!(
            xml(&moved)
                .contains("<text:p>B<text:span>C</text:span><text:span>A</text:span></text:p>")
        );
    }
}

#[test]
fn paragraphs_without_a_bullet_stay_without_one() {
    // "More" and "Rest" continue an item and have no number of their own.
    const ITEMS: &str = r#"<text:list text:style-name="Number"><text:list-item><text:p>A</text:p><text:list><text:list-item><text:p>Sub</text:p></text:list-item></text:list><text:p>More</text:p></text:list-item><text:list-item><text:p>B</text:p><text:p>Rest</text:p></text:list-item><text:list-item><text:p>C</text:p></text:list-item><text:list-item><text:p>D</text:p></text:list-item></text:list>"#;
    for file in presentations(&FLAT.replace("<text:p>Title</text:p>", ITEMS)) {
        let cut = replace(BOX, "A\nSub\nMore");
        let extend = replace(BOX, "A\nSub\nMore\nNext");
        let saved = xml(&exercise(&file, &[cut, extend]));
        assert!(saved.contains("<text:p>More</text:p><text:p>Next</text:p></text:list-item>"));
        for (from, to) in [(6, 6), (1, 5), (4, 6)] {
            let mut item = BatchItem::new("move");
            item.path = Some(format!("{BOX}/paragraph[{from}]").into());
            item.index = Some(to);
            let raw = xml(&exercise(&file, &[item]));
            for paragraph in ["<text:p>More</text:p>", "<text:p>Rest</text:p>"] {
                assert!(
                    !raw.contains(&format!("<text:list-item>{paragraph}")),
                    "{from} to {to}: {raw}"
                );
            }
        }
    }
}

fn replace<'a>(path: &'a str, text: &'a str) -> BatchItem<'a> {
    let mut set = BatchItem::new("set");
    set.path = Some(path.into());
    set.props = Some(litchi_ops::Props::from_wire([("text", text)]));
    set
}

#[test]
fn replacement_keeps_each_list_slot_and_extends_the_last_one() {
    let raw = source()
        .replace(
            r#"text:start-value="7""#,
            r#"text:start-value="7" xml:id="restart""#,
        )
        .replace(
            "<text:list-item><text:p>M</text:p></text:list-item>",
            "<!--end-->",
        );
    for file in presentations(&raw) {
        let text = "First\nTop\nSub\nBack\nOne\nTwo\n";
        let after = exercise(&file, &[replace(BOX, text)]);
        let levels_of = |f| levels(f, 0).into_iter().map(|(_, l)| l).collect::<Vec<_>>();
        assert_eq!(levels_of(&after), [0, 1, 2, 1, 1, 1, 1]);
        let saved = xml(&after);
        assert_eq!(saved.matches("text:start-value").count(), 1);
        assert_eq!(saved.matches("xml:id=\"restart\"").count(), 1);
        assert!(saved.contains("<!--end-->"));
        assert_eq!(
            exercise(&after, &[replace(BOX, text)]).to_bytes().unwrap(),
            after.to_bytes().unwrap()
        );

        // Growth after truncation follows the new last item, including in a batch.
        let again = exercise(
            &file,
            &[replace(BOX, "First\nTop\nSub"), replace(BOX, text)],
        );
        assert_eq!(levels_of(&again), [0, 1, 2, 2, 2, 2, 2]);
        assert!(!xml(&again).contains("text:start-value"));
    }
}

#[test]
fn replacement_and_formatting_keep_the_impress_outline() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/odf/corpus/impress-basic.odp").to_vec(),
    )
    .unwrap();
    let shape = "/slide[1]/shape[2]";
    let text = "A\nB\nC\nD\nE\nF\nG\nH\nI\nJ\nK\nL\nM\nN\nO";
    let mut props = [("text", text), ("bold", "true")];
    for _ in 0..2 {
        let mut set = replace(shape, text);
        set.props = Some(litchi_ops::Props::from_wire(props));
        let after = exercise(&file, &[set]);
        let raw = xml(&after);
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        let p = scene.pages()[0].objects()[1].story().unwrap().paragraphs();
        assert_eq!(
            p.iter().map(|p| p.level()).collect::<Vec<_>>(),
            [1, 1, 2, 2, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 5]
        );
        super::super::check(&after, shape, "bold", "true");
        super::super::check(&after, "/slide[1]/shape[2]/p[15]/r[1]", "size", "16pt");
        props.reverse();
    }
}

#[test]
fn replacement_accepts_an_indented_flat_list() {
    // Impress indents the list elements of flat presentations.
    let raw = source()
        .replace("<text:list", "\n  <text:list")
        .replace("</text:list", "\n  </text:list")
        .replace("<text:p>", "\n    <text:p>");
    for file in presentations(&raw) {
        for (text, expected) in [
            ("First\nTop", &[0, 1][..]),
            (
                "First\nTop\nSub\nBack\nOne\nTwo\nThree",
                &[0, 1, 2, 1, 1, 1, 1],
            ),
        ] {
            let after = exercise(&file, &[replace(BOX, text)]);
            let (lines, found): (Vec<_>, Vec<_>) = levels(&after, 0).into_iter().unzip();
            assert_eq!(lines.join("\n"), text);
            assert_eq!(found, expected);
        }
    }
}
