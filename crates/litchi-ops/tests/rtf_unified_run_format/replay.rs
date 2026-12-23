use super::property;
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Key, Props, create, open_bytes};

#[test]
fn independent_runs_survive_replay_barriers() {
    let source=br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red255\green0\blue0;}\pard\plain\f0 A {\highlight1\chcbpat1\ulc1 hi }plain\par\pard\plain B{\highlight1 C}D\par}";
    let file = open_bytes(source).unwrap();
    let dump = file.dump().unwrap();
    for title in [false, true] {
        let mut items = dump.items().to_vec();
        if title {
            for item in &mut items {
                if let Some(parent) = &mut item.parent {
                    *parent = parent
                        .replace("p[2]", "p[3]")
                        .replace("p[1]", "p[2]")
                        .into();
                }
            }
            let mut add = BatchItem::new("add");
            add.parent = Some("/body".into());
            add.kind = Some("paragraph".into());
            add.props = Some(Props::new().with(Key::wire("text"), "Title"));
            items.insert(1, add);
        } else {
            let mut set = BatchItem::new("set");
            set.path = Some("/body/p[1]/r[1]".into());
            set.props = Some(Props::new().with(Key::wire("bold"), true));
            items.insert(3, set);
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let blank = create(FileFormat::Rtf).unwrap();
            let commit = blank.batch(&items, mode).unwrap();
            let result = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            let n = usize::from(title) + 1;
            for (i, text) in [(n, "plain"), (n + 1, "D")] {
                assert_eq!(
                    property(&result, &format!("/body/p[{i}]/r[2]"), "highlight"),
                    "#FF0000"
                );
                let path = format!("/body/p[{i}]/r[3]");
                let node = result.get(path.as_str()).unwrap();
                assert_eq!(node.view().text().unwrap().as_deref(), Some(text));
                assert!(
                    !node
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| matches!(p.key(), "highlight" | "fill" | "underline.color")),
                    "{path}, {mode:?}"
                );
            }
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                blank.to_bytes().unwrap()
            );
        }
    }
}
