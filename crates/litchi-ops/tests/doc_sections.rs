//! DOC section lookup and insertion through the unified API.
#![cfg(feature = "doc")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchMode, File, ItemResult, Props,
    batch::{Options, SourceLimits, Unsupported, from_bytes},
    create,
};

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn section_add_clears_inherited_vertical_alignment_in_either_order() {
    let doc = create(FileFormat::Doc)
        .unwrap()
        .set("/section[1]", Props::from_wire([("vAlign", "bottom")]))
        .unwrap();
    for clear in [r#""off""#, r#""none""#, "null"] {
        for reverse in [true, false] {
            let mut keys = [
                format!(r#""vALIgn":{clear}"#),
                r#""MaRginLeft":"54pt""#.into(),
            ];
            if reverse {
                keys.reverse();
            }
            let commands = format!(
                r#"[{{"command":"add","parent":"/body","type":"section","props":{{{}}}}}]"#,
                keys.join(",")
            );
            let items = from_bytes(commands.as_bytes(), &SourceLimits::default()).unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = doc
                    .batch_with(
                        &items,
                        &Options::new().mode(mode).unsupported(Unsupported::Warn),
                    )
                    .unwrap();
                assert!(
                    matches!(&batch.value()[0],ItemResult::Applied(a) if a.changed && a.warnings.is_empty())
                );
                assert_eq!(
                    prop(batch.file(), "/section[1]", "marginLeft").as_deref(),
                    Some("54pt")
                );
                assert_eq!(
                    prop(batch.file(), "/section[1]", "vAlign").as_deref(),
                    Some("top")
                );
                assert_eq!(
                    prop(batch.file(), "/section[2]", "vAlign").as_deref(),
                    Some("bottom")
                );
            }
        }
    }
}
