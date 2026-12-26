use super::{BatchMode, blank, import, paragraph};
use serde_json::{Value, json};

fn refuses(props: Value, key: &str, reason: &str) {
    let mut a = import(props);
    let mut add = litchi_ops::BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("paragraph".into());
    add.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "Independent"));
    a.push(add);
    let file = blank();
    let error = file.batch(&a, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1), "{error:?}");
    assert_eq!(error.property_wire(), Some(key), "{error:?}");
    assert!(error.message().contains(reason), "{error:?}");
    let best = file.batch(&a, BatchMode::BestEffort).unwrap();
    assert!(best.file().text().unwrap().contains("Independent"));
}

#[test]
fn named_keys_and_limits() {
    for (key, value, reason) in [
        ("MiXeD", "true", "key"),
        ("image", "x", "relationship"),
        ("link", "x", "relationship"),
        ("header/X", "<broken>", "XML"),
        ("block/0", &paragraph("x"), "position"),
        ("block/43", &paragraph("x"), "position"),
    ] {
        refuses(json!({"block/1":paragraph("Start"),key:value}), key, reason);
    }
    let mut props = json!({"block/1":paragraph("Start")});
    for i in 100..229 {
        props[format!("media/{i}.png")] = json!("YQ==");
    }
    refuses(props, "media/228.png", "128");
    refuses(
        json!({"block/1":paragraph("x"),"media/1.png":"a".repeat(4*1024*1024)}),
        "media/1.png",
        "4194304",
    );
}
