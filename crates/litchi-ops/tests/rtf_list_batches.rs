//! Consecutive changes to RTF paragraphs, notes and comments.
#![cfg(feature = "rtf")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, batch, create, open_bytes};

fn apply(file: &File, items: &[String], commits: usize) -> File {
    let commands = format!("[{}]", items.join(","));
    let items = batch::from_bytes(commands.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&items, BatchMode::Atomic).unwrap();
    assert!(
        result.diagnostics().commits() <= commits,
        "{} commits",
        result.diagnostics().commits()
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

fn add(i: usize, props: &str) -> String {
    format!(
        r#"{{"command":"add","parent":"/body","type":"p","props":{{"text":"Item {i}"{props}}}}}"#
    )
}

#[test]
fn plain_text_resets_the_staged_counter_without_closing_the_batch() {
    let items: Vec<_> = (0..40)
        .map(|i| {
            add(
                i,
                if i % 2 == 0 {
                    ""
                } else {
                    r#","listStyle":"ordered""#
                },
            )
        })
        .collect();
    let after = apply(&create(FileFormat::Rtf).unwrap(), &items, 1);
    let doc = litchi_rtf::Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    for (i, p) in doc.body().paragraphs().enumerate() {
        assert_eq!(
            p.format().list_override(),
            (i % 2 == 1).then_some((i / 2 + 1) as i32)
        );
    }
}

fn numbered() -> File {
    let items: Vec<_> = (0..32)
        .map(|i| add(i, r#","listStyle":"ordered""#))
        .collect();
    apply(&create(FileFormat::Rtf).unwrap(), &items, 1)
}

#[test]
fn adjacent_changes_share_a_list_and_one_commit() {
    let original = numbered();
    let items: Vec<_> = (1..=32)
        .map(|i| {
            format!(r#"{{"command":"set","path":"/body/p[{i}]","props":{{"listStyle":"bullet"}}}}"#)
        })
        .collect();
    let changed = apply(&original, &items, 1);
    let doc = litchi_rtf::Package::from_bytes(&changed.to_bytes().unwrap()).unwrap();
    assert_eq!(doc.lists().len(), 2);
    assert!(
        doc.body()
            .paragraphs()
            .all(|p| p.format().list_override() == Some(2))
    );
    assert!(doc.lists()[1].levels[0].is_bullet());
}
