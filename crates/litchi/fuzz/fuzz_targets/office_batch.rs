#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi::{BatchItem, FileFormat, create, open_bytes, props};

fuzz_target!(|data: &[u8]| {
    let Some((&choice, commands)) = data.split_first() else {
        return;
    };
    let formats = [
        FileFormat::Docx,
        FileFormat::Xlsx,
        FileFormat::Pptx,
        FileFormat::Doc,
        FileFormat::Xls,
        FileFormat::Ppt,
    ];
    let format = formats[usize::from(choice) % formats.len()];
    let original = create(format).unwrap().to_bytes().unwrap();
    let document = open_bytes(original).unwrap();
    let mut items = Vec::new();
    for &command in commands.iter().take(4) {
        let mut item = BatchItem::new("set");
        item.path = Some("/metadata".into());
        let key = if command & 1 == 0 { "title" } else { "subject" };
        item.props = Some(
            litchi::Props::from_props(
                props! { litchi::Key::wire(key) => format!("Text {command}") },
            )
            .unwrap(),
        );
        items.push(item);
    }
    if let Ok(commit) = document.batch(items.iter().cloned(), litchi::BatchMode::Atomic) {
        assert_eq!(commit.value().len(), items.len());
        if let Ok(output) = commit.file().to_bytes() {
            assert_eq!(open_bytes(output).unwrap().format(), Some(format));
        }
    }
});
