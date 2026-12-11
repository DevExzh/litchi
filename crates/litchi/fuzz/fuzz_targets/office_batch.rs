#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi::{BatchItem, BatchMode, FileFormat, Key, Props, create, open_bytes, props};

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
        let text = format!("Text {command}");
        let (key, path) = match (command % 3, format) {
            (0, _) => ("title", "/metadata"),
            (1, _) => ("subject", "/metadata"),
            (_, FileFormat::Xls | FileFormat::Xlsx) => ("value", "/sheet[1]/A1"),
            (_, FileFormat::Doc | FileFormat::Docx) => {
                item = BatchItem::new("add");
                item.parent = Some("/body".into());
                item.kind = Some("paragraph".into());
                item.props = Some(Props::from_props(props! { Key::wire("text") => text }).unwrap());
                items.push(item);
                continue;
            },
            _ => {
                item = BatchItem::new("add");
                item.parent = Some("/".into());
                item.kind = Some("slide".into());
                items.push(item);
                continue;
            },
        };
        item.path = Some(path.into());
        item.props = Some(Props::from_props(props! { Key::wire(key) => text }).unwrap());
        items.push(item);
    }
    if let Ok(commit) = document.batch(&items, BatchMode::Atomic) {
        assert_eq!(commit.value().len(), items.len());
        if let Ok(output) = commit.file().to_bytes() {
            assert_eq!(open_bytes(output).unwrap().format(), Some(format));
        }
    }
});
