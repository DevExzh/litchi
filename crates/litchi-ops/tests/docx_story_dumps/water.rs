use super::{BatchMode, blank, parts, sample};
#[test]
fn simple_watermark_keeps_one_editable_label() {
    let file = sample("libreoffice-core/sw/qa/extras/ooxmlexport/data/textWatermark.docx");
    let dump = file.dump().unwrap();
    let json = serde_json::to_string(&dump).unwrap();
    assert!(json.contains(r#""text":"Airplane""#));
    assert_eq!(json.matches("Airplane").count(), 1);
    let edited = json.replace("Airplane", "Draft & Review");
    let items = litchi_ops::batch::from_bytes(edited.as_bytes(), &Default::default()).unwrap();
    let copy = blank().batch(items, BatchMode::Atomic).unwrap();
    let headers = parts(copy.file(), "word/header");
    let xml = String::from_utf8(headers.concat()).unwrap();
    assert!(xml.contains("Draft &amp; Review"));
    assert!(!xml.contains("Airplane"));
}

#[test]
fn label_can_be_the_first_text_path_attribute() {
    let file = sample("libreoffice-core/sw/qa/extras/ooxmlexport/data/textWatermark.docx");
    let file = (1..=3).fold(file, |file, n| {
        super::modify(&file, &format!("word/header{n}.xml"), |xml| {
            let (start, tail) = xml.split_once("<v:textpath style=").unwrap();
            let (_, rest) = tail.split_once(" string=").unwrap();
            format!("{start}<v:textpath string={rest}")
        })
    });
    let copy = super::replay(&file);
    assert_eq!(parts(&copy, "word/header"), parts(&file, "word/header"));
}
