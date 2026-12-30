use super::*;
#[test]
fn single_properties_do_not_disclose_siblings() {
    for format in [Docx, Xlsx, Xlsb, Pptx, Doc, Xls, Ppt] {
        let mut props = litchi_ops::Props::new()
            .with(Key::wire("custom.X"), "secret")
            .with(Key::wire("custom.Y"), true);
        let mut keys = vec![
            "company",
            "manager",
            "application",
            "template",
            "version",
            "contentStatus",
            "language",
        ];
        if matches!(format, Doc | Xls | Ppt) {
            keys.push("contentType");
        }
        for &key in &keys {
            props.push(Key::wire(key), "value");
        }
        let file = create(format).unwrap().set("/metadata", props).unwrap();
        let bytes = file.to_bytes().unwrap();
        for file in [&file, &open_bytes(bytes).unwrap()] {
            for key in &keys {
                assert_eq!(
                    read(file, &format!("/metadata/{key}")),
                    json!({(*key):"value"}),
                    "{format:?} {key}"
                );
            }
            let custom =
                serde_json::to_value(file.get("/metadata/custom.Y").unwrap().view()).unwrap();
            assert_eq!(custom["format"], json!({"custom.Y":true}));
            assert_eq!(read(file, "/metadata")["custom.X"], "secret");
        }
    }
}
