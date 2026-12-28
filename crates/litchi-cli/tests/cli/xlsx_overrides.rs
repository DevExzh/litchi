//! Creating workbook parts when a producer already declared them.
use super::{arg, expect, json, scratch};
use soapberry_zip::office::{ArchiveReader, StreamingArchiveWriter};

const TYPES: &str = "[Content_Types].xml";

fn with_declarations(blank: &[u8], declarations: &str) -> Vec<u8> {
    let source = ArchiveReader::new(blank, Default::default()).unwrap();
    let mut zip = StreamingArchiveWriter::new(Default::default());
    for name in source.file_names() {
        let mut bytes = source.read(name).unwrap();
        if name == TYPES {
            let mut xml = String::from_utf8(bytes).unwrap();
            xml.insert_str(xml.rfind("</").unwrap(), declarations);
            bytes = xml.into_bytes();
        }
        zip.write_stored(name, &bytes).unwrap();
    }
    zip.finish_to_bytes().unwrap()
}

#[test]
fn paired_overrides_allow_settings_in_every_command_mode() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "input.xlsx", None);
    let blank = std::fs::read(&path).unwrap();
    let other =
        "<Override PartName='/other.xml' ContentType='application/xml'> <!--keep--> </Override>";
    for (name, mime, key, value) in [
        (
            "docProps/app.xml",
            "extended-properties",
            "extended.application",
            "Keep",
        ),
        (
            "xl/theme/theme1.xml",
            "theme",
            "theme.color.accent1",
            "#FF9900",
        ),
    ] {
        let ty = format!("application/vnd.openxmlformats-officedocument.{mime}+xml");
        for (old, suffix) in [
            (ty.as_str(), "></Override>"),
            ("application/octet-stream", ">\n<!--old--> </Override>"),
            ("application/octet-stream", "/>"),
            ("application/octet-stream", "><![CDATA[ ]]></Override>"),
        ] {
            let declarations =
                format!("{other}<Override PartName='/{name}' ContentType='{old}'{suffix}");
            let input = with_declarations(&blank, &declarations);
            for mode in ["set", "--atomic", "--best-effort"] {
                for warn in [false, true] {
                    std::fs::write(&path, &input).unwrap();
                    let prop = format!("{key}={value}");
                    let mut props = json!({(key): value});
                    let mixed = warn && mime == "theme";
                    if mixed {
                        props["title"] = json!("Kept");
                    }
                    let commands = json!([{"command":"set","path":"/","props":props}]).to_string();
                    let mut args = if mode == "set" {
                        let mut args = vec!["set", arg(&path), "/", "--prop", &prop];
                        if mixed {
                            args.extend(["--prop", "title=Kept"]);
                        }
                        args
                    } else {
                        vec!["batch", arg(&path), mode, "--commands", &commands]
                    };
                    if warn {
                        args.extend(["--unsupported", "warn"]);
                    }
                    args.push("--json");
                    expect(0, args);
                    let saved = std::fs::read(&path).unwrap();
                    let archive = ArchiveReader::new(&saved, Default::default()).unwrap();
                    let types = String::from_utf8(archive.read(TYPES).unwrap()).unwrap();
                    assert_eq!(types.matches(name).count(), 1);
                    assert!(types.contains(&ty));
                    if !mixed && !suffix.contains("CDATA") {
                        assert!(types.contains(other));
                    }
                    let xml = String::from_utf8(archive.read(name).unwrap()).unwrap();
                    assert!(xml.contains(value.trim_start_matches('#')));
                    if mixed {
                        assert!(
                            String::from_utf8(archive.read("docProps/core.xml").unwrap())
                                .unwrap()
                                .contains(">Kept<")
                        );
                    }
                }
            }
        }
    }
}
