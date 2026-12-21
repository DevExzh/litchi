//! Compare rendered text with equivalent explicit font directories.
#![cfg(target_os = "linux")]

use std::{fs, path::Path, process::Command};

use litchi_imgconv::{InputFormat, OutputFormat, convert_metafile};

const DRAW_STRING: &[u8] = include_bytes!(
    "../../../test-data/libreoffice-core/emfio/qa/cppunit/emf/data/TestDrawString.emf"
);
const DEJAVU: &str = "<dir>/usr/share/fonts/truetype/dejavu</dir>";
const LIBERATION: &str = "<dir>/usr/share/fonts/truetype/liberation</dir>";

// Each rendering needs a fresh process because font discovery is cached.
fn render(root: &Path, config: &str) -> Vec<u8> {
    let file = root.join("fonts.conf");
    let output = root.join("rendered");
    fs::write(&file, format!("<fontconfig>{config}</fontconfig>")).unwrap();
    let result = Command::new(std::env::current_exe().unwrap())
        .args(["--exact", "include_resolution"])
        .env("FONTCONFIG_FILE", file)
        .env("FONTCONFIG_PATH", root)
        .env("LITCHI_FONT_TEST_OUTPUT", &output)
        .output()
        .unwrap();
    assert!(result.status.success(), "{result:?}");
    fs::read(output).unwrap()
}

#[test]
fn include_resolution() {
    if let Some(output) = std::env::var_os("LITCHI_FONT_TEST_OUTPUT") {
        let mut fonts = fontconfig_parser::FontConfig::default();
        // fontdb keeps directories discovered before a missing include.
        let _ = fonts.merge_config(Path::new(&std::env::var_os("FONTCONFIG_FILE").unwrap()));
        let mut result = Vec::new();
        for dir in fonts.dirs {
            result.extend_from_slice(dir.path.as_os_str().as_encoded_bytes());
            result.push(0);
        }
        for format in [OutputFormat::Png, OutputFormat::Jpeg] {
            let image = convert_metafile(DRAW_STRING, InputFormat::Emf, format, Default::default())
                .unwrap();
            result.extend_from_slice(&image.bytes.len().to_le_bytes());
            result.extend_from_slice(&image.bytes);
        }
        fs::write(output, result).unwrap();
        return;
    }

    let temp = tempfile::tempdir().unwrap();
    let root = temp.path();
    let includes = root.join("conf.d");
    fs::create_dir(&includes).unwrap();
    let extra = format!("<fontconfig>{LIBERATION}</fontconfig>");
    // Directory includes load only files named like `10-name.conf`, as
    // fontconfig does; the other file must be skipped.
    fs::write(includes.join("10-local.conf"), &extra).unwrap();
    fs::write(
        includes.join("local.conf"),
        "<fontconfig><dir>/nonexistent-litchi-fonts</dir></fontconfig>",
    )
    .unwrap();
    fs::write(root.join("litchi-test-fonts.conf"), extra).unwrap();

    let absolute = litchi_core::xml::escape_xml(includes.to_str().unwrap());
    assert_eq!(
        render(root, &format!("{DEJAVU}<include>{absolute}</include>")),
        render(root, &format!("{DEJAVU}{LIBERATION}"))
    );
    // A relative include resolves against FONTCONFIG_PATH, as fontconfig does.
    assert_eq!(
        render(
            root,
            &format!("{DEJAVU}<include>litchi-test-fonts.conf</include>")
        ),
        render(root, &format!("{DEJAVU}{LIBERATION}"))
    );
}
