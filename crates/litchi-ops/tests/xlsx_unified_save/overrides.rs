use super::{FileFormat, create, member, open_bytes_owner, settings::modify};
use litchi_ops::{Key, Props};

#[test]
fn creating_app_or_theme_reconciles_unused_declarations_and_undo_restores_them() {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    for (path, mime, key, value) in [
        (
            "docProps/app.xml",
            "extended-properties",
            "extended.application",
            "Kept",
        ),
        (
            "xl/theme/theme1.xml",
            "theme",
            "theme.color.accent1",
            "#FF9900",
        ),
    ] {
        let ty = format!("application/vnd.openxmlformats-officedocument.{mime}+xml");
        for old in [&ty[..], "application/octet-stream"] {
            let input = modify(&blank, |parts| {
                let manifest = parts.get_mut("[Content_Types].xml").unwrap();
                manifest.insert_str(manifest.rfind("</").unwrap(), &format!(r#"<!--keep--><Override PartName="/{path}" ContentType="{old}"/><Override PartName="/unused.xml" ContentType="application/unused"/>"#));
            });
            for eager in [true, false] {
                let file = open_bytes_owner(input.clone(), eager);
                let props = || Props::new().with(Key::wire(key), value);
                let commit = file
                    .edit(|edit| {
                        edit.set("/", props())?;
                        Ok(())
                    })
                    .unwrap();
                let saved = commit.file().to_bytes().unwrap();
                let types = String::from_utf8(member(&saved, "[Content_Types].xml")).unwrap();
                assert!(types.contains("<!--keep-->") && types.contains("application/unused"));
                assert_eq!(types.matches(path).count(), 1);
                assert!(types.contains(&ty));
                let reopened = open_bytes_owner(saved.clone(), eager);
                assert!(reopened.set("/", props()).unwrap().to_bytes().unwrap() == saved);
                let restored = commit.patch().inverse().apply(commit.file()).unwrap();
                assert!(restored.to_bytes().unwrap() == input);
            }
        }
    }
}

#[test]
fn mixed_theme_and_title_keep_unrelated_declarations_in_both_orders() {
    let blank = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    const KEPT: &str =
        r#"<Override PartName="/extra/unused.xml" ContentType="application/test"/><!--original-->"#;
    let input = modify(&blank, |parts| {
        let manifest = parts.get_mut("[Content_Types].xml").unwrap();
        manifest.insert_str(manifest.rfind("</").unwrap(), KEPT);
    });
    for eager in [true, false] {
        let file = open_bytes_owner(input.clone(), eager);
        let mut assignments = [("theme.color.accent1", "#123456"), ("title", "Kept")];
        for _ in 0..2 {
            let mut props = Props::new();
            for (key, value) in assignments {
                props.push(Key::wire(key), value);
            }
            let commit = file
                .edit(|edit| {
                    edit.set("/", props)?;
                    Ok(())
                })
                .unwrap();
            let saved = commit.file().to_bytes().unwrap();
            let xml = |name| String::from_utf8(member(&saved, name)).unwrap();
            assert!(xml("[Content_Types].xml").contains(KEPT));
            assert!(xml("docProps/core.xml").contains(">Kept<"));
            assert!(xml("xl/theme/theme1.xml").contains("123456"));
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert!(restored.to_bytes().unwrap() == input);
            assignments.reverse();
        }
    }
}
