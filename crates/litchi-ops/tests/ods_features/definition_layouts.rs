//! Files of other programs that have the named definitions before the sheets
//! and content that is not compact. Every edit works, moves the definitions
//! and keeps all other bytes.
use super::structure::packed;
use super::{File, Must, NewNode, part, props};
use litchi_ops::Key;

const GLOBAL: &str = r#"<table:named-expressions><table:named-range table:name="All" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$A$1"/></table:named-expressions>"#;
const LOCAL: &str = r#"<table:named-expressions><table:named-range table:name="Here" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$A$1"/></table:named-expressions>"#;

/// The content with the definitions at the start or at the end of the
/// workbook and the sheet.
fn content(root: &str, early: bool, global: &str, local: &str) -> String {
    let [first, last] = if early {
        [(global, local), ("", "")]
    } else {
        [("", ""), (global, local)]
    };
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:{root} xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"{mimetype}><office:automatic-styles/><office:body><office:spreadsheet>{}<table:table table:name="S">{}<table:table-column/><table:table-row><table:table-cell/><table:table-cell/></table:table-row>{}</table:table><table:table table:name="Other"><table:table-column/><table:table-row><table:table-cell/></table:table-row></table:table>{}</office:spreadsheet></office:body></office:{root}>"#,
        first.0,
        first.1,
        last.1,
        last.0,
        mimetype = if root == "document" {
            r#" office:mimetype="application/vnd.oasis.opendocument.spreadsheet""#
        } else {
            ""
        },
    )
}

/// A change of the layout that no reader notices.
type Layout = fn(&str) -> String;

const LAYOUTS: [(&str, Layout); 9] = [
    ("compact", str::to_owned),
    ("space before a tag closes", |xml| {
        xml.replace("<table:table-column/>", "<table:table-column />")
            .replace("$A$1\"/>", "$A$1\" />")
    }),
    ("line break between attributes", |xml| {
        xml.replace(" table:cell-range-address", "\n  table:cell-range-address")
            .replace(" xmlns:text", "\n xmlns:text")
    }),
    ("line break after the definitions", |xml| {
        xml.replace("</table:named-expressions>", "</table:named-expressions>\n")
    }),
    ("line break in the definitions", |xml| {
        xml.replace("<table:named-range", "\n  <table:named-range")
    }),
    ("line break after the sheets", |xml| {
        xml.replace("</table:table>", "</table:table>\r\n  ")
    }),
    ("line break at the end", |xml| format!("{xml}\n")),
    ("comments", |xml| {
        xml.replace("<table:named-range", "<!-- in --><table:named-range")
            .replace("<table:table ", "<!-- before --> <table:table ")
    }),
    ("processing instructions", |xml| {
        xml.replace("<table:table ", "<?a b?><table:table ")
            .replace("<office:body>", "<?c d?>\n<office:body>")
    }),
];

type Change = fn(&File) -> litchi_ops::Result<File>;

const CHANGES: [(&str, Change); 5] = [
    ("value", |file| {
        file.set("/S/A1", props! {Key::wire("value") => 9})
    }),
    ("font", |file| {
        file.set("/S/A1", props! {Key::wire("font.name") => "Arial"})
    }),
    ("sheet", |file| {
        let sheet = NewNode::wire("sheet").prop(Key::wire("name"), "New");
        file.add("/", sheet).map(|added| added.file)
    }),
    ("name", |file| {
        file.set("/namedrange[All]", props! {Key::wire("ref") => "S!$B$1"})
    }),
    ("no name", |file| file.remove("/namedrange[All]")),
];

/// Whether the definitions stand behind the rows and the sheets.
fn assert_ordered(xml: &str, what: &str) {
    let last = |text: &str| xml.rfind(text).unwrap();
    let first = |text: &str| xml.find(text).unwrap_or(usize::MAX);
    assert!(last("<table:table ") < first("\"All\""), "{what}: {xml}");
    let row = first("</table:table-row>");
    assert!(row < first("\"Here\""), "{what}: {xml}");
}

#[test]
fn edits_of_packages_work_in_every_layout() {
    for (layout, spell) in LAYOUTS {
        let file = |early| {
            let xml = content("document-content", early, GLOBAL, LOCAL);
            packed(&spell(&xml)).must()
        };
        for (change, apply) in CHANGES {
            let what = format!("{layout}, {change}");
            let old = file(true);
            let new = apply(&old).unwrap_or_else(|error| panic!("{what}: {error}"));
            assert_ordered(&part(&new, "content.xml"), &what);
        }
    }
}

#[test]
fn edits_of_flat_files_work_in_every_layout() {
    for (layout, spell) in LAYOUTS {
        for (change, apply) in CHANGES {
            let what = format!("{layout}, {change}");
            let xml = spell(&content("document", true, GLOBAL, LOCAL));
            let old = litchi_ops::open_bytes(xml.into_bytes()).must();
            let new = apply(&old).unwrap_or_else(|error| panic!("{what}: {error}"));
            assert_ordered(&String::from_utf8(new.to_bytes().must()).unwrap(), &what);
        }
    }
}

#[test]
fn all_other_bytes_stay() {
    for (layout, spell) in LAYOUTS {
        // The marks show where the definitions go. No change touches them.
        let xml = spell(&content("document-content", true, GLOBAL, LOCAL));
        let old = packed(&xml).must();
        let cut = |from: &str| {
            let start = from.find("<table:named-expressions>").unwrap();
            let end = "</table:named-expressions>";
            let end = start + from[start..].find(end).unwrap() + end.len();
            (
                from[start..end].to_owned(),
                from[..start].to_owned() + &from[end..],
            )
        };
        let (global, rest) = cut(&xml);
        let (local, rest) = cut(&rest);
        let right = rest
            .replacen("</table:table>", &format!("{local}</table:table>"), 1)
            .replace(
                "</office:spreadsheet>",
                &format!("{global}</office:spreadsheet>"),
            );
        let right = packed(&right).must();
        for (change, apply) in CHANGES {
            let edited = |file: &File| part(&apply(file).must(), "content.xml");
            assert_eq!(edited(&old), edited(&right), "{layout}, {change}");
        }
    }
}

#[test]
fn a_file_without_names_of_a_sheet_is_ordered_too() {
    for (layout, spell) in LAYOUTS {
        let xml = spell(&content("document-content", true, GLOBAL, ""));
        let new = packed(&xml)
            .must()
            .set("/S/A1", props! {Key::wire("value") => 9})
            .must();
        assert_ordered(&part(&new, "content.xml"), layout);
    }
}

#[test]
fn an_archive_whose_members_cannot_be_copied_is_no_obstacle() {
    for (layout, spell) in LAYOUTS {
        let xml = spell(&content("document-content", true, GLOBAL, LOCAL));
        let bytes = packed(&xml).must().to_bytes().must();
        let mut source = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for index in 0..source.len() {
            let mut member = source.by_index(index).unwrap();
            // The media type must be stored without compression.
            let deflated = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Deflated);
            writer.start_file(member.name().unwrap(), deflated).unwrap();
            std::io::copy(&mut member, &mut writer).unwrap();
        }
        let old = litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).must();
        for (change, apply) in &CHANGES[3..] {
            let what = format!("{layout}, {change}");
            let new = apply(&old).unwrap_or_else(|error| panic!("{what}: {error}"));
            assert_ordered(&part(&new, "content.xml"), &what);
        }
    }
}

#[test]
fn a_moved_definition_can_be_undone() {
    for (layout, spell) in LAYOUTS {
        let old = packed(&spell(&content("document-content", true, GLOBAL, LOCAL))).must();
        let new = old
            .edit(|tx| tx.set("/S/A1", props! {Key::wire("value") => 9}))
            .must();
        assert_ordered(&part(new.file(), "content.xml"), layout);
        let undone = new.patch().inverse().apply(new.file()).must();
        assert!(
            undone.to_bytes().must() == old.to_bytes().must(),
            "{layout}"
        );
    }
}

#[test]
fn several_containers_go_to_one_place_in_their_order() {
    let other = GLOBAL.replace("All", "More");
    let xml = content("document-content", true, &format!("{GLOBAL}\n{other}"), "");
    let new = packed(&xml)
        .must()
        .set("/S/A1", props! {Key::wire("value") => 9})
        .must();
    let xml = part(&new, "content.xml");
    let end = format!("{GLOBAL}{other}</office:spreadsheet>");
    assert!(xml.contains(&end), "{xml}");
}

#[test]
fn a_patch_with_moved_definitions_can_be_stored() {
    let xml = content("document-content", true, GLOBAL, LOCAL);
    let bytes = packed(&format!("{xml}\n")).must().to_bytes().must();
    let mut edit = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .edit()
        .unwrap();
    assert!(edit.with_ordered_definitions().is_none());
    edit.append_sheet(&litchi_ods::Sheet::new("New").unwrap())
        .unwrap();
    let commit = edit.with_ordered_definitions().unwrap().commit().unwrap();
    let json = commit.patch().to_deterministic_json().unwrap();
    let limits = litchi_ods::document::Limits::default();
    let read = litchi_ods::document::Patch::from_deterministic_json(&json, limits).unwrap();
    assert!(read.to_deterministic_json().unwrap() == json);
}

#[test]
fn hidden_named_ranges_survive_edits() {
    for usage in ["hidden", "hidden print-range"] {
        let hidden = GLOBAL.replace(
            r#"table:name="All""#,
            &format!(r#"table:name="All" table:range-usable-as="{usage}""#),
        );
        let file = packed(&content("document-content", false, &hidden, LOCAL)).must();
        let file = file.set("/S/B1", props! {Key::wire("value")=>7}).must();
        assert!(part(&file, "content.xml").contains(&hidden));
        let renamed = file
            .set("/namedrange[All]", props! {Key::wire("name")=>"Totals"})
            .must();
        let xml = part(&renamed, "content.xml");
        assert!(xml.contains(&format!(r#"table:range-usable-as="{usage}""#)));
    }
}
