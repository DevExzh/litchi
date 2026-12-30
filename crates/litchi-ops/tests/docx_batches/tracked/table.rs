use super::super::{applied, items};
use super::{open, reject, xml};
use litchi_ops::{BatchMode, Code, Props};

const TABLE: &str = r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:tcPr/><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;

#[test]
fn table_changes_preserve_positions_review_replay_and_exact_undo() {
    let file = open(TABLE);
    let commands = items(
        r#"[
        {"command":"add","parent":"/body/tbl[1]","type":"row","index":1,"props":{"revision.author":"Ada","revision.id":17,"header":true}},
        {"command":"remove","path":"/body/tbl[1]/tr[3]","props":{"revision.type":"del","revision.author":"Ada"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]","type":"cell","index":1,"props":{"revision.author":"Ada","revision.type":"ins","text":"new"}},
        {"command":"remove","path":"/body/tbl[1]/tr[1]/tc[3]","props":{"revision.author":"Ada"}}
    ]"#,
    );
    let mut single = file.clone();
    for command in &commands {
        single = single.apply(command).unwrap().into_file();
    }
    assert!(xml(&single).contains(r#"<w:trPr><w:cantSplit/><w:del "#));
    assert!(single.get("/revision[@id=17]").is_ok());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(&commands, mode).unwrap();
        for item in result.value() {
            applied(item);
        }
        assert_eq!(xml(result.file()), xml(&single));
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
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(result.file().dump().unwrap().items(), mode)
            .unwrap();
        for edited in [result.file(), replay.file()] {
            assert_eq!(edited.query("revision[@author=Ada]").unwrap().count(), 4);
            assert_eq!(
                reject(edited, "/revision").text().unwrap(),
                file.text().unwrap()
            );
            let accepted = edited
                .set("/revision", Props::from_wire([("action", "accept")]))
                .unwrap();
            assert_eq!(accepted.query("revision").unwrap().count(), 0);
            assert_eq!(accepted.query("tr").unwrap().count(), 2);
            assert_eq!(accepted.query("tc").unwrap().count(), 4);
            assert_eq!(
                accepted
                    .text()
                    .unwrap()
                    .split_whitespace()
                    .collect::<Vec<_>>(),
                ["A", "new"]
            );
        }
    }
}

#[test]
fn a_row_cannot_take_a_range_endpoint_or_another_authors_insertion() {
    for (body, obstacle) in [
        (
            TABLE
                .replacen(
                    "<w:p>",
                    r#"<w:p><w:bookmarkStart w:id="7" w:name="range"/>"#,
                    1,
                )
                .replace(
                    "<w:t>C</w:t></w:r>",
                    r#"<w:t>C</w:t></w:r><w:bookmarkEnd w:id="7"/>"#,
                ),
            "range",
        ),
        (
            TABLE.replacen(
                "<w:tr>",
                r#"<w:tr><w:trPr><w:ins w:id="1" w:author="Ben"/></w:trPr>"#,
                1,
            ),
            "insertion",
        ),
    ] {
        let file = open(&body);
        let error = file.apply(&items(r#"[{"command":"remove","path":"/body/tbl[1]/tr[1]","props":{"Revision.Author":"Ada"}}]"#)[0]).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Revision.Author"));
        assert!(error.message().contains(obstacle), "{error}");
    }
}
