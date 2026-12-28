//! Source-preserving edits of styled runs beside fields.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_ops::{BatchMode, batch, open_bytes};

#[test]
fn body_header_and_note_runs_leave_instructions_and_results_alone() {
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt {\b 42}}}";
    let story = format!(r"\pard\s1 Before {field} after\par");
    for (src, path) in [
        (story.clone(), "/body/p[1]/r[1]"),
        (
            format!(r"\sectd{{\header{story}}}\pard Body\par"),
            "/header[1]/p[1]/r[1]",
        ),
        (
            format!(
                r"\ftnbj\pard Body{{\super\chftn{{\footnote\pard\plain\s1{{\super\chftn}}Before {field} after}}}}\par"
            ),
            "/footnote[1]/p[1]/r[1]",
        ),
    ] {
        let bytes = format!(r"{{\rtf1\ansi{{\stylesheet{{\s1 Heading;}}}}{src}}}").into_bytes();
        let file = open_bytes(bytes.clone()).unwrap();
        let json = format!(
            r#"[{{"command":"set","path":"{path}","props":{{"text":"New 😀 אב \\ {{x}} ","italic":true}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let result = file
            .batch(&items, BatchMode::Atomic)
            .unwrap_or_else(|e| panic!("{path} {e}"));
        let output = String::from_utf8(result.file().to_bytes().unwrap()).unwrap();
        assert!(
            output.contains(field) && output.contains(" after") && output.contains(r"\i"),
            "{output}"
        );
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn detached_result_is_counted_and_preserved() {
    let source=br"{\rtf1\ansi{\stylesheet{\s1 Header;}}\sectd{\header\pard\s1 {\b Title}{\fldrslt {\noproof  ?}}}\pard Body\par}";
    let file = open_bytes(source.to_vec()).unwrap();
    let json = br#"[{"command":"set","path":"/header[1]/p[1]/r[1]","props":{"text":"Changed"}}]"#;
    let items = batch::from_bytes(json, &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&items, BatchMode::Atomic).unwrap();
    let output = String::from_utf8(result.file().to_bytes().unwrap()).unwrap();
    assert!(
        output.contains(r"{\fldrslt {\noproof  ?}}") && output.contains("Changed"),
        "{output}"
    );
}
