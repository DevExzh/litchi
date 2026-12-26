use super::*;
use litchi_ops::NewNode;

fn three_sections(format: FileFormat) -> File {
    let mut file = create(format).unwrap();
    let text = Props::from_wire([("text", "Text")]);
    if format == FileFormat::Doc {
        file = file.set("/body/p[1]", text).unwrap();
    } else {
        file = file
            .add("/body", NewNode::wire("p").with_props(text).unwrap())
            .unwrap()
            .file;
    }
    for columns in ["1", "2"] {
        let section = NewNode::wire("section")
            .with_props(Props::from_wire([("columns", columns)]))
            .unwrap();
        file = file.add("/body", section).unwrap().file;
    }
    file.set("/body/section[1]", Props::from_wire([("columns", "3")]))
        .unwrap()
}

// Each bit identifies one node, in traversal order. The final section
// belongs to the body, which also contains three paragraphs.
const FIRST: u8 = 1;
const SECOND: u8 = 2;
const BODY: u8 = 4;
const P1: u8 = 8;
const P2: u8 = 16;
const P3: u8 = 32;
const LAST: u8 = 64;
const PARAS: u8 = P1 | P2 | P3;
const SECTIONS: u8 = FIRST | SECOND | LAST;
const SELECTORS: &[(&str, u8)] = &[
    ("[type=body] > section", LAST),
    ("body > p[1]", P1),
    ("body[type=body] > section", LAST),
    ("[type=body] > *", PARAS | LAST),
    ("[type=body]:has(section) > sectPr", LAST),
    ("section", SECTIONS),
    ("section[1]", FIRST),
    ("section[2]", SECOND),
    ("section[3]", LAST),
    ("section[4]", 0),
    ("section[columns=1]", FIRST),
    ("section:has(p)", 0),
    ("section[columns=3]", LAST),
    ("section[columns>0]", SECTIONS),
    ("section:not([columns=1])", SECOND | LAST),
    ("sectionBreak[1]", FIRST),
    ("body > section", LAST),
    ("body > sectPr[1]", LAST),
    ("body section[2]", 0),
    ("body > section[columns=3]", LAST),
    ("body > section[columns=1]", 0),
    ("body > section:not([columns=1])", LAST),
    ("body > section:not(*)", 0),
    ("body:has(section) > section", LAST),
    ("body:has(sectPr[columns=3]) > p", PARAS),
    ("body:not(:has(sectPr)) > p", 0),
    ("body:has(section) > *", PARAS | LAST),
    ("body:has(section) > p", PARAS),
    ("body:has(section)", BODY),
    ("body:has(section[2])", 0),
    ("body:not(:has(section))", 0),
    ("body > *", PARAS | LAST),
    ("*", PARAS | LAST),
    ("body:has(p)", BODY),
    ("body:has(sectPr[1]):has(sectionBreak[last()])", BODY),
    ("body:has(section[columns=3]) > *[1]", P1),
    ("body:has(p:has(r)) > p:contains(Text)", P1),
    ("body > p", PARAS),
    ("body > *[4]", LAST),
    ("body > [columns>0]", LAST),
    ("body > *:not(p)", LAST),
    ("body:not(:has(section[columns=1]))", BODY),
];

#[test]
fn section_unions_follow_the_document_tree() {
    for (format, last) in [
        (FileFormat::Doc, "/section[3]"),
        #[cfg(feature = "docx")]
        (FileFormat::Docx, "/body/section[1]"),
    ] {
        let file = three_sections(format);
        let nodes = [
            "/section[1]",
            "/section[2]",
            "/body",
            "/body/p[1]",
            "/body/p[2]",
            "/body/p[3]",
            last,
        ];
        for &(left, a) in SELECTORS {
            for &(right, b) in SELECTORS {
                let query = format!("{left}, {right}");
                let expected: Vec<_> = nodes
                    .iter()
                    .enumerate()
                    .filter_map(|(i, &path)| ((a | b) & (1 << i) != 0).then_some(path))
                    .collect();
                assert_eq!(paths(&file, &query), expected, "{format:?} {query}");
                let first: Vec<_> = file
                    .query(query.as_str())
                    .unwrap()
                    .limit(1)
                    .map(|n| n.unwrap().view().path().to_string())
                    .collect();
                assert_eq!(
                    first,
                    &expected[..expected.len().min(1)],
                    "{format:?} {query}"
                );
            }
        }
    }
}

/// The selector as edits take it, anchored at the document.
fn scoped(selector: &str) -> Option<String> {
    if let Some(child) = selector.strip_prefix("body > ") {
        // A path step cannot start with a filter.
        (!child.starts_with('[')).then(|| format!("/body/{child}"))
    } else {
        (selector.starts_with("body:") || selector.starts_with("section"))
            .then(|| format!("/{selector}"))
    }
}

#[test]
fn edits_select_what_queries_return() {
    use litchi_ops::{
        Code,
        query::{Plan, Query},
    };
    // Paragraphs that end with a break take no formatting, so this document
    // has only its final section.
    let mut file = create(FileFormat::Doc)
        .unwrap()
        .set("/section[1]", Props::from_wire([("columns", "3")]))
        .unwrap()
        .set("/body/p[1]", Props::from_wire([("text", "Text")]))
        .unwrap();
    for _ in 0..2 {
        let paragraph = NewNode::wire("p")
            .with_props(Props::from_wire([("text", "Text")]))
            .unwrap();
        file = file.add("/body", paragraph).unwrap().file;
    }
    let all = paths(&file, "body > p");
    let refused = file.replace("/section[1]", "Text", "New").unwrap_err();
    let mut edits = 0;
    for selector in SELECTORS.iter().filter_map(|&(s, _)| scoped(s)) {
        // Compiled, because plain path text such as `/section` names one element.
        let plan = Plan::compile(&Query::parse(&selector).unwrap(), FileFormat::Doc).unwrap();
        let selected = paths(&file, &selector);
        let set = file.set(&plan, Props::from_wire([("text", "New")]));
        let remove = file.remove(&plan);
        let replace = file.replace(&plan, "Text", "New");
        if selected.is_empty() {
            for result in [set, remove] {
                assert_eq!(result.unwrap_err().code(), Code::ZeroMatches, "{selector}");
            }
            assert_eq!(
                replace.unwrap().to_bytes().unwrap(),
                file.to_bytes().unwrap(),
                "{selector}"
            );
        } else if selected.iter().any(|path| path == "/section[1]") {
            // A section has no text and cannot be removed, so the edit is
            // refused as a whole, also when a wildcard selects the section.
            assert!(set.is_err() && remove.is_err(), "{selector}");
            assert_eq!(replace.unwrap_err().code(), refused.code(), "{selector}");
        } else if selected == ["/body"] {
            // Replacing text in the body covers its paragraphs.
            assert!(set.is_err() && remove.is_err(), "{selector}");
            assert!(!paragraphs(&replace.unwrap()).contains(&"Text".to_owned()));
        } else {
            let expected: Vec<_> = all
                .iter()
                .map(|path| {
                    if selected.contains(path) {
                        "New"
                    } else {
                        "Text"
                    }
                })
                .collect();
            assert_eq!(paragraphs(&set.unwrap()), expected, "set {selector}");
            assert_eq!(
                paragraphs(&replace.unwrap()),
                expected,
                "replace {selector}"
            );
            // The body keeps at least one paragraph.
            if selected == all {
                assert_eq!(remove.unwrap_err().code(), Code::InvalidArgument);
            } else {
                let left = all.len() - selected.len();
                assert_eq!(paragraphs(&remove.unwrap()).len(), left, "{selector}");
            }
            edits += 1;
        }
    }
    assert!(edits >= 5, "{edits}");
}
