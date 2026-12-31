//! Check the actual order of DOC paragraphs and nested row marks.
#![cfg(feature = "rtf")]

use litchi_convert::{FileFormat, Options, convert};

#[test]
fn paragraphs_surround_their_nested_tables_at_each_depth() {
    let source = concat!(
        r"{\rtf1\trowd\cellx5000\pard\intbl\itap1 Before",
        r"\intbl\itap2 Inside{\pard\intbl\itap3 Deep\nestcell}",
        r"{\*\nesttableprops\itap3\trowd\cellx800\nestrow}{\nonesttables\par}",
        r"\intbl\itap2 Tail\nestcell",
        r"{\*\nesttableprops\itap2\trowd\cellx2000\nestrow}{\nonesttables\par}",
        r"\intbl\itap1 After\cell\row\pard {\*\bkmkstart TailMark}Last{\*\bkmkend TailMark}\par}"
    );
    let out = convert(source.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    let pkg = litchi_doc::Package::from_bytes(&out.output).unwrap();
    let paragraphs = pkg.document().paragraphs().unwrap();
    let mark = &pkg.document().bookmarks().unwrap()[0];
    let last = paragraphs
        .iter()
        .find(|p| p.text().unwrap() == "Last")
        .unwrap()
        .content_cp_range()
        .unwrap();
    assert_eq!((mark.start, mark.end), (last.start(), last.end()));
    let text: Vec<_> = paragraphs
        .iter()
        .filter_map(|p| {
            let text = p.text().unwrap();
            (!text.is_empty()).then_some((p.properties().table_depth(), text))
        })
        .collect();
    assert_eq!(
        text,
        [
            (1, "Before"),
            (2, "Inside"),
            (3, "Deep"),
            (2, "Tail"),
            (1, "After"),
            (0, "Last")
        ]
    );
}

#[test]
fn table_at_the_start_of_an_intermediate_cell() {
    let input = concat!(
        r"{\rtf1\trowd\cellx5000\pard\intbl\itap1 Before",
        r"{\pard\intbl\itap3 Deep\nestcell}",
        r"{\*\nesttableprops\itap3\trowd\cellx800\nestrow}{\nonesttables\par}",
        r"\intbl\itap2 Tail\nestcell",
        r"{\*\nesttableprops\itap2\trowd\cellx2000\nestrow}{\nonesttables\par}",
        r"\intbl\itap1 After\cell\row\pard Last\par}"
    );
    for target in [
        FileFormat::Docx,
        #[cfg(feature = "odt")]
        FileFormat::Odt,
        FileFormat::Doc,
    ] {
        let out = convert(input.as_bytes(), target, &Options::new()).unwrap();
        if target == FileFormat::Doc {
            let pkg = litchi_doc::Package::from_bytes(&out.output).unwrap();
            let paragraphs = pkg.document().paragraphs().unwrap();
            let order: Vec<_> = paragraphs
                .iter()
                .filter_map(|p| {
                    let text = p.text().unwrap();
                    (!text.is_empty()).then_some((p.properties().table_depth(), text))
                })
                .collect();
            assert_eq!(
                order,
                [
                    (1, "Before"),
                    (3, "Deep"),
                    (2, "Tail"),
                    (1, "After"),
                    (0, "Last")
                ]
            );
        }
    }
}
