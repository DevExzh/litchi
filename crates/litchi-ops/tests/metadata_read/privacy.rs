use super::*;

#[test]
fn dump_excludes_additional_personal_and_producer_fields() {
    for fmt in [Docx, Pptx, Xlsx, Xlsb, Doc, Xls, Ppt, Rtf, Ods, Odp, Odt] {
        let mut props = litchi_ops::Props::new()
            .with(Key::wire("title"), "Report")
            .with(Key::wire("author"), "Ada")
            .with(Key::wire("lastModifiedBy"), "Editor");
        if !matches!(fmt, Ods | Odp | Odt) {
            for (key, value) in [
                ("revisionNumber", "5"),
                ("version", "9"),
                ("created", "2020-01-02T03:04:00Z"),
                ("modified", "2021-02-03T04:05:00Z"),
                ("lastPrinted", "2019-05-06T07:08:00Z"),
            ] {
                props.push(Key::wire(key), value);
            }
            if fmt != Rtf {
                props.push(Key::wire("template"), "personal.dotx");
                props.push(Key::wire("application"), "Producer");
                props.push(Key::wire("contentStatus"), "Final");
                props.push(Key::wire("custom.Region"), "East");
            }
        }
        let dump = create(fmt)
            .unwrap()
            .set("/metadata", props)
            .unwrap()
            .dump()
            .unwrap();
        let has = |key| {
            dump.items().iter().any(|item| {
                item.props
                    .as_ref()
                    .is_some_and(|props| props.get(Key::wire(key)).is_some())
            })
        };
        for key in ["title", "author"] {
            assert!(has(key), "{fmt:?} {key}");
        }
        for key in [
            "lastPrinted",
            "version",
            "template",
            "application",
            "contentType",
        ] {
            assert!(!has(key), "{fmt:?} {key}");
        }
        assert_eq!(
            has("extended.application"),
            matches!(fmt, Doc | Xlsx),
            "{fmt:?}"
        );
        assert_eq!(has("extended.template"), fmt == Doc, "{fmt:?}");
        assert_eq!(
            has("lastModifiedBy"),
            matches!(fmt, Doc | Xls | Rtf | Odt),
            "{fmt:?}"
        );
        assert_eq!(
            has("revisionNumber"),
            matches!(fmt, Doc | Xls | Rtf),
            "{fmt:?}"
        );
        for key in ["created", "modified"] {
            assert_eq!(has(key), matches!(fmt, Doc | Rtf), "{fmt:?} {key}");
        }
        if !matches!(fmt, Rtf | Ods | Odp | Odt) {
            assert!(has("contentStatus") && has("custom.Region"), "{fmt:?}");
        }
    }
}
