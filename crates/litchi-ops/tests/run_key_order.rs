//! Run diagnostics follow the JSON source even when JSON maps are sorted.
#![cfg(any(feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_ops::{Code, Key, Props, create};

#[test]
fn first_invalid_run_key() {
    for format in [
        #[cfg(feature = "xlsx")]
        FileFormat::Xlsx,
        #[cfg(feature = "xlsb")]
        FileFormat::Xlsb,
    ] {
        let file = create(format).unwrap();
        for (first, second) in [("zzz", "aaa"), ("aaa", "zzz")] {
            for value in ["true", "[]"] {
                let json = format!(r#"[{{"text":"x","{first}":{value},"{second}":{value}}}]"#);
                let error = file
                    .set("/Sheet1/A1", Props::new().with(Key::wire("runs"), json))
                    .unwrap_err();
                assert_eq!(error.code(), Code::InvalidValue);
                assert_eq!(error.property_wire(), Some("runs"));
                assert!(error.message().contains(first), "{format:?} {error}");
            }
        }
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn duplicate_run_keys_do_not_hide_an_invalid_assignment() {
    let file = create(FileFormat::Xlsx).unwrap();
    for json in [
        r#"[{"text":"x","bold":"wrong","bold":true}]"#,
        r#"[{"text":"x","bold":true,"bold":"wrong"}]"#,
    ] {
        let error = file
            .set("/Sheet1/A1", Props::new().with(Key::wire("runs"), json))
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("runs"));
    }
}

#[test]
fn earlier_bad_field_precedes_later_shape_errors() {
    for format in [
        #[cfg(feature = "xlsx")]
        FileFormat::Xlsx,
        #[cfg(feature = "xlsb")]
        FileFormat::Xlsb,
    ] {
        let file = create(format).unwrap();
        for (json, first) in [
            (r#"[{"text":"a","FoNt.SiZe":1e900}]"#, "number out of range"),
            (r#"[{"text":"hi","ZZZ":true},123]"#, "ZZZ"),
            (r#"[{"text":"hi","bold":"bad","italic":[]}]"#, "bold"),
            (
                r#"[{"text":"hi","font.bold":"bad","italic":[]}]"#,
                "font.bold",
            ),
            (r#"[{"italic":[],"text":"hi"}]"#, "italic"),
            (r#"[{"text":"hi","italic":[],"bold":"bad"}]"#, "italic"),
            (r#"[{"text":"hi","ZZZ":true,"bold":{}}]"#, "ZZZ"),
        ] {
            let error = file
                .set("/Sheet1/A1", Props::new().with(Key::wire("runs"), json))
                .unwrap_err();
            assert_eq!(error.property_wire(), Some("runs"));
            assert!(error.message().contains(first), "{format:?} {error}");
        }
    }
}
