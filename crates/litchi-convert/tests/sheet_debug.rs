#![cfg(feature = "sheet")]
mod common;
#[test]
#[ignore = "debug helper"]
fn debug_one() {
    let stem = std::env::var("STEM").unwrap_or_default();
    let to = match std::env::var("TO").as_deref() {
        Ok("xls") => litchi_convert::FileFormat::Xls,
        Ok("xlsb") => litchi_convert::FileFormat::Xlsb,
        _ => litchi_convert::FileFormat::Xlsx,
    };
    let from = std::env::var("FROM").unwrap_or_else(|_| "xlsx".into());
    let path = common::corpus_root()
        .join("excel")
        .join(format!("{stem}.{from}"));
    let bytes = std::fs::read(&path).unwrap();
    match litchi_convert::convert(&bytes, to, &litchi_convert::Options::new()) {
        Ok(c) => {
            for f in c.report.findings() {
                println!("{f}");
            }
            std::fs::write(std::env::temp_dir().join("out.bin"), &c.output).unwrap();
        },
        Err(e) => {
            let mut s: Option<&dyn std::error::Error> = Some(&e);
            while let Some(x) = s {
                println!("{x}");
                s = x.source();
            }
        },
    }
}

/// Converts every file listed (one path per line) in the file named by
/// `SHEET_LIST` into the other two spreadsheet formats, printing one
/// status line per conversion; panics are caught and reported.
#[test]
#[ignore = "robustness helper driven by an external runner"]
fn convert_listed_files() {
    use litchi_convert::FileFormat;
    let Ok(list) = std::env::var("SHEET_LIST") else {
        return;
    };
    for path in std::fs::read_to_string(list).unwrap().lines() {
        let Ok(bytes) = std::fs::read(path) else {
            continue;
        };
        for to in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
            let outcome = std::panic::catch_unwind(|| {
                match litchi_convert::convert(&bytes, to, &litchi_convert::Options::new()) {
                    Ok(converted) => {
                        let reopened = match to {
                            FileFormat::Xls => {
                                litchi_xls::Package::from_bytes(&converted.output).is_ok()
                            },
                            FileFormat::Xlsx => {
                                litchi_xlsx::Package::from_bytes(&converted.output).is_ok()
                            },
                            _ => litchi_xlsb::Package::from_bytes(&converted.output).is_ok(),
                        };
                        format!(
                            "ok reopen={reopened} findings={}",
                            converted.report.findings().len()
                        )
                    },
                    Err(litchi_convert::Error::Unsupported { .. }) => "skip".to_owned(),
                    Err(error) => {
                        let mut text = format!("err {error}");
                        let mut source = std::error::Error::source(&error);
                        while let Some(inner) = source {
                            text.push_str(&format!(": {inner}"));
                            source = inner.source();
                        }
                        text
                    },
                }
            });
            match outcome {
                Ok(status) => println!("RESULT {to:?} {status} {path}"),
                Err(_) => println!("RESULT {to:?} PANIC {path}"),
            }
        }
    }
}

#[test]
#[ignore = "debug helper"]
fn dump_xls_features() {
    let stem = std::env::var("STEM").unwrap_or_default();
    let path = common::corpus_root()
        .join("excel")
        .join(format!("{stem}.xls"));
    let package = litchi_xls::Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
    let features = package
        .sheet_features(0, litchi_xls::sheet_features::FeatureSet::ALL)
        .unwrap();
    for format in &features.formats {
        println!(
            "{:?} {:?}",
            format.ranges,
            format
                .rule
                .as_ref()
                .map(|rule| (&rule.rule_type, &rule.formulas, rule.template))
        );
    }
}
