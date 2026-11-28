#![cfg(feature = "sheet")]
mod common;
#[test]
#[ignore = "debug helper"]
fn debug_one() {
    let stem = std::env::var("STEM").unwrap_or_default();
    let to = match std::env::var("TO").as_deref() { Ok("xls") => litchi_convert::FileFormat::Xls, Ok("xlsb") => litchi_convert::FileFormat::Xlsb, _ => litchi_convert::FileFormat::Xlsx };
    let from = std::env::var("FROM").unwrap_or_else(|_| "xlsx".into());
    let path = common::corpus_root().join("excel").join(format!("{stem}.{from}"));
    let bytes = std::fs::read(&path).unwrap();
    match litchi_convert::convert(&bytes, to, &litchi_convert::Options::new()) {
        Ok(c) => { for f in c.report.findings() { println!("{f}"); } std::fs::write(std::env::temp_dir().join("out.bin"), &c.output).unwrap(); }
        Err(e) => { let mut s: Option<&dyn std::error::Error> = Some(&e); while let Some(x) = s { println!("{x}"); s = x.source(); } }
    }
}
