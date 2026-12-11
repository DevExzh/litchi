use litchi_rtf::raw::Tree;

const FIXTURES: &[&str] = &[
    "background.rtf",
    "chtoutline.rtf",
    "cjklist12.rtf",
    "cjklist13.rtf",
    "cjklist16.rtf",
    "cjklist20.rtf",
    "cjklist21.rtf",
    "column-break.rtf",
    "hidden-linebreaks.rtf",
    "hyperlink-target.rtf",
    "hyperlink-with-backslashes.rtf",
    "hyperlink.rtf",
    "hyperlink_empty.rtf",
    "page-background.rtf",
    "page-border.rtf",
    "page-break-emptyparas-spltpgpar.rtf",
    "page-break-emptyparas.rtf",
    "para-adjust-distribute.rtf",
    "para-border.rtf",
    "para-bottom-margin.rtf",
    "para-shadow.rtf",
    "para-style-bottom-margin-2.rtf",
    "test10001Encoding.rtf",
    "test10007Encoding.rtf",
    "test437Encoding.rtf",
    "test874Encoding.rtf",
    "test950Encoding.rtf",
    "testDefaultEncodingParse.rtf",
    "testEncodingParse.rtf",
    "testGreekEncoding.rtf",
    "testHex.rtf",
    "testJapaneseJisEncoding.rtf",
    "testJapaneseJisEncodingTwoFonts.rtf",
    "testJapaneseUtf8Encoding.rtf",
    "testKoreanEncoding.rtf",
    "testMultiByteHex.rtf",
    "testNecCharacters.rtf",
    "testNegativeUnicode.rtf",
    "testSpecialChars.rtf",
    "testStyles.rtf",
    "testTurkishEncoding.rtf",
    "testUnicode.rtf",
    "testUpr.rtf",
    "watermark.rtf",
];

#[test]
fn parses_the_real_world_rtf_compatibility_corpus() {
    let corpus = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/rtf");
    for fixture in FIXTURES {
        let path = corpus.join(fixture);
        let bytes = std::fs::read(&path)
            .unwrap_or_else(|error| panic!("failed to read {}: {error}", path.display()));
        Tree::from_bytes(&bytes, litchi_rtf::read::OpenOptions::default())
            .unwrap_or_else(|error| panic!("failed to parse {}: {error}", path.display()));
    }
}

#[test]
fn mac_cyrillic_decodes_the_original_code_page() {
    let doc =
        litchi_rtf::Package::from_bytes(br"{\rtf1\ansi\ansicpg10007 \'80\'a2\'e0\'ff}").unwrap();
    assert_eq!(doc.text(), "А¢а¤");
}

#[test]
fn mac_japanese_reads_kana_and_kanji_and_refuses_unmapped_extensions() {
    let p = litchi_rtf::Package::from_bytes(include_bytes!(
        "../../../test-data/rtf/test10001Encoding.rtf"
    ))
    .unwrap();
    assert!(p.text().contains("お読みください"));
    let unsupported = br"{\rtf1\mac\ansicpg10001 \'85\'40}";
    assert!(matches!(
        litchi_rtf::Package::from_bytes(unsupported),
        Err(litchi_rtf::Error::UnsupportedCodePage(10001))
    ));
}

#[test]
fn mac_japanese_punctuation_uses_the_mac_mapping() {
    let doc = litchi_rtf::Package::from_bytes(
        br"{\rtf1\mac\ansicpg10001 \'82\'a0\'81\'41\'81\'42\'81\'60}",
    )
    .unwrap();
    assert_eq!(doc.text(), "あ、。〜");
}

#[test]
fn short_cells_in_a_large_ledger_fit_the_native_memory_budget() {
    let mut row = String::from(r"\trowd");
    for column in 1..=20 {
        row.push_str(&format!(r"\cellx{}", column * 100));
    }
    row.push_str(r"\intbl ");
    row.push_str(&r"x\cell ".repeat(20));
    row.push_str(r"\row ");
    let input = format!(r"{{\rtf1\ansi {}}}", row.repeat(5001));
    let doc = litchi_rtf::Package::from_bytes(input.as_bytes()).unwrap();
    assert_eq!(doc.tables()[0].rows().len(), 5001);
    assert_eq!(doc.tables()[0].rows()[5000].cells()[19].text(), "x");
}
