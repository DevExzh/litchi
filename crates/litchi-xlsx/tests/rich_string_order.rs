use litchi_xlsx::raw::shared_strings::Table;

#[test]
fn identical_rich_items_reuse_the_lowest_index() {
    let xml = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><rPr><b/></rPr><t>ABC</t></r></si><si><r><rPr><b/></rPr><t>ABC</t></r></si></sst>"#;
    for _ in 0..32 {
        let mut table = Table::parse(xml, &Default::default()).unwrap();
        let runs = table.rich_text_runs(1).unwrap().to_vec();
        assert_eq!(table.intern_rich(runs).unwrap(), 0);
    }
}
