use litchi_rtf::raw::Tree;

#[test]
fn word_unicode_tables_keep_their_local_fallback_counts() {
    let input = concat!(
        r"{\rtf1\ansi\uc1",
        r"{\upr{\fonttbl{\f0 Wrong;}}{\*\ud\uc0{\fonttbl{\f0 A{\uc1\u20013 ?}\u946;}}}}",
        r"{\upr{\*\filetbl{\file\fid1 Wrong;}}{\*\ud\uc0{\*\filetbl{\file\fid1 {\uc1\u20013 ?}.doc;}}}}",
        r"{\upr{\stylesheet{\s0 Wrong;}}",
        "\r\n",
        r"{\*\ud\uc0{\stylesheet{\s0 A{\uc1\u-10179 ?\u-8704 ?}\u946;}}}}",
        r"{\upr{\*\listtable}{\*\ud\uc0{\*\listtable{\list{\listlevel\levelnfc0",
        r"{\leveltext\'03{\uc1\u31532 ?\'00\u31456 ?};}{\levelnumbers\'02;}}",
        r"{\listname {\uc1\u31456 ?};}\listid7}}}}",
        r"{\upr{\*\listoverridetable}{\*\ud{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}}}}",
        r"{\info{\upr{\title Wrong}{\*\ud\uc0{\title {\uc1\u31456 ?}\u946 x}}}}",
        r"{\upr{\*\bkmkstart Wrong}{\*\ud\uc0{\*\bkmkstart {\uc1\u31456 ?}\u946 x}}}Body",
        r"{\upr{\*\bkmkend Wrong}{\*\ud\uc0{\*\bkmkend {\uc1\u31456 ?}\u946 x}}}}"
    );
    let doc = Tree::parse(input, Default::default()).unwrap();
    assert_eq!(doc.font_table().get(0).unwrap().name, "A中β");
    assert_eq!(doc.file_table().unwrap().get(1).unwrap().name, "中.doc");
    assert_eq!(doc.stylesheet().styles()[0].name, "A😀β");
    let list = doc.list_table().get(7).unwrap();
    assert_eq!(list.name, "章");
    assert_eq!(list.levels[0].number_text, "第\0章");
    assert_eq!(doc.list_override_table().get(1).unwrap().list_id, 7);
    assert_eq!(doc.info().title.as_deref(), Some("章βx"));
    let bookmark = &doc.bookmarks().bookmarks()[0];
    assert_eq!(bookmark.name, "章βx");
    assert_eq!(bookmark.content, "Body");
}

#[test]
fn unicode_table_still_requires_header_scope_and_a_starred_branch() {
    let table = r"{\upr{\stylesheet}{\*\ud{\stylesheet{\s0 Normal;}}}}";
    for input in [
        format!(r"{{\rtf1 Text{table}}}"),
        format!(r"{{\rtf1{{{table}}}}}"),
        format!(r"{{\rtf1{table}{table}}}"),
        format!(r"{{\rtf1{table}}}").replace(r"\*\ud", r"\ud"),
    ] {
        assert!(Tree::parse(&input, Default::default()).is_err(), "{input}");
    }
}

#[test]
fn removal_leaves_the_fallback_table_untouched() {
    let input = concat!(
        r"{\rtf1{\upr{\stylesheet{\s0 Normal;}{\s1 Wrong;}}",
        r"{\*\ud\uc0{\stylesheet{\s0 Normal;}{\s1 {\uc1\u31456 ?};}}}}",
        r"{\upr{\*\listtable{\list\listid7}}",
        r"{\*\ud{\*\listtable{\list{\listlevel\levelnfc0}\listid7}}}}Body}"
    );
    let doc = litchi_rtf::Package::parse(input).unwrap();
    let doc = doc
        .remove_style(litchi_core::Position::new(1))
        .unwrap()
        .into_package();
    let doc = doc.remove_list(7, false).unwrap().into_package();
    let expected = input
        .replace(r"{\s1 {\uc1\u31456 ?};}", "")
        .replace(r"{\list{\listlevel\levelnfc0}\listid7}", "");
    assert_eq!(doc.to_bytes().unwrap(), expected.as_bytes());
}

#[test]
fn alternate_font_name_resumes_after_nested_unicode() {
    for suffix in ["", "xy"] {
        let input = format!(
            r"{{\rtf1\ansi{{\fonttbl{{\f0\fnil{{\*\falt {{\uc1\u23435 ?}}{suffix}}}Arial;}}}}Body}}"
        );
        let doc = Tree::parse(&input, Default::default()).unwrap();
        let font = doc.font_table().get(0).unwrap();
        assert_eq!(
            font.alternate_name.as_deref(),
            Some(format!("宋{suffix}").as_str())
        );
        assert_eq!(font.name, "Arial");
    }
}

#[test]
fn an_escaped_semicolon_is_part_of_the_style_name() {
    let input = r"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1 A\'3bB;}{\s2 A\'3b\'43;}}Body}";
    let doc = Tree::parse(input, Default::default()).unwrap();
    assert_eq!(doc.stylesheet().styles()[1].name, "A;B");
    assert_eq!(doc.stylesheet().styles()[2].name, "A;C");
}
