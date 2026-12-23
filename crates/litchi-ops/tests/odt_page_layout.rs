//! ODT page settings address the layout of the first master.

#![cfg(feature = "odt")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, Props, create, open_bytes};

fn flat(styles: &str) -> File {
    open_bytes(
        format!(
            r#"<o:document o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3"
    xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
    {styles}
    <o:body><o:text><t:p>  keep <t:s/> this  </t:p></o:text></o:body>
    </o:document>"#
        )
        .into_bytes(),
    )
    .unwrap()
}

fn prop(file: &File, name: &str) -> Option<String> {
    file.get("/")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == name)
        .map(|p| p.to_string())
}

#[test]
fn creates_a_layout_and_replays_it_with_metadata_in_one_root_edit() {
    let attrs = [
        ("pageWidth", "11in"),
        ("pageHeight", "8in"),
        ("orientation", "landscape"),
        ("marginTop", "1cm"),
        ("marginBottom", "2cm"),
        ("marginLeft", "3cm"),
        ("marginRight", "4cm"),
        ("direction", "rtl"),
        ("pageNumFmt", "upperRoman"),
        ("title", "Title"),
    ];
    for file in [create(FileFormat::Odt).unwrap(), flat("<o:meta/>")] {
        let before = file.to_bytes().unwrap();
        let commit = file
            .edit(|tx| {
                tx.set("/", Props::from_wire(attrs))?;
                Ok(())
            })
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let file = open_bytes(bytes.clone()).unwrap();
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for (name, expected) in attrs {
            let value = prop(&file, name).unwrap();
            if !name.starts_with("pageW") && name != "pageHeight" {
                assert_eq!(value, expected, "{name}");
            }
            assert_eq!(prop(replay.file(), name).as_ref(), Some(&value), "{name}");
        }
        assert_eq!(
            file.set("/", Props::from_wire(attrs))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn follows_the_master_and_preserves_adjacent_layouts_and_indented_text() {
    let other = r#"<s:page-layout s:name="other"><s:page-layout-properties f:margin="9cm"/></s:page-layout>"#;
    let file = flat(&format!(
        r#"<o:automatic-styles>
      {other}
      <s:page-layout s:name="used">
       <s:page-layout-properties f:margin="1cm" f:page-width="20cm" f:page-height="30cm" s:print-orientation="portrait" s:scale-to='85%'>
        <s:columns f:column-count="2"/>
       </s:page-layout-properties>
      </s:page-layout>
    </o:automatic-styles>
    <o:master-styles>
     <s:master-page s:name="One" s:page-layout-name="used"/>
     <s:master-page s:name="Two" s:page-layout-name="used"/>
     <s:master-page s:name="Three" s:page-layout-name="other"/>
    </o:master-styles>"#
    ));
    let original = file.to_bytes().unwrap();
    let same = Props::from_wire([("marginLeft", "10mm"), ("orientation", "portrait")]);
    assert_eq!(file.set("/", same).unwrap().to_bytes().unwrap(), original);
    let mut pairs = [
        ("orientation", "landscape"),
        ("pageWidth", "20cm"),
        ("marginLeft", "15mm"),
    ];
    for _ in 0..2 {
        pairs.reverse();
        let edited = file.set("/", Props::from_wire(pairs)).unwrap();
        for (name, expected) in [
            ("pageWidth", "20cm"),
            ("pageHeight", "20cm"),
            ("marginLeft", "1.5cm"),
            ("marginRight", "1cm"),
        ] {
            assert_eq!(prop(&edited, name).as_deref(), Some(expected), "{name}");
        }
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(
            edited
                .set("/", Props::from_wire(pairs))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let xml = String::from_utf8(bytes).unwrap();
        for keep in [
            other,
            "s:scale-to='85%'",
            "<t:p>  keep <t:s/> this  </t:p>",
            r#"<s:columns f:column-count="2"/>"#,
        ] {
            assert!(xml.contains(keep), "{keep}");
        }
    }
}

#[test]
fn refused_format_names_the_original_key_and_invalid_sizes_are_fatal() {
    let file = create(FileFormat::Odt).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    for (name, value, code) in [
        ("PageNumFMT", "ordinal", Code::UnsupportedProperty),
        ("pageWidth", "0cm", Code::InvalidValue),
        ("orientation", "wrong", Code::InvalidValue),
    ] {
        let props = Props::from_wire([("marginLeft", "1cm"), (name, value)]);
        let error = file.set("/", props.clone()).unwrap_err();
        assert_eq!(error.code(), code);
        assert_eq!(error.property_wire(), Some(name));
        item.props = Some(props);
        let result = file.batch_with(std::slice::from_ref(&item), &options);
        if code == Code::UnsupportedProperty {
            assert_eq!(
                prop(result.unwrap().file(), "marginLeft").as_deref(),
                Some("1cm")
            );
        } else {
            assert_eq!(result.unwrap_err().code(), code);
        }
    }
    assert!(
        file.set(
            "/",
            Props::from_wire([("pageWidth", "10cm"), ("PAGEWIDTH", "10cm")])
        )
        .is_err()
    );
}
