use litchi_core::{Budget, CancellationSource, ExecutionContext, ExecutionLimits, Limits, Profile};
use litchi_ops::{BatchMode, ItemResult};
use litchi_ops::{OpenOptions, SourceMode};
use std::num::{NonZeroU64, NonZeroUsize};

#[test]
fn execution_options_keep_the_ordinary_docx_edit_route() {
    let budget = Budget::root("open", Limits::for_profile(Profile::Desktop));
    let (_source, token) = CancellationSource::pair();
    let limits = ExecutionLimits::new(
        NonZeroUsize::MIN,
        NonZeroUsize::MIN,
        NonZeroU64::new(1 << 20).unwrap(),
        0,
    )
    .unwrap();
    let context = ExecutionContext::new(budget, token, limits);
    let wrapped = super::package(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:smartTag w:element="tag"><w:r><w:t>One</w:t></w:r></w:smartTag><w:hyperlink w:anchor="here"><w:r><w:t>Two</w:t></w:r></w:hyperlink></w:p>
        <w:sdt><w:sdtContent><w:p><w:r><w:t>Three</w:t></w:r></w:p></w:sdtContent></w:sdt></w:body></w:document>"#,
    );
    let edits = litchi_ops::batch::from_bytes(br#"[
        {"command":"add","parent":"/body/p[1]/hyperlink[1]","type":"run","props":{"text":"Four"}},
        {"command":"add","parent":"/body/p[1]","type":"run","before":"/body/p[1]/r[1]","props":{"text":"Zero"}},
        {"command":"move","path":"/body/p[1]/r[1]","after":"/body/p[1]/r[3]"},
        {"command":"swap","path":"/body/p[1]/r[3]","path2":"/body/sdt[1]/p[1]/r[1]"},
        {"command":"remove","path":"/body/p[1]/r[1]"}
    ]"#, &Default::default()).unwrap();
    let blocks = super::package(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:customXml w:element="text"><w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p></w:customXml>
        <w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:sdt><w:sdtContent><w:tr><w:tc><w:p/></w:tc></w:tr></w:sdtContent></w:sdt>
        <w:customXml w:element="row"><w:tr><w:customXml w:element="cell"><w:tc><w:customXml w:element="blocks"><w:p/><w:p><w:r><w:t>Last</w:t></w:r></w:p></w:customXml></w:tc></w:customXml></w:tr></w:customXml></w:tbl></w:body></w:document>"#,
    );
    let nested = litchi_ops::batch::from_bytes(br#"[
        {"command":"add","parent":"/body","before":"/body/p[1]","type":"paragraph","props":{"text":"Extra"}},
        {"command":"set","path":"/body/p[2]/r[1]","props":{"text":"Changed"}},
        {"command":"move","path":"/body/p[1]","after":"/body/p[2]"},
        {"command":"swap","path":"/body/p[1]","path2":"/body/tbl[1]/tr[1]/tc[1]/p[1]"},
        {"command":"remove","path":"/body/p[2]"},
        {"command":"remove","path":"/body/tbl[1]/tr[2]/tc[1]/p[1]"},
        {"command":"add","parent":"/body/tbl[1]/tr[2]/tc[1]/p[1]","type":"run","props":{"text":"!"}},
        {"command":"add","parent":"/body/tbl[1]/tr[2]/tc[1]/p[1]","type":"run","props":{"text":"?"}}
    ]"#, &Default::default()).unwrap();
    let commands = litchi_ops::batch::from_bytes(
        br#"[
        {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"text":"added"}},
        {"command":"add","parent":"/body","type":"paragraph","index":0,"props":{"text":"last"}},
        {"command":"set","path":"/body/p[1]","props":{"align":"center"}},
        {"command":"move","path":"/body/p[1]","after":"/body/p[2]"},
        {"command":"swap","path":"/body/p[1]","path2":"/body/p[2]"},
        {"command":"remove","path":"/body/p[1]"}
    ]"#,
        &Default::default(),
    )
    .unwrap();
    for (bytes, commands) in [
        (blocks, nested.as_slice()),
        (wrapped, edits.as_slice()),
        (super::fixture(), commands.as_slice()),
        (
            include_bytes!("../../../../test-data/microsoft-office/word/word-text-structure.docx")
                .to_vec(),
            commands.as_slice(),
        ),
    ] {
        for source in [SourceMode::Auto, SourceMode::Eager] {
            let ordinary = OpenOptions::new().source_mode(source);
            let expected = litchi_ops::open_bytes_with(bytes.clone(), &ordinary)
                .unwrap()
                .batch(commands, BatchMode::Atomic)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap();
            let file =
                litchi_ops::open_bytes_with(bytes.clone(), &ordinary.execution(context.clone()))
                    .unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch(commands, mode).unwrap();
                for item in commit.value() {
                    assert!(
                        matches!(item, ItemResult::Applied(edit) if edit.changed),
                        "{item:?}"
                    );
                }
                assert_eq!(commit.file().to_bytes().unwrap(), expected);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
        }
    }
}
