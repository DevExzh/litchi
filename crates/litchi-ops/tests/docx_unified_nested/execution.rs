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
    for bytes in [
        super::fixture(),
        include_bytes!("../../../../test-data/microsoft-office/word/word-text-structure.docx")
            .to_vec(),
    ] {
        for source in [SourceMode::Auto, SourceMode::Eager] {
            let ordinary = OpenOptions::new().source_mode(source);
            let expected = litchi_ops::open_bytes_with(bytes.clone(), &ordinary)
                .unwrap()
                .batch(&commands, BatchMode::Atomic)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap();
            let file =
                litchi_ops::open_bytes_with(bytes.clone(), &ordinary.execution(context.clone()))
                    .unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch(&commands, mode).unwrap();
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
