//! Atomic closure execution and opaque process-local patch contracts.
#![cfg(feature = "docx")]
use litchi_ops::error::Source;
use litchi_ops::transaction::{Error, LimitKind, SemanticLimits};
use litchi_ops::{Code, File, NewNode, OpenOptions, Placement, Props, SourceMode, props};
use std::io::{Cursor, Write as _};

const XML: &str = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>FIRST_PRIVATE</w:t></w:r><w:r><w:t>tail</w:t></w:r></w:p><!--between--><w:p><w:r><w:t>second</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#;

fn bytes() -> Vec<u8> {
    bytes_with_document(XML)
}

fn bytes_with_document(xml: &str) -> Vec<u8> {
    document_package(xml, false)
}

fn document_package(xml: &str, protected: bool) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, text) in [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        ("word/document.xml", xml),
        ("opaque.xml", "<opaque>UNTOUCHED_PRIVATE</opaque>"),
    ] {
        if name == "[Content_Types].xml" && protected {
            writer.start_file(name, options).unwrap();
            let types = text.replace("</Types>", r#"<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>"#);
            writer.write_all(types.as_bytes()).unwrap();
            continue;
        }
        writer.start_file(name, options).unwrap();
        writer.write_all(text.as_bytes()).unwrap();
    }
    if protected {
        for (name, text) in [
            (
                "word/settings.xml",
                r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>"#,
            ),
        ] {
            writer.start_file(name, options).unwrap();
            writer.write_all(text.as_bytes()).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}

fn open(eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}
fn text(file: &File) -> String {
    file.get("/body/p[1]/r[1]")
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}
fn conflict(error: litchi_ops::Error) {
    assert_eq!(error.code(), Code::InvalidInput);
    assert!(matches!(
        error.leaf(),
        Source::Transaction(Error::PatchConflict)
    ));
}

#[test]
fn edit_handles_and_results_remain_shareable() {
    fn shared<T: Send + Sync + Unpin>() {}
    shared::<File>();
    shared::<litchi_ops::transaction::Edit>();
    shared::<litchi_ops::transaction::Patch>();
    shared::<litchi_ops::transaction::Commit<()>>();
    shared::<litchi_ops::BatchCommit>();
    shared::<litchi_ops::ItemResult>();
    #[cfg(feature = "doc")]
    {
        shared::<litchi_doc::Package>();
        shared::<litchi_doc::Edit<'static>>();
    }
}

#[test]
fn sequential_addressing_and_all_five_verbs_match_single_operation_oracle() {
    for eager in [false, true] {
        let file = open(eager);
        let original = file.to_bytes().unwrap();
        let commit = file
            .edit(|tx| {
                let path = tx.add(
                    "/body",
                    NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "third"),
                )?;
                assert_eq!(path.to_string(), "/body/p[3]");
                assert_eq!(tx.get(&path)?.view().text()?.as_deref(), Some("third"));
                tx.set(
                    "/body/p[3]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "last"},
                )?;
                tx.move_to(&path, Placement::Start)?;
                tx.swap("/body/p[1]", "/body/p[2]")?;
                tx.remove("/body/p[3]")?;
                assert!(tx.find("/body/p[3]")?.is_none());
                Ok("PRIVATE_CLOSURE_VALUE")
            })
            .unwrap();
        let oracle = file
            .add(
                "/body",
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "third"),
            )
            .unwrap()
            .file
            .set(
                "/body/p[3]/r[1]",
                props! {litchi_ops::Key::wire("text") => "last"},
            )
            .unwrap()
            .move_to("/body/p[3]", Placement::Start)
            .unwrap()
            .swap("/body/p[1]", "/body/p[2]")
            .unwrap()
            .remove("/body/p[3]")
            .unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            oracle.to_bytes().unwrap()
        );
        assert_eq!(file.to_bytes().unwrap(), original);
        assert_eq!(*commit.value(), "PRIVATE_CLOSURE_VALUE");
        assert!(commit.diagnostics().changed());
        assert_eq!(commit.diagnostics().operations(), 5);
        assert!(commit.diagnostics().leaf_operations() >= 5);
        assert!(commit.diagnostics().snapshot_bytes() > 0);
        assert!(!format!("{commit:?} {:?}", commit.patch()).contains("PRIVATE"));
        assert_eq!(
            commit
                .patch()
                .apply(&file.clone())
                .unwrap()
                .to_bytes()
                .unwrap(),
            oracle.to_bytes().unwrap()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&commit.file().clone())
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .inverse()
                .apply(&file)
                .unwrap()
                .to_bytes()
                .unwrap(),
            oracle.to_bytes().unwrap()
        );
    }
}

#[test]
fn replay_accepts_byte_identical_reopens_and_rejects_other_content() {
    for eager in [false, true] {
        let file = open(eager);
        let commit = file
            .edit(|tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "new"},
                )
            })
            .unwrap();
        assert_eq!(text(&commit.patch().apply(&open(eager)).unwrap()), "new");
        conflict(commit.patch().apply(commit.file()).unwrap_err());
        conflict(commit.patch().inverse().apply(&file).unwrap_err());
        let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(
            text(&commit.patch().inverse().apply(&reopened).unwrap()),
            "FIRST_PRIVATE"
        );
        let first = commit.patch().apply(&file).unwrap();
        assert_eq!(
            text(&commit.patch().inverse().apply(&first).unwrap()),
            "FIRST_PRIVATE"
        );
        assert_eq!(text(&commit.patch().apply(&file).unwrap()), "new");
        let noop = file.edit(|_| Ok(())).unwrap();
        assert!(noop.patch().is_noop());
        assert_eq!(
            noop.patch()
                .apply(&open(eager))
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn empty_noop_and_cancelled_edits_preserve_exact_archive_and_identity() {
    for eager in [false, true] {
        let file = open(eager);
        let empty = file.edit(|_| Ok(7)).unwrap();
        assert_eq!(*empty.value(), 7);
        assert_eq!(empty.diagnostics().operations(), 0);
        assert_eq!(empty.diagnostics().snapshot_bytes(), 0);
        assert!(empty.patch().is_noop());
        let noop = file
            .edit(|tx| {
                tx.set("/body/p[1]/r[1]", Props::new())?;
                tx.swap("/body/p[1]", "/body/p[1]")?;
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "FIRST_PRIVATE"},
                )
            })
            .unwrap();
        assert!(noop.patch().is_noop());
        assert_eq!(noop.diagnostics().operations(), 3);
        let cancel = file
            .edit(|tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "temporary"},
                )?;
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "FIRST_PRIVATE"},
                )
            })
            .unwrap();
        assert!(cancel.patch().is_noop());
        assert!(!cancel.diagnostics().changed());
        assert_eq!(cancel.diagnostics().operations(), 2);
        assert!(cancel.diagnostics().leaf_operations() > 0);
        for result in [empty.file(), noop.file(), cancel.file()] {
            assert_eq!(result.to_bytes().unwrap(), bytes());
            assert_eq!(
                cancel.patch().apply(result).unwrap().to_bytes().unwrap(),
                bytes()
            );
            assert_eq!(
                cancel
                    .patch()
                    .inverse()
                    .apply(result)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes()
            );
        }
    }
}

#[test]
fn caught_mutation_failure_poisoning_closure_error_and_panic_roll_back() {
    for eager in [false, true] {
        let file = open(eager);
        let error = file
            .edit(|tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "staged"},
                )?;
                let failure = tx
                    .set(
                        "/body/p[1]/r[1]",
                        props! {litchi_ops::Key::wire("not-a-property") => true},
                    )
                    .unwrap_err();
                assert_eq!(failure.item(), Some(1));
                let next = tx.remove("/body/p[1]").unwrap_err();
                assert_eq!(next.item(), Some(1));
                assert_eq!(next.code(), failure.code());
                assert_eq!(tx.get("/body").unwrap_err().item(), Some(1));
                Ok(())
            })
            .unwrap_err();
        assert_eq!(error.item(), Some(1));
        let error = file
            .edit::<()>(|tx| {
                tx.remove("/body/p[1]")?;
                Err(litchi_ops::Error::new(
                    Code::InvalidArgument,
                    "closure refusal",
                ))
            })
            .unwrap_err();
        assert_eq!(error.item(), None);
        let panic = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            let _ = file.edit::<()>(|tx| {
                tx.remove("/body/p[1]")?;
                panic!("user closure panic")
            });
        }));
        assert!(panic.is_err());
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn read_errors_can_be_handled_without_poisoning_mutations() {
    let file = open(false);
    let result = file
        .edit(|tx| {
            assert!(tx.get("/body/p[99]").is_err());
            tx.set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("text") => "new"},
            )
        })
        .unwrap();
    assert_eq!(text(result.file()), "new");
}

#[test]
fn swapped_nested_proxies_cannot_transfer_limits_or_failure_state() {
    let file = open(false);
    let error = file
        .edit(|outer| {
            let inner_error = file
                .edit(|inner| {
                    std::mem::swap(outer, inner);
                    Ok(())
                })
                .unwrap_err();
            conflict(inner_error);
            Ok(())
        })
        .unwrap_err();
    conflict(error);
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn operation_and_retention_bounds_are_typed_and_discard_candidates() {
    let file = open(false);
    let limits = SemanticLimits::builder()
        .max_operations(1)
        .unwrap()
        .build()
        .unwrap();
    let error = file
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "new"},
                )?;
                tx.remove("/body/p[2]")
            },
        )
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), Code::LimitExceeded);
    assert!(matches!(
        error.leaf(),
        Source::Transaction(Error::Limit {
            kind: LimitKind::Operations,
            observed: 2,
            maximum: 1
        })
    ));
    let commit = file
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |tx| tx.remove("/body/p[2]"),
        )
        .unwrap();
    let charge = commit.diagnostics().snapshot_bytes();
    for (bound, success) in [(charge, true), (charge - 1, false)] {
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(bound)
            .unwrap()
            .build()
            .unwrap();
        let result = file.edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |tx| tx.remove("/body/p[2]"),
        );
        assert_eq!(result.is_ok(), success);
        if let Err(error) = result {
            assert_eq!(error.item(), Some(0));
            assert!(
                matches!(error.leaf(), Source::Transaction(Error::Limit {kind: LimitKind::SnapshotBytes, observed, maximum}) if *observed == charge && *maximum == bound)
            );
        }
    }
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn stale_physical_sources_refuse_transaction_and_both_replay_directions() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("source.docx");
    std::fs::write(&path, bytes()).unwrap();
    let file = litchi_ops::open(&path).unwrap();
    let commit = file.edit(|tx| tx.remove("/body/p[2]")).unwrap();
    std::fs::write(&path, b"changed physical source").unwrap();
    for error in [
        commit.patch().apply(&file).unwrap_err(),
        commit.patch().inverse().apply(commit.file()).unwrap_err(),
        file.edit(|_| Ok(())).unwrap_err(),
    ] {
        assert_eq!(error.code(), Code::IoError);
    }
}

#[test]
fn final_source_fence_includes_closure_failures_and_mutations() {
    for fail in [false, true] {
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("source.docx");
        std::fs::write(&path, bytes()).unwrap();
        let file = litchi_ops::open(&path).unwrap();
        let error = file
            .edit(|tx| {
                tx.remove("/body/p[2]")?;
                std::fs::write(&path, b"changed physical source").unwrap();
                if fail {
                    Err(litchi_ops::Error::new(
                        Code::InvalidArgument,
                        "closure refusal",
                    ))
                } else {
                    Ok(())
                }
            })
            .unwrap_err();
        assert_eq!(error.code(), Code::IoError);
    }
}

#[test]
fn read_only_handles_refuse_before_running_closure() {
    let file =
        litchi_ops::open_bytes_with(bytes(), &OpenOptions::new().retain_source(false)).unwrap();
    let error = file
        .edit::<()>(|_| panic!("read-only closure ran"))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
}

const SIGNED: &[u8] = include_bytes!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/poi/test-data/xmldsign/hello-world-signed.docx"
));
const SIGNED_OTHER: &[u8] = include_bytes!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/poi/test-data/xmldsign/hello-world-signed-twice.docx"
));
#[test]
fn signature_authorization_is_bound_and_inverse_never_restores_signatures() {
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            SIGNED.to_vec(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let File::Signed(signed) = file else {
            panic!("signed fixture")
        };
        let signed_outer = File::Signed(signed.clone());
        let signed_inner = signed.file().clone();
        let signed_noop = signed_outer.edit(|_| Ok(())).unwrap();
        assert!(signed_noop.patch().is_noop());
        let reopened_signed = litchi_ops::open_bytes(SIGNED.to_vec()).unwrap();
        let replayed = signed_noop.patch().apply(&reopened_signed).unwrap();
        assert!(replayed.is_signed());
        assert_eq!(replayed.to_bytes().unwrap(), SIGNED);
        let signed_leaf_noop = signed_inner.edit(|_| Ok(())).unwrap();
        let reopened_signed_leaf = match litchi_ops::open_bytes(SIGNED.to_vec()).unwrap() {
            File::Signed(signed) => signed.file().clone(),
            _ => panic!("signed fixture"),
        };
        let replayed_leaf = signed_leaf_noop
            .patch()
            .apply(&reopened_signed_leaf)
            .unwrap();
        assert!(replayed_leaf.is_signed());
        assert_eq!(replayed_leaf.to_bytes().unwrap(), SIGNED);
        let original_text = text(&signed_inner);
        let setter_noop = signed_outer
            .edit(|tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => original_text.clone()},
                )
            })
            .unwrap_or_else(|error| panic!("setter no-op: {error}; leaf={:?}", error.leaf()));
        assert!(setter_noop.patch().is_noop());
        assert!(setter_noop.file().is_signed());
        assert_eq!(setter_noop.file().to_bytes().unwrap(), SIGNED);
        let leaf_setter_noop = signed_inner
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("text") => original_text.clone()},
            )
            .unwrap_or_else(|error| panic!("leaf setter no-op: {error}; leaf={:?}", error.leaf()));
        assert!(leaf_setter_noop.is_signed());
        assert_eq!(leaf_setter_noop.to_bytes().unwrap(), SIGNED);
        let facade_setter_noop = signed_outer
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("text") => original_text},
            )
            .unwrap_or_else(|error| {
                panic!("facade setter no-op: {error}; leaf={:?}", error.leaf())
            });
        assert!(facade_setter_noop.is_signed());
        assert_eq!(facade_setter_noop.to_bytes().unwrap(), SIGNED);
        assert_eq!(
            signed_inner
                .edit(|tx| tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "blocked"}
                ))
                .unwrap_err()
                .code(),
            Code::DocumentProtected
        );
        assert_eq!(
            signed_outer
                .edit(|tx| tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "blocked"}
                ))
                .unwrap_err()
                .code(),
            Code::DocumentProtected
        );
        assert_eq!(
            signed_inner
                .set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "blocked"}
                )
                .unwrap_err()
                .code(),
            Code::DocumentProtected
        );
        assert_eq!(
            signed_outer
                .set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "blocked"}
                )
                .unwrap_err()
                .code(),
            Code::DocumentProtected
        );
        let unsigned = signed.unsign();
        let baseline = unsigned.to_bytes().unwrap();
        let commit = unsigned
            .edit(|tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("text") => "unsigned edit"},
                )
            })
            .unwrap();
        assert_eq!(
            commit.patch().apply(&signed_inner).unwrap_err().code(),
            Code::DocumentProtected
        );
        assert_eq!(
            commit.patch().apply(&signed_outer).unwrap_err().code(),
            Code::DocumentProtected
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&signed_outer)
                .unwrap_err()
                .code(),
            Code::DocumentProtected,
            "an inverse of an authorized changed edit cannot restore a signed state"
        );
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert!(!restored.is_signed());
        assert_eq!(restored.to_bytes().unwrap(), baseline);
        assert!(
            !litchi_ops::open_bytes(restored.to_bytes().unwrap())
                .unwrap()
                .is_signed()
        );
        let noop = unsigned.edit(|_| Ok(())).unwrap();
        assert!(noop.patch().is_noop());
        assert_eq!(noop.file().to_bytes().unwrap(), baseline);
        let genuinely_unsigned = litchi_ops::open_bytes(baseline.clone()).unwrap();
        assert!(!genuinely_unsigned.is_signed());
        let unsigned_noop = genuinely_unsigned.edit(|_| Ok(())).unwrap();
        for recipient in [&genuinely_unsigned, &unsigned] {
            let replayed = noop.patch().apply(recipient).unwrap();
            assert!(!replayed.is_signed());
            assert_eq!(replayed.to_bytes().unwrap(), baseline);
        }
        assert_eq!(
            unsigned_noop
                .patch()
                .apply(&signed_outer)
                .unwrap_err()
                .code(),
            Code::InvalidInput,
            "an ordinary unsigned base cannot match a signed recipient"
        );
        assert_eq!(
            noop.patch().apply(&signed_outer).unwrap_err().code(),
            Code::InvalidInput,
            "an authorized unsigned base cannot match a signed recipient"
        );
        let other = litchi_ops::open_bytes(SIGNED_OTHER.to_vec()).unwrap();
        assert!(other.is_signed());
        assert_eq!(
            signed_noop.patch().apply(&other).unwrap_err().code(),
            Code::InvalidInput,
            "a signed recipient with different recorded bytes is a patch conflict"
        );
    }
}

#[test]
fn source_guards_survive_signature_removal_promotion_to_eager_owner() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("signed.docx");
    std::fs::write(&path, SIGNED).unwrap();
    let File::Signed(signed) = litchi_ops::open(&path).unwrap() else {
        panic!("signed fixture")
    };
    let signed_target = File::Signed(signed.clone());
    let signed_noop = signed_target.edit(|_| Ok(())).unwrap();
    let unsigned = signed.unsign();
    let noop = unsigned.edit(|_| Ok(())).unwrap();
    let commit = unsigned
        .edit(|tx| {
            tx.set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("text") => "unsigned edit"},
            )
        })
        .unwrap();
    std::fs::write(&path, b"changed physical source").unwrap();
    assert_eq!(
        signed_noop
            .patch()
            .apply(&signed_target)
            .unwrap_err()
            .code(),
        Code::IoError,
        "a signed no-op checks its retained source before replay"
    );
    assert_eq!(
        noop.patch().apply(&signed_target).unwrap_err().code(),
        Code::IoError,
        "a signed no-op recipient still checks its retained source"
    );
    assert_eq!(
        commit.patch().apply(&unsigned).unwrap_err().code(),
        Code::IoError
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap_err()
            .code(),
        Code::IoError
    );
}

#[test]
fn unsigned_noop_and_cancelled_transactions_keep_the_logical_unsigned_baseline() {
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            SIGNED.to_vec(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let File::Signed(signed) = file else {
            panic!("signed fixture")
        };
        let file = signed.unsign();
        let baseline = file.to_bytes().unwrap();
        let original_text = text(&file);
        for cancel in [false, true] {
            let commit = file
                .edit(|tx| {
                    if cancel {
                        tx.set(
                            "/body/p[1]/r[1]",
                            props! {litchi_ops::Key::wire("text") => "temporary"},
                        )?;
                    }
                    tx.set(
                        "/body/p[1]/r[1]",
                        props! {litchi_ops::Key::wire("text") => original_text.as_str()},
                    )
                })
                .unwrap();
            assert!(!commit.diagnostics().changed());
            assert!(commit.patch().is_noop());
            for endpoint in [
                commit.file().clone(),
                commit.patch().apply(&file).unwrap(),
                commit.patch().inverse().apply(commit.file()).unwrap(),
            ] {
                assert!(!endpoint.is_signed());
                assert_eq!(endpoint.to_bytes().unwrap(), baseline);
                assert!(
                    !litchi_ops::open_bytes(endpoint.to_bytes().unwrap())
                        .unwrap()
                        .is_signed()
                );
            }
        }
    }
}

#[test]
fn replay_preserves_origin_for_both_endpoints() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("origin.docx");
    std::fs::write(&path, bytes()).unwrap();
    let file =
        litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Eager)).unwrap();
    let commit = file
        .edit(|tx| {
            tx.set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("text") => "new"},
            )
        })
        .unwrap();
    let forward = commit.patch().apply(&file).unwrap();
    let inverse = commit.patch().inverse().apply(&forward).unwrap();
    assert_eq!(forward.save().unwrap().path, path);
    assert_eq!(text(&litchi_ops::open(&path).unwrap()), "new");
    assert_eq!(inverse.save().unwrap().path, path);
    assert_eq!(std::fs::read(path).unwrap(), bytes());
}

#[cfg(feature = "encryption")]
#[test]
fn locked_input_refuses_before_closure_execution() {
    let encrypted = litchi_crypto::ooxml::encrypt(
        bytes(),
        "transaction",
        litchi_crypto::ooxml::Mode::Agile,
        &litchi_crypto::ooxml::Limits::default(),
    )
    .unwrap();
    let locked = litchi_ops::open_bytes(encrypted).unwrap();
    let error = locked
        .edit::<()>(|_| panic!("locked closure ran"))
        .unwrap_err();
    assert_eq!(error.code(), Code::DocumentProtected);
    let plain = open(false);
    let noop = plain.edit(|_| Ok(())).unwrap();
    assert_eq!(
        noop.patch().apply(&locked).unwrap_err().code(),
        Code::DocumentProtected,
        "a no-op patch must not bypass a locked recipient"
    );
}

#[cfg(feature = "encryption")]
#[test]
fn unlocked_encrypted_input_keeps_protection_across_edits_and_undo() {
    let encrypted = litchi_crypto::ooxml::encrypt(
        bytes(),
        "transaction",
        litchi_crypto::ooxml::Mode::Agile,
        &litchi_crypto::ooxml::Limits::default(),
    )
    .unwrap();
    let File::Locked(locked) = litchi_ops::open_bytes(encrypted).unwrap() else {
        panic!("locked fixture")
    };
    let file = locked
        .unlock(litchi_ops::Password::new("transaction".to_owned()))
        .unwrap();
    let original = file.to_bytes().unwrap();
    let unchanged = file
        .set(
            "/body/p[2]",
            props! { litchi_ops::Key::wire("text") => "second" },
        )
        .unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), original);
    let commit = file
        .edit(|tx| {
            tx.set(
                "/body/p[1]",
                props! {litchi_ops::Key::wire("text") => "edited"},
            )?;
            Ok(())
        })
        .unwrap();
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), original);
    let plain = open(false);
    let noop = plain.edit(|_| Ok(())).unwrap();
    conflict(noop.patch().apply(&file).unwrap_err());
    conflict(commit.patch().apply(&plain).unwrap_err());
    assert!(
        file.capabilities()
            .verb(litchi_ops::capabilities::Verb::Edit)
            .is_supported()
    );
}

#[test]
fn closure_formatting_coalesces_typed_targets_and_preserves_exact_inverse() {
    for eager in [false, true] {
        let file = open(eager);
        let path = litchi_ops::path::Path::parse("/body/p[1]/r[1]").unwrap();
        let commit = file
            .edit(|tx| {
                tx.set(&path, props! {litchi_ops::Key::wire("bold") => true})?;
                tx.set(&path, props! {litchi_ops::Key::wire("bold") => true})?;
                tx.set(
                    "/body/p[2]",
                    props! {litchi_ops::Key::wire("align") => "center"},
                )?;
                tx.set(&path, props! {litchi_ops::Key::wire("italic") => true})
            })
            .unwrap();
        let oracle = file
            .set(&path, props! {litchi_ops::Key::wire("bold")=>true})
            .unwrap()
            .set(
                "/body/p[2]",
                props! {litchi_ops::Key::wire("align")=>"center"},
            )
            .unwrap()
            .set(&path, props! {litchi_ops::Key::wire("italic")=>true})
            .unwrap();
        assert_eq!(commit.diagnostics().operations(), 4);
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            oracle.to_bytes().unwrap()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
    }
}

#[test]
fn closure_reads_publish_pending_formatting_and_structural_barriers_readdress() {
    for eager in [false, true] {
        let file = open(eager);
        let commit = file
            .edit(|tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("bold")=>true},
                )?;
                assert!(
                    tx.get("/body/p[1]/r[1]")?
                        .view()
                        .format()?
                        .any(|p| p.key() == "bold" && p.to_string() == "true")
                );
                assert!(tx.find("/body/p[9]")?.is_none());
                tx.set(
                    "/body/p[2]",
                    props! {litchi_ops::Key::wire("align")=>"center"},
                )?;
                tx.remove("/body/p[1]")?;
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("italic")=>true},
                )
            })
            .unwrap();
        let oracle = file
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("bold")=>true},
            )
            .unwrap()
            .set(
                "/body/p[2]",
                props! {litchi_ops::Key::wire("align")=>"center"},
            )
            .unwrap()
            .remove("/body/p[1]")
            .unwrap()
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("italic")=>true},
            )
            .unwrap();
        assert_eq!(commit.diagnostics().commits(), 4);
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            oracle.to_bytes().unwrap()
        );
    }
}

#[test]
fn pending_formatting_is_poisoned_by_caught_input_errors_and_operation_limits() {
    let file = open(false);
    let error = file
        .edit(|tx| {
            tx.set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("bold")=>true},
            )?;
            let first = tx
                .set("/body/p[1]/r[1]", props::wire_entries(&["malformed"][..]))
                .unwrap_err();
            assert_eq!(first.item(), Some(1));
            assert_eq!(tx.get("/body/p[1]").unwrap_err().code(), first.code());
            assert_eq!(
                tx.set(
                    "/body/p[2]",
                    props! {litchi_ops::Key::wire("align")=>"center"}
                )
                .unwrap_err()
                .item(),
                Some(1)
            );
            Ok(())
        })
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
    assert_eq!(file.to_bytes().unwrap(), bytes());
    let limits = SemanticLimits::builder()
        .max_operations(1)
        .unwrap()
        .build()
        .unwrap();
    let error = file
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |tx| {
                tx.set(
                    "/body/p[1]/r[1]",
                    props! {litchi_ops::Key::wire("bold")=>true},
                )?;
                assert_eq!(
                    tx.set("bad[", props! {litchi_ops::Key::wire("unknown")=>true})
                        .unwrap_err()
                        .code(),
                    Code::LimitExceeded
                );
                Ok(())
            },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
    assert_eq!(error.item(), Some(1));
}

#[test]
fn closure_group_retention_is_bounded_and_cancellation_keeps_exact_baseline() {
    let file = open(true)
        .set(
            "/body/p[1]/r[1]",
            props! {litchi_ops::Key::wire("bold")=>false},
        )
        .unwrap();
    let original = file.to_bytes().unwrap();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(2048)
        .unwrap()
        .build()
        .unwrap();
    let commit = file
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |tx| {
                for index in 0..100 {
                    tx.set(
                        "/body/p[1]/r[1]",
                        props! {litchi_ops::Key::wire("bold")=>index % 2 == 0},
                    )?;
                }
                Ok(())
            },
        )
        .unwrap();
    assert_eq!(commit.diagnostics().operations(), 100);
    assert_eq!(commit.diagnostics().commits(), 1);
    assert!(!commit.diagnostics().changed());
    assert!(commit.patch().is_noop());
    assert_eq!(commit.file().to_bytes().unwrap(), original);
}

#[test]
fn closure_selectors_observe_pending_formatting_before_matching() {
    for eager in [false, true] {
        let file = open(eager);
        let commit = file
            .edit(|tx| {
                tx.set(
                    "/body/p[1]",
                    props! {litchi_ops::Key::wire("align")=>"center"},
                )?;
                tx.set(
                    "/body/p[align=center]",
                    props! {litchi_ops::Key::wire("style")=>"Heading1"},
                )
            })
            .unwrap();
        let oracle = file
            .set(
                "/body/p[1]",
                props! {litchi_ops::Key::wire("align")=>"center"},
            )
            .unwrap()
            .set(
                "/body/p[align=center]",
                props! {litchi_ops::Key::wire("style")=>"Heading1"},
            )
            .unwrap();
        assert_eq!(commit.diagnostics().commits(), 2);
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            oracle.to_bytes().unwrap()
        );
    }
}

#[test]
fn native_paragraph_text_controls_preserve_slots_and_inverse() {
    for eager in [false, true] {
        let file = open(eager);
        let commit = file
            .edit(|edit| {
                edit.set(
                    "/body/p[1]",
                    props! { litchi_ops::Key::wire("text") => "first\tline\nsecond" },
                )?;
                Ok(())
            })
            .unwrap();
        let bytes_after = commit.file().to_bytes().unwrap();
        let package = litchi_docx::Package::from_bytes(&bytes_after).unwrap();
        let paragraphs = package.document().unwrap().paragraphs().unwrap();
        assert_eq!(paragraphs.len(), 2);
        assert_eq!(paragraphs[0].text().unwrap(), "first\tline\nsecond");
        assert_eq!(paragraphs[0].runs().unwrap().len(), 2);
        let repeat = commit
            .file()
            .edit(|edit| {
                edit.set(
                    "/body/p[1]",
                    props! { litchi_ops::Key::wire("text") => "first\tline\nsecond" },
                )
            })
            .unwrap();
        assert!(!repeat.diagnostics().changed());
        assert_eq!(repeat.file().to_bytes().unwrap(), bytes_after);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
        for invalid in ["bad\rtext", "bad\u{b}text", "bad\u{1}text"] {
            assert!(
                commit
                    .file()
                    .set(
                        "/body/p[1]",
                        props! { litchi_ops::Key::wire("text") => invalid }
                    )
                    .is_err()
            );
        }
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn paragraph_appends_publish_at_reads_and_match_separate_edits() {
    for eager in [true, false] {
        let base = open(eager);
        let node = |value| NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), value);
        let mut reference = base.clone();
        for text in ["one", "two", "three"] {
            reference = reference.add("/body", node(text)).unwrap().file;
        }
        let commit = base
            .edit(|tx| {
                assert_eq!(tx.add("/body", node("one"))?.to_string(), "/body/p[3]");
                assert_eq!(tx.add("/body", node("two"))?.to_string(), "/body/p[4]");
                assert_eq!(tx.get("/body/p[4]")?.view().text()?.as_deref(), Some("two"));
                tx.add("/body", node("three"))?;
                Ok(())
            })
            .unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            reference.to_bytes().unwrap()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            base.to_bytes().unwrap()
        );
        let failure = base
            .edit(|tx| {
                tx.add("/body", node("valid"))?;
                let _ = tx.add("/body", node("invalid\0text"));
                Ok(())
            })
            .unwrap_err();
        assert_eq!(failure.item(), Some(1));
        assert_eq!(base.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn ordinal_moves_and_removals_resolve_against_each_staged_paragraph() {
    for eager in [true, false] {
        let base = open(eager)
            .add(
                "/body",
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "third"),
            )
            .unwrap()
            .file;
        let oracle = base
            .move_to("/body/p[1]", Placement::End)
            .unwrap()
            .remove("/body/p[2]")
            .unwrap()
            .move_to("/body/p[2]", Placement::Start)
            .unwrap();
        let actual = base
            .edit(|tx| {
                tx.move_to("/body/p[1]", Placement::End)?;
                tx.remove("/body/p[2]")?;
                tx.move_to("/body/p[2]", Placement::Start)
            })
            .unwrap();
        assert_eq!(
            actual.file().to_bytes().unwrap(),
            oracle.to_bytes().unwrap()
        );
        assert_eq!(
            actual
                .patch()
                .inverse()
                .apply(actual.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            base.to_bytes().unwrap()
        );
        let error = base
            .edit(|tx| {
                tx.remove("/body/p[1]")?;
                tx.remove("/body/p[3]")
            })
            .unwrap_err();
        assert_eq!(error.item(), Some(1));
        assert_eq!(error.code(), Code::PathNotFound);
    }
}

#[test]
fn moving_identical_adjacent_paragraphs_is_unchanged() {
    let start = XML.find("<w:p>").unwrap();
    let end = XML.find("<w:sectPr").unwrap();
    let xml = format!("{}<w:p/><w:p/>{}", &XML[..start], &XML[end..]);
    for (mode, protected) in [
        (SourceMode::Eager, false),
        (SourceMode::Auto, false),
        (SourceMode::Eager, true),
        (SourceMode::Auto, true),
    ] {
        let bytes = document_package(&xml, protected);
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        if protected {
            assert_eq!(
                file.remove("/body/p[1]").unwrap_err().code(),
                Code::DocumentProtected
            );
        }
        let commit = file
            .edit(|tx| tx.move_to("/body/p[1]", Placement::End))
            .unwrap();
        assert!(!commit.diagnostics().changed());
        assert!(commit.patch().is_noop());
        assert_eq!(commit.file().to_bytes().unwrap(), bytes);
        let mut item = litchi_ops::BatchItem::new("move");
        item.path = Some("/body/p[1]".into());
        item.index = Some(1);
        let result = file.batch(&[item], litchi_ops::BatchMode::Atomic).unwrap();
        assert!(
            matches!(result.value(), [litchi_ops::batch::ItemResult::Applied(applied)] if !applied.changed)
        );
    }
}

#[test]
fn grouped_appends_charge_the_original_and_final_xml_sizes() {
    use litchi_ops::{BatchItem, BatchMode, EditOptions, Key};

    fn xml_size(bytes: &[u8]) -> usize {
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        usize::try_from(zip.by_name("word/document.xml").unwrap().size()).unwrap()
    }

    let node = || NewNode::wire("p").prop(Key::wire("text"), "hello");
    let mut add = BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("p".into());
    add.props = Some(Props::from_wire([("text", "hello")]));

    for eager in [false, true] {
        let file = open(eager).add("/body", node()).unwrap().file;
        let original = file.to_bytes().unwrap();
        let mut expected = file.clone();
        for count in 1..=3 {
            expected = expected.add("/body", node()).unwrap().file;
            let bytes = expected.to_bytes().unwrap();
            let charge = xml_size(&original) + xml_size(&bytes);
            for bound in [charge, charge - 1] {
                let limits = SemanticLimits::builder()
                    .max_snapshot_bytes(bound)
                    .unwrap()
                    .build()
                    .unwrap();
                let options = EditOptions::new().semantic_limits(limits);
                let closure = file
                    .edit_with_options(options, |tx| {
                        for _ in 0..count {
                            tx.add("/body", node())?;
                        }
                        Ok(())
                    })
                    .map(|commit| (*commit.diagnostics(), commit.file().to_bytes().unwrap()));
                let batch = file
                    .batch_with_options(vec![add.clone(); count], BatchMode::Atomic, options)
                    .map(|commit| (*commit.diagnostics(), commit.file().to_bytes().unwrap()));
                for result in [closure, batch] {
                    if bound == charge {
                        let (diagnostics, output) = result.unwrap();
                        assert_eq!(diagnostics.commits(), 1);
                        assert_eq!(diagnostics.snapshot_bytes(), charge);
                        assert_eq!(output, bytes);
                    } else {
                        let error = result.unwrap_err();
                        assert_eq!(
                            (error.code(), error.item()),
                            (Code::LimitExceeded, Some(count - 1))
                        );
                        assert!(matches!(error.leaf(), Source::Transaction(Error::Limit {
                            kind: LimitKind::SnapshotBytes, observed, maximum
                        }) if *observed == charge && *maximum == bound));
                    }
                }
            }
        }
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn append_admits_each_projected_part_size_before_returning_a_path() {
    let xml = XML.replace("<w:sectPr", &format!("{}<w:sectPr", " ".repeat(1000)));
    let limits = litchi_opc::SourceLimits::builder()
        .max_part_bytes(xml.len() as u64 + 150)
        .unwrap()
        .build()
        .unwrap();
    let file = litchi_ops::open_bytes_with(
        bytes_with_document(&xml),
        &OpenOptions::new().ooxml_limits(limits),
    )
    .unwrap();
    let text = "X".repeat(50);
    for formatted in [false, true] {
        let node = || {
            let node =
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), text.as_str());
            if formatted {
                node.prop(litchi_ops::Key::wire("bold"), true)
            } else {
                node
            }
        };
        let err = file
            .edit(|tx| {
                tx.add("/body", node())?;
                let error = tx.add("/body", node()).unwrap_err();
                assert_eq!((error.code(), error.item()), (Code::LimitExceeded, Some(1)));
                Ok(())
            })
            .unwrap_err();
        assert_eq!((err.code(), err.item()), (Code::LimitExceeded, Some(1)));
        let mut add = litchi_ops::BatchItem::new("add");
        add.parent = Some("/body".into());
        add.kind = Some("paragraph".into());
        let mut props = Props::from_wire([("text", text.as_str())]);
        if formatted {
            props = props.with(litchi_ops::Key::wire("bold"), true);
        }
        add.props = Some(props);
        let err = file
            .batch(&[add.clone(), add], litchi_ops::BatchMode::Atomic)
            .unwrap_err();
        assert_eq!((err.code(), err.item()), (Code::LimitExceeded, Some(1)));
    }
}

#[test]
fn appends_refuse_the_first_paragraph_over_the_xml_text_limit() {
    // Keep every token within its own limit while the combined text approaches
    // the publication audit's aggregate character-data limit.
    let count = 1024;
    let remaining = 75;
    let mut body = String::new();
    let text = "x".repeat(16 * 1024);
    for i in 0..count {
        let len = if i == 0 {
            text.len() - remaining
        } else {
            text.len()
        };
        body.push_str("<w:p><w:r><w:t>");
        body.push_str(&text[..len]);
        body.push_str("</w:t></w:r></w:p>");
    }
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}<w:sectPr/></w:body></w:document>"#
    );
    let file = litchi_ops::open_bytes(bytes_with_document(&xml)).unwrap();
    let primed = file.add("/body", NewNode::wire("p")).unwrap().file;
    let text = "X".repeat(50);
    let node = || NewNode::wire("p").prop(litchi_ops::Key::wire("text"), text.as_str());
    let mut add = litchi_ops::BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("p".into());
    add.props = Some(Props::from_wire([("text", text.as_str())]));
    for (source, path) in [(file, "/body/p[1025]"), (primed, "/body/p[1026]")] {
        let err = source
            .edit(|tx| {
                assert_eq!(tx.add("/body", node())?.to_string(), path);
                let error = tx.add("/body", node()).unwrap_err();
                assert_eq!((error.code(), error.item()), (Code::LimitExceeded, Some(1)));
                Ok(())
            })
            .unwrap_err();
        assert_eq!((err.code(), err.item()), (Code::LimitExceeded, Some(1)));
        let err = source
            .batch(&[add.clone(), add.clone()], litchi_ops::BatchMode::Atomic)
            .unwrap_err();
        assert_eq!((err.code(), err.item()), (Code::LimitExceeded, Some(1)));
    }
}

#[test]
fn exhausted_operations_precede_malformed_add_and_move_paths() {
    let limits = SemanticLimits::builder()
        .max_operations(1)
        .unwrap()
        .build()
        .unwrap();
    for moving in [false, true] {
        let err = open(false)
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(limits),
                |tx| {
                    tx.add("/body", NewNode::wire("p"))?;
                    if moving {
                        tx.move_to("/body/p[", Placement::End)?;
                    } else {
                        tx.add("/body/p[", NewNode::wire("p"))?;
                    }
                    Ok(())
                },
            )
            .unwrap_err();
        assert_eq!((err.code(), err.item()), (Code::LimitExceeded, Some(1)));
    }
}

#[test]
fn separate_appends_branch_and_reopen_with_the_same_bytes_as_atomic_edits() {
    let file = open(false);
    let node = |t| NewNode::wire("p").prop(litchi_ops::Key::wire("text"), t);
    let first = file.add("/body", node("shared")).unwrap().file;
    let mut left = first.clone();
    let right = first.add("/body", node("right")).unwrap().file;
    for _ in 0..12 {
        left = left.add("/body", node("left & <")).unwrap().file;
    }
    let reference = first
        .edit(|tx| {
            for _ in 0..12 {
                tx.add("/body", node("left & <"))?;
            }
            Ok(())
        })
        .unwrap()
        .into_file();
    assert_eq!(left.to_bytes().unwrap(), reference.to_bytes().unwrap());
    let reopened = litchi_ops::open_bytes(left.to_bytes().unwrap()).unwrap();
    for f in [&left, &reopened] {
        assert_eq!(
            f.get("/body/p[15]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("left & <")
        );
    }
    assert_eq!(
        right
            .get("/body/p[4]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("right")
    );
    assert!(first.find("/body/p[4]").unwrap().is_none());
}

#[test]
fn deferred_protection_error_precedes_argument_conversion_failures() {
    use litchi_ops::{BatchItem, BatchMode};
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = litchi_ops::open_bytes_with(
            document_package(XML, true),
            &OpenOptions::new().source_mode(mode),
        )
        .unwrap();
        let mut set = BatchItem::new("set");
        set.path = Some("/body/p[1]".into());
        set.props = Some(Props::from_wire([("align", "right")]));
        let mut add = BatchItem::new("add");
        add.parent = Some("/body".into());
        let mut valid_add = add.clone();
        valid_add.kind = Some("p".into());
        for command in [add, valid_add] {
            let error = file
                .batch(&[set.clone(), command], BatchMode::Atomic)
                .unwrap_err();
            assert_eq!(
                (error.code(), error.item()),
                (Code::DocumentProtected, Some(0))
            );
        }
        for command in ["add", "move", "placement"] {
            let error = file
                .edit(|tx| {
                    tx.set("/body/p[1]", Props::from_wire([("align", "right")]))?;
                    match command {
                        "add" => {
                            tx.add("/body/p[", NewNode::wire("p"))?;
                        },
                        "move" => tx.move_to("/body/p[", Placement::End)?,
                        _ => tx.move_to(
                            "/body/p[1]",
                            Placement::Before(litchi_ops::path::PathArg::parse(
                                "/body/p[@text!=other]",
                            )?),
                        )?,
                    }
                    Ok(())
                })
                .unwrap_err();
            assert_eq!(
                (error.code(), error.item()),
                (Code::DocumentProtected, Some(0))
            );
        }
    }
}

#[test]
fn absent_theme_is_omitted_and_cannot_be_set() {
    let file = litchi_ops::open_bytes(bytes()).unwrap();
    assert!(
        !file
            .get("/")
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|p| p.key().starts_with("theme."))
    );
    let error = file
        .set("/", Props::from_wire([("theme.color.accent1", "123456")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::PathNotFound);
}

#[test]
fn unknown_theme_key_keeps_metadata_warning_policy_without_a_theme() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = litchi_ops::open_bytes(bytes()).unwrap();
    let props = Props::from_wire([("title", "Hello"), ("theme.bogus", "1")]);
    let error = file.set("/", props.clone()).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("theme.bogus"));

    let mut item = litchi_ops::BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(props);
    let commit = file
        .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    let warnings = &commit.value().warnings;
    assert_eq!(warnings.len(), 1);
    assert_eq!(warnings[0].property_wire(), Some("theme.bogus"));
    assert_eq!(
        commit.file().metadata().unwrap().unwrap().title.as_deref(),
        Some("Hello")
    );
}
