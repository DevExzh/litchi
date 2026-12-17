//! Emit the public results of a generated batch for edit_differential.py.
//! Run the same driver against both revisions. The Python driver compares
//! the diagnostic stream and every saved archive separately.

use std::{env, fs, path::Path};

use litchi::{
    BatchMode, EditOptions, Error, File, ItemResult, OpenOptions, SourceMode,
    batch::{self, BatchOp},
    transaction::{Diagnostics, Patch, SemanticLimits},
};

fn failure(error: &Error) {
    println!(
        "error {error:?} {error} {:?} {:?} {:?} {:?} {:?} {:?}",
        error.item(),
        error.property_wire(),
        error.message(),
        error.suggestion(),
        error.remedy(),
        error.limit_option(),
    );
    for warning in error.warnings() {
        failure(warning);
    }
}

fn published(
    out: &Path,
    source: &File,
    file: &File,
    diagnostics: &Diagnostics,
    patch: &Patch,
) -> Result<(), Box<dyn std::error::Error>> {
    println!("commit {diagnostics:?} {patch:?} noop={}", patch.is_noop());
    let bytes = file.to_bytes()?;
    fs::write(out, &bytes)?;
    println!("metadata {:?} text {:?}", file.metadata(), file.text());
    println!("repairs {:?}", file.tolerance_report());
    match file.dump() {
        Ok(dump) => {
            println!("dump {dump:?}");
            for warning in dump.warnings() {
                failure(warning);
            }
        },
        Err(error) => {
            print!("dump ");
            failure(&error);
        },
    }
    let original = source.to_bytes()?;
    let undo = patch.inverse().apply(file)?;
    assert_eq!(undo.to_bytes()?, original);
    assert_eq!(patch.apply(&undo)?.to_bytes()?, bytes);
    assert_eq!(patch.apply(source)?.to_bytes()?, bytes);
    let reopened = litchi::open_bytes(bytes)?;
    println!("reopened {:?} {:?}", reopened.metadata(), reopened.text());
    match patch.inverse().apply(&reopened) {
        Ok(restored) => assert_eq!(restored.to_bytes()?, original),
        Err(error) => failure(&error),
    }
    Ok(())
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut args = env::args().skip(1);
    let input = fs::read(args.next().ok_or("missing document")?)?;
    let json = fs::read(args.next().ok_or("missing batch")?)?;
    let out = args.next().ok_or("missing output directory")?;
    let items = batch::from_bytes(&json, &batch::SourceLimits::default())?;
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(args.next().ok_or("missing snapshot limit")?.parse()?)?
        .max_operations(args.next().ok_or("missing operation limit")?.parse()?)?
        .max_staged_bytes(args.next().ok_or("missing staged limit")?.parse()?)?
        .max_expanded_targets(
            args.next()
                .ok_or("missing expanded target limit")?
                .parse()?,
        )?
        .build()?;
    let options = EditOptions::new().semantic_limits(limits);
    for owner in [SourceMode::Auto, SourceMode::Eager] {
        let open =
            || litchi::open_bytes_with(input.clone(), &OpenOptions::new().source_mode(owner));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let source = open()?;
            let name = format!("{owner:?}-{mode:?}");
            println!("{name}");
            match source.batch_with_options(&items, mode, options) {
                Ok(commit) => {
                    for (i, result) in commit.value().iter().enumerate() {
                        print!("{i} ");
                        match result {
                            ItemResult::Applied(item) => {
                                println!(
                                    "{item:?} {:?}",
                                    item.path.as_ref().map(|p| p.to_string())
                                );
                                for warning in &item.warnings {
                                    failure(warning);
                                }
                            },
                            ItemResult::Failed(error) => failure(error),
                            other => panic!("unhandled outcome {other:?}"),
                        }
                    }
                    published(
                        &Path::new(&out).join(name),
                        &source,
                        commit.file(),
                        commit.diagnostics(),
                        commit.patch(),
                    )?;
                },
                Err(error) => failure(&error),
            }
            assert_eq!(source.to_bytes()?, input);
        }
        let source = open()?;
        println!("{owner:?}-edit");
        let result = source.edit_with_options(options, |edit| {
            for (i, item) in items.iter().enumerate() {
                let path = edit.apply(BatchOp::try_from(item)?)?;
                println!("operation {i} {:?}", path.map(|p| p.to_string()));
            }
            Ok::<(), Error>(())
        });
        match result {
            Ok(commit) => published(
                &Path::new(&out).join(format!("{owner:?}-edit")),
                &source,
                commit.file(),
                commit.diagnostics(),
                commit.patch(),
            )?,
            Err(error) => failure(&error),
        }
        assert_eq!(source.to_bytes()?, input);
    }
    Ok(())
}
