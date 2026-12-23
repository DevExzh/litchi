//! A source-backed dump must not check the file again for each paragraph.
use std::sync::Arc;
use std::sync::atomic::{AtomicUsize, Ordering};

use litchi_core::{OwnedSource, ReadAt, SourceVersion};

use crate::format::pptx::Pptx;
use crate::{File, Key, OpenOptions, props};

struct CountingSource {
    inner: OwnedSource,
    checks: AtomicUsize,
}

impl ReadAt for CountingSource {
    fn len(&self) -> std::io::Result<u64> {
        self.inner.len()
    }

    fn version(&self) -> std::io::Result<SourceVersion> {
        self.checks.fetch_add(1, Ordering::Relaxed);
        self.inner.version()
    }

    fn read_at(&self, offset: u64, output: &mut [u8]) -> std::io::Result<usize> {
        self.inner.read_at(offset, output)
    }
}

fn dump_checks(count: usize) -> usize {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder
        .presentation()
        .unwrap()
        .add_slide()
        .unwrap()
        .add_text_box("plain", 0, 0, 100_000, 100_000);
    let deck = crate::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let text = vec!["plain"; count].join("\n");
    let deck = deck
        .set("/slide[1]/shape[1]", props! {Key::wire("text") => text})
        .unwrap();
    let source = Arc::new(CountingSource {
        inner: OwnedSource::new(deck.to_bytes().unwrap()),
        checks: AtomicUsize::new(0),
    });
    let owner = litchi_pptx::SourceBackedPresentation::from_read_at(source.clone()).unwrap();
    let file = File::Pptx(Pptx::from_source(owner, &OpenOptions::new()));
    file.get(format!("/slide[1]/shape[1]/paragraph[{count}]").as_str())
        .unwrap();
    source.checks.store(0, Ordering::Relaxed);
    file.dump().unwrap();
    source.checks.load(Ordering::Relaxed)
}

#[test]
fn plain_paragraphs_do_not_add_source_checks() {
    let one = dump_checks(1);
    assert!(one > 0);
    assert_eq!(dump_checks(200), one);
}
