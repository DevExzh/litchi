//! Publish the edited Workbook through the admitted compound file.

use super::{Arc, Inner, ObjectPackage, OpenOptions, Result, Targets};

// The snapshot already owns the original file and Workbook bytes. Retain
// their shared capture for formula edits when the rest of the file (including
// sector overhead) is small. This bounds extra stream data even for workbooks
// containing large embedded objects.
pub(super) fn retain(
    package: Option<ObjectPackage>,
    has_results: bool,
    file: usize,
    workbook: usize,
) -> Option<ObjectPackage> {
    package.filter(|_| has_results && file.saturating_sub(workbook) <= file / 32)
}

impl Inner {
    pub(super) fn publish(&self, workbook: Arc<[u8]>) -> Result<ObjectPackage> {
        // Both routes retain the source object and physical CFB limits.
        let mut editor = match &self.capture {
            Some(package) => package.edit()?,
            None => ObjectPackage::open_with_options(
                self.bytes.to_vec(),
                OpenOptions::new()
                    .targets(Targets::default())
                    .limits(self.limits)
                    .cfb_limits(self.cfb_limits),
            )?
            .edit()?,
        };
        editor.put_stream_shared(&self.workbook_path, workbook)?;
        Ok(editor.commit()?.into_package())
    }
}

#[test]
fn editing_shared_workbook_bytes_matches_a_fresh_capture() {
    use super::{FormulaCache, Reference, Value};

    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_number(sheet, 0, 0, 1.).unwrap();
    builder.write_formula(sheet, 0, 1, "A1&1").unwrap();
    for row in 1..3000 {
        builder.write_number(sheet, row, 0, f64::from(row)).unwrap();
    }
    let book = builder.build().unwrap();
    assert!(book.cell_values().unwrap().inner.capture.is_none());
    let mut edit = book.edit().unwrap();
    edit.set_value(
        0,
        Reference::new(0, 1).unwrap(),
        Value::FormulaCache(FormulaCache::String("11".into())),
    )
    .unwrap();
    let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
    let mut source = super::Snapshot::from_bytes(bytes, super::Limits::default()).unwrap();
    let publish = |source: &super::Snapshot| {
        let mut edit = source.edit();
        edit.set_number("Data".into(), Reference::new(0, 0).unwrap(), 2.)
            .unwrap();
        edit.commit().unwrap().snapshot
    };
    let shared = publish(&source);
    let package = Arc::get_mut(&mut source.inner)
        .unwrap()
        .capture
        .take()
        .unwrap();
    let fresh = publish(&source);
    assert_eq!(shared.bytes(), fresh.bytes());

    let mut embedded = package.edit().unwrap();
    embedded
        .add_stream(vec!["Opaque".into()], vec![42; 1 << 18])
        .unwrap();
    let embedded = super::Snapshot::open_package(
        embedded.commit().unwrap().into_package(),
        None,
        crate::ExternalLinkLimits::new(),
    )
    .unwrap();
    assert!(embedded.inner.capture.is_none());
}
