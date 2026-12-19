//! Pages text storages and Numbers worksheets for the Python read classes.
//! Table cells and presentation text use the unified family views.

use litchi::{Code, File, FileFormat};

use crate::errors::Failure;

/// The `File` of an iWork variant was expected but another one arrived.
fn not_iwork(format: FileFormat) -> Failure {
    Failure::new(
        Code::InternalError,
        format!("expected a {format:?} file from the unified open"),
    )
}

/// The Pages package an opened `File::Pages` retains.
pub(crate) fn pages(file: &File) -> Result<&litchi::pages::Package, Failure> {
    match file {
        File::Pages(handle) => handle.pages(),
        _ => None,
    }
    .ok_or_else(|| not_iwork(FileFormat::Pages))
}

/// The Numbers package an opened `File::Numbers` retains.
pub(crate) fn numbers(file: &File) -> Result<&litchi::numbers::Package, Failure> {
    match file {
        File::Numbers(handle) => handle.numbers(),
        _ => None,
    }
    .ok_or_else(|| not_iwork(FileFormat::Numbers))
}

/// The paragraph-like text values of a Pages document, in section order:
/// each section's heading, paragraphs and non-empty text storages. This is
/// the projection the facade's `Document::paragraphs` made, one value per
/// text block (a block can hold `\n`).
pub(crate) fn pages_paragraphs(package: &litchi::pages::Package) -> Vec<String> {
    package
        .sections()
        .iter()
        .flat_map(|section| {
            section
                .heading()
                .into_iter()
                .chain(section.paragraphs().iter().map(String::as_str))
                .chain(
                    section
                        .text_storages()
                        .iter()
                        .filter(|storage| !storage.is_empty())
                        .map(|storage| storage.text()),
                )
        })
        .map(str::to_owned)
        .collect()
}

#[cfg(test)]
mod tests {
    #[test]
    fn pages_table_failures_preserve_the_reader_category() {
        use litchi::{Code, pages::PackageError};
        for (error, code) in [
            (
                PackageError::PayloadLimit {
                    observed: 376,
                    limit: 375,
                },
                Code::LimitExceeded,
            ),
            (PackageError::Allocation { amount: 1 }, Code::InternalError),
            (
                PackageError::InvalidFormat("bad attachment".into()),
                Code::CorruptFile,
            ),
        ] {
            assert_eq!(super::Failure::read(&error.into()).code(), code);
        }
    }
}
