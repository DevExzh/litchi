//! Recovery advice for a history limit encountered after a batch read.
use super::{Error, Source};
use crate::transaction;

impl Error {
    #[cold]
    pub(crate) fn after_batch_read(mut self) -> Self {
        match self.leaf() {
            Source::Transaction(transaction::Error::Limit {
                kind: transaction::LimitKind::SnapshotBytes,
                ..
            }) => {},
            #[cfg(feature = "docx")]
            Source::DocxTransaction(litchi_docx::document::Error::Limit {
                kind: litchi_docx::document::LimitKind::ProjectedXmlBytes,
                ..
            }) => {},
            #[cfg(feature = "xlsx")]
            Source::Xlsx(litchi_xlsx::Error::Limit {
                kind:
                    litchi_xlsx::LimitKind::Workbook(
                        litchi_xlsx::workbook::edit::LimitKind::SnapshotBytes,
                    ),
                ..
            }) => {},
            #[cfg(feature = "xlsb")]
            Source::Xlsb(litchi_xlsb::package::PackageError::Limit {
                kind:
                    litchi_xlsb::package::LimitKind::CellValues(
                        litchi_xlsb::cell_values::LimitKind::PatchBytes
                        | litchi_xlsb::cell_values::LimitKind::HistoryBytes,
                    ),
                ..
            }) => {},
            _ => return self,
        }
        if self.message() == self.code().summary() {
            self.0.message = "the edit exceeds the remaining batch history budget".into();
        }
        self.with_suggestion(
            "reduce edit history by using fewer reads or split the edits into separate batches",
        )
    }
}
