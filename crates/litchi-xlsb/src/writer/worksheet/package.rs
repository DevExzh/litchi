//! XLSB worksheet package/stream assembly.

use crate::conditional_formatting::{self, Formatting, RecordKind as FormatKind};
use crate::package::data_validation::RecordKind;
use crate::package::error::{Error, Result};
use crate::part_edit::Rank;
use crate::raw::{Encoder, kind};
use std::io::Write;

use super::model::Worksheet;

// Check the streaming order against the same ranks used for insertions,
// without buffering or sorting worksheet records at run time.
macro_rules! worksheet_blocks {
    ($($rank:ident => $write:expr),+ $(,)?) => {
        const {
            let ranks = [$(Rank::$rank as usize),+];
            let mut i = 1;
            while i < ranks.len() {
                assert!(ranks[i - 1] < ranks[i], "worksheet blocks out of order");
                i += 1;
            }
        }
        $($write;)+
    };
}

impl Worksheet {
    /// Validate and fully encode the optional sparkline block without
    /// publishing any worksheet or relationship state.
    pub(crate) fn stage_sparkline_block(&self) -> Result<Option<Vec<u8>>> {
        self.sparkline_groups
            .as_ref()
            .map(|groups| {
                crate::sparkline::encode_block(groups, self.sparkline_limits)
                    .map_err(|_error| Error::InvalidFormula("unable to encode sparkline groups"))
            })
            .transpose()
    }

    /// Write worksheet to binary format
    ///
    /// Following Excel's required structure
    #[cfg(test)]
    pub(crate) fn write<W: Write>(
        &self,
        writer: &mut Encoder<W>,
        shared_strings: &mut crate::writer::SharedStringsWriter,
    ) -> Result<()> {
        let sparkline_block = self.stage_sparkline_block()?;
        self.write_with_sparkline_block(writer, shared_strings, sparkline_block.as_deref(), None)
    }

    /// Serialize with a block staged during workbook-wide validation.
    pub(crate) fn write_with_sparkline_block<W: Write>(
        &self,
        writer: &mut Encoder<W>,
        shared_strings: &mut crate::writer::SharedStringsWriter,
        sparkline_block: Option<&[u8]>,
        stream: Option<super::CellStream<'_>>,
    ) -> Result<()> {
        // Write BrtBeginSheet
        writer.write_record(kind::BEGIN_SHEET, &[])?;

        // Write worksheet properties and basic formatting information.
        self.write_ws_properties(writer)?;

        // Write worksheet dimensions
        if let Some(stream) = &stream {
            if !self.cells.is_empty() || !self.formula_groups.is_empty() {
                return Err(Error::InvalidFormat(
                    "a streamed worksheet already has draft cells",
                ));
            }
            let mut data = [0; 16];
            data[4..8].copy_from_slice(&self.max_row.max(stream.last_row).to_le_bytes());
            data[12..].copy_from_slice(&self.max_col.max(stream.last_column).to_le_bytes());
            writer.write_record(kind::WS_DIM, &data)?;
        } else {
            self.write_dimensions(writer)?;
        }

        // Write worksheet views (minimal SheetJS-style layout)
        self.write_ws_views(writer)?;

        // Write sheet formatting properties (BrtSheetFormatPr)
        self.write_sheet_format_pr(writer)?;

        // Column information (BrtBeginColInfos / BrtColInfo / BrtEndColInfos)
        self.write_col_infos(writer)?;

        // Write sheet data
        writer.write_record(kind::BEGIN_SHEET_DATA, &[])?;
        if let Some(stream) = stream {
            self.write_stream(writer, shared_strings, stream)?;
        } else {
            self.write_cells(writer, shared_strings)?;
        }
        writer.write_record(kind::END_SHEET_DATA, &[])?;

        worksheet_blocks! {
            SheetProtection => self.write_sheet_protection(writer)?,
            AutoFilter => self.write_auto_filter(writer)?,
            MergeCells => if !self.merged_cells.is_empty() {
                self.write_merged_cells(writer)?;
            },
            ConditionalFormatting => self.write_formats(writer, FormatKind::Classic)?,
            DataValidations => self.write_classic_validations(writer)?,
            Hyperlink => if !self.hyperlinks.is_empty() {
                self.write_hyperlinks(writer)?;
            },
            PageSetup => self.write_page_setup(writer)?,
            HeaderFooter => if let Some(sections) = &self.header_footer {
                writer.write_encoded_records(&sections.encode(writer.limits())?)?;
            },
            Drawing => if self.has_drawing_objects() {
                let rel_id = self.drawing_rel_id.as_deref().ok_or(Error::InvalidFormula(
                    "worksheet drawing objects lack a Drawings relationship ID",
                ))?;
                write_relationship(writer, kind::DRAWING, rel_id)?;
            },
            LegacyDrawing => if let Some(rel_id) = &self.legacy_drawing_rel_id {
                write_relationship(writer, kind::LEGACY_DRAWING, rel_id)?;
            },
            ListParts => if !self.tables.is_empty() {
                if self.table_rel_ids.len() != self.tables.len() {
                    return Err(Error::InvalidFormula(
                        "worksheet tables lack relationship IDs from the workbook writer",
                    ));
                }
                crate::package::table::write::write_list_parts(writer, &self.table_rel_ids)?;
            },
            FutureRecords => self.write_extensions(writer, sparkline_block)?,
        }
        writer.write_record(kind::END_SHEET, &[])?;
        Ok(())
    }

    fn write_classic_validations<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        if !self.validation_payloads.is_empty() && writer.limits() == crate::raw::Limits::DEFAULT {
            crate::writer::data_validation::write_prepared(
                writer,
                &self.validation_payloads,
                self.data_validation_settings,
            )?;
        } else if !self.data_validations.is_empty() {
            crate::writer::data_validation::write_data_validations(
                writer,
                &self.data_validations,
                RecordKind::Classic,
                self.data_validation_settings,
            )?;
        }

        Ok(())
    }

    fn write_formats<W: Write>(&self, writer: &mut Encoder<W>, group: FormatKind) -> Result<()> {
        use FormatKind::{Classic, Extension14};
        let formats = &self.conditional_formattings;
        if formats.is_empty() {
            return Ok(());
        }
        if group == Classic {
            Formatting::validate_collection(formats).map_err(format_error)?;
        }
        let mut entries = formats
            .iter()
            .filter(|format| format.record_kind == group)
            .peekable();
        if entries.peek().is_none() {
            return Ok(());
        }
        if group == Extension14 {
            writer.write_record(kind::FRT_BEGIN, &[2, 14, 0, 0])?;
            writer.write_record(kind::BEGIN_COND_FORMATTINGS, &[])?;
        }
        for format in entries {
            format.write_records(writer).map_err(format_error)?;
        }
        if group == Extension14 {
            writer.write_record(kind::END_COND_FORMATTINGS, &[])?;
            writer.write_record(kind::FRT_END, &[])?;
        }
        Ok(())
    }

    // FRTWORKSHEET in [MS-XLSB] 2.1.7.62.
    fn write_extensions<W: Write>(
        &self,
        writer: &mut Encoder<W>,
        sparkline_block: Option<&[u8]>,
    ) -> Result<()> {
        self.write_formats(writer, FormatKind::Extension14)?;
        if !self.data_validations.is_empty() && self.validation_payloads.is_empty() {
            crate::writer::data_validation::write_data_validations(
                writer,
                &self.data_validations,
                RecordKind::Extension14,
                self.data_validation14_settings,
            )?;
        }
        if let Some(block) = sparkline_block {
            writer.write_record(kind::FRT_BEGIN, &[2, 14, 0, 0])?;
            writer.get_mut().write_all(block)?;
            writer.write_record(kind::FRT_END, &[])?;
        }

        if !self.web_extension_bindings.is_empty() {
            writer.write_record(kind::FRT_BEGIN, &[3, 15, 0, 0])?;
            writer.write_record(kind::BEGIN_WEB_EXTENSIONS, &[])?;
            for binding in &self.web_extension_bindings {
                writer.write_record(
                    kind::WEB_EXTENSION,
                    &binding.to_payload(crate::raw::Limits::DEFAULT)?,
                )?;
            }
            writer.write_record(kind::END_WEB_EXTENSIONS, &[])?;
            writer.write_record(kind::FRT_END, &[])?;
        }

        Ok(())
    }
}

fn write_relationship<W: Write>(
    writer: &mut Encoder<W>,
    record: crate::raw::Kind,
    rel_id: &str,
) -> Result<()> {
    let mut payload = Vec::with_capacity(4 + rel_id.len() * 2);
    Encoder::new(&mut payload, crate::raw::Limits::DEFAULT).write_wide_string(rel_id)?;
    writer.write_record(record, &payload)?;
    Ok(())
}

fn format_error(error: conditional_formatting::Error) -> Error {
    match error {
        conditional_formatting::Error::UnsupportedFeature(_)
        | conditional_formatting::Error::Unrecognized { .. } => Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "build_xlsb",
            "the conditional format contains unsupported authored content",
        ),
        error @ (conditional_formatting::Error::InvalidLength { .. }
        | conditional_formatting::Error::InvalidFormula(_)
        | conditional_formatting::Error::InvalidCellReference(_)
        | conditional_formatting::Error::Encoding(_)
        | conditional_formatting::Error::Wire(_)
        | conditional_formatting::Error::Formula(_)
        | conditional_formatting::Error::Io(_)) => error.into(),
    }
}
