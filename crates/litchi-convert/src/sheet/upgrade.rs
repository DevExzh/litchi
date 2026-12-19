//! Fidelity findings from the BIFF4/5 reader and the BIFF8 writer.

use crate::convert::write_limited;
use crate::report::Recorder;
use crate::{Category, Converted, Error, FileFormat, Location, Options, Reason, Result};
use litchi_xls::upgrade::{Change, Record, Upgraded};

pub(crate) fn finish(upgraded: Upgraded, options: &Options) -> Result<Converted<Vec<u8>>> {
    let mut recorder = Recorder::new(options);
    let report = upgraded.report;
    for (category, count) in [
        (Category::Text, report.text_cells),
        (Category::Formulas, report.formulas),
        (Category::CellStyles, report.cell_formats as u64),
        (Category::NumberFormats, report.number_formats as u64),
        (Category::Fonts, report.fonts as u64),
        (Category::Protection, report.protected_objects),
    ] {
        recorder.converted(category, count);
    }
    for record in report.records {
        record_loss(&record, &mut recorder)?;
    }
    for name in report.omitted_entries {
        let category = match name.to_ascii_uppercase().as_str() {
            "_VBA_PROJECT" | "_VBA_PROJECT_CUR" | "VBA" | "PROJECT" | "PROJECTWM" => {
                Category::Macros
            },
            "_XMLSIGNATURES" | "_SIGNATURES" | "DIGITALSIGNATURE" | "\u{5}DIGITALSIGNATURE" => {
                Category::DigitalSignatures
            },
            "CTLS" => Category::Controls,
            "\u{1}COMPOBJ" | "\u{1}OLE" => Category::Metadata,
            name if name == "OBJECTPOOL"
                || name.starts_with("MBD")
                || name.starts_with("OBJECT") =>
            {
                Category::EmbeddedObjects
            },
            _ => Category::Other,
        };
        recorder.dropped(
            category,
            Location::Document,
            Reason::OmittedCompoundEntry { name },
        )?;
    }
    for sheet in report.inactive_protection {
        recorder.dropped(
            Category::Protection,
            Location::Sheet { sheet },
            Reason::NotYetSupported,
        )?;
    }
    for location in report.normalized_notes {
        if let litchi_xls::writer::book::Location::Cell { sheet, row, column } = location {
            recorder.degraded(
                Category::Comments,
                Location::Cell { sheet, row, column },
                Reason::CommentAuthorNormalized,
            )?;
        }
    }
    for finding in report.writer_findings {
        super::xls::write::map_finding(finding, &mut recorder)?;
    }
    let bytes = write_limited(
        options,
        |sink| upgraded.package.write_to(sink),
        |e| Error::write(FileFormat::Xls, e),
    )?;
    Ok(recorder.finish(bytes))
}

pub(super) fn record_loss(record: &Record, recorder: &mut Recorder<'_>) -> Result<()> {
    use Category as C;
    use Reason as R;
    let location = Location::BiffRecords {
        offset: record.offset,
        record_type: record.record_type,
        count: record.count,
        description: record.description,
    };
    let (category, reason) = match record.change {
        Change::FormulaText
        | Change::FormulaName
        | Change::FormulaExternal
        | Change::SharedFormula => (C::Formulas, R::CachedValueOnly),
        Change::MacroFormula => {
            recorder.dropped(C::Macros, location, R::NotYetSupported)?;
            (C::Formulas, R::CachedValueOnly)
        },
        Change::TextDecoding | Change::CodePage => (C::Text, R::Approximated),
        Change::MissingStringResult | Change::NonFiniteNumber | Change::SubnormalOrNegativeZero => {
            (C::Cells, R::Approximated)
        },
        Change::FontFamily | Change::FontName | Change::FontReference => {
            (C::Fonts, R::FontSubstituted)
        },
        Change::NumberFormatReference | Change::FormatIdentifier => {
            (C::NumberFormats, R::Approximated)
        },
        Change::XfReference | Change::UsedAttributeFlags => (C::CellStyles, R::Approximated),
        Change::SheetName | Change::NoVisibleSheet | Change::HiddenTab | Change::ViewFlags => {
            (C::SheetViews, R::Approximated)
        },
        // Both the observed value and its meaning survive translation.
        Change::PaperSize | Change::ActiveCell => return Ok(()),
        Change::WindowSettings => (C::SheetViews, R::Approximated),
        Change::ChartSheet | Change::MacroSheet => {
            let category = if record.change == Change::ChartSheet {
                C::Charts
            } else {
                C::Macros
            };
            recorder.dropped(category, location, R::NotYetSupported)?;
            (C::SheetKinds, R::Approximated)
        },
        dropped => {
            let category = match dropped {
                Change::DefinedNames => C::DefinedNames,
                Change::EmbeddedChart => C::Charts,
                Change::DrawingObjects => C::Shapes,
                Change::Picture => C::Images,
                Change::Control => C::Controls,
                Change::OleObject => C::EmbeddedObjects,
                Change::ObjectMacro => C::Macros,
                Change::VbaProject => C::Macros,
                Change::RichTextRuns => C::CharacterFormatting,
                Change::SheetContent | Change::UnlistedSubstream => match record.observed {
                    1 | 6 | 0x40 => C::Macros,
                    2 | 0x20 => C::Charts,
                    _ => C::SheetKinds,
                },
                Change::SheetPosition => C::SheetKinds,
                Change::DuplicateCell => C::Cells,
                Change::CellSelection => C::SheetViews,
                Change::PageSetupFields => C::PrintSettings,
                Change::OtherRecord | Change::MalformedRecord => {
                    record_category(record.record_type)
                },
                _ => C::Other,
            };
            let reason = if dropped == Change::MalformedRecord {
                R::UnreadableSource
            } else {
                R::NotYetSupported
            };
            return recorder.dropped(category, location, reason);
        },
    };
    recorder.degraded(category, location, reason)
}

fn record_category(kind: Option<u16>) -> Category {
    use litchi_xls::autofilter::{
        AUTOFILTER_TYPE, AUTOFILTERINFO_TYPE, FILTERMODE_TYPE, SORT_TYPE,
    };

    match kind {
        // Page breaks, margins, headings, gridlines, PRINTSIZE, PLS, centering, LPR and SETUP.
        Some(
            0x001A | 0x001B | 0x0026..=0x002B | 0x0033 | 0x004D | 0x0082..=0x0084 | 0x0098 | 0x00A1,
        ) => Category::PrintSettings,
        Some(0x0014 | 0x0015 | 0x0866) => Category::HeadersFooters, // HEADER, FOOTER, HFPicture
        Some(AUTOFILTERINFO_TYPE | AUTOFILTER_TYPE | FILTERMODE_TYPE | SORT_TYPE) => {
            Category::AutoFilters
        },
        // DIMENSIONS, default/individual column widths, GUTS, GCW and row properties.
        Some(0x0000 | 0x0200 | 0x0055 | 0x007D | 0x0080 | 0x0099 | 0x00AB | 0x0208 | 0x0225) => {
            Category::Dimensions
        },
        // Selection, window, pane, HIDEOBJ, SYNC and zoom.
        Some(0x001D | 0x003D | 0x023E | 0x0041 | 0x008D | 0x0097 | 0x00A0) => Category::SheetViews,
        // Backup, country, function groups, template, TOOLBARVER, toolbar and menu customizations, BOOKBOOL.
        Some(
            0x0040 | 0x0058 | 0x0060 | 0x008C | 0x009A | 0x009C | 0x00A4 | 0x00BF | 0x00C0 | 0x00C2
            | 0x00C3 | 0x00DA,
        ) => Category::Settings,
        // External references, cached link values and refresh-on-open.
        Some(0x0016 | 0x0017 | 0x0023 | 0x0223 | 0x0059 | 0x005A | 0x01B7) => {
            Category::ExternalLinks
        },
        Some(0x00B0..=0x00B6 | 0x00C5..=0x00CF | 0x00D5 | 0x00E3) => Category::Pivots,
        Some(0x0012 | 0x0013 | 0x0019 | 0x005b | 0x0063 | 0x0086 | 0x00DD) => Category::Protection,
        Some(0x0018 | 0x0218) => Category::DefinedNames,
        // Calculation flags, DCON consolidation ranges and what-if scenarios.
        Some(0x000C..=0x0011 | 0x0050..=0x0052 | 0x005E | 0x005F | 0x00AE | 0x00AF) => {
            Category::Calculation
        },
        Some(0x005C | 0x0094) => Category::Metadata, // WRITEACCESS and Lotus conversion metadata
        Some(0x0095) => Category::Charts,            // LHNGRAPH (Lotus named graph)
        Some(0x00D3) => Category::Macros,            // OBPROJ
        Some(0x00EA) => Category::TrackedChanges,    // TABIDCONF (conflict history tab)
        Some(0x0293 | 0x0892) => Category::CellStyles, // STYLE and STYLEEXT
        _ => Category::Other,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Two FORMULA cells in column B share the definition following B1.
    fn shared_workbook(tokens: &[u8]) -> Vec<u8> {
        fn append(stream: &mut Vec<u8>, kind: u16, payload: &[u8]) {
            stream.extend(kind.to_le_bytes());
            stream.extend(u16::try_from(payload.len()).unwrap().to_le_bytes());
            stream.extend(payload);
        }
        let mut stream = Vec::new();
        append(&mut stream, 0x0809, &[0, 5, 5, 0, 0, 0, 0, 0]);
        let sheet_offset = stream.len() + 4;
        append(&mut stream, 0x0085, &[0, 0, 0, 0, 0, 0, 1, b'S']);
        append(&mut stream, 0x000A, &[]);
        let start = u32::try_from(stream.len()).unwrap();
        stream[sheet_offset..sheet_offset + 4].copy_from_slice(&start.to_le_bytes());
        append(&mut stream, 0x0809, &[0, 5, 0x10, 0, 0, 0, 0, 0]);
        for row in 0u16..2 {
            let mut formula = row.to_le_bytes().to_vec();
            formula.extend([1, 0, 0, 0]);
            formula.extend(42_f64.to_le_bytes());
            formula.extend([8, 0, 0, 0, 0, 0, 5, 0, 1, 0, 0, 1, 0]);
            append(&mut stream, 0x0006, &formula);
            if row == 0 {
                let mut definition = vec![0, 0, 1, 0, 1, 1, 0, 2];
                definition.extend(u16::try_from(tokens.len()).unwrap().to_le_bytes());
                definition.extend(tokens);
                append(&mut stream, 0x04BC, &definition);
            }
        }
        append(&mut stream, 0x000A, &[]);
        let mut ole = litchi_cfb::writer::OleWriter::new();
        ole.create_stream_owned(&["Book"], stream).unwrap();
        let mut bytes = std::io::Cursor::new(Vec::new());
        ole.write_to(&mut bytes).unwrap();
        bytes.into_inner()
    }

    #[test]
    fn expanded_shared_formulas_pass_fail_on_loss_when_all_members_translate() {
        let options = Options::new()
            .upgrade_biff8(true)
            .on_loss(crate::OnLoss::Fail);
        let input = shared_workbook(&[0x1e, 42, 0]);
        let converted = crate::convert(&input, FileFormat::Xls, &options).unwrap();
        assert!(converted.report.is_lossless());
        assert_eq!(converted.report.converted(Category::Formulas), 2);
        let book = litchi_xls::Package::from_bytes(&converted.output).unwrap();
        let sheet = book.reader_ref().unwrap().xls_worksheet(0).unwrap();
        for row in 0..2 {
            assert_eq!(sheet.get_cell(row, 1).unwrap().formula(), Some("=42"));
        }

        let input = shared_workbook(&[0x23, 1, 0]); // A legacy defined-name operand.
        assert!(matches!(
            crate::convert(&input, FileFormat::Xls, &options),
            Err(Error::LossRefused { .. })
        ));
        let converted = crate::convert(
            &input,
            FileFormat::Xls,
            &options.on_loss(crate::OnLoss::Degrade),
        )
        .unwrap();
        let failures: Vec<_> = converted.report.findings_in(Category::Formulas).collect();
        assert_eq!(failures.len(), 2);
        assert!(failures.iter().all(|f| f.reason == Reason::CachedValueOnly));
        assert!(failures.iter().any(|f| matches!(
            f.location,
            Location::BiffRecords {
                record_type: Some(0x04BC),
                count: 1,
                ..
            }
        )));
        assert!(
            failures
                .iter()
                .any(|f| matches!(f.location, Location::BiffRecords { count: 2, .. }))
        );
    }

    #[test]
    fn legacy_record_findings_identify_the_affected_feature() {
        for (kind, category) in [
            (0x004D, Category::PrintSettings),
            (0x0082, Category::PrintSettings),
            (0x0098, Category::PrintSettings),
            (0x0090, Category::AutoFilters),
            (0x009D, Category::AutoFilters),
            (0x009E, Category::AutoFilters),
            (0x0080, Category::Dimensions),
            (0x00AB, Category::Dimensions),
            (0x008D, Category::SheetViews),
            (0x008C, Category::Settings),
            (0x00A4, Category::Settings),
            (0x00EA, Category::TrackedChanges),
            (0x0094, Category::Metadata),
            (0x0095, Category::Charts),
            (0x00D3, Category::Macros),
            (0x00E3, Category::Pivots),
            (0x0293, Category::CellStyles),
            (0xFFFF, Category::Other),
        ] {
            assert_eq!(
                record_category(Some(kind)),
                category,
                "BIFF record {kind:#06x}"
            );
        }
        assert_eq!(record_category(None), Category::Other);
    }
}
