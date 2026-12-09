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

fn record_loss(record: &Record, recorder: &mut Recorder<'_>) -> Result<()> {
    use Category as C;
    use Reason as R;
    let location = Location::BiffRecords {
        offset: record.offset,
        record_type: record.record_type,
        count: record.count,
        description: record.description,
    };
    let (category, reason) = match record.change {
        Change::FormulaText | Change::FormulaName | Change::FormulaExternal => {
            (C::Formulas, R::CachedValueOnly)
        },
        Change::SharedFormula => (C::Formulas, R::Approximated),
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
    match kind {
        Some(0x0016 | 0x0017 | 0x0023 | 0x0223 | 0x0059 | 0x005A) => Category::ExternalLinks,
        Some(0x00B0..=0x00B6 | 0x00C5..=0x00CE | 0x00D5) => Category::Pivots,
        Some(0x0012 | 0x0013 | 0x0019 | 0x005b | 0x0063 | 0x0086 | 0x00DD) => Category::Protection,
        Some(0x0018 | 0x0218) => Category::DefinedNames,
        Some(0x000C..=0x0011 | 0x005E | 0x005F) => Category::Calculation,
        Some(0x005C) => Category::Metadata,
        _ => Category::Other,
    }
}
