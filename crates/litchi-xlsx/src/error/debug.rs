//! The `Debug` output of the crate's errors.
//!
//! A derived implementation is compiled again in every crate that prints an
//! error. These two are large and are compiled once, with the same output.

use super::{Error, LimitKind};
use std::fmt;

macro_rules! debug_variants {
    (
        $name:ident,
        [$($(#[$tuple_cfg:meta])? $tuple:ident),* $(,)?],
        [$($(#[$fields_cfg:meta])? $fields:ident { $($field:ident),* }),* $(,)?],
        [$($unit:ident),* $(,)?]
    ) => {
        impl fmt::Debug for $name {
            fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
                match self {
                    $($(#[$tuple_cfg])?
                    Self::$tuple(value) => f.debug_tuple(stringify!($tuple)).field(value).finish(),)*
                    $($(#[$fields_cfg])?
                    Self::$fields { $($field),* } => f
                        .debug_struct(stringify!($fields))
                        $(.field(stringify!($field), $field))*
                        .finish(),)*
                    $(Self::$unit => f.write_str(stringify!($unit)),)*
                }
            }
        }
    };
}

debug_variants!(
    Error,
    [
        #[cfg(feature = "encryption")]
        Encryption,
        Package,
        MarkupCompatibility,
        Xml,
        SheetNameDependency,
        Drawing,
        Common,
        ResourceLimit,
        Refused,
        UncalculatedSortKey,
        PartialTableSort,
        FormControl,
        Coordinate,
        Range,
        ColumnWidth,
        RowHeight,
        DefaultHeight,
        DefaultWidth,
        Descent,
        Outline,
        SheetName,
        Invalid,
        TableFormulaReference,
        PivotOccupied,
        PivotContent,
        Uri,
        Internal,
        DurablePatch,
        Join,
        #[cfg(feature = "equation")]
        Equation
    ],
    [
        #[cfg(feature = "encryption")]
        EncryptionPolicy { operation, source },
        TableTotalOccupied { address, key },
        PivotField { key, name, reason },
        GridDependency { part, reason },
        InternalLink { part, target },
        Limit {
            kind,
            observed,
            maximum
        },
        InvalidLimit {
            kind,
            value,
            maximum
        },
        InvalidSparklineProperty { property, reason },
        Allocation { resource, source },
        SheetNameConflict {
            name,
            first,
            second
        },
        Ambiguous { kind, matches },
        NotWorksheet { sheet },
        DanglingWebBinding { sheet, app_ref },
        EditBlocked {
            sheet,
            address,
            reason
        },
        RowEditBlocked { sheet, row, reason },
        ColumnEditBlocked {
            sheet,
            column,
            reason
        },
        DefaultsEditBlocked { sheet, reason },
        MergeEditBlocked {
            sheet,
            range,
            reason
        },
        TabEditBlocked {
            sheet,
            position,
            reason
        },
        RenameBlocked {
            sheet,
            position,
            part,
            reason
        },
        SheetRemoveBlocked {
            sheet,
            position,
            part,
            reason
        },
        PatchConflict { part },
        SourceChanged { expected, observed },
        Unsupported { feature },
        UnreadableFormulas { place, reason },
        CustomDataReferenced { id, connections }
    ],
    [ForeignStyle, Signed, UnsupportedSelector]
);

debug_variants!(
    LimitKind,
    [
        Workbook,
        ConditionalFormatting,
        DataValidation,
        AutoFilter,
        Comments,
        Chart,
        Drawing,
        Opc,
        CustomData,
        Survey,
        CalculationProperties,
        PageBreaks,
        PivotTableData,
        PivotServerFormats,
        CachedUniqueNames,
        XmlMaps,
        CellValues,
        RowVisibility,
        Revisions,
        DataTypeIcons,
        DataModel,
        ExternalLinks,
        OleObjects,
        Connections,
        RichValueRefresh,
        RichValues,
        FormControl,
        TabState
    ],
    [],
    [XmlAttributes]
);

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn debug_output_names_the_variant_and_its_fields() {
        let error = Error::Limit {
            kind: LimitKind::XmlAttributes,
            observed: 2,
            maximum: 1,
        };
        assert_eq!(
            format!("{error:?}"),
            "Limit { kind: XmlAttributes, observed: 2, maximum: 1 }"
        );
        assert_eq!(
            format!("{:?}", Error::Invalid("x".into())),
            r#"Invalid("x")"#
        );
        assert_eq!(format!("{:?}", Error::ForeignStyle), "ForeignStyle");
    }
}
