//! Structured table metadata used by XLSB formula resolution.
use super::*;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Definition {
    pub(super) table_id: u32,
    pub(super) sheet_index: usize,
    pub(super) display_name: String,
    pub(super) columns: std::sync::Arc<[String]>,
}

impl Definition {
    /// Build a validated table definition with columns in table-relative order.
    pub fn try_new(
        table_id: u32,
        sheet_index: usize,
        display_name: impl Into<String>,
        columns: Vec<String>,
    ) -> Result<Self> {
        Self::from_fields(
            table_id,
            sheet_index,
            display_name.into(),
            columns,
            Vec::new(),
        )
    }

    pub(crate) fn from_fields(
        table_id: u32,
        sheet_index: usize,
        display_name: String,
        mut columns: Vec<String>,
        field_names: Vec<(usize, String)>,
    ) -> Result<Self> {
        if table_id == 0 || table_id == u32::MAX {
            return Err(Error::InvalidFormula(
                "table identifier is outside 14294967294",
            ));
        }
        validate_table_name(&display_name)?;
        if let Err(error) = Self::validate_columns(&columns) {
            // An imported table can have ambiguous captions. Keep its
            // original field bindings when the captions cannot be used.
            if field_names.is_empty() {
                return Err(error);
            }
            for (index, field) in field_names {
                columns[index] = field;
            }
            Self::validate_columns(&columns)?;
        }
        Ok(Self {
            table_id,
            sheet_index,
            display_name,
            columns: columns.into(),
        })
    }

    fn validate_columns(columns: &[String]) -> Result<()> {
        if columns.is_empty() || columns.len() > 16_384 {
            return Err(Error::InvalidFormula("table has columns, outside 116384"));
        }
        for (index, column) in columns.iter().enumerate() {
            validate_table_column_name(column, index)?;
            if columns[..index]
                .iter()
                .any(|existing| excel_name_eq(existing, column))
            {
                return Err(Error::InvalidFormula("table contains duplicate column"));
            }
        }
        Ok(())
    }

    pub fn table_id(&self) -> u32 {
        self.table_id
    }

    pub fn sheet_index(&self) -> usize {
        self.sheet_index
    }

    pub fn display_name(&self) -> &str {
        &self.display_name
    }

    pub fn columns(&self) -> &[String] {
        &self.columns
    }
}
