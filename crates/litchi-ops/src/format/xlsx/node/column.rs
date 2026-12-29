//! Number formats contributed by explicit column styles.
use super::{Grid, GridInner, Item, Node};
use litchi_xlsx::{Column, LocalStyle};

impl Grid {
    pub(super) fn column_code(&self, column: Column<'_>) -> Option<String> {
        if !column.has_style() {
            return None;
        }
        let format = match &*self.0 {
            GridInner::Eager(sheet) => match sheet.column_style(column.index()).ok()?? {
                LocalStyle::Shared(style) => style.format().ok()?,
                _ => return None,
            },
            GridInner::Source { sheet, .. } | GridInner::Prefix { sheet, .. } => {
                sheet.column_format(column.index()).ok()??
            },
        };
        let number = format.number_format();
        if number.is_general()
            || number
                .code()
                .is_some_and(|code| code.eq_ignore_ascii_case("General"))
        {
            return None;
        }
        Some(number.code()?.to_owned())
    }
}

impl Node<'_> {
    pub(crate) fn dump_column_code(&self, column: Column<'_>) -> Option<String> {
        let Item::Sheet(sheet) = self.item() else {
            return None;
        };
        column.width()?;
        let code = sheet.grid.get()?.column_code(column)?;
        let admitted = super::super::write::admit_number_format(
            &code,
            "numberformat",
            &crate::transaction::SemanticLimits::default(),
        )
        .ok()?;
        (admitted.as_ref() == code).then_some(code)
    }
}
