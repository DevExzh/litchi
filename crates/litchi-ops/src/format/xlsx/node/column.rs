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
        column.own_width()?;
        #[cfg(test)]
        DECODES.set(DECODES.get() + 1);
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

#[cfg(test)]
thread_local! {
    static DECODES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
#[test]
fn dump_resolves_a_shared_column_style_once_per_sheet() {
    // A has its own width. B:XFD shares its style with A.
    let file = crate::open_bytes(
        include_bytes!(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/poi/test-data/spreadsheet/62834.xlsx"
        ))
        .to_vec(),
    )
    .unwrap();
    DECODES.set(0);
    let dump = file.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|i| i.path.as_deref() == Some("/sheet[1]/B:XFD"))
    );
    assert_eq!(DECODES.get(), 1);
}
