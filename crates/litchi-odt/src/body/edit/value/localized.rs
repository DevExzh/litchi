//! Keep a Writer cell's existing data style when changing its result.
//! Look up the referenced style once per source XML part, never per cell.
use super::{Body, CellValue, Format, Node, Ns};
use crate::elements::text::ValueStyles;

impl CellValue {
    pub(super) fn retain_style(&mut self, cell: Node<'_>) -> super::Result<()> {
        if cell.raw_attribute(Ns::Office, "value-type").as_deref() != Some(self.format.name())
            || cell.raw_attribute(Ns::Office, "currency").as_deref() != self.currency.as_deref()
        {
            return Ok(());
        }
        let body = cell.body();
        let Some(mut style) = cell
            .table_base()
            .and_then(|n| body.style_in_family(&n, "table-cell"))
        else {
            return Ok(());
        };
        for _ in 0..=body.tree().common_names.len().min(64) {
            if let Some(name) = style.attribute(Ns::Style, "data-style-name") {
                // This style only has the decimals of the value it was made for.
                if name.strip_prefix("litchi_Data").is_some_and(|tail| {
                    !tail.is_empty() && tail.bytes().all(|b| b.is_ascii_digit())
                }) {
                    break;
                }
                let display = formats(body).edited(
                    &name,
                    if self.format == Format::Time {
                        &self.display
                    } else {
                        &self.raw
                    },
                    self.format == Format::Date,
                );
                let Some(display) = display else {
                    return Err(super::unsupported(
                        "the Writer number format cannot be reproduced; simplify it in Writer before changing the value",
                    ));
                };
                self.display = display;
                self.keep_style = true;
                return Ok(());
            }
            let Some(parent) = style.parent_style() else {
                break;
            };
            style = parent;
        }
        Ok(())
    }
}

fn formats(body: Body<'_>) -> &ValueStyles {
    body.tree()
        .data_formats
        .get_or_init(|| Box::new(ValueStyles::for_edit(body.content(), body.styles)))
}
