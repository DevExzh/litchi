//! OfficeCLI input forms that differ from the canonical table read values.
use super::{LayoutKey, Setter};
use crate::PropValue;
use crate::registry::{Access, Entry};

/// Normalize only the assignment being bound. The same registry entry is also
/// used by queries, which must keep its canonical token and numeric types.
pub(in super::super) fn input<'a>(
    entry: &mut Entry<Setter>,
    key: &str,
    raw: &'a PropValue<'_>,
) -> PropValue<'a> {
    let (Access::Set(setter) | Access::SetAndAdd(setter)) = entry.access else {
        return raw.reborrow();
    };
    let text = raw.as_text().map(str::trim);
    let boolean = || match raw {
        PropValue::Bool(b) => Some(*b),
        PropValue::Int(n @ 0..=1) => Some(*n == 1),
        _ => crate::value::parse_bool(text?).ok(),
    };
    let clear = match setter {
        // A null fill removes just the background of an existing pattern.
        // Non-null inputs share the complete shading syntax.
        Setter::ParagraphShadingFill
            if !key.eq_ignore_ascii_case("fill") || !matches!(raw, PropValue::Null) =>
        {
            entry.spec.ty = crate::value::ValueType::Text;
            entry.access = Access::SetAndAdd(Setter::ParagraphShading);
            false
        },
        Setter::TableLayout(LayoutKey::Direction) => {
            let rtl = match text {
                Some(s) if s.eq_ignore_ascii_case("right-to-left") => Some(true),
                Some(s) if s.eq_ignore_ascii_case("left-to-right") => Some(false),
                _ => boolean(),
            };
            if let Some(rtl) = rtl {
                return if rtl { "rtl" } else { "ltr" }.into();
            }
            false
        },
        Setter::CellHorizontalMerge | Setter::CellVerticalMerge => match boolean() {
            Some(true) => return "continue".into(),
            Some(false) => true,
            None => text.is_some_and(|s| {
                s.is_empty() || s.eq_ignore_ascii_case("clear") || s.eq_ignore_ascii_case("none")
            }),
        },
        Setter::TableLayout(LayoutKey::Padding) | Setter::RowCellSpacing => {
            if let Some(s) = text
                && !s.is_empty()
                && let Some(twips) = super::super::nested::twips_length(s)
            {
                return i64::from(twips).into();
            }
            setter == Setter::RowCellSpacing && text == Some("")
        },
        Setter::ConditionalStyle
        | Setter::RowWidthBefore
        | Setter::RowWidthAfter
        | Setter::RowGridBefore
        | Setter::RowGridAfter
        | Setter::TableLayout(LayoutKey::Look | LayoutKey::CellWidth) => text == Some(""),
        _ => false,
    };
    if clear {
        entry.clear = true;
        PropValue::Null
    } else {
        raw.reborrow()
    }
}
