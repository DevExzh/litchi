//! Project filter predicates using the add command's column operators.
use crate::{Key, Props};
use litchi_xlsx::auto_filter::{Column, Definition, DynamicType, Item, Operator, Payload};

#[cold]
pub(super) fn criteria(filter: &Definition, skipped: &mut bool) -> Props<'static> {
    let mut props = Props::new();
    let Some(range) = filter.reference() else {
        *skipped = true;
        return props;
    };
    for c in filter.columns() {
        if !emit(c, &mut props) {
            *skipped = true;
        }
        *skipped |= c.hidden_button()
            || !c.show_button()
            || !c.unknown_elements().is_empty()
            || !c.unknown_attributes().is_empty();
    }
    if !props.is_empty() {
        props.push(Key::wire("range"), range.as_str().to_owned());
    }
    props
}

fn emit(c: &Column, props: &mut Props<'static>) -> bool {
    let id = c.column_id();
    let mut set =
        |op: &str, value: String| props.push(Key::wire(format!("criteria{id}.{op}")), value);
    match c.payload() {
        Some(Payload::Values(v)) => {
            if v.items().is_empty() && !v.blank() {
                return false;
            }
            let mut list = String::new();
            for item in v.items() {
                let Item::Value(value) = item else {
                    return false;
                };
                if value.is_empty() || value.contains(',') || value.trim() != value {
                    return false;
                }
                if !list.is_empty() {
                    list.push(',');
                }
                list.push_str(value);
            }
            if !list.is_empty() {
                set("values", list);
            }
            if v.blank() {
                set("blanks", "true".into());
            }
        },
        Some(Payload::Custom(group)) => {
            if let [a, b] = group.filters() {
                if group.and() {
                    if a.operator() != Operator::GreaterThanOrEqual
                        || b.operator() != Operator::LessThanOrEqual
                        || [a, b]
                            .iter()
                            .any(|f| f.value().contains(',') || f.value().trim() != f.value())
                    {
                        return false;
                    }
                    set("between", format!("{},{}", a.value(), b.value()));
                    return true;
                }
                if a.operator() == b.operator() {
                    return false;
                }
            }
            for f in group.filters() {
                set(
                    match f.operator() {
                        Operator::Equal => "equals",
                        Operator::NotEqual => "notEquals",
                        Operator::GreaterThan => "gt",
                        Operator::GreaterThanOrEqual => "gte",
                        Operator::LessThan => "lt",
                        Operator::LessThanOrEqual => "lte",
                    },
                    f.value().to_owned(),
                );
            }
        },
        Some(Payload::Top10(t)) => set(
            match (t.top(), t.percent()) {
                (true, true) => "topPercent",
                (true, false) => "top",
                (false, true) => "bottomPercent",
                (false, false) => "bottom",
            },
            t.value().to_string(),
        ),
        Some(Payload::Dynamic(d)) if d.filter_type() != DynamicType::Null => {
            set("dynamic", d.filter_type().as_str().to_owned())
        },
        None => {},
        _ => return false,
    }
    true
}
