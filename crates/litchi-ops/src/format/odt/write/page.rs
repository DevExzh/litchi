//! Collect every page assignment before deciding which dimensions to rotate.

use super::{Code, Coerced, Odt, PropValue, Result, coerce, refusal, wrong};
use crate::format::odt::document::{self, PAGE_KEYS, PAGE_PROPS};
use crate::node::Value;
use crate::value::Length;
use litchi_odt::page_layout::Property as P;

#[derive(Default)]
pub(super) struct Page<'a> {
    names: [Option<&'a str>; PAGE_KEYS.len()],
    requested: [Option<Value<'static>>; PAGE_KEYS.len()],
}

fn unsupported(name: &str) -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "cannot apply this property to the ODT page layout",
    )
    .with_property_wire(name.to_owned())
}

impl<'a> Page<'a> {
    pub(super) fn accept(&mut self, name: &'a str, value: &PropValue<'_>) -> Result<bool> {
        let Some(i) = PAGE_PROPS
            .iter()
            .position(|spec| spec.name.eq_ignore_ascii_case(name))
        else {
            return Ok(false);
        };
        if self.names[i].replace(name).is_some() {
            return Err(refusal(Code::InvalidArgument, "repeated page property")
                .with_property_wire(name.to_owned()));
        }
        let spec = &PAGE_PROPS[i];
        let value = coerce(value, spec.ty, spec.name).map_err(|error| {
            if (matches!(PAGE_KEYS[i], P::Top | P::Bottom)
                && value
                    .as_text()
                    .and_then(|s| Length::parse(s).ok())
                    .is_some_and(|l| l.emu() < 0))
                || PAGE_KEYS[i] == P::NumberFormat
                    && value
                        .as_text()
                        .is_some_and(|s| s.trim().parse::<crate::tokens::PageNumFmt>().is_ok())
            {
                unsupported(name)
            } else {
                error.with_property_wire(name.to_owned())
            }
        })?;
        let value = value.ok_or_else(|| unsupported(name))?;
        self.requested[i] = Some(match value {
            Coerced::Length(v) if document::valid_length(PAGE_KEYS[i], v) => Value::Length(v),
            Coerced::Token(token) => Value::Token(token),
            Coerced::Int(n @ 1..=45) => Value::Int(n),
            Coerced::Bool(value) => Value::Bool(value),
            _ => return Err(wrong(spec.name).with_property_wire(name.to_owned())),
        });
        Ok(true)
    }

    pub(super) fn stage(mut self, file: &Odt, edit: &mut litchi_odt::metadata::Edit) -> Result<()> {
        let Some(first) = self.names.iter().flatten().copied().next() else {
            return Ok(());
        };
        let geometry = file.page_geometry()?.ok_or_else(|| unsupported(first))?;
        // In ODF an active header or footer starts at the page margin.
        // Both spellings address one attribute, regardless of input order.
        for (alias, side) in [(14, 3), (15, 4)] {
            if let Some(name) = self.names[alias].take() {
                if !geometry.has_region(PAGE_KEYS[side]) || self.names[side].is_some() {
                    return Err(unsupported(name));
                }
                self.names[side] = Some(name);
                self.requested[side] = self.requested[alias].take();
            }
        }
        let mut current = PAGE_KEYS.map(|k| document::page_value(&geometry, k));
        if let Some(Value::Token(orientation)) = self.requested[2]
            && current[2] != self.requested[2]
            && (self.requested[0].is_none() || self.requested[1].is_none())
        {
            let dimension = |i: usize, mm: i64| match current[i] {
                Some(Value::Length(length)) => Ok(length),
                _ if geometry.get(PAGE_KEYS[i]).is_none() => Ok(Length::from_emu(mm * 36_000)),
                _ => Err(unsupported(self.names[2].unwrap_or(first))),
            };
            // Writer needs both physical dimensions. Use A4 for absent
            // dimensions, then retain every dimension explicitly supplied.
            let mut width = dimension(0, 210)?;
            let mut height = dimension(1, 297)?;
            if (width.emu() > height.emu()) != (orientation == "landscape") {
                std::mem::swap(&mut width, &mut height);
            }
            self.requested[0].get_or_insert(Value::Length(width));
            self.requested[1].get_or_insert(Value::Length(height));
        }
        // get hides a one-column gap and rule. Compare the stored values
        // before a count change can make them visible again.
        if current[10].is_none() {
            current[10] = crate::format::odt::props::length(geometry.get(P::Gap).as_deref());
        }
        current[11] = Some(Value::Bool(
            geometry.get(P::Separator).as_deref() == Some("true"),
        ));
        let count = self.requested[9].as_ref().or(current[9].as_ref());
        if count.is_none()
            && let Some(name) = self.names[10]
        {
            return Err(unsupported(name));
        }
        if !matches!(count, Some(Value::Int(2..=45))) {
            if self.requested[11] == Some(Value::Bool(true))
                && let Some(name) = self.names[11]
            {
                return Err(unsupported(name));
            }
        }
        let mut changes = Vec::new();
        for (i, requested) in self.requested.into_iter().enumerate() {
            if requested == current[i] {
                continue;
            }
            let raw = match requested {
                None => continue,
                // Six fractional digits keep the EMU value after parsing.
                Some(Value::Length(v)) => format!("{:.6}pt", v.points()),
                Some(Value::Token(token)) => document::odf_token(i, token).to_owned(),
                Some(Value::Int(n)) => n.to_string(),
                Some(Value::Bool(b)) if PAGE_KEYS[i] == P::Mirrored => {
                    if b { "mirrored" } else { "all" }.to_owned()
                },
                Some(Value::Bool(b)) => b.to_string(),
                _ => return Err(wrong(PAGE_PROPS[i].name)),
            };
            if !geometry.supports(PAGE_KEYS[i])
                || (matches!(PAGE_KEYS[i], P::Columns | P::Gap) && geometry.has_explicit_columns())
            {
                return Err(unsupported(
                    self.names[i].or(self.names[2]).unwrap_or(first),
                ));
            }
            changes.push((PAGE_KEYS[i], raw));
        }
        edit.set_page_properties(&changes)
            .map_err(|error| match error {
                litchi_odf_common::Error::Core(
                    litchi_core::Error::InvalidFormat(_) | litchi_core::Error::Unsupported(_),
                ) => unsupported(first),
                other => super::odf_error(other),
            })?;
        Ok(())
    }
}
