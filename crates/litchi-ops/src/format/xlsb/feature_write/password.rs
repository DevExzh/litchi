//! The worksheet protection password.

use super::{Code, FileFormat, Operation, Props, Result, error, invalid};
use crate::format::xlsb::spec::PASSWORD;
use crate::value::Scalar;

/// Split `password` from the other properties: its verifier (0 removes the
/// password), and the rest when there was one.
pub(super) fn take<'a>(props: &Props<'a>) -> Result<(Option<u16>, Option<Props<'a>>)> {
    let is_password = |key: &str| key.eq_ignore_ascii_case(PASSWORD.spec.name);
    if !props.iter().any(|(key, _)| is_password(key.as_str())) {
        return Ok((None, None));
    }
    let mut verifier = None;
    let mut rest = Props::new();
    for (key, value) in props.iter() {
        if !is_password(key.as_str()) {
            rest.push(key.clone(), value.clone());
            continue;
        }
        PASSWORD
            .prepare(Operation::Set, value, |_, value| {
                let Some(Scalar::Text(text)) = value else {
                    return Err(invalid("password", "expected text"));
                };
                // Other text hashes differently for each code page.
                if !text.is_ascii() || text.contains('\0') || text.len() > 15 {
                    return Err(invalid(
                        "password",
                        "expected at most 15 ASCII password characters",
                    ));
                }
                match verifier.replace(litchi_sheet::protection::verifier(text)) {
                    None => Ok(()),
                    Some(_) => Err(error(
                        Code::InvalidArgument,
                        "a worksheet setting was assigned twice",
                    )),
                }
            })
            .map_err(|error| {
                error
                    .with_property_wire(key.as_str().to_owned())
                    .with_format(FileFormat::Xlsb)
            })?;
    }
    Ok((verifier, Some(rest)))
}
