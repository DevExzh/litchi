use super::{Code, Error, FileFormat, InlineObject, K, NewNode, Result, update::unsupported};

pub(super) fn create(node: &NewNode<'_>) -> Result<(InlineObject, bool)> {
    let link = node.kind() == Some(K::Hyperlink);
    let names = if link {
        ["text", "url", "anchor", "tooltip"]
    } else {
        ["text", "instruction", "fieldType", "type"]
    };
    let mut values = [None; 4];
    let mut target = false;
    for (key, value) in node.props().iter() {
        let key = key.as_str();
        let Some(i) = names.iter().position(|k| key.eq_ignore_ascii_case(k)) else {
            return Err(unsupported(key, "this RTF field property cannot be added"));
        };
        let text = value.as_text().ok_or_else(|| invalid(key))?;
        if i != 0 && text.trim().is_empty() {
            return Err(invalid(key));
        }
        if text
            .chars()
            .any(|c| c.is_control() && !(i == 0 && c == '\t'))
        {
            return Err(unsupported(
                key,
                "RTF field text cannot contain this control character",
            ));
        }
        // url and anchor are alternatives, as are instruction and fieldType.
        let is_target = i != 0 && !(link && i == 3);
        if values[i].is_some() || (is_target && target) {
            return Err(unsupported(key, "conflicting RTF field assignments"));
        }
        target |= is_target;
        values[i] = Some(text);
    }
    let missing = |key| {
        Error::new(
            Code::MissingProperty,
            "supply a target or instruction for the RTF field",
        )
        .with_property_wire(key)
        .with_format(FileFormat::Rtf)
    };
    if link {
        let [text, url, anchor, tooltip] = values;
        if url.or(anchor).is_none() {
            return Err(missing("url"));
        }
        return Ok((
            InlineObject::hyperlink(url, anchor, tooltip, text.unwrap_or_default())?,
            true,
        ));
    }
    let [text, raw, kind, alias] = values;
    let instruction = if let Some(code) = raw {
        code.to_owned()
    } else {
        kind.or(alias)
            .ok_or_else(|| missing("fieldType"))?
            .to_ascii_uppercase()
    };
    let default = if raw.is_none()
        && matches!(
            instruction.as_str(),
            "PAGE" | "NUMPAGES" | "SECTION" | "SECTIONPAGES"
        ) {
        "1"
    } else {
        ""
    };
    let link = instruction
        .split_whitespace()
        .next()
        .is_some_and(|s| s.eq_ignore_ascii_case("HYPERLINK"));
    Ok((
        InlineObject::field(instruction, text.unwrap_or(default).to_owned())?,
        link,
    ))
}

fn invalid(key: &str) -> Error {
    Error::new(Code::InvalidValue, "invalid RTF field value")
        .with_property_wire(key)
        .with_format(FileFormat::Rtf)
}
