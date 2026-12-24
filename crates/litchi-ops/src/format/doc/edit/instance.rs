//! Existing DOC definitions can back multiple one-based numbering instances.
use super::super::{marks_write, spec::NUM_PROPS};
use super::{Code, Doc, Error, Props, Result, SemanticLimits, WriteCommit, run::unsupported};
use litchi_core::FileFormat;

pub(super) fn write(
    doc: &Doc,
    at: Option<usize>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let missing = || {
        Error::new(
            Code::MissingProperty,
            "a DOC numbering instance requires an existing definition",
        )
        .with_format(FileFormat::Doc)
        .with_property_wire("abstractNumId")
    };
    let tables = doc.parsed().list_tables().ok_or_else(missing)?;
    let index = at.unwrap_or(tables.overrides().len());
    let mut definition = None;
    let mut starts = [None; 9];
    let mut names = [None; 12];
    let mut continues = false;
    for (key, value) in props.iter() {
        let key = key.as_str();
        let Some(i) = NUM_PROPS
            .iter()
            .position(|p| key.eq_ignore_ascii_case(p.name))
        else {
            return Err(unsupported(key, "unsupported DOC numbering property"));
        };
        if at.is_some() && i != 1 {
            return Err(unsupported(
                key,
                "set only the definition of an existing DOC list instance",
            ));
        }
        let slot = match i {
            11 => 2,
            12 => 11,
            n => n,
        };
        if names[slot].replace(key).is_some() {
            return Err(unsupported(key, "repeated DOC numbering assignment"));
        }
        if i == 12 {
            continues = marks_write::boolean(value, key)?;
            continue;
        }
        let n = marks_write::int(value, key)?;
        let invalid =
            || marks_write::invalid("DOC list identifier or start is outside its range", key);
        let n = usize::try_from(n).map_err(|_| invalid())?;
        match i {
            0 if !(1..=2046).contains(&n) => return Err(invalid()),
            0 if n != index + 1 => {
                return Err(unsupported(key, "DOC assigns the next list id in order"));
            },
            0 => {},
            1 => definition = Some(n),
            _ if n > 32767 => return Err(invalid()),
            _ => starts[slot - 2] = Some(n as u32),
        }
    }
    let definition = definition.ok_or_else(missing)?;
    let key = names[1].unwrap_or("abstractNumId");
    let def = tables
        .structures()
        .get(definition)
        .ok_or_else(|| marks_write::invalid("no DOC list definition has this index", key))?;
    if at.is_none() && !continues && starts[0].is_none() {
        starts[0] = def.level(0).map(|l| l.start_at);
    }
    let mut values = Vec::new();
    for (level, start) in starts.iter().enumerate() {
        if let Some(start) = start {
            if def.level(level as u8).is_none() || *start > 32767 {
                return Err(unsupported(
                    names[level + 2].unwrap_or(key),
                    "the list definition cannot supply this start",
                ));
            }
            values.push((level as u8, *start));
        }
    }
    let mut edit = doc.native_edit(limits)?;
    edit.write_list_override(index, definition, &values)
        .map_err(|e| {
            if let litchi_doc::package::edit::Error::Body(litchi_doc::body_text::Error::Refused(
                litchi_doc::body_text::Refusal::ParagraphLayoutDependency,
            )) = e
            {
                return unsupported(
                    key,
                    "this DOC list cannot switch to the selected definition",
                );
            }
            e.into()
        })?;
    doc.publish(edit, 1, limits)
}
