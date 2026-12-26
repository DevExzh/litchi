//! RTF comments use the Word packed minute, day, month, year and weekday.
use super::{
    Commit, Props, Result, Rtf, SemanticLimits, bound, destination::Target, native_edit,
    publish_format, update::unsupported,
};
use crate::{Code, Error, transaction::LimitKind};
use litchi_rtf::edit::{CommentPatch, InlineObject};

fn invalid(key: &str) -> Error {
    Error::new(Code::InvalidValue, "invalid RTF comment value").with_property_wire(key.to_owned())
}

fn date(key: &str, value: &str) -> Result<String> {
    // Accept the decimal spelling returned by get as well as ISO timestamps.
    if value.parse::<i32>().is_ok() {
        return CommentPatch::valid_date(value)
            .then(|| value.to_owned())
            .ok_or_else(|| invalid(key));
    }
    let time = litchi_core::metadata::Timestamp::parse(value)
        .map_err(|_| invalid(key))?
        .clock();
    if !(1900..=2411).contains(&time.year) || time.second != 0 || time.nanosecond != 0 {
        return Err(unsupported(
            key,
            "RTF comment dates have minute precision and years from 1900 to 2411",
        ));
    }
    let day = time
        .civil()
        .ok_or_else(|| invalid(key))?
        .weekday()
        .to_sunday_zero_offset();
    let packed = i32::from(time.minute)
        | (i32::from(time.hour) << 6)
        | (i32::from(time.day) << 11)
        | (i32::from(time.month) << 16)
        | ((time.year - 1900) << 20)
        | (i32::from(day) << 29);
    Ok(packed.to_string())
}

fn parse<'a>(
    props: &'a Props<'_>,
    packed: &'a mut String,
    unchanged: Option<&str>,
) -> Result<CommentPatch<'a>> {
    let mut patch = CommentPatch::default();
    let mut has_date = false;
    for (key, value) in props.iter() {
        let key = key.as_str();
        let pos = super::super::spec::COMMENT_PROPS
            .iter()
            .position(|p| key.eq_ignore_ascii_case(p.name))
            .ok_or_else(|| unsupported(key, "a comment takes text, author, initials and date"))?;
        let text = value.as_text().ok_or_else(|| invalid(key))?;
        if text
            .chars()
            .any(|c| c.is_control() && !(pos == 0 && matches!(c, '\n' | '\t')))
            || text.ends_with('\n')
        {
            return Err(invalid(key));
        }
        let duplicate = match pos {
            0 => patch.text.replace(text).is_some(),
            1 => patch.author.replace(text).is_some(),
            2 => patch.initials.replace(text).is_some(),
            _ => {
                if unchanged != Some(text) {
                    *packed = date(key, text)?;
                }
                std::mem::replace(&mut has_date, true)
            },
        };
        if duplicate {
            return Err(unsupported(
                key,
                "a comment property can only be assigned once",
            ));
        }
    }
    if !packed.is_empty() {
        patch.date = Some(packed);
    }
    Ok(patch)
}

pub(super) fn create(props: &Props<'_>) -> Result<InlineObject> {
    let mut packed = String::new();
    let patch = parse(props, &mut packed, None)?;
    if patch.text.is_none_or(str::is_empty) {
        return Err(
            Error::new(Code::MissingProperty, "a new comment needs text")
                .with_property_wire("text"),
        );
    }
    Ok(patch.object()?)
}

pub(super) fn change(
    file: &Rtf,
    targets: &[Target],
    props: Option<&Props<'_>>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let mut packed = String::new();
    let indices = targets
        .iter()
        .map(|t| match t {
            Target::Comment(i) => Ok(*i),
            _ => Err(Error::new(
                Code::UnsupportedType,
                "select only RTF comments",
            )),
        })
        .collect::<Result<Vec<_>>>()?;
    let dates = file.package().annotations();
    let unchanged = indices
        .first()
        .and_then(|&i| dates.get(i)?.date.as_deref())
        .filter(|d| {
            indices
                .iter()
                .all(|&i| dates.get(i).and_then(|a| a.date.as_deref()) == Some(*d))
        });
    let patch = props
        .map(|p| parse(p, &mut packed, unchanged))
        .transpose()?;
    bound(
        LimitKind::Operations,
        indices.len(),
        limits.max_operations(),
    )?;
    let bytes = props.map_or(0, |p| {
        p.iter()
            .map(|(_, v)| v.as_text().map_or(0, str::len))
            .sum::<usize>()
    });
    bound(
        LimitKind::StagedBytes,
        indices
            .len()
            .saturating_mul(bytes.saturating_add(size_of::<usize>())),
        limits.max_staged_bytes(),
    )?;
    let native = native_edit(file, limits)?
        .commit_comments(&indices, patch)
        .map_err(|e| {
            let key = props.and_then(|p| {
                p.iter()
                    .find(|(k, _)| k.eq_ignore_ascii_case("text"))
                    .or_else(|| p.iter().next())
            });
            super::scripts::named_refusal(key.map(|(k, _)| k.as_str()), Error::from(e))
        })?;
    publish_format(file, native, limits)
}
