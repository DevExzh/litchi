//! The explicit document-property path. It is outside ordinary tree walks so
//! reading a root or selecting unrelated content never opens property parts.

use std::borrow::Cow;

use litchi_core::selector::Path;
use litchi_core::{FileFormat, Metadata};

use super::spec::PropSpec;
use super::{Children, Format, Node, NodePath, PathStep, Project, Value, ViewOptions};
use crate::value::ValueType;
use crate::{ElementKind, File, Result};

const fn field(name: &'static str) -> PropSpec {
    let mut spec = PropSpec::new(name, ValueType::Text).clearable();
    spec.access.set = true;
    spec
}

// Shared prefixes in writer vocabulary order. RTF skips language.
static FIELDS: [PropSpec; 19] = [
    field("title"),
    field("author"),
    PropSpec {
        ty: ValueType::List,
        ..field("keywords")
    },
    field("description"),
    field("subject"),
    field("lastModifiedBy"),
    field("language"),
    field("category"),
    field("company"),
    field("manager"),
    field("created"),
    field("modified"),
    field("lastPrinted"),
    field("revisionNumber"),
    field("version"),
    field("template"),
    field("application"),
    field("contentStatus"),
    field("contentType"),
];
const IWORK_INDEX: [usize; 7] = [0, 1, 2, 3, 13, 16, 17];
static IWORK: [PropSpec; IWORK_INDEX.len()] = {
    let mut fields = [FIELDS[0]; IWORK_INDEX.len()];
    let mut i = 0;
    while i < fields.len() {
        let field = FIELDS[IWORK_INDEX[i]];
        fields[i] = PropSpec::new(field.name, field.ty);
        i += 1;
    }
    fields
};

pub(crate) fn fields(format: FileFormat) -> &'static [PropSpec] {
    use FileFormat::{Doc, Docx, Keynote, Numbers, Odi, Pages, Ppt, Pptx, Rtf, Xls, Xlsb, Xlsx};
    match format {
        Doc | Xls | Ppt => &FIELDS,
        Docx | Xlsx | Xlsb | Pptx => &FIELDS[..18],
        Rtf => &FIELDS[..15],
        Pages => &FIELDS[..4],
        Numbers | Keynote => &IWORK,
        Odi => &FIELDS[..5],
        _ => &FIELDS[..7],
    }
}

pub(crate) fn native(format: FileFormat) -> bool {
    matches!(
        format,
        FileFormat::Odt | FileFormat::Oth | FileFormat::Odm | FileFormat::Odi
    )
}

pub(crate) fn target<'a>(path: &'a Path<'_>) -> Option<Option<&'a str>> {
    let (first, rest) = path.steps().split_first()?;
    if !path.is_absolute()
        || !first.predicates().is_empty()
        || !first.name().eq_ignore_ascii_case("metadata")
    {
        return None;
    }
    match rest {
        [] => Some(None),
        [key] if key.predicates().is_empty() => Some(Some(key.name())),
        _ => None,
    }
}

/// Document properties selected by `/metadata` or a single property path.
pub struct MetadataNode {
    format: FileFormat,
    fields: &'static [PropSpec],
    values: Vec<Option<Value<'static>>>,
    pub(crate) custom: super::properties::Custom,
    single: bool,
}

impl MetadataNode {
    /// Custom fields, including their `custom.` prefix. These names come
    /// from the file and cannot be keys in the static property vocabulary.
    #[must_use]
    pub fn custom_properties(&self) -> &[(String, Value<'static>)] {
        &self.custom.values
    }

    pub(crate) fn find<'f>(file: &'f File, key: Option<&str>) -> Result<Option<Node<'f>>> {
        let file = match file {
            File::Signed(signed) => signed.file(),
            file => file,
        };
        let Some(format) = file.format() else {
            return Ok(None);
        };
        let mut fields = fields(format);
        let mut values = Vec::new();
        let mut custom = super::properties::Custom::default();
        if native(format) {
            let Some(key) = key else {
                return Ok(None);
            };
            let node = file.get("/metadata")?;
            let Some(prop) = node
                .view()
                .format()?
                .find(|p| p.key().eq_ignore_ascii_case(key))
            else {
                return Ok(None);
            };
            fields = std::slice::from_ref(prop.spec);
            values.push(Some(prop.into_value().into_owned()));
        } else {
            let mut data = file.metadata()?.unwrap_or_default();
            let key = key.map(canonical);
            let mut index = 0;
            if let Some(key) = key {
                if is_custom(key) {
                    fields = &[];
                } else {
                    let Some(i) = fields.iter().position(|s| s.name.eq_ignore_ascii_case(key))
                    else {
                        return Ok(None);
                    };
                    index = i;
                    fields = &fields[i..=i];
                }
            }
            // Only the additional OLE document summary, Word application
            // properties and file-defined names need native property access.
            if key.is_none()
                || fields.is_empty()
                || matches!(
                    (format, index),
                    (FileFormat::Docx, 8 | 9 | 15 | 16)
                        | (
                            FileFormat::Doc | FileFormat::Xls | FileFormat::Ppt,
                            6 | 14 | 17 | 18
                        )
                )
            {
                // Application and summary fields need no user-defined properties.
                custom.skip = key.is_some() && !fields.is_empty();
                super::properties::read(file, &mut data, &mut custom)?;
            }
            if let Some(key) = key
                && fields.is_empty()
            {
                custom
                    .values
                    .retain(|(name, _)| name.eq_ignore_ascii_case(key));
                if custom
                    .unsupported
                    .iter()
                    .any(|name| name.eq_ignore_ascii_case(key))
                {
                    return Err(crate::Error::new(
                        crate::Code::UnsupportedProperty,
                        "the custom property's native type has no settable scalar value",
                    )
                    .with_property_wire(key)
                    .with_format(format));
                }
                if custom.values.is_empty() {
                    return Ok(None);
                }
            }
            values.reserve(fields.len());
            for (offset, _) in fields.iter().enumerate() {
                let slot = index + offset;
                let i = if matches!(format, FileFormat::Keynote | FileFormat::Numbers) {
                    IWORK_INDEX[slot]
                } else {
                    slot
                };
                let value = take(&mut data, format, i);
                if key.is_some() && value.is_none() {
                    return Ok(None);
                }
                values.push(value);
            }
        }
        Ok(Some(Node::Metadata(Self {
            format,
            fields,
            values,
            custom,
            single: key.is_some(),
        })))
    }
}

pub(crate) fn resolve<'f>(
    file: &'f File,
    path: &crate::path::PathArg<'_>,
) -> Option<Result<Option<Node<'f>>>> {
    let key = target(path.path())?;
    let format = file.format()?;
    if (key.is_none() && native(format)) || key.is_some_and(|k| !property_name(format, k)) {
        return None;
    }
    Some(crate::path::arg::validate(path).and_then(|()| {
        // An existing worksheet owns its name, including its ordinary child paths.
        if key.is_none()
            && file.family() == Some(crate::Family::Workbook)
            && let Some(sheet) = file.find_content(path.reborrow())?
        {
            return Ok(Some(sheet));
        }
        MetadataNode::find(file, key)
    }))
}

/// Check aliases before staging the first assignment, including when
/// warning mode might later remove an unrelated key.
#[cfg(any(
    feature = "doc",
    feature = "xls",
    feature = "ppt",
    feature = "odt",
    feature = "ods",
    feature = "odp",
    odf_objects
))]
pub(crate) fn check_keys(props: &crate::Props<'_>, format: FileFormat) -> Result<()> {
    if props.len() < 2 {
        return Ok(());
    }
    let mut seen = std::collections::HashSet::new();
    for (key, _) in props.iter() {
        let name = key.as_str();
        if !seen.insert(canonical(name).to_ascii_lowercase()) {
            return Err(crate::Error::new(
                crate::Code::InvalidArgument,
                "a document property was assigned more than once",
            )
            .with_property_wire(name)
            .with_format(format));
        }
    }
    Ok(())
}

fn canonical(name: &str) -> &str {
    if name.eq_ignore_ascii_case("creator") {
        return "author";
    }
    if let Some((prefix, key)) = name.split_once('.')
        && prefix.eq_ignore_ascii_case("extended")
        && ["company", "manager", "template"]
            .iter()
            .any(|k| k.eq_ignore_ascii_case(key))
    {
        return key;
    }
    name
}

// Preserve cell and sheet selectors on a worksheet named metadata.
pub(crate) fn property_name(format: FileFormat, name: &str) -> bool {
    if !matches!(
        format,
        FileFormat::Xls
            | FileFormat::Xlsx
            | FileFormat::Xlsb
            | FileFormat::Ods
            | FileFormat::Numbers
    ) {
        return !name.eq_ignore_ascii_case("metadata");
    }
    let name = canonical(name);
    is_custom(name)
        || FIELDS
            .iter()
            .any(|field| field.name.eq_ignore_ascii_case(name))
}

fn is_custom(name: &str) -> bool {
    name.get(..7)
        .is_some_and(|prefix| prefix.eq_ignore_ascii_case("custom."))
}

pub(crate) fn take(
    data: &mut Metadata,
    format: FileFormat,
    index: usize,
) -> Option<Value<'static>> {
    let date = |time: litchi_core::metadata::Timestamp| {
        #[cfg(any(feature = "pptx", feature = "xlsx", feature = "xlsb"))]
        if matches!(
            format,
            FileFormat::Xlsx | FileFormat::Pptx | FileFormat::Xlsb
        ) && time.clock().nanosecond % 100 == 0
            && time.clock().second < 60
        {
            return Value::from(crate::format::metadata::round_trip(time));
        }
        Value::from(time.to_string())
    };
    match index {
        0 => data.title.take(),
        1 => data.author.take(),
        2 => {
            return (!data.keywords.is_empty())
                .then(|| Value::from(std::mem::take(&mut data.keywords)));
        },
        3 => data.description.take(),
        4 => data.subject.take(),
        5 => data.last_modified_by.take(),
        6 if format != FileFormat::Rtf => data.language.take(),
        7 => data.category.take(),
        8 => data.company.take(),
        9 => data.manager.take(),
        10 => return data.created.take().map(date),
        11 => return data.modified.take().map(date),
        12 => return data.last_printed.take().map(date),
        13 => data.revision.take(),
        14 => data.version.take(),
        15 => data.template.take(),
        16 => data.application.take(),
        17 => data.content_status.take(),
        18 => data.content_type.take(),
        _ => None,
    }
    .map(Value::from)
}

impl<'f> Project<'f> for MetadataNode {
    fn kind(&self) -> ElementKind {
        ElementKind::Metadata
    }
    fn file_format(&self) -> FileFormat {
        self.format
    }
    fn path(&self) -> NodePath<'_> {
        let key = self
            .fields
            .first()
            .map(|s| s.name)
            .or_else(|| self.custom.values.first().map(|(k, _)| k.as_str()));
        NodePath::short(
            PathStep::new("metadata"),
            key.filter(|_| self.single).map(PathStep::new),
        )
    }
    fn text(&self) -> Result<Option<Cow<'_, str>>> {
        Ok(None)
    }
    fn child_count(&self, _: &ViewOptions) -> Result<Option<u32>> {
        Ok(Some(0))
    }
    fn children(&self, _: &ViewOptions) -> Children<'_, 'f> {
        Children::empty()
    }
    fn format(&self) -> Result<Format<'_>> {
        Ok(Format::new(
            self.fields,
            super::view::Source::Metadata(&self.values),
        ))
    }
}
