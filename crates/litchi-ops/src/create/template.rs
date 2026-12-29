//! Office template names and the main part types they select.

use super::{FileFormat, Flavor};

static TEMPLATES: &[(&str, FileFormat, Flavor)] = &[
    ("dot", FileFormat::Doc, Flavor::Template),
    ("xlt", FileFormat::Xls, Flavor::Template),
    ("pot", FileFormat::Ppt, Flavor::Template),
    ("dotx", FileFormat::Docx, Flavor::Template),
    ("xltx", FileFormat::Xlsx, Flavor::Template),
    ("potx", FileFormat::Pptx, Flavor::Template),
    ("dotm", FileFormat::Docx, Flavor::MacroTemplate),
    ("xltm", FileFormat::Xlsx, Flavor::MacroTemplate),
    ("potm", FileFormat::Pptx, Flavor::MacroTemplate),
];

impl Flavor {
    /// The Office format and template flavor named by an extension.
    #[must_use]
    pub fn template_for_extension(extension: &str) -> Option<(FileFormat, Self)> {
        TEMPLATES
            .iter()
            .find(|row| row.0.eq_ignore_ascii_case(extension))
            .map(|&(_, f, k)| (f, k))
    }
}

#[cfg(any(
    feature = "doc",
    feature = "xls",
    feature = "docx",
    feature = "xlsx",
    feature = "pptx"
))]
pub(crate) fn check_destination(file: &super::File, extension: &str) -> super::Result<()> {
    use super::{Code, Error};
    let expected: Option<&str> = match file {
        #[cfg(feature = "doc")]
        super::File::Doc(doc) => doc.parsed().fib().is_template().then_some("dot"),
        #[cfg(feature = "xls")]
        super::File::Xls(xls) => xls.owner().is_template()?.then_some("xlt"),

        #[cfg(feature = "docx")]
        super::File::Docx(doc) => doc.template_info()?.0,
        #[cfg(feature = "xlsx")]
        super::File::Xlsx(book) => book.template_extension(),
        #[cfg(feature = "pptx")]
        super::File::Pptx(deck) => deck.template_info()?.0,
        // PowerPoint 97–2003 distinguishes templates by filename alone.
        _ => None,
    };
    if let Some(name) = expected {
        if !extension.eq_ignore_ascii_case(name) {
            return Err(Error::new(
                Code::InvalidArgument,
                format!("use .{name} to save this template instead of .{extension}"),
            ));
        }
    } else if !extension.eq_ignore_ascii_case("pot")
        && Flavor::template_for_extension(extension).is_some()
    {
        return Err(Error::new(
            Code::InvalidArgument,
            format!("saving a document as .{extension} would require creating a template"),
        )
        .with_suggestion("use create to make a new template"));
    }
    Ok(())
}

pub(crate) fn has_vba(source: &super::File) -> super::Result<bool> {
    use super::File;
    // Inspect only the template's storage or main relationships. VBA
    // payloads are opaque and never part of a replay script.
    let file = match source {
        File::Signed(signed) => signed.file(),
        file => file,
    };
    Ok(match file {
        #[cfg(feature = "doc")]
        File::Doc(doc) => doc.template_has_vba(),
        #[cfg(feature = "xls")]
        File::Xls(book) => book.owner().is_template()? && book.owner().has_vba_project()?,
        #[cfg(feature = "docx")]
        File::Docx(doc) => doc.template_info()?.1,
        #[cfg(feature = "xlsx")]
        File::Xlsx(book) => book.template_has_vba()?,
        #[cfg(feature = "pptx")]
        File::Pptx(deck) => deck.template_info()?.1,
        _ => false,
    })
}
