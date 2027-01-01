//! Publish one picture or attachment at a time. Only the caller chooses a directory.

use std::collections::HashSet;
use std::io::Write;
use std::path::{Path, PathBuf};

use litchi_core::atomic;

use crate::extraction::{Issue, Report, Saved};
use crate::node::Node;
use crate::{Code, ElementKind, Error, File, Overwrite, Result};

#[cfg(any(
    feature = "rtf",
    feature = "doc",
    feature = "docx",
    feature = "pptx",
    feature = "ppt",
    feature = "odp",
    feature = "xlsx"
))]
pub(crate) mod package;

impl File {
    /// Write pictures, embedded files or charts selected by a path or selector.
    ///
    /// A node path accepts an output file or an existing directory. A selector
    /// takes a directory, created if missing. Files are published individually
    /// in document order. A selector skips unreadable nodes and name conflicts.
    /// Check the report for skips or a failure that stopped a partially saved run.
    /// Use a private destination and [`Overwrite::Refuse`] for untrusted files.
    /// Linked resources are never fetched.
    ///
    /// # Errors
    /// Returns an error for a single node failure, an empty selection or a
    /// failure before any result was recorded.
    pub fn extract(&self, target: &str, output: &Path, overwrite: Overwrite) -> Result<Report> {
        self.extract_with_limit(
            target,
            output,
            overwrite,
            crate::extraction::DEFAULT_MAX_BYTES,
        )
    }

    /// Like [`File::extract`] with a limit on the sum of published bytes.
    /// A shared resource counts once per output file. The default is 512 MiB.
    ///
    /// # Errors
    /// Returns the errors of [`File::extract`]. An output that would exceed
    /// the remaining allowance stops the run before that file is written.
    pub fn extract_with_limit(
        &self,
        target: &str,
        output: &Path,
        overwrite: Overwrite,
        max_bytes: u64,
    ) -> Result<Report> {
        let mut remaining = max_bytes;
        if let Self::Signed(signed) = self {
            return signed
                .file()
                .extract_with_limit(target, output, overwrite, max_bytes);
        }
        let mut report = Report::default();
        #[cfg(feature = "xlsx")]
        let workbook = std::cell::OnceCell::new();
        let mut names = HashSet::new();
        let origin = crate::save::origin_path(self, self.format())
            .ok()
            .and_then(|p| p.canonicalize().ok());
        let mut save = |node: &Node<'_>, directory: bool| -> Result<PathBuf> {
            let data = payload(
                node,
                #[cfg(feature = "xlsx")]
                &workbook,
            )?;
            let path = if directory {
                let name = data.filename(node);
                let mut candidate = name.clone();
                let mut number = names.len();
                while !names.insert(crate::path::vocabulary::caseless_key(&candidate)) {
                    number += 1;
                    candidate = format!("{number}-{name}");
                }
                output.join(candidate)
            } else {
                output.to_owned()
            };
            if origin.is_some() && path.canonicalize().ok() == origin {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "choose an output other than the input document",
                ));
            }
            let size = data.bytes.len() as u64;
            if size > remaining {
                return Err(Error::new(
                    Code::OutputTooLarge,
                    format!(
                        "{} would exceed the {max_bytes}-byte extraction limit. Raise --max-extract-bytes or the API max_bytes argument for trusted inputs",
                        node.path()
                    ),
                ));
            }
            publish(&path, &data.bytes, overwrite)?;
            remaining -= size;
            Ok(path)
        };
        if let Ok(parsed) = crate::TargetArg::parse(target)
            && let Some(path) = parsed.path()
        {
            if output.is_dir() && output.components().as_path().is_symlink() {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "choose a directory that is not a symbolic link",
                ));
            }
            let node = self.get(path.path())?;
            let path = save(&node, output.is_dir())?;
            report.saved.push(Saved {
                node: node.path().to_string(),
                path,
            });
        } else {
            let mut matches = self.query(target)?;
            let first = matches.next().transpose()?.ok_or_else(|| {
                Error::new(Code::ZeroMatches, format!("no nodes match {target:?}"))
            })?;
            if !output.try_exists()? {
                std::fs::create_dir_all(output)?;
            }
            if !output.components().as_path().symlink_metadata()?.is_dir() {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "choose a directory for a selector",
                ));
            }
            for entry in std::iter::once(Ok(first)).chain(matches) {
                let navigation_error = entry.is_err();
                let (node, result) = match entry {
                    Ok(n) => (n.path().to_string(), save(&n, true)),
                    Err(e) => (target.to_owned(), Err(e)),
                };
                match result {
                    Ok(path) => report.saved.push(Saved { node, path }),
                    Err(e) => {
                        let issue = Issue {
                            node,
                            code: e.code(),
                            reason: e.message().to_owned(),
                        };
                        if navigation_error
                            || matches!(
                                e.code(),
                                Code::IoError
                                    | Code::FileLocked
                                    | Code::FileNotFound
                                    | Code::OutputTooLarge
                                    | Code::Cancelled
                            )
                        {
                            if report.saved.is_empty() && report.skipped.is_empty() {
                                return Err(e);
                            }
                            report.stopped = Some(issue);
                            break;
                        }
                        report.skipped.push(issue);
                    },
                }
            }
        }
        Ok(report)
    }
}

fn publish(path: &Path, data: &[u8], overwrite: Overwrite) -> Result<()> {
    let mode = match overwrite {
        Overwrite::Refuse => atomic::Overwrite::Refuse,
        Overwrite::Replace => atomic::Overwrite::Replace,
    };
    atomic::save::<_, atomic::Error, _, _>(
        path,
        Default::default(),
        mode,
        |writer| Ok(writer.write_all(data)?),
        || Ok(()),
    )
    .map_err(|e| {
        let code = match &e {
            atomic::Error::Io(err) if err.kind() == std::io::ErrorKind::AlreadyExists => {
                Code::FileExists
            },
            _ => Code::IoError,
        };
        Error::new(code, format!("cannot save {}: {e}", path.display()))
    })
}

pub(crate) struct Content {
    bytes: Vec<u8>,
    name: Option<String>,
    kind: Option<&'static str>,
}

impl Content {
    pub(crate) fn new(bytes: Vec<u8>, name: Option<&str>) -> Self {
        Self {
            bytes,
            name: name.map(str::to_owned),
            kind: None,
        }
    }

    #[cfg(any(feature = "doc", feature = "xls", feature = "ppt", feature = "rtf"))]
    pub(crate) fn legacy_picture(
        bytes: Vec<u8>,
        name: Option<&str>,
        kind: &'static str,
    ) -> Result<Self> {
        let bytes = if kind == "dib" && !bytes.starts_with(b"BM") {
            crate::format::bitmap::bmp(&bytes).ok_or_else(|| {
                Error::new(
                    Code::CorruptFile,
                    "cannot read the DIB header or color table",
                )
            })?
        } else {
            bytes
        };
        let mut data = Self::new(bytes, name);
        if kind == "pict" {
            data.kind = Some("pict");
        }
        Ok(data)
    }

    fn filename(&self, node: &Node<'_>) -> String {
        let ext = self.kind.unwrap_or_else(|| extension(&self.bytes));
        if let Some(name) = self.name.as_deref().and_then(basename)
            && (node.kind() != ElementKind::Picture
                || name.rsplit_once('.').is_some_and(|(_, suffix)| {
                    suffix.eq_ignore_ascii_case(ext)
                        || (ext == "bin" && picture_suffix(suffix))
                        || (ext == "jpg" && suffix.eq_ignore_ascii_case("jpeg"))
                        || (ext == "tif" && suffix.eq_ignore_ascii_case("tiff"))
                }))
        {
            return name;
        }
        let path = node.path().to_string();
        let stem = path.trim_start_matches('/').replace('/', "-");
        format!("{}.{ext}", basename(&stem).as_deref().unwrap_or("embedded"))
    }
}

pub(crate) fn basename(name: &str) -> Option<String> {
    let name = name.rsplit(['/', '\\']).next()?.trim_matches([' ', '.']);
    if name.is_empty() {
        return None;
    }
    let stem = name.split('.').next()?.trim_end().to_ascii_uppercase();
    let device = matches!(
        stem.as_str(),
        "CON" | "NUL" | "AUX" | "PRN" | "CONIN$" | "CONOUT$"
    ) || stem
        .strip_prefix("COM")
        .or_else(|| stem.strip_prefix("LPT"))
        .is_some_and(|n| {
            n.len() == 1 && n.as_bytes()[0].is_ascii_digit() || matches!(n, "¹" | "²" | "³")
        });
    let mut safe = name.replace(|c:char| {
        c.is_control() || "<>:\"|?*".contains(c)
            || matches!(c, '\u{ad}' | '\u{61c}' | '\u{200b}'..='\u{200f}' | '\u{202a}'..='\u{202e}' | '\u{2060}'..='\u{206f}' | '\u{feff}')
    }, "_");
    if device {
        safe.insert(0, '_');
    }
    if safe.len() > 200 {
        let suffix = safe
            .rfind('.')
            .filter(|&i| safe.len() - i <= 32)
            .unwrap_or(safe.len());
        let end = safe.floor_char_boundary(200 - (safe.len() - suffix));
        safe.replace_range(end..suffix, "");
    }
    Some(safe.trim_end_matches([' ', '.']).to_owned())
}

// For an unrecognised picture, keep only known image extensions. A
// signature we do recognise still takes precedence over the stored name.
fn picture_suffix(suffix: &str) -> bool {
    ["emz", "wdp", "heic"]
        .iter()
        .any(|s| suffix.eq_ignore_ascii_case(s))
}

fn extension(bytes: &[u8]) -> &'static str {
    match bytes {
        [0x89, b'P', b'N', b'G', ..] => "png",
        [0xff, 0xd8, ..] => "jpg",
        [b'G', b'I', b'F', b'8', ..] => "gif",
        [b'B', b'M', ..] => "bmp",
        [b'I', b'I', 42, 0, ..] | [b'M', b'M', 0, 42, ..] => "tif",
        _ if bytes.starts_with(b"RIFF") && bytes.get(8..12) == Some(b"WEBP") => "webp",
        _ if bytes.starts_with(b"\xd7\xcd\xc6\x9a") || bytes.starts_with(&[1, 0, 9, 0]) => "wmf",
        _ if bytes.get(40..44) == Some(b" EMF") => "emf",
        _ if bytes.starts_with(b"%PDF-") => "pdf",
        _ if bytes.starts_with(b"VCLMTF") || bytes.starts_with(b"SVGDI") => "svm",
        _ if memchr::memmem::find(&bytes[..bytes.len().min(4096)], b"<svg").is_some() => "svg",
        _ if bytes.starts_with(litchi_core::detection::utils::ZIP_SIGNATURE) => "zip",
        _ => "bin",
    }
}

fn payload(
    node: &Node<'_>,
    #[cfg(feature = "xlsx")] workbook: &std::cell::OnceCell<litchi_opc::OpcPackage>,
) -> Result<Content> {
    #[cfg(any(feature = "docx", feature = "pptx"))]
    if node.kind() == ElementKind::Chart {
        let xml = match node {
            #[cfg(feature = "docx")]
            Node::Docx(n) => n.chart_xml()?,
            #[cfg(feature = "pptx")]
            Node::Pptx(n) => n.chart_xml()?,
            _ => None,
        };
        if let Some(bytes) = xml {
            return Ok(Content {
                bytes,
                kind: Some("xml"),
                name: None,
            });
        }
    }
    #[cfg(feature = "odt")]
    if let Node::Odt(n) = node
        && node.kind() == ElementKind::Chart
    {
        return n.content()?.ok_or_else(|| {
            Error::new(
                Code::UnsupportedElement,
                "the ODT chart has no embedded document",
            )
        });
    }
    if !matches!(node.kind(), ElementKind::Picture | ElementKind::Ole) {
        return Err(Error::new(
            Code::UnsupportedElement,
            format!(
                "select a picture or embedded object instead of {}",
                node.path()
            ),
        ));
    }
    let missing = || {
        Error::new(
            Code::UnsupportedElement,
            format!(
                "{} has no readable embedded file. Select an embedded picture or object",
                node.path()
            ),
        )
    };
    let data = match node {
        #[cfg(feature = "docx")]
        Node::Docx(n) => n.content()?,
        #[cfg(feature = "pptx")]
        Node::Pptx(n) => n.content()?,
        #[cfg(feature = "xlsx")]
        Node::Xlsx(n) => n.content(workbook)?,
        #[cfg(feature = "xlsb")]
        Node::Xlsb(n) => n.content()?,
        #[cfg(feature = "doc")]
        Node::Doc(n) => n.content()?,
        #[cfg(feature = "ppt")]
        Node::Ppt(n) => n.content()?,
        #[cfg(feature = "xls")]
        Node::Xls(n) => n.content()?,
        #[cfg(feature = "rtf")]
        // RTF already unpacked the object. Its enclosed file may be empty
        // or itself contain a compound file.
        Node::Rtf(n) if node.kind() == ElementKind::Ole => return n.content()?.ok_or_else(missing),
        #[cfg(feature = "rtf")]
        Node::Rtf(n) => n.content()?,
        #[cfg(feature = "ods")]
        Node::Ods(n) => n.content()?,
        #[cfg(feature = "odt")]
        Node::Odt(n) => n.content()?,
        #[cfg(feature = "odp")]
        Node::Odp(n) => n.content()?,
        _ => None,
    }
    .filter(|data| !data.bytes.is_empty())
    .ok_or_else(missing)?;
    #[cfg(any(
        feature = "doc",
        feature = "docx",
        feature = "pptx",
        feature = "ppt",
        feature = "odp",
        feature = "xlsx"
    ))]
    if node.kind() == ElementKind::Ole {
        return package::unpack(data);
    }
    Ok(data)
}

#[cfg(any(feature = "pptx", feature = "xlsx", feature = "xlsb"))]
impl Content {
    pub(crate) fn eager(p: &litchi_opc::OpcPackage, uri: &litchi_opc::PackURI) -> Result<Self> {
        let part = p.get_part(uri)?;
        part.ensure_payload()?;
        Ok(Self::new(part.blob().to_vec(), Some(uri.as_str())))
    }
    pub(crate) fn source(
        p: &litchi_opc::SourceBackedPackage,
        uri: &litchi_opc::PackURI,
    ) -> Result<Self> {
        Ok(Self::new(
            p.part(uri)?.data()?.as_bytes().to_vec(),
            Some(uri.as_str()),
        ))
    }
}

#[cfg(any(
    feature = "doc",
    feature = "ppt",
    feature = "xls",
    feature = "rtf",
    feature = "odp",
    feature = "docx",
    feature = "pptx",
    feature = "xlsx"
))]
pub(crate) fn damaged(error: impl std::fmt::Display) -> Error {
    Error::new(Code::CorruptFile, error.to_string())
}

#[cfg(test)]
mod tests {
    use super::{basename, extension};

    #[test]
    fn vector_file_types_include_starview_and_xml_prologs() {
        assert_eq!(extension(b"VCLMTF"), "svm");
        assert_eq!(extension(b"<?xml version='1.0'?><svg/>"), "svg");
    }

    #[test]
    #[cfg(feature = "docx")]
    fn only_known_picture_suffixes_survive_unknown_bytes() {
        let doc =
            crate::open("../../test-data/microsoft-office/word/word-visual-objects.docx").unwrap();
        let pic = doc.query("picture").unwrap().next().unwrap().unwrap();
        for ext in ["emz", "WDP", "heic", "exe"] {
            let name = format!("image.{ext}");
            let content = super::Content::new(vec![1, 2, 3], Some(&name));
            let result = content.filename(&pic);
            if ext == "exe" {
                assert!(result.ends_with(".bin"));
            } else {
                assert_eq!(result, name);
            }
            let png = super::Content::new(b"\x89PNG".to_vec(), Some(&name));
            assert!(png.filename(&pic).ends_with(".png"));
        }
    }

    #[test]
    fn keep_one_safe_component() {
        assert_eq!(
            basename(r"C:\Folder\..\report.txt").as_deref(),
            Some("report.txt")
        );
        assert_eq!(basename("../../a:b?.txt").as_deref(), Some("a_b_.txt"));
        assert_eq!(basename("NUL.txt").as_deref(), Some("_NUL.txt"));
        assert_eq!(basename(".."), None);
    }
}
