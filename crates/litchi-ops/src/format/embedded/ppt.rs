//! PowerPoint stores an Office ZIP in a compound file with the application's
//! class and clipboard format. The ZIP itself goes in the Package stream.
use super::{OFFICE, PACKAGE, Result, invalid, office_archive, wrap};
use litchi_cfb::{OleFile, OleWriter};
use litchi_core::FileFormat;
use litchi_core::detection::utils::{OLE2_SIGNATURE, ZIP_SIGNATURE};

struct Class {
    program: &'static str,
    clsid: &'static str,
    name: &'static str,
    clipboard: &'static str,
}

// The program's class identifier, user type and clipboard format in PowerPoint.
// The root class also identifies an existing Office Package without opening its ZIP.
#[rustfmt::skip]
static CLASSES: &[Class] = &[
    Class { program: "Excel.Sheet.12", clsid: "00020830-0000-0000-C000-000000000046", name: "Microsoft Excel Worksheet", clipboard: "ExcelML12" },
    Class { program: "Excel.SheetMacroEnabled.12", clsid: "00020832-0000-0000-C000-000000000046", name: "Microsoft Excel Macro-Enabled Worksheet", clipboard: "ExcelML12" },
    Class { program: "Excel.SheetBinaryMacroEnabled.12", clsid: "00020833-0000-0000-C000-000000000046", name: "Microsoft Excel Binary Worksheet", clipboard: "Biff12" },
    Class { program: "Word.Document.12", clsid: "F4754C9B-64F5-4B40-8AF4-679732AC0607", name: "Microsoft Word Document", clipboard: "MSWordDocx" },
    Class { program: "Word.DocumentMacroEnabled.12", clsid: "18A06B6B-2F3F-4E2B-A611-52BE631B2D22", name: "Microsoft Word Macro-Enabled Document", clipboard: "MSWordDocm" },
    Class { program: "PowerPoint.Show.12", clsid: "CF4F55F4-8F87-4D47-80BB-5808164BB3F8", name: "Microsoft PowerPoint Presentation", clipboard: "MSPresentation" },
    Class { program: "PowerPoint.ShowMacroEnabled.12", clsid: "DC020317-E6E2-4A62-B9FA-B3EFE16626F4", name: "Microsoft PowerPoint Macro-Enabled Presentation", clipboard: "MSPresentation" },
];

impl Class {
    fn store(&self, bytes: Vec<u8>) -> Result<Vec<u8>> {
        let mut writer = OleWriter::new();
        let mut clsid = u128::from_str_radix(&self.clsid.replace('-', ""), 16)
            .map_err(|_| invalid("invalid Office class identifier"))?
            .to_be_bytes();
        // COM stores the first three fields of a GUID little-endian.
        clsid[..4].reverse();
        clsid[4..6].reverse();
        clsid[6..8].reverse();
        writer.set_root_clsid(clsid);
        // CompObjStream ([MS-OLEDS] 2.3.8), with the empty Unicode fields
        // PowerPoint writes for these ASCII names.
        let mut info = b"\x01\x00\xfe\xff\x03\x0a\x00\x00\xff\xff\xff\xff".to_vec();
        info.resize(28, 0);
        for name in [self.name, self.clipboard] {
            info.extend_from_slice(&(name.len() as u32 + 1).to_le_bytes());
            info.extend_from_slice(name.as_bytes());
            info.push(0);
        }
        info.extend_from_slice(&[0, 0, 0, 0, 0xf4, 0x39, 0xb2, 0x71]);
        info.extend_from_slice(&[0; 12]);
        writer.create_stream_owned(&["\u{1}CompObj"], info)?;
        writer.create_stream_owned(&["Package"], bytes)?;
        let mut output = std::io::Cursor::new(Vec::new());
        writer.write_to(&mut output)?;
        Ok(output.into_inner())
    }
}

pub(crate) fn read(source: &str, hint: Option<&str>, maximum: usize) -> Result<(String, Vec<u8>)> {
    let (bytes, _) = super::super::picture_source::read(source, maximum, FileFormat::Ppt)?;
    if bytes.is_empty() {
        return Err(invalid("the file to embed is empty"));
    }
    let (bytes, office) = if bytes.starts_with(ZIP_SIGNATURE) {
        office_archive(bytes)
    } else {
        (bytes, None)
    };
    if let Some(office) = office
        && let Some(class) = CLASSES.iter().find(|c| c.program == office.1)
    {
        return Ok((office.1.to_owned(), class.store(bytes)?));
    }
    if let Some(program) = stored_program(&bytes, hint)? {
        return Ok((program.to_owned(), bytes));
    }
    let name = if source.starts_with("data:") {
        "embedded.bin"
    } else {
        std::path::Path::new(source)
            .file_name()
            .and_then(|n| n.to_str())
            .ok_or_else(|| invalid("the file needs a name"))?
    };
    Ok((PACKAGE.to_owned(), wrap(name, &bytes)?))
}

/// A dump reuses the storage verbatim only if loading it would preserve
/// its program. Never emit a data URI that would get wrapped a second time.
pub(crate) fn stored_program<'a>(bytes: &[u8], hint: Option<&'a str>) -> Result<Option<&'a str>> {
    if !bytes.starts_with(OLE2_SIGNATURE) {
        return Ok(None);
    }
    let Ok(mut ole) = OleFile::open_slice(bytes, Default::default()) else {
        return Ok(None);
    };
    let exists = |name: &str| ole.exists(&[name]);
    let ext = if exists("EncryptedPackage") {
        return Ok(None);
    } else if exists("WordDocument") {
        "doc"
    } else if exists("Workbook") || exists("Book") {
        "xls"
    } else if exists("PowerPoint Document") {
        "ppt"
    } else if exists("\u{1}Ole10Native")
        && ole.root_entry().is_some_and(|r| {
            r.clsid
                .eq_ignore_ascii_case("0003000C-0000-0000-C000-000000000046")
        })
    {
        return Ok(Some(PACKAGE));
    } else {
        if exists("Package") {
            if let Some(class) = ole.root_entry().and_then(|root| {
                CLASSES
                    .iter()
                    .find(|c| root.clsid.eq_ignore_ascii_case(c.clsid))
            }) {
                return Ok(Some(class.program));
            }
            if let Some(office) = office_archive(ole.open_stream(&["Package"])?).1 {
                return Ok(Some(office.1));
            }
        }
        // Only an existing server-specific storage can take a custom
        // program. A plain file needs the Windows Package handler.
        return Ok(hint.filter(|id| {
            !id.eq_ignore_ascii_case(PACKAGE)
                && !OFFICE.iter().any(|o| o.1.eq_ignore_ascii_case(id))
                && ole.root_entry().is_some_and(|r| !r.clsid.is_empty())
        }));
    };
    Ok(OFFICE.iter().find(|o| o.0 == ext).map(|o| o.1))
}
