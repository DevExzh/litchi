# Security model

Litchi is meant to read untrusted files. These are the guarantees it gives
and the choices it leaves to you.

## Active content is inert

Litchi never executes or activates anything a document contains: macros and
VBA projects, ActiveX controls, OLE objects, embedded documents, DDE links,
field codes, scripts, actions or external links. Such content is kept as
inert data when a file is edited and saved, and some of it can be inspected
(for example VBA source with the `vba-inspection` feature), but it is never
run.

Embedded fonts are inert data too: reading, preserving or replacing one never
installs it or loads it into a renderer. Embedding a font (the `fonts`
features) follows the font's own embedding-license flags and refuses
restricted and bitmap-only fonts.

Litchi makes no network requests. External link targets are reported, never
fetched. The `WEBSERVICE` formula function (the `web-functions` feature)
fetches only through a transport that the caller supplies, and returns an
error value without one.

## Bounded reading

Formats are detected from the content; a file name can make `open` refuse
an input, never read it as another format (see
[What the file name changes](reading.md#what-the-file-name-changes)). Every
reader has finite ceilings on input size, decompressed size, archive
members, XML nesting depth, record counts and similar resources, so a
malicious file fails with `limit_exceeded` rather than exhausting memory or
time. `OpenOptions` can tighten those ceilings for hostile or multi-tenant
input; see [Errors and limits](errors-and-limits.md#read-limits). The
ceilings are Litchi's own safety policy, not limits defined by the file
format specifications.

XML that Litchi writes, including XML supplied through the
[raw layer](raw-parts.md), must be well-formed UTF-8 with a single root
element and no DTD, and must stay within the package's size limits.

## Encrypted files

An encrypted input opens as `File::Locked`. Every read and edit of it fails
with `document_protected` until `Locked::unlock` (the `encryption` feature)
consumes the handle with the password. Passwords never pass through
`OpenOptions`. The `Password` type is not `Clone`, prints as
`Password([REDACTED])` and clears its memory when dropped.

```rust
use litchi::{File, Password};

fn main() -> litchi::Result<()> {
    let file = match litchi::open("../../test-data/poi/test-data/document/password_password_cryptoapi.doc")? {
        File::Locked(locked) => {
            println!("{:?} encrypted with {:?}", locked.format(), locked.encryption());
            // A wrong password fails with `invalid_argument`.
            locked.unlock(Password::new("password".to_owned()))?
        },
        file => file,
    };
    println!("{}", file.text()?);
    Ok(())
}
```

For DOCX, XLSX, PPTX and XLSB, the unlocked file and its edits share
the password until the last snapshot or patch using it is dropped. The
same edit commands work as on the inner package, including batches.
Document and sheet restrictions still apply. Dumps contain readable
content and omit the password. See [Saving](saving.md#encrypted-and-signed-files)
to change or remove the password.

The CLI (`--password-env NAME`), Rust (`Locked::unlock`) and Python
(`File.unlock`) share the following support for password-to-open files.
Each format keeps its usual limits on what can be read, edited and dumped.

| Format | Open, get, dump | Set, add, remove, batch | Save with same password | Change or remove password |
|---|---|---|---|---|
| DOCX | Yes | Yes | Yes | Yes |
| XLSX | Yes | Yes | Yes | Yes |
| PPTX | Yes | Yes | Yes | Yes |
| XLSB | Yes | Yes | Yes | Yes |
| DOC | Yes | No | Unchanged copy | No |
| XLS | Yes | No | No | No |
| PPT | Yes | No | No | No |

```rust
use litchi::{File, Password};

# fn main() -> litchi::Result<()> {
let path = "../../test-data/microsoft-office/excel/excel-encrypted.xlsb";
let File::Locked(locked) = litchi::open(path)? else {
    panic!("expected the password-protected Excel fixture");
};
let workbook = locked.unlock(Password::new("OfficeFixture42!".to_owned()))?;
assert!(workbook.text()?.contains("EXCEL_ENCRYPTED_011"));
assert!(matches!(litchi::open_bytes(workbook.to_bytes()?)?, File::Locked(_)));
# Ok(())
# }
```

## Signed files

A signed OOXML or legacy binary file opens as `File::Signed`. It reads like
any other file; nothing is verified when it opens. So that no edit can strip
a signature silently, editing a signed file requires removing the signature
explicitly first with `Signed::unsign`.

```rust
use litchi::File;

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/poi/test-data/xmldsign/hello-world-signed.docx")?;
    println!("{}", file.text()?); // reads the signed content
    if let File::Signed(signed) = file {
        println!("signature in the {:?} container", signed.origin());
        let unsigned: File = signed.unsign();
        assert!(!unsigned.is_signed());
    }
    Ok(())
}
```

## Edits never half-apply

Write verbs, transactions and atomic batches either apply completely or not
at all, and the input `File` is never modified. A save to a path replaces
the destination atomically; a failed save leaves it unchanged.
