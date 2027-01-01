# Errors and limits

## Errors

Every failure of the unified API is one `litchi::Error`. It carries:

- a stable `Code`; `code().as_str()` is its `snake_case` name, the same name
  the command line and the Python bindings report;
- a message and an optional suggestion (`suggestion()`), such as the cargo
  feature to enable or the property name you probably meant;
- the format involved (`format()`), and for an unrecognized or refused input
  the format that was detected (`detected()`);
- for a batch or transaction, the zero-based item that failed (`item()`);
- the typed error of the format crate that failed, as `leaf()` and as its
  `std::error::Error::source`.

```rust
use litchi::Code;

fn main() {
    let error = litchi::open_bytes(b"plain text".to_vec()).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedFormat);
    assert_eq!(error.code().as_str(), "unsupported_format");
    assert_eq!(error.detected(), None);
}
```

A recognized format whose cargo feature is off is also `unsupported_format`:
`detected()` names it and the suggestion names the feature.

```rust no_run
use litchi::Code;

fn main() -> litchi::Result<()> {
    match litchi::open("notes.pages") {
        Ok(file) => println!("{}", file.text()?),
        Err(error) if error.code() == Code::UnsupportedFormat => {
            println!("detected {:?}", error.detected());
            if let Some(suggestion) = error.suggestion() {
                println!("{suggestion}");
            }
        },
        Err(error) => return Err(error),
    }
    Ok(())
}
```

### Codes

| Code | Meaning |
|---|---|
| `file_not_found` | The path does not exist. |
| `file_locked` | Another process holds the file. |
| `file_exists` | The destination exists and the save was told not to replace it. |
| `file_required` | The operation needs a file path, for example `save()` on a file opened from bytes. |
| `io_error` | Reading or writing failed, or a handle detected a change to a file it still reads. |
| `unsupported_format` | Not an Office file, a format whose cargo feature is off, or a family view of a file of another family. |
| `corrupt_file` | A container, record, XML part or payload is malformed. |
| `invalid_input` | An input document or payload is invalid. |
| `document_protected` | The file is encrypted, signed or edit-protected; the suggestion names the way out (`Locked::unlock`, `Signed::unsign`, `SaveOptions::reencrypt`). |
| `not_found`, `path_not_found` | Nothing is at the requested path. |
| `zero_matches` | A selector matched nothing where a match was required. |
| `out_of_range` | An index or position is outside its collection. |
| `range_target_not_found` | The target of a range operation does not exist. |
| `invalid_path`, `invalid_selector`, `invalid_xpath` | A path, selector or XPath is malformed. |
| `unsupported_path` | The path form is not supported by this format. |
| `bare_selector_rejected` | A bare selector was used where a scoped one is required. |
| `invalid_value` | A property value is invalid for its property. |
| `invalid_argument` | An argument is invalid, including a wrong password for `Locked::unlock`. |
| `missing_property`, `missing_argument` | A required property or argument is missing. |
| `duplicate_name` | A name is already in use. |
| `unsupported_property` | The element does not support the property. |
| `unsupported_element`, `unsupported_type` | The element kind or value type is not supported here. |
| `unsupported_command` | The batch command is not supported. |
| `unsupported_capability` | The format cannot do what was asked: a rendering view mode or an edit the format does not support. |
| `invalid_json`, `corrupt_batch` | A JSON or batch payload is malformed. |
| `validation_error` | The result failed validation. |
| `output_too_large` | The output would exceed its size ceiling. |
| `max_depth_exceeded` | Nesting exceeded its depth ceiling. |
| `merge_not_exact` | A template merge could not be applied exactly. |
| `refresh_failed` | Derived content could not be refreshed. |
| `limit_exceeded` | A resource limit was exceeded. Retrying with the same limits fails again; raise the limit only for trusted input. |
| `cancelled` | The caller cancelled the operation. |
| `stale_preview` | A chart edit succeeded. Save the DOCX or PPTX in Office to refresh its fallback picture. For PPT, open and save the embedded chart. |
| `internal_error` | An allocation failure or a broken internal invariant. |

An unedited, source-backed DOCX, PPTX or XLSX can report `io_error` if the
source changes. A committed edit can still save its own snapshot. Saving at
the original path overwrites intervening changes. See [Saving](saving.md)
for the temporary storage used by DOCX and PPTX edits.

## Read limits

Every reader is bounded: input size, archive members, decompressed sizes,
XML nesting depth, record counts and similar resources all have finite
ceilings, so a hostile file fails with `limit_exceeded` instead of exhausting
memory. The defaults suit ordinary desktop documents. `OpenOptions` tightens
or raises them per open; plain `open` needs none.

```rust
use litchi::{Code, OpenOptions};

fn main() {
    let options = OpenOptions::new().max_input_bytes(16);
    let error = litchi::open_bytes_with(vec![0_u8; 1024], &options).unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
}
```

| `OpenOptions` method | Applies to |
|---|---|
| `max_input_bytes` | The physical input, every format. |
| `ooxml_limits` | DOCX, PPTX, XLSX and XLSB packages (`litchi::opc::SourceLimits`). |
| `ooxml_encryption_limits` | Encrypted OOXML packages. |
| `doc` | Legacy Word source limits and leniency (`DocOptions`). |
| `ppt_source_limits` | Legacy PowerPoint. |
| `xls_external_link_limits` | The external-link records a legacy Excel workbook keeps: linked workbooks, their sheet names and cached cell values (`litchi::xls::ExternalLinkLimits`). Opening the workbook from a path or from bytes applies them, and edits, conversions and validation of the workbook keep them. |
| `rtf_options` | RTF source limits and repair policy. |
| `odf_options` | Every OpenDocument format. |
| `pages_options`, `keynote_options`, `numbers_options` | Apple iWork. |
| `source_mode` | `SourceMode::Auto` (read lazily from the retained input where supported) or `SourceMode::Eager` (load everything at open). |
| `execution` | A caller-owned execution context whose cancellation token stops the open with `cancelled`. |

Each limits type has a checked builder; a profile whose ceilings contradict
each other is refused when it is built. When an option raises the exceeded
bound, the error's `remedy()` is `Remedy::RaiseLimit`, its suggestion names
the option, and `limit_option()` returns it as a `LimitOption` for the bounds
the Python bindings and the command line spell in their own terms.

```rust
use litchi::OpenOptions;
use litchi::opc::SourceLimits;

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let limits = SourceLimits::builder().max_part_bytes(8 << 20)?.build()?;
    let options = OpenOptions::new().ooxml_limits(limits);
    let _ = options;
    Ok(())
}
```

## Edit limits

Transactions, batches, imports, merges and refreshes are bounded too: the
number of operations, the retained snapshots and the bytes an edit stages.
The forms without options use `EditOptions::default()`; the `_with_options`
forms (`edit_with_options`, `batch_with_options`, `import_with_options`, ...)
take an `EditOptions` with other `litchi::transaction::SemanticLimits`.
