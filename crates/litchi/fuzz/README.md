# litchi fuzz targets

| Target | Purpose |
| --- | --- |
| `open_bytes` | Open ordinary Office bytes and read the unified surface. |
| `roundtrip_ole` | Round-trip legacy DOC, XLS and PPT inputs. |
| `roundtrip_ooxml` | Round-trip DOCX, XLSX, XLSB and PPTX inputs. |
| `convert_office` | Convert documents within the Word, spreadsheet and presentation families and reopen the results. |
| `parse_iwork` | Open Pages, Numbers and Keynote packages and read their contents. |
| `office_batch` | Apply short metadata and content edits to Word, Excel and PowerPoint files and reopen them. |
| `package_limits` | Check the input size limit against generated Word packages. |
| `sheet_formulas` | Write and recalculate small arithmetic formulas in XLS, XLSB and XLSX workbooks. |

```sh
cargo +nightly fuzz run <target>
```
