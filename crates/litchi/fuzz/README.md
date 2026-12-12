# litchi fuzz targets

| Target | Purpose |
| --- | --- |
| `open_bytes` | Open ordinary Office bytes and read the unified surface. |
| `roundtrip_ole` | Round-trip legacy DOC, XLS and PPT inputs. |
| `roundtrip_ooxml` | Round-trip DOCX, XLSX, XLSB and PPTX inputs. |
| `convert_office` | Convert documents within the Word, spreadsheet and presentation families and reopen the results. |
| `parse_iwork` | Open Pages, Numbers and Keynote packages and read their contents. |
| `office_batch` | Apply short metadata and content edits to Word, Excel and PowerPoint files and reopen them. |
| `office_container_limits` | Open, save and convert Office files at their directory and expanded-size limits. |
| `office_zip_framing` | Open, save and convert Office and OpenDocument files whose ZIP headers disagree with each other. |
| `office_cfb_tables` | Open, save and convert Word, Excel and PowerPoint compound files with broken sector chains and directory links. |
| `markup_limits` | Check XML and RTF group limits at and just above their boundaries. |
| `ods_repeat_limits` | Open OpenDocument spreadsheets whose row and column repeat counts sit around the sheet maxima. |
| `biff_range_limits` | Open, save and convert Excel workbooks whose cell-range records disagree with their cells. |
| `package_limits` | Open, publish and convert generated Word packages with different sizes and entry layouts. |
| `compound_workbook` | Check directory, sector-table and sheet-count limits on compound Excel workbooks. |
| `odf_grid_limits` | Check XML limits and repeated rows and columns in OpenDocument spreadsheets. |
| `rtf_group_limits` | Check the exact event budget for repeated, nested RTF paragraphs. |
| `sheet_formulas` | Write and recalculate small arithmetic formulas in XLS, XLSB and XLSX workbooks. |
| `open_limited` | Open arbitrary bytes under tight limits, then read, recalculate, edit and save. |

```sh
cargo +nightly fuzz run <target>
```
