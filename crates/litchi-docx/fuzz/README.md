# litchi-docx fuzz targets

| Target | Purpose |
| --- | --- |
| `parse_docx` | Read Word packages and their document text. |
| `tail_append` | Append content to a Word document and check the saved package. |
| `source_backed_tail_append_stream` | Stream appended paragraphs from an existing Word package. |
| `sequential_ingress` | Open a Word package from a sequential reader. |
| `direct_properties` | Read and change direct paragraph and run properties. |
| `formatting` | Edit Word paragraph and run formatting. |

```sh
cargo +nightly fuzz run <target>
```
