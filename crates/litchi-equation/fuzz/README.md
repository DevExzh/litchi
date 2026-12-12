# litchi-equation fuzz targets

| Target | Purpose |
| --- | --- |
| `equation_object` | Write an equation to a compound object and read the equation stream back. |
| `convert_equation` | Convert Office equations between binary, XML and mathematical notation. |
| `parse_equation_object` | Read arbitrary bytes as an OLE equation object. |

```sh
cargo +nightly fuzz run <target>
```
