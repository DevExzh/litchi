# litchi-imgconv fuzz targets

| Target | Purpose |
| --- | --- |
| `emf_svg` | Convert EMF pictures to SVG. |
| `emf_png` | Convert EMF pictures to PNG. |
| `wmf_svg` | Convert WMF pictures to SVG. |
| `wmf_png` | Convert WMF pictures to PNG. |
| `pict_png` | Convert PICT pictures to PNG. |
| `pict_convert` | Render PICT pictures to PNG at their original width or a requested width. |
| `pict_svg` | Convert PICT pictures to SVG. |
| `bitmap_op` | Draw an EMF or WMF bitmap record or a bitmap brush. |
| `blip_convert` | Parse, decode and convert one OfficeArt picture record. |
| `odraw_scan` | Scan and look up OfficeArt picture records in a picture store. |
| `emfplus_stream` | Iterate a bare EMF+ record stream. |
| `emfplus_render` | Render an EMF+ payload to SVG, alone and embedded in an EMF. |
| `dib_decode` | Decode a packed device-independent bitmap. |

```sh
cargo +nightly fuzz run <target>
```
