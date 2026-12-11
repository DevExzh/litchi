# litchi-imgconv fuzz targets

| Target | Purpose |
| --- | --- |
| `emf_svg` | Convert EMF bytes to SVG and to PNG. |
| `emf_png` | Convert EMF bytes to SVG and to PNG. |
| `wmf_svg` | Convert WMF bytes to SVG and to PNG. |
| `wmf_png` | Convert WMF bytes to SVG and to PNG. |
| `pict_png` | Convert PICT bytes to SVG and PNG through each PICT entry point. |
| `pict_convert` | Convert PICT bytes to SVG and PNG through each PICT entry point. |
| `pict_svg` | Convert PICT bytes to SVG and PNG through each PICT entry point. |
| `bitmap_op` | Draw an EMF or WMF bitmap record or a bitmap brush. |
| `blip_convert` | Parse, decode and convert one OfficeArt picture record. |
| `odraw_scan` | Scan and look up OfficeArt picture records in a picture store. |
| `emfplus_stream` | Iterate a bare EMF+ record stream. |
| `emfplus_render` | Render an EMF+ payload to SVG, alone and embedded in an EMF. |
| `dib_decode` | Decode a packed device-independent bitmap. |

```sh
cargo +nightly fuzz run <target>
```
