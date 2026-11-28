# litchi-imgconv fuzzing

This fuzz package exercises the metafile and bitmap conversion pipeline under small resource budgets.

| Target | Purpose |
| --- | --- |
| `emf_svg`, `emf_png` | Convert EMF bytes to SVG and to PNG. |
| `wmf_svg`, `wmf_png` | Convert WMF bytes to SVG and to PNG. |
| `pict_svg`, `pict_png`, `pict_convert` | Convert PICT bytes to SVG and PNG through each PICT entry point. |
| `blip_convert` | Parse, decode and convert one OfficeArt picture record. |
| `odraw_scan` | Scan and look up OfficeArt picture records in a picture store. |
| `emfplus_stream` | Iterate a bare EMF+ record stream. |
| `emfplus_render` | Render an EMF+ payload to SVG, alone and embedded in an EMF. |
| `bitmap_op` | Draw an EMF or WMF bitmap record or a bitmap brush. |
| `dib_decode` | Decode a packed device-independent bitmap. |

Run from this directory:

```sh
cargo +nightly fuzz run <target>
```
