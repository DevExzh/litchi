# Image Conversion Feature Matrix

✅ Supported · 🟡 Partial · ❌ Unsupported · N/A Not applicable

## Inputs and outputs

| Feature | Status |
|---|---|
| EMF to SVG | ✅ |
| EMF to PNG, JPEG, and WebP | ✅ |
| EMF+ (including dual EMF+/EMF metafiles) to SVG, PNG, JPEG, and WebP | 🟡 |
| WMF, with or without placeable header, to SVG | ✅ |
| WMF to PNG, JPEG, and WebP | ✅ |
| PICT version 1, version 2, and extended version 2 to SVG | ✅ |
| PICT to PNG, JPEG, and WebP | ✅ |
| Compressed OfficeArt metafile BLIPs | ✅ |
| DIB, PNG, JPEG, and TIFF BLIPs to PNG, JPEG, and WebP | ✅ |
| Automatic output selection (SVG, or PNG for bitmap-only metafiles) | ✅ |
| Resizing to a requested width or height | ✅ |

## EMF, EMF+, and WMF records

| Feature | Status |
|---|---|
| Classic EMF drawing, state, and object records | ✅ |
| Classic EMF metadata and query records (validated, no drawing) | ✅ |
| `EMR_WIDENPATH`, `EMR_EXTFLOODFILL`, `EMR_DRAWESCAPE`, `EMR_EXTESCAPE`, `EMR_NAMEDESCAPE` | ❌ |
| WMF drawing, state, and object records | ✅ |
| WMF control records (validated, no drawing) | ✅ |
| EMF+ drawing, state, and object records | ✅ |
| EMF+ complex brushes, effects, some clip combinations, and curve approximation | 🟡 |
| EMF+ reserved MultiFormat records | ❌ |
| EMF+-only metafiles containing `GetDC` | ❌ |
| Escape and driver payload execution | ❌ |

## Bitmaps

| Feature | Status |
|---|---|
| DIB CORE, INFO, V4, and V5 headers | ✅ |
| 1/4/8/16/24/32-bit pixels and indexed palettes | ✅ |
| RGB, RLE4, RLE8, and bitfields compression | ✅ |
| Embedded PNG and JPEG bitmaps | ✅ |
| Top-down images and alpha | ✅ |
| Crop, mirror, and stretch | ✅ |
| `AlphaBlend` and `TransparentBlt` | ✅ |
| Device-dependent `Bitmap16` sources | ❌ |
| CMYK bitmaps | ❌ |
| Unsupported bitmap masks | ❌ |

## Raster operations and brushes

| Feature | Status |
|---|---|
| Solid, hatch, monochrome pattern, and DIB pattern brushes | ✅ |
| ROP2 mix modes independent of the destination | ✅ |
| ROP2 mix modes that read the destination | ❌ |
| XOR fill brackets | ✅ |
| ROP3 constants, brush fills, and source copies | ✅ |
| Composed mask and image blits | ✅ |
| ROP3 operations that depend on the destination | 🟡 |

## Text and pens

| Feature | Status |
|---|---|
| `ExtTextOut` glyph placement, including vertical and double-byte text | ✅ |
| Font heights and pen widths through world transform and page mapping | ✅ |
| Cosmetic and zero-width pens | ✅ |
| Symbol fonts mapped to Unicode | ✅ |
| Font substitution with metric-compatible families in raster output | ✅ |
| Text given as font glyph indices | 🟡 |
| Text in character sets that cannot be decoded exactly | 🟡 |

## Macintosh PICT

| Feature | Status |
|---|---|
| Pictures with or without the 512-byte file header | ✅ |
| Lines, rectangles, rounded rectangles, ovals, arcs, polygons, and regions | ✅ |
| Pen sizes, patterns, and port colours | ✅ |
| One-bit, dither, and colour pixel patterns | ✅ |
| Text with font, face, size, ratio, and spacing (Mac OS Roman and Symbol) | ✅ |
| Clipping regions and origin changes | ✅ |
| `BitsRect`, `BitsRgn`, `PackBitsRect`, `PackBitsRgn`, `DirectBitsRect`, and `DirectBitsRgn` | ✅ |
| Copy, or, bit-clear, and transparent transfer modes | ✅ |
| QuickTime images using JPEG, PNG, GIF, TIFF, BMP, raw, DIB, or Windows metafile codecs | ✅ |
| QuickTime video codecs and mattes | 🟡 |
| Exclusive-or, inverting, and arithmetic transfer modes | 🟡 |

## Safety

| Feature | Status |
|---|---|
| Configurable input, decoded-size, dimension, pixel, record, and output limits | ✅ |
| External resource loading | ❌ |
