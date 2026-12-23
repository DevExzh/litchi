//! Bounded decoding and rendering for image payloads used by Litchi.
//!
//! OfficeArt BLIP and BStore grammar lives in `litchi-odraw`. This crate is
//! the optional codec layer: it consumes borrowed OfficeArt image views and
//! performs decompression, file adaptation, rasterization, and encoding.

// quick-xml's checked attribute iteration is quadratic on hostile tags; read
// attributes through `BytesStartExt` (workspace `clippy.toml`).
#![cfg_attr(not(test), deny(clippy::disallowed_methods))]
// `zerocopy` derives generate non-ASCII helper identifiers for the packed EMF
// record definitions. Rust only permits this lint allowance at crate scope.
#![allow(non_ascii_idents)]

mod codec;
pub mod density;
pub mod dib;
pub mod emf;
pub mod emfplus;
mod file;
pub mod frame;
pub mod metafile_bitmap;
pub mod pict;
mod raster;
pub mod svg;
pub mod svg_utils;
mod text_charset;
pub mod wmf;

pub use codec::{
    ConversionDiagnostic, ConversionReport, ConvertedFormat, ConvertedImage, InputFormat, Limits,
    Options, OutputFormat, convert, convert_metafile, decode_data, to_jpeg, to_png, to_svg,
    to_webp, validate_bitmap, wmf_with_header,
};
pub use file::Convert;
