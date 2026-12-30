//! Bounded local files and base64 data URIs for picture and media insertion.
#[cfg(any(feature = "xlsx", feature = "pptx"))]
pub(crate) mod dump;

use crate::{
    Code, Error, Result,
    transaction::{self, LimitKind},
};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;

pub(super) fn read(
    src: &str,
    maximum: usize,
    format: FileFormat,
) -> Result<(Vec<u8>, Option<&str>)> {
    let error = |code, reason: &'static str| {
        Error::new(code, reason)
            .with_format(format)
            .with_property_wire("src")
    };
    let check = |observed| {
        if observed <= maximum {
            return Ok(());
        }
        if format == FileFormat::Ods {
            return Err(error(Code::InvalidValue, "the image is too large"));
        }
        Err(transaction::Error::Limit {
            kind: LimitKind::StagedBytes,
            observed,
            maximum,
        }
        .into())
    };
    let Some(data) = src.strip_prefix("data:") else {
        return Ok((super::picture_bytes(src, maximum, check)?, None));
    };
    let (header, payload) = data.split_once(',').ok_or_else(|| {
        error(
            Code::InvalidValue,
            "a data URI needs a comma before its payload",
        )
    })?;
    let header = header.strip_suffix(";base64").ok_or_else(|| {
        let code = if format == FileFormat::Odp {
            Code::InvalidValue
        } else {
            Code::UnsupportedCapability
        };
        error(code, "only base64 data URIs are accepted")
    })?;
    let payload = payload.trim();
    let padding = payload.len() - payload.trim_end_matches('=').len();
    check((payload.len() / 4 * 3).saturating_sub(padding.min(2)))?;
    let bytes = STANDARD
        .decode(payload)
        .map_err(|_| error(Code::InvalidValue, "the data URI payload is not base64"))?;
    let media = header.split(';').next().filter(|v| !v.is_empty());
    Ok((bytes, media))
}
