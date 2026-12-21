//! Additional worksheet chart properties. Existing summaries keep their
//! original parser, including its handling of unsupported chart families.

use crate::error::{Code, Error, Result};
use crate::format::chart::{LazySummary, Summary};
use crate::node::{Value, spec::PropSpec};
use crate::props::Props;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{Scalar, ValueType};
use litchi_sheet::drawing::plot::{Axis, Change, Properties, Series};
use sha2::{Digest, Sha256};
use std::{borrow::Cow, sync::Arc};

#[derive(Debug)]
pub(crate) struct Part {
    summary: LazySummary,
    pub(crate) digest: [u8; 32],
    properties: Option<Properties>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Field {
    Visible,
    MajorGridlines,
    MinorGridlines,
    MajorUnit,
    MinorUnit,
    Format,
    Marker,
    MarkerSize,
    MarkerColor,
    LineWidth,
    LineDash,
}
const fn field(name: &'static str, ty: ValueType, field: Field) -> Entry<Field> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::Set(field),
        constraint: Constraint::None,
        clear: false,
    }
}
const AXIS: Table<Field, 6, 0> = Table::new(
    [
        field("visible", ValueType::Bool, Field::Visible),
        field("majorGridlines", ValueType::Bool, Field::MajorGridlines),
        field("minorGridlines", ValueType::Bool, Field::MinorGridlines),
        field("majorUnit", ValueType::Number, Field::MajorUnit),
        field("minorUnit", ValueType::Number, Field::MinorUnit),
        field("format", ValueType::Text, Field::Format),
    ],
    [],
);
const SERIES: Table<Field, 6, 0> = Table::new(
    [
        field("marker", ValueType::Text, Field::Marker),
        field("markerSize", ValueType::Int, Field::MarkerSize),
        field("markerColor", ValueType::Text, Field::MarkerColor),
        Entry::read(PropSpec::new("smooth", ValueType::Bool)),
        field("lineWidth", ValueType::Number, Field::LineWidth),
        field("lineDash", ValueType::Text, Field::LineDash),
    ],
    [],
);

pub(crate) const fn extend(base: &[PropSpec], axis: bool) -> [PropSpec; 10] {
    let extra = if axis {
        AXIS.readable()
    } else {
        SERIES.readable()
    };
    [
        base[0], base[1], base[2], base[3], extra[0], extra[1], extra[2], extra[3], extra[4],
        extra[5],
    ]
}

fn text(value: &Option<String>) -> Option<Value<'_>> {
    value.as_deref().map(|s| Value::Text(Cow::Borrowed(s)))
}
fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid chart formatting property")
}
fn positive(value: Scalar<'_>) -> Result<f64> {
    let v = match value {
        Scalar::Int(i) => i as f64,
        Scalar::Number(n) => n,
        _ => return Err(invalid()),
    };
    if !(1e-12..=1e12).contains(&v) {
        return Err(invalid());
    }
    Ok(v)
}
impl Part {
    pub(crate) fn new(xml: Vec<u8>, properties: Option<Properties>) -> Self {
        Self {
            properties,
            digest: Sha256::digest(&xml).into(),
            summary: LazySummary::new(xml),
        }
    }
    pub(crate) fn get(&self) -> Result<&Arc<Summary>> {
        self.summary.get()
    }

    pub(crate) fn axis(&self, id: u32, index: usize) -> Option<Value<'_>> {
        let a = self.properties.as_ref()?.axes.get(&id)?;
        match index {
            4 => a.visible.map(Value::Bool),
            5 => a.major_gridlines.map(Value::Bool),
            6 => a.minor_gridlines.map(Value::Bool),
            7 => a.major_unit.and_then(Value::number),
            8 => a.minor_unit.and_then(Value::number),
            9 => text(&a.format),
            _ => None,
        }
    }
    pub(crate) fn series(&self, id: u32, index: usize) -> Option<Value<'_>> {
        let s = self.properties.as_ref()?.series.get(&id)?;
        match index {
            4 => text(&s.marker),
            5 => s.marker_size.map(|v| Value::Int(v.into())),
            6 => s
                .marker_color
                .map(|[r, g, b]| Value::Text(Cow::Owned(format!("#{r:02X}{g:02X}{b:02X}")))),
            7 => s.smooth.map(Value::Bool),
            8 => s
                .line_width
                .and_then(|w| Value::number(f64::from(w) / 12_700.0)),
            9 => text(&s.line_dash),
            _ => None,
        }
    }

    pub(crate) fn change(
        &self,
        axis: bool,
        child: u32,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Change>> {
        let table = if axis { &AXIS } else { &SERIES };
        // Mixed assignments and free-form formats use the shared axis editor.
        if axis
            && props.iter().any(|(k, v)| {
                table.lookup(k.as_str()).is_none()
                    || k.as_str().eq_ignore_ascii_case("format")
                        && !matches!(
                            v.as_text(),
                            Some(
                                "General"
                                    | "0"
                                    | "0.0"
                                    | "0.00"
                                    | "#,##0"
                                    | "#,##0.00"
                                    | "0%"
                                    | "0.0%"
                                    | "0.00%"
                            )
                        )
            })
        {
            return Ok(None);
        }
        if !props
            .iter()
            .any(|(key, _)| table.lookup(key.as_str()).is_some())
        {
            return Ok(None);
        }
        let unavailable = || {
            Error::new(
                Code::UnsupportedCapability,
                "the chart has no unique editable plot child of this kind",
            )
        };
        let extra = self.properties.as_ref().ok_or_else(unavailable)?;
        let summary = self.get()?;
        let mut a = Axis::default();
        let mut s = Series::default();
        let mut seen = [false; 6];
        let mut observed = size_of::<Change>();
        for (key, value) in props.iter() {
            let Some((i, e)) = table.lookup(key.as_str()) else {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "set plot formatting separately from other chart properties",
                )
                .with_property_wire(key.as_str().to_owned()));
            };
            if let Access::Set(Field::MajorUnit | Field::MinorUnit) = e.access {
                summary
                    .axes
                    .get(child as usize)
                    .ok_or_else(unavailable)?
                    .require_numeric(e.spec.name)?;
            }
            if std::mem::replace(&mut seen[i], true) {
                return Err(
                    Error::new(Code::InvalidArgument, "duplicate chart property")
                        .with_property_wire(e.spec.name),
                );
            }
            observed = observed.saturating_add(
                value
                    .as_text()
                    .map_or_else(|| value.to_string().len(), str::len),
            );
            if observed > limits.max_staged_bytes() {
                return Err(Error::from(crate::transaction::Error::Limit {
                    kind: LimitKind::StagedBytes,
                    observed,
                    maximum: limits.max_staged_bytes(),
                }));
            }
            e.prepare(Operation::Set,value,|field,scalar|{
                let v=scalar.ok_or_else(invalid)?;
                if let (Some(raw),Scalar::Bool(_))=(value.as_text(),v) && !matches!(raw,"true"|"false"|"0"|"1"){return Err(invalid());}
                if let (Some(raw),Scalar::Number(_) | Scalar::Int(_))=(value.as_text(),v) && raw.trim()!=raw{return Err(invalid());}
                match (field,v){
                    (Field::Visible,Scalar::Bool(v))=>a.visible=Some(v),
                    (Field::MajorGridlines,Scalar::Bool(v))=>a.major_gridlines=Some(v),
                    (Field::MinorGridlines,Scalar::Bool(v))=>a.minor_gridlines=Some(v),
                    (Field::MajorUnit,v)=>a.major_unit=Some(positive(v)?),
                    (Field::MinorUnit,v)=>a.minor_unit=Some(positive(v)?),
                    (Field::Format,Scalar::Text(v))=>a.format=Some(v.to_owned()),
                    (Field::Marker,Scalar::Text(v))=>s.marker=Some(v.to_owned()),
                    (Field::MarkerSize,Scalar::Int(v @ 2..=72))=>s.marker_size=Some(u8::try_from(v).map_err(|_|invalid())?),
                    (Field::MarkerColor,Scalar::Text(v))=>{
                        let hex=v.strip_prefix('#').unwrap_or(v);
                        if hex.len()!=6 || !hex.bytes().all(|c|c.is_ascii_hexdigit()){return Err(invalid());}
                        let [_,r,g,b]=u32::from_str_radix(hex,16).map_err(|_|invalid())?.to_be_bytes();
                        s.marker_color=Some([r,g,b]);
                    },
                    (Field::LineWidth,v)=>{
                        let width=positive(v)?*12_700.0;
                        if !(1.0..=20_116_800.0).contains(&width)||(width.round()-width).abs()>1e-6{return Err(invalid());}
                        #[allow(clippy::cast_possible_truncation,clippy::cast_sign_loss,reason="the integral EMU width is positive and within the DrawingML limit")]
                        let emu=width.round() as u32;
                        s.line_width=Some(emu);
                    },
                    (Field::LineDash,Scalar::Text(v))=>s.line_dash=Some(v.to_owned()),
                    _=>return Err(invalid()),
                }
                Ok(())
            }).map_err(|err|err.with_property_wire(e.spec.name))?;
        }
        if axis {
            let id = summary.axes.get(child as usize).ok_or_else(unavailable)?.id;
            if !extra.axes.contains_key(&id) {
                return Err(unavailable());
            }
            Ok(Some(Change::Axis(id, a)))
        } else {
            let id = summary
                .series
                .get(child as usize)
                .ok_or_else(unavailable)?
                .index;
            if !extra.series.contains_key(&id) {
                return Err(unavailable());
            }
            Ok(Some(Change::Series(id, s)))
        }
    }
}
