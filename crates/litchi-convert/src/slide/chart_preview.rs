//! The display picture of a Graph OLE frame. EMF retains vector marks and
//! Unicode labels even when the receiving application has no Graph server.

use super::model::chart::{Kind, Spec};
use litchi_imgconv::Limits;

const WIDTH: i32 = 640;
const HEIGHT: i32 = 360;
const COLORS: [[u8; 3]; 6] = [
    [68, 114, 196],
    [237, 125, 49],
    [112, 173, 71],
    [165, 165, 165],
    [255, 192, 0],
    [91, 155, 213],
];

struct Metafile {
    bytes: Vec<u8>,
    records: u32,
    limit: usize,
    max_records: usize,
}

impl Metafile {
    fn new(limits: &Limits) -> Option<Self> {
        let limit = limits.max_output_bytes.min(limits.max_encoded_bytes);
        if limit < 88 {
            return None;
        }
        let mut file = Self {
            bytes: Vec::new(),
            records: 0,
            limit,
            max_records: limits.max_records,
        };
        // EMR_HEADER with bounds in pixels, frame in hundredths of a millimeter.
        file.record(
            1,
            &[
                0,
                0,
                WIDTH,
                HEIGHT,
                0,
                0,
                WIDTH * 2540 / 96,
                HEIGHT * 2540 / 96,
                0x464d4520,
                0x10000,
                0,
                0,
                3,
                0,
                0,
                0,
                WIDTH,
                HEIGHT,
                WIDTH * 254 / 960,
                HEIGHT * 254 / 960,
            ],
        )?;
        file.record(18, &[1])?; // transparent text background
        Some(file)
    }

    fn begin(&mut self, kind: u32, size: usize) -> Option<()> {
        let total = self.bytes.len().checked_add(size)?;
        if total > self.limit
            || total > u32::MAX as usize
            || self.records as usize >= self.max_records
        {
            return None;
        }
        self.bytes.try_reserve(size).ok()?;
        self.bytes.extend_from_slice(&kind.to_le_bytes());
        self.bytes
            .extend_from_slice(&u32::try_from(size).ok()?.to_le_bytes());
        self.records += 1;
        Some(())
    }

    fn words(&mut self, values: &[i32]) {
        for value in values {
            self.bytes.extend_from_slice(&value.to_le_bytes());
        }
    }

    fn record(&mut self, kind: u32, values: &[i32]) -> Option<()> {
        self.begin(kind, 8 + 4 * values.len())?;
        self.words(values);
        Some(())
    }

    fn text(&mut self, x: i32, y: i32, value: &str) -> Option<()> {
        let units = value.encode_utf16().count();
        let size = (76usize.checked_add(units.checked_mul(2)?)? + 3) & !3;
        let end = self.bytes.len().checked_add(size)?;
        self.begin(84, size)?; // EMR_EXTTEXTOUTW, no separate character advances
        self.words(&[
            0,
            0,
            WIDTH,
            HEIGHT,
            1,
            1f32.to_bits() as i32,
            1f32.to_bits() as i32,
            x,
            y,
            i32::try_from(units).ok()?,
            76,
            0,
            0,
            0,
            WIDTH,
            HEIGHT,
            0,
        ]);
        for ch in value.encode_utf16() {
            self.bytes.extend_from_slice(&ch.to_le_bytes());
        }
        self.bytes.resize(end, 0);
        Some(())
    }

    fn color(&mut self, rgb: [u8; 3]) -> Option<()> {
        let color = i32::from_le_bytes([rgb[0], rgb[1], rgb[2], 0]);
        self.record(39, &[1, 0, color, 0])?; // EMR_CREATEBRUSHINDIRECT
        self.record(38, &[2, 0, 2, 0, color])?; // EMR_CREATEPEN
        self.record(37, &[1])?;
        self.record(37, &[2])
    }

    fn release_color(&mut self) -> Option<()> {
        self.record(37, &[i32::MIN])?; // WHITE_BRUSH
        self.record(37, &[i32::MIN + 7])?; // BLACK_PEN
        self.record(40, &[1])?;
        self.record(40, &[2])
    }

    fn line(&mut self, x: i32, y: i32, end_x: i32, end_y: i32) -> Option<()> {
        self.record(27, &[x, y])?;
        self.record(54, &[end_x, end_y])
    }

    fn finish(mut self) -> Option<Vec<u8>> {
        self.record(14, &[0, 0, 20])?;
        let size = self.bytes.len() as u32;
        self.bytes[48..52].copy_from_slice(&size.to_le_bytes());
        self.bytes[52..56].copy_from_slice(&self.records.to_le_bytes());
        Some(self.bytes)
    }
}

pub(super) fn render(spec: &Spec, limits: &Limits) -> Option<Vec<u8>> {
    let mut file = Metafile::new(limits)?;
    file.record(43, &[0, 0, WIDTH - 1, HEIGHT - 1])?;
    if let Some(title) = spec.title() {
        file.text(45, 8, title)?;
    }
    match spec.variant().kind {
        Kind::Pie | Kind::Doughnut => pie(&mut file, spec)?,
        Kind::Scatter | Kind::Column | Kind::Bar | Kind::Line | Kind::Area | Kind::Combo => {
            plot(&mut file, spec)?
        },
        _ => return None,
    }
    file.finish()
}

fn pie(file: &mut Metafile, spec: &Spec) -> Option<()> {
    let values = &spec.series().first()?.values;
    let largest = values.iter().map(|v| v.abs()).fold(0.0, f64::max);
    if largest == 0.0 || !largest.is_finite() {
        return None;
    }
    let sum: f64 = values.iter().map(|v| v.abs() / largest).sum();
    let mut angle = -std::f64::consts::FRAC_PI_2;
    for (i, value) in values.iter().enumerate() {
        if *value == 0.0 {
            continue;
        }
        let delta = value.abs() / largest / sum * std::f64::consts::TAU;
        let steps = (delta * 20.0).ceil() as usize;
        let count = steps + 2;
        file.color(COLORS[i % COLORS.len()])?;
        file.begin(3, 28 + count * 8)?; // EMR_POLYGON
        file.words(&[50, 40, 350, 340, count as i32, 200, 190]);
        for n in 0..=steps {
            let t = angle + delta * n as f64 / steps.max(1) as f64;
            file.words(&[
                200 + (t.cos() * 150.).round() as i32,
                190 + (t.sin() * 150.).round() as i32,
            ]);
        }
        angle += delta;
        if i < 14 {
            let y = 48 + (i as i32) * 20;
            file.record(43, &[380, y, 392, y + 12])?;
            if let Some(label) = spec.categories().get(i) {
                file.text(400, y, label)?;
            }
        }
        file.release_color()?;
    }
    if spec.variant().kind == Kind::Doughnut {
        file.record(42, &[125, 115, 275, 265])?;
    }
    Some(())
}

fn plot(file: &mut Metafile, spec: &Spec) -> Option<()> {
    let series = spec.series();
    let count = series.iter().map(|s| s.values.len()).max()?.max(1);
    let scale = series
        .iter()
        .flat_map(|s| &s.values)
        .map(|v| v.abs())
        .fold(0.0, f64::max);
    let scale = if scale == 0.0 { 1.0 } else { scale };
    if !scale.is_finite() {
        return None;
    }
    let (low, high) = series
        .iter()
        .flat_map(|s| &s.values)
        .fold((0.0_f64, 0.0_f64), |(lo, hi), v| {
            (lo.min(v / scale), hi.max(v / scale))
        });
    let unit = |v: f64| (v / scale - low) / (high - low).max(f64::EPSILON);
    let y = |v: f64| 300 - (250.0 * unit(v)) as i32;
    let key = spec.variant().kind;
    let xs = if key == Kind::Scatter {
        Some(
            spec.categories()
                .iter()
                .map(|s| s.parse::<f64>().ok().filter(|v| v.is_finite()))
                .collect::<Option<Vec<_>>>()?,
        )
    } else {
        None
    };
    let (xmin, xmax) = xs
        .iter()
        .flatten()
        .fold((f64::INFINITY, f64::NEG_INFINITY), |(lo, hi), &v| {
            (lo.min(v), hi.max(v))
        });
    file.line(52, 47, 52, 300)?;
    file.line(52, y(0.), 610, y(0.))?;
    for (i, s) in series.iter().enumerate() {
        file.color(
            s.color
                .map_or(COLORS[i % COLORS.len()], |color| color.rgb().channels()),
        )?;
        let mut last = None;
        for (n, &v) in s.values.iter().enumerate() {
            let center = 52 + ((n as f64 + 0.5) * 550.0 / count as f64) as i32;
            let point_y = y(v);
            match if key == Kind::Combo {
                spec.series_kind(i)
            } else {
                key
            } {
                Kind::Column | Kind::Bar => {
                    let fraction = (i as f64 + 0.12) / series.len() as f64;
                    let left = 52 + ((n as f64 + fraction) * 550.0 / count as f64) as i32;
                    let width = (450 / (count.saturating_mul(series.len()).max(1))).max(1) as i32;
                    if key == Kind::Bar {
                        let top = 50 + ((n as f64 + fraction) * 250.0 / count as f64) as i32;
                        let x = 52 + (unit(v) * 550.0) as i32;
                        let zero = 52 + (unit(0.0) * 550.0) as i32;
                        file.record(
                            43,
                            &[zero.min(x), top, zero.max(x), top + (width / 2).max(1)],
                        )?;
                    } else {
                        file.record(
                            43,
                            &[left, point_y.min(y(0.)), left + width, point_y.max(y(0.))],
                        )?;
                    }
                },
                Kind::Scatter => {
                    let v = *xs.as_ref()?.get(n)?;
                    let x = 52 + ((v - xmin) / (xmax - xmin).max(f64::EPSILON) * 550.0) as i32;
                    file.record(42, &[x - 2, point_y - 2, x + 2, point_y + 2])?;
                },
                _ => {
                    if let Some((x, y)) = last {
                        file.line(x, y, center, point_y)?;
                    }
                    file.record(42, &[center - 2, point_y - 2, center + 2, point_y + 2])?;
                    last = Some((center, point_y));
                },
            }
        }
        if i < 5 {
            let x = 54 + i as i32 * 110;
            file.record(43, &[x, 335, x + 9, 344])?;
            file.text(x + 12, 333, &s.name)?;
        }
        file.release_color()?;
    }
    if key != Kind::Scatter && key != Kind::Bar {
        let stride = count.div_ceil(6).max(1);
        for (n, label) in spec.categories().iter().enumerate().step_by(stride) {
            file.text(
                52 + ((n as f64 + 0.2) * 550.0 / count as f64) as i32,
                305,
                label,
            )?;
        }
    }
    Some(())
}
