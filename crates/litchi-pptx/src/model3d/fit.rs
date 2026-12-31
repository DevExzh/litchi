//! Fit the transformed bounds of a glTF scene to the PowerPoint camera.
use super::glb::{document, index, invalid, list, unsupported};
use crate::Result;
use serde_json::Value;

type Point = [f64; 3];
type Matrix = [[f64; 4]; 3];
const IDENTITY: Matrix = [[1., 0., 0., 0.], [0., 1., 0., 0.], [0., 0., 1., 0.]];
const EMU_PER_METRE: f64 = 36_000_000.;

fn numbers<const N: usize>(value: &Value) -> Result<[f64; N]> {
    let mut out = [0.; N];
    fill(value, &mut out)?;
    Ok(out)
}

fn fill(value: &Value, out: &mut [f64]) -> Result<()> {
    let Some(values) = value.as_array().filter(|v| v.len() == out.len()) else {
        return Err(invalid(
            "missing or invalid GLB transform or POSITION bounds",
        ));
    };
    for (slot, n) in out.iter_mut().zip(values) {
        *slot = n
            .as_f64()
            .ok_or_else(|| invalid("non-numeric GLB transform or POSITION bound"))?;
    }
    Ok(())
}

// Float32 exporters can round the homogeneous row of an inverse bind matrix.
fn affine(m: &[f64; 16]) -> bool {
    m[3].abs() <= 1e-4 && m[7].abs() <= 1e-4 && m[11].abs() <= 1e-4 && (m[15] - 1.).abs() <= 1e-4
}

fn transform(node: &Value) -> Result<Matrix> {
    if let Some(matrix) = node.get("matrix") {
        let m = numbers::<16>(matrix)?;
        // PowerPoint ignores the matrix when its last row is not exact.
        if [m[3], m[7], m[11], m[15]] != [0., 0., 0., 1.]
            || ["translation", "rotation", "scale"]
                .iter()
                .any(|k| node.get(k).is_some())
        {
            return Err(invalid("invalid GLB node matrix"));
        }
        // glTF stores the matrix in column-major order.
        return Ok(std::array::from_fn(|i| {
            std::array::from_fn(|j| m[j * 4 + i])
        }));
    }
    let t = node
        .get("translation")
        .map(numbers)
        .transpose()?
        .unwrap_or([0.; 3]);
    let s = node
        .get("scale")
        .map(numbers)
        .transpose()?
        .unwrap_or([1.; 3]);
    let [x, y, z, w] = node
        .get("rotation")
        .map(numbers)
        .transpose()?
        .unwrap_or([0., 0., 0., 1.]);
    if (x * x + y * y + z * z + w * w - 1.).abs() > 0.001 {
        return Err(invalid("invalid GLB rotation quaternion"));
    }
    // Local points are scaled, rotated by the quaternion, then translated.
    let mut m = [
        [
            1. - 2. * (y * y + z * z),
            2. * (x * y - z * w),
            2. * (x * z + y * w),
            t[0],
        ],
        [
            2. * (x * y + z * w),
            1. - 2. * (x * x + z * z),
            2. * (y * z - x * w),
            t[1],
        ],
        [
            2. * (x * z - y * w),
            2. * (y * z + x * w),
            1. - 2. * (x * x + y * y),
            t[2],
        ],
    ];
    for row in &mut m {
        for (v, k) in row.iter_mut().zip(s) {
            *v *= k;
        }
    }
    Ok(m)
}

fn compose(parent: Matrix, local: Matrix) -> Matrix {
    parent.map(|r| {
        std::array::from_fn(|j| {
            r[0] * local[0][j]
                + r[1] * local[1][j]
                + r[2] * local[2][j]
                + if j == 3 { r[3] } else { 0. }
        })
    })
}

// A skin maps the mesh into joint space before the joint's world
// transform. The accessor range was checked against the BIN chunk.
fn inverse_bind(doc: &Value, bin: &[u8], skin: &Value, count: usize, i: usize) -> Result<Matrix> {
    use super::glb::offset;
    let Some(id) = skin.get("inverseBindMatrices") else {
        return Ok(IDENTITY);
    };
    let bad = || invalid("invalid GLB skin inverse bind matrices");
    let a = list(doc, "accessors")?.get(index(id)?).ok_or_else(bad)?;
    if a["type"] != "MAT4" || a["componentType"] != 5126 || index(&a["count"])? < count {
        return Err(bad());
    }
    if a.get("sparse").is_some() {
        return Err(unsupported(
            "Export the GLB skin with dense inverse bind matrices.",
        ));
    }
    let view = list(doc, "bufferViews")?
        .get(index(&a["bufferView"])?)
        .ok_or_else(bad)?;
    let stride = view.get("byteStride").map(index).transpose()?.unwrap_or(64);
    let start = offset(view)? + offset(a)? + i * stride;
    let bytes = bin.get(start..start + 64).ok_or_else(bad)?;
    let mut m = [0.; 16];
    for (slot, raw) in m.iter_mut().zip(bytes.as_chunks::<4>().0) {
        *slot = f64::from(f32::from_le_bytes(*raw));
    }
    if !affine(&m) || !m.iter().all(|v| v.is_finite()) {
        return Err(bad());
    }
    Ok(std::array::from_fn(|r| {
        std::array::from_fn(|c| m[c * 4 + r])
    }))
}

struct Bounds {
    min: Point,
    max: Point,
}

impl Bounds {
    fn include(&mut self, accessor: &Value, world: Matrix) -> Result<()> {
        if accessor["type"] != "VEC3"
            || (accessor.get("bufferView").is_none() && accessor.get("sparse").is_none())
        {
            return Err(invalid("missing GLB POSITION data"));
        }
        let lo: Point = numbers(&accessor["min"])?;
        let hi: Point = numbers(&accessor["max"])?;
        let mut local = [(0., 0.); 3];
        // Each row gives an interval in one world axis. Select each corner
        // component by the sign of its coefficient, including reflections.
        for (i, row) in world.iter().enumerate() {
            let mut low = row[3];
            let mut high = low;
            for j in 0..3 {
                if lo[j] > hi[j] {
                    return Err(invalid("reversed GLB POSITION bounds"));
                }
                let a = lo[j] * row[j];
                let b = hi[j] * row[j];
                low += a.min(b);
                high += a.max(b);
            }
            if !low.is_finite() || !high.is_finite() {
                return Err(invalid("GLB transform overflow"));
            }
            local[i] = (low, high);
        }
        // Even a line can span several world axes after rotation. Require
        // two local dimensions that survive the node's scale as well.
        let dimensions = (0..3)
            .filter(|&j| lo[j] < hi[j] && world.iter().any(|row| row[j] != 0.))
            .count();
        if dimensions < 2 || local.iter().filter(|(lo, hi)| lo < hi).count() < 2 {
            return Ok(());
        }
        for (i, (low, high)) in local.into_iter().enumerate() {
            self.min[i] = self.min[i].min(low);
            self.max[i] = self.max[i].max(high);
        }
        Ok(())
    }
}

/// Normalization of the active scene, independent of the slide frame.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct Fit {
    pub(crate) numerator: i64,
    pub(crate) denominator: i64,
    pub(crate) offset: [i64; 3],
    pub(crate) distance: i64,
}

impl Fit {
    /// Validate a self-contained GLB and measure its rendered scene.
    ///
    /// # Errors
    /// Returns an error for invalid media, external dependencies, an
    /// inconsistent node graph or missing or unrepresentable bounds.
    pub fn read(data: &[u8]) -> Result<Self> {
        let (doc, bin) = document(data)?;
        let nodes = list(&doc, "nodes")?;
        let scenes = list(&doc, "scenes")?;
        let meshes = list(&doc, "meshes")?;
        let accessors = list(&doc, "accessors")?;
        let materials = list(&doc, "materials")?;
        let mut checked = vec![false; materials.len()];
        let mut used_images = vec![false; list(&doc, "images")?.len()];
        let skins = list(&doc, "skins")?;
        let mut worlds = vec![None; if skins.is_empty() { 0 } else { nodes.len() }];
        let mut skinned = Vec::new();
        let mut stack = Vec::new();
        let scene = match doc.get("scene") {
            Some(n) => scenes.get(index(n)?),
            None if scenes.len() > 1 => return Err(unsupported(
                "GLB has multiple scenes without a default. Select a default scene before exporting.",
            )),
            None => scenes.first(),
        }
        .ok_or_else(|| invalid("GLB has no scene at the selected index"))?;
        let roots = list(scene, "nodes")?;
        if roots.is_empty() {
            return Err(invalid(
                "GLB has an empty scene. Export a scene containing a mesh.",
            ));
        }
        super::glb::resources(&doc, bin.len())?;
        for root in roots {
            stack.push((index(root)?, IDENTITY));
        }
        let mut seen = vec![false; nodes.len()];
        let mut bounds = Bounds {
            min: [f64::INFINITY; 3],
            max: [f64::NEG_INFINITY; 3],
        };
        // Reused meshes can multiply a small JSON document into billions
        // of instances. Limit total work, regardless of the graph depth.
        let mut remaining = 1_000_000usize;
        while let Some((id, parent)) = stack.pop() {
            let node = nodes
                .get(id)
                .ok_or_else(|| invalid("invalid GLB node index"))?;
            if std::mem::replace(&mut seen[id], true) {
                return Err(invalid("cyclic or repeated GLB node"));
            }
            let world = compose(parent, transform(node)?);
            if !worlds.is_empty() {
                worlds[id] = Some(world);
            }
            for child in list(node, "children")? {
                stack.push((index(child)?, world));
            }
            if let Some(mesh) = node.get("mesh") {
                let mesh = meshes
                    .get(index(mesh)?)
                    .ok_or_else(|| invalid("invalid GLB mesh index"))?;
                let parts = list(mesh, "primitives")?;
                if parts.is_empty() {
                    return Err(invalid("GLB mesh has no primitives"));
                }
                remaining = remaining
                    .checked_sub(parts.len())
                    .ok_or_else(|| invalid("too many GLB primitive instances"))?;
                for part in parts {
                    // PowerPoint loads materials even on points and lines
                    // that do not contribute to the camera bounds.
                    if let Some(id) = part.get("material") {
                        let i = index(id)?;
                        let material = materials
                            .get(i)
                            .ok_or_else(|| invalid("missing GLB material"))?;
                        if !std::mem::replace(&mut checked[i], true) {
                            super::glb::textures(&doc, material, &mut used_images)?;
                        }
                    }
                    match part.get("mode").map(index).transpose()?.unwrap_or(4) {
                        0..=3 => continue,
                        4..=6 => {},
                        _ => return Err(invalid("invalid GLB primitive mode")),
                    }
                    let position = &part["attributes"]["POSITION"];
                    let accessor = position
                        .as_u64()
                        .and_then(|n| usize::try_from(n).ok())
                        .and_then(|n| accessors.get(n))
                        .ok_or_else(|| invalid("missing GLB POSITION accessor"))?;
                    if let Some(skin) = node.get("skin") {
                        skinned.push((skin, accessor));
                    } else {
                        bounds.include(accessor, world)?;
                    }
                }
            }
        }
        super::glb::images(&doc, bin, &used_images)?;
        // A joint can occur after its mesh. The union encloses every
        // weighted combination without decoding a vertex or weight stream.
        for (id, accessor) in skinned {
            let skin = skins
                .get(index(id)?)
                .ok_or_else(|| invalid("missing GLB skin"))?;
            let joints = list(skin, "joints")?;
            if joints.is_empty() {
                return Err(invalid("GLB skin has no joints"));
            }
            remaining = remaining
                .checked_sub(joints.len())
                .ok_or_else(|| invalid("too many GLB skin joint instances"))?;
            for (i, joint) in joints.iter().enumerate() {
                let world = worlds
                    .get(index(joint)?)
                    .copied()
                    .flatten()
                    .ok_or_else(|| invalid("GLB skin joint is outside the scene"))?;
                let bind = inverse_bind(&doc, bin, skin, joints.len(), i)?;
                bounds.include(accessor, compose(world, bind))?;
            }
        }
        if !bounds.min[0].is_finite() {
            return Err(unsupported(
                "GLB scene has no visible triangles. Export surfaces instead of only points or lines.",
            ));
        }
        let size: Point = std::array::from_fn(|i| bounds.max[i] - bounds.min[i]);
        let side = size.iter().copied().fold(0., f64::max);
        if !(1e-9..=1e9).contains(&side) {
            return Err(invalid("GLB scene has empty or unrepresentable bounds"));
        }
        // PowerPoint normalizes the longest side to a metre. Keep enough
        // precision for large and tiny objects within signed ratio fields.
        // A distant origin can push the centering translation outside
        // signed 32-bit EMUs. Reduce both model and camera distances in
        // that case, preserving the same angular size and rotation.
        let centre: Point = std::array::from_fn(|i| bounds.min[i] + 0.5 * size[i]);
        let furthest = centre.iter().map(|x| x.abs()).fold(0., f64::max);
        let span = side.max(furthest * EMU_PER_METRE / 2_000_000_000.);
        let d = (span * 1e6).clamp(1e6, 1e9).min(span * 1e9).round();
        let n = (d / span).round();
        let unit = EMU_PER_METRE * n / d;
        let mut offset = [0; 3];
        for (i, value) in offset.iter_mut().enumerate() {
            let x = (-centre[i] * unit).round();
            if x.abs() > f64::from(i32::MAX) {
                return Err(invalid(
                    "GLB centre is outside PowerPoint's coordinate range",
                ));
            }
            *value = x as i64;
        }
        // Fit the bounding sphere to the camera's 45 degree field of view.
        let radius = size.iter().map(|v| v * v).sum::<f64>().sqrt() * unit / 2.;
        let distance = (radius / std::f64::consts::FRAC_PI_8.sin()).ceil() as i64;
        // PowerPoint clips geometry within about one millimetre of the camera.
        if distance as f64 - radius < EMU_PER_METRE / 1000. {
            return Err(unsupported(
                "GLB origin is too far from its mesh to fit the camera. Recenter the model before exporting.",
            ));
        }
        Ok(Self {
            numerator: n as i64,
            denominator: d as i64,
            offset,
            distance,
        })
    }

    // Share the exact defaults with the dump's loss check.
    pub(crate) fn scene(self, [ax, ay, az]: [i32; 3], viewport: i64) -> (String, String) {
        let Self {
            numerator,
            denominator,
            offset: [dx, dy, dz],
            distance,
        } = self;
        (
            format!(
                r#"<m:camera><m:pos x="0" y="0" z="{distance}"/><m:up dx="0" dy="36000000" dz="0"/><m:lookAt x="0" y="0" z="0"/><m:perspective fov="2700000"/></m:camera><m:trans><m:meterPerModelUnit n="{numerator}" d="{denominator}"/><m:preTrans dx="{dx}" dy="{dy}" dz="{dz}"/><m:scale><m:sx n="1" d="1"/><m:sy n="1" d="1"/><m:sz n="1" d="1"/></m:scale><m:rot ax="{ax}" ay="{ay}" az="{az}"/><m:postTrans dx="0" dy="0" dz="0"/></m:trans>"#
            ),
            format!(
                r#"<m:objViewport viewportSz="{viewport}"/><m:ambientLight><m:clr><a:scrgbClr r="50000" g="50000" b="50000"/></m:clr><m:illuminance n="500000" d="1000000"/></m:ambientLight><m:ptLight rad="0"><m:clr><a:scrgbClr r="100000" g="75000" b="50000"/></m:clr><m:intensity n="9765625" d="1000000"/><m:pos x="21959998" y="70920001" z="16344003"/></m:ptLight><m:ptLight rad="0"><m:clr><a:scrgbClr r="40000" g="60000" b="95000"/></m:clr><m:intensity n="12250000" d="1000000"/><m:pos x="-37964106" y="51130435" z="57631972"/></m:ptLight><m:ptLight rad="0"><m:clr><a:scrgbClr r="86837" g="72700" b="100000"/></m:clr><m:intensity n="3125000" d="1000000"/><m:pos x="-37739122" y="58056624" z="-34769649"/></m:ptLight>"#
            ),
        )
    }
}
