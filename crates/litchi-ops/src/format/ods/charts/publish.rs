//! One worksheet splice and one package publication for consecutive chart adds.
use super::super::{
    Nav,
    feature_write::{Parent, feature_path, native, sheet_name},
    node::Item,
};
use super::{
    Code, Commit, Data, Error, Feature, Ods, OdsOwner, Result, SemanticLimits, create, paths, write,
};
use crate::{
    NewNode, PathArg, Placement,
    transaction::{Error as TransactionError, LimitKind},
};
use litchi_core::selector::Path;
use litchi_ods::advanced::sheet_features::charts::Frame;

pub(crate) struct Appends {
    base: Ods,
    sheet: u32,
    offset: usize,
    frames: Vec<Frame>,
    bytes: usize,
}

impl Appends {
    fn new(base: &Ods, sheet: u32) -> Result<Self> {
        Ok(Self {
            base: base.clone(),
            sheet,
            offset: paths(base, sheet)?.len(),
            frames: Vec::new(),
            bytes: 0,
        })
    }
    pub(in crate::format::ods) fn append(
        base: &Ods,
        run: &mut Option<Box<Self>>,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Path<'static>>> {
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Ok(None);
        }
        let parent = crate::path::resolve::get(&Nav::new(base), parent)?;
        if !matches!(parent.item(), Item::Sheet(_)) {
            return Ok(None);
        }
        let sheet = parent.sheet_position();
        if let Some(current) = run {
            if current.sheet != sheet {
                return Ok(None);
            }
            return current.push(node, limits).map(Some);
        }
        let mut next = Self::new(base, sheet)?;
        let path = next.push(node, limits)?;
        *run = Some(Box::new(next));
        Ok(Some(path))
    }
    #[inline(never)]
    fn push(&mut self, node: &NewNode<'_>, limits: &SemanticLimits) -> Result<Path<'static>> {
        let frame = create::frame(&self.base, self.sheet, node.props(), limits)?;
        let observed = self.bytes.saturating_add(frame.xml.len());
        if observed > limits.max_staged_bytes() {
            return Err(TransactionError::Limit {
                kind: LimitKind::StagedBytes,
                observed,
                maximum: limits.max_staged_bytes(),
            }
            .into());
        }
        let index = self.offset + self.frames.len();
        self.frames.push(frame);
        self.bytes = observed;
        Ok(feature_path(self.sheet, "chart", Some(index)))
    }

    /// Publish every chart, or tell which one is the first that cannot be.
    #[cold]
    pub(in crate::format::ods) fn commit(
        self,
        limits: &SemanticLimits,
    ) -> std::result::Result<Commit, (Error, usize)> {
        let (mut good, mut bad) = (0, self.frames.len());
        let mut error = match self.publish(bad, limits) {
            Ok(commit) => return Ok(commit),
            Err(error) => error,
        };
        // Size and count limits can stop a later chart than the first.
        while bad - good > 1 {
            let count = good + (bad - good) / 2;
            match self.publish(count, limits) {
                Ok(_) => good = count,
                Err(e) => (bad, error) = (count, e),
            }
        }
        Err((error, bad.saturating_sub(1)))
    }

    fn publish(&self, count: usize, limits: &SemanticLimits) -> Result<Commit> {
        let name = sheet_name(&self.base, self.sheet)?;
        let frames = &self.frames[..count];
        if let OdsOwner::Flat(flat) = self.base.owner() {
            let bytes = flat.append_charts(&name, frames).map_err(native)?;
            return flat_commit(&self.base, Some(bytes), count, limits);
        }
        let mut edit = self.base.leaf_edit()?;
        edit.append_sheet_charts(&name, frames).map_err(native)?;
        write::finish(&self.base, edit, count, limits)
    }
}

pub(in crate::format::ods) fn add(
    file: &Ods,
    parent: &Parent,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    if parent.reference.is_some() {
        return Err(Error::new(
            Code::UnsupportedType,
            "add charts under a sheet",
        ));
    }
    let mut run = Appends::new(file, parent.sheet)?;
    let path = run.push(node, limits)?;
    let commit = run.commit(limits).map_err(|(error, _)| error)?;
    Ok((commit, path))
}

#[cold]
pub(in crate::format::ods) fn remove(
    file: &Ods,
    sheet: u32,
    feature: &Feature,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let Data::Chart(chart, None) = &feature.data else {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "chart axes cannot be removed",
        ));
    };
    let index = feature.index as usize;
    if let OdsOwner::Flat(flat) = file.owner() {
        return flat_commit(
            file,
            Some(
                flat.edit_chart(sheet as usize, index, None)
                    .map_err(native)?,
            ),
            1,
            limits,
        );
    }
    let path = &chart.object.path;
    let occurrence = paths(file, sheet)?
        .iter()
        .take(index)
        .filter(|p| p.as_ref() == Some(path))
        .count();
    let mut edit = file.leaf_edit()?;
    edit.remove_sheet_chart(&sheet_name(file, sheet)?, path, occurrence)
        .map_err(native)?;
    write::finish(file, edit, 1, limits)
}

#[inline(never)]
pub(super) fn flat_commit(
    file: &Ods,
    bytes: Option<Vec<u8>>,
    operations: usize,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let changed = bytes.is_some();
    let snapshot_bytes = bytes.as_ref().map_or(0, |b| {
        file.flat_bytes()
            .map_or(0, <[u8]>::len)
            .saturating_add(b.len())
    });
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(TransactionError::Limit {
            kind: LimitKind::SnapshotBytes,
            observed: snapshot_bytes,
            maximum: limits.max_snapshot_bytes(),
        }
        .into());
    }
    let after = match bytes {
        Some(bytes) => Ods::from_flat(
            bytes,
            &crate::OpenOptions::new().odf_options(file.odf_options()),
        )?
        .with_origin(file.origin()),
        None => file.clone(),
    };
    Ok(Commit {
        before: file.clone(),
        after,
        operations,
        snapshot_bytes,
        patch: write::Patch::Flat(changed),
    })
}
