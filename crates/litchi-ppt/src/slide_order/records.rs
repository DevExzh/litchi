//! Persisted-record rewrites staged by element edits.
//!
//! Comments, hyperlinks and table-cell text live in records the slide-order
//! root does not otherwise model: the slide's `___PPT10` programmable tag, a
//! shape's `OfficeArtClientData` and `ClientTextbox`, and the live document's
//! `ExObjListContainer`. An element edit computes the complete replacement
//! of each record it changes from the exact source bytes of that record; this
//! module publishes those replacements in one append-only user edit, proves
//! that every replaced record reads back byte-exactly and that the slide list
//! is unchanged, and carries the change through exact, inverse and durable
//! patches. Every record an edit does not name keeps its bytes.

use std::borrow::Cow;
use std::sync::Arc;

use super::{
    Error, PackageError, Position, Result, Snapshot, persisted_object_record, persisted_record,
};

/// The persisted owner one record rewrite replaces.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Owner {
    /// The live `DocumentContainer`.
    Document,
    /// The Office link cache includes producer-specific hashes that cannot
    /// be reconstructed from the URL when reversing a deletion.
    LinkCache,
    /// The root Pictures stream containing delayed OfficeArt BLIPs.
    Pictures,
    /// A first BLIP creates this stream. Its inverse restores absence.
    NewPictures,
    /// The slide at this position of the artifact's own slide list.
    Slide(Position),
    /// The persisted record with this persist identifier, such as a master.
    Persist(u32),
}

/// One complete persisted-record replacement.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Rewrite {
    pub(crate) owner: Owner,
    pub(crate) before: Arc<[u8]>,
    pub(crate) after: Arc<[u8]>,
}

/// The record rewrites of one element edit, published together.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct ElementChange {
    pub(crate) rewrites: Vec<Rewrite>,
}

impl ElementChange {
    /// Undoing an insertion retains its drawing clusters and can remove
    /// an empty slide list left by an old writer. Reproduce that exact
    /// intermediate document for the precondition of the next undo.
    pub(super) fn durable_inverse(
        &self,
        structure: Option<&super::Patch>,
    ) -> std::result::Result<Self, litchi_core::patch::PatchError> {
        let mut inverse = self.inverse();
        if let Some(patch) = structure
            && let Some(doc) = inverse
                .rewrites
                .iter_mut()
                .find(|r| r.owner == Owner::Document)
        {
            let mut edit = patch.after.document.edit();
            let invalid = || litchi_core::patch::PatchError::InvalidText {
                field: "slide-list restoration",
            };
            for change in patch.structural.iter().rev() {
                super::replay_structural_changes(&mut edit, &[super::inverse_structural(change)])
                    .map_err(|_| invalid())?;
            }
            doc.before = edit
                .commit()
                .map_err(|_| invalid())?
                .snapshot()
                .bytes()
                .into();
        }
        Ok(inverse)
    }

    /// The change that restores every record, in reverse order.
    pub(crate) fn inverse(&self) -> Self {
        Self {
            rewrites: self
                .rewrites
                .iter()
                .rev()
                .map(|rewrite| Rewrite {
                    owner: rewrite.owner,
                    before: Arc::clone(&rewrite.after),
                    after: Arc::clone(&rewrite.before),
                })
                .collect(),
        }
    }
}

/// Whether consecutive element edits share one user edit.
#[derive(Debug, Clone, Default)]
pub(super) enum Joined {
    #[default]
    No,
    Next,
    /// The artifact before the staged change of this number, which can take
    /// more rewrites while it is the last one.
    Since(Box<Snapshot>, usize),
}

impl super::Transaction {
    /// Let the element edits that follow share one user edit, and give their
    /// shapes the fonts and inherited styles of a slide of `model`. Each edit
    /// is still checked by itself.
    pub(crate) fn draft_for(&mut self, model: crate::Presentation, slide: Position) {
        if matches!(self.joined, Joined::No) {
            self.joined = Joined::Next;
        }
        self.model = Some((super::OpenedProjection(model), slide));
    }

    /// Publish and record the rewrites of one element edit.
    pub(super) fn publish_element(&mut self, rewrites: Vec<Rewrite>) -> Result<()> {
        let count = self.formatting.len();
        if let (Joined::Since(base, number), Some(super::FormattingChange::Element(last))) =
            (&self.joined, self.formatting.last_mut())
            && *number == count
        {
            let mut all = last.rewrites.clone();
            for rewrite in rewrites {
                match all.iter_mut().find(|r| r.owner == rewrite.owner) {
                    Some(earlier) => earlier.after = rewrite.after,
                    None => all.push(rewrite),
                }
            }
            self.working = publish(base, &all)?;
            last.rewrites = all;
            return Ok(());
        }
        let published = publish(&self.working, &rewrites)?;
        let before = std::mem::replace(&mut self.working, published);
        if !matches!(self.joined, Joined::No) {
            self.joined = Joined::Since(Box::new(before), count + 1);
        }
        self.formatting
            .push(super::FormattingChange::Element(ElementChange { rewrites }));
        Ok(())
    }
}

/// The records an element edit reads: the exact persisted bytes of the
/// selected slide and, when requested, the live document.
pub(crate) struct View<'a> {
    pub(crate) snapshot: &'a Snapshot,
    /// The selected slide's `SlideContainer`.
    pub(crate) slide: Option<SlideRecord<'a>>,
    /// The live `DocumentContainer`.
    pub(crate) document: Option<&'a [u8]>,
}

/// One slide record offered to an element edit.
pub(crate) struct SlideRecord<'a> {
    pub(crate) bytes: &'a [u8],
}

/// The replacements an element edit asks for; `None` keeps the record.
#[derive(Debug, Default)]
pub(crate) struct Replacement {
    pub(crate) slide: Option<Vec<u8>>,
    pub(crate) document: Option<Vec<u8>>,
}

impl Replacement {
    pub(crate) const fn is_noop(&self) -> bool {
        self.slide.is_none() && self.document.is_none()
    }
}

fn owner_persist_id(snapshot: &Snapshot, owner: Owner) -> Result<u32> {
    match owner {
        Owner::Pictures | Owner::NewPictures | Owner::LinkCache => Err(
            super::invalid_durable_patch("expected a persisted record, found a stream"),
        ),
        Owner::Document => Ok(snapshot.document_persist_id),
        Owner::Slide(position) => snapshot
            .document
            .slides()
            .get(position.get())
            .map(|slide| slide.persist_id())
            .ok_or(Error::Refused(super::Refusal::SlideNotFound { position })),
        Owner::Persist(persist_id) => Ok(persist_id),
    }
}

/// The current exact bytes of one owner in `snapshot`.
pub(crate) fn owner_record(snapshot: &Snapshot, owner: Owner) -> Result<Vec<u8>> {
    match owner {
        Owner::Pictures | Owner::NewPictures => super::picture_stream(snapshot),
        Owner::LinkCache => super::records_of(snapshot)?
            .presentation_stream(super::link_cache::STREAM)
            .map(ToOwned::to_owned)
            .ok_or_else(|| super::invalid_durable_patch("missing Office hyperlink cache")),
        Owner::Document => Ok(snapshot.document.bytes().to_vec()),
        Owner::Slide(_) => persisted_record(snapshot, owner_persist_id(snapshot, owner)?),
        Owner::Persist(persist_id) => persisted_object_record(snapshot, persist_id),
    }
}

/// Inserting formatting, proofing or click records shifts later slide-list child indices.
/// Keep the exact slide references, text and every unrelated record.
fn same_outline_content(before: &Snapshot, after: &Snapshot) -> bool {
    fn list(snapshot: &Snapshot) -> Option<&crate::Record> {
        let doc = &snapshot.document;
        doc.record()
            .children
            .get(doc.structure().slide_list_child_index()?)
    }
    let (Some(a), Some(b)) = (list(before), list(after)) else {
        return false;
    };
    let (short, long) = if a.children.len() < b.children.len() {
        (&a.children, &b.children)
    } else {
        (&b.children, &a.children)
    };
    if long.len() - short.len() == 2 && one_click_difference(short, long, before.limits) {
        return true;
    }
    if long.len() >= short.len() + 2 && split_interaction(short, long, before.limits) == Some(true)
    {
        return true;
    }
    if long.len() == short.len() + 1 {
        let at = short.iter().zip(long).take_while(|(a, b)| a == b).count();
        if long[at].record_type == crate::RecordType::TextSpecInfoAtom {
            return long[at + 1..] == short[at..]
                && crate::text_edit::runs::language::valid_insertion(long, at);
        }
    }
    let keep = |r: &&crate::Record| r.record_type != crate::RecordType::StyleTextPropAtom;
    a.children
        .iter()
        .filter(keep)
        .eq(b.children.iter().filter(keep))
}

/// A run inserted through a link can add a second action/range pair to
/// the outline. Reproduce the splice in that body and require byte equality
/// for every record, including those that follow on other slides.
fn split_interaction(
    short: &[crate::Record],
    long: &[crate::Record],
    limits: crate::SourceLimits,
) -> Option<bool> {
    use crate::{RecordType as T, text_edit::runs};
    let first = short.iter().zip(long).position(|(a, b)| a != b)?;
    if !matches!(
        short[first].record_type,
        T::TextBytesAtom | T::TextCharsAtom
    ) {
        return None;
    }
    let header = first.checked_sub(1)?;
    if short[header].record_type != T::TextHeaderAtom {
        return None;
    }
    let end = short[first..]
        .iter()
        .position(|r| matches!(r.record_type, T::TextHeaderAtom | T::SlidePersistAtom))
        .map_or(short.len(), |n| n + first);
    let extra = long.len() - short.len();
    if short[end..] != long[end + extra..] {
        return None;
    }
    let before = &short[header..end];
    let after = &long[header..end + extra];
    let pair = before
        .iter()
        .zip(after)
        .position(|(a, b)| a.record_type == T::TextInteractiveInfoAtom && a != b)?;
    let at = super::read_payload_u32(&after[pair].data, 4).ok()? as usize;
    let next = super::read_payload_u32(&after.get(pair + 2)?.data, 0).ok()? as usize;
    let units = after[1].text().encode_utf16().collect::<Vec<_>>();
    let text = String::from_utf16(units.get(at..next)?).ok()?;
    let encode = |records: &[crate::Record]| {
        let mut bytes = Vec::new();
        for r in records {
            bytes.extend(super::encode_record(r).ok()?);
        }
        Some(bytes)
    };
    let bytes = encode(before)?;
    let records = crate::record_wire::sequence(&bytes).ok()?;
    let expected = runs::replace_run(
        &records,
        at..at,
        &text,
        runs::interaction_limits_for_source(limits),
    )
    .ok()??;
    Some(expected == encode(after)?)
}

/// Verify a single added or removed click and its adjacent UTF-16 range.
/// The requested target is checked separately by the native hyperlink edit.
fn one_click_difference(
    short: &[crate::Record],
    long: &[crate::Record],
    limits: crate::SourceLimits,
) -> bool {
    use crate::RecordType as T;
    let mut at = short.iter().zip(long).take_while(|(a, b)| a == b).count();
    // Two adjacent links can have identical actions but different anchors.
    if at > 0 && long[at - 1].record_type == T::InteractiveInfo {
        at -= 1;
    }
    let pair = &long[at..at + 2];
    if pair[0].record_type != T::InteractiveInfo
        || pair[0].instance != 0
        || pair[1].record_type != T::TextInteractiveInfoAtom
        || pair[1].instance != 0
        || short[at..] != long[at + 2..]
    {
        return false;
    }
    let Some(header) = long[..at]
        .iter()
        .rposition(|r| matches!(r.record_type, T::TextHeaderAtom | T::SlidePersistAtom))
    else {
        return false;
    };
    if long[header].record_type != T::TextHeaderAtom {
        return false;
    }
    let Ok(units) = crate::text_interaction::text_units_from_records(long[header..at].iter())
    else {
        return false;
    };
    crate::text_interaction::TextInteraction::parse_records(
        pair,
        units,
        crate::text_interaction::limits_for_source(limits),
    )
    .is_ok()
}

/// Publish `rewrites` over `snapshot` in one append-only user edit.
///
/// Every rewrite's `before` must be the owner's current exact record. The
/// candidate is reopened, its slide list must equal the source's, and every
/// rewritten owner must read back as exactly its `after` bytes.
pub(crate) fn publish(snapshot: &Snapshot, rewrites: &[Rewrite]) -> Result<Snapshot> {
    let mut editor = crate::embedded::object::Editor::open_records_arc_with_limit(
        snapshot.shared_bytes(),
        snapshot.limits.max_package_bytes,
        snapshot.limits,
    )?;
    let mut related = None;
    for rewrite in rewrites {
        if matches!(
            rewrite.owner,
            Owner::Pictures | Owner::NewPictures | Owner::LinkCache
        ) {
            let stream = if rewrite.owner == Owner::LinkCache {
                super::link_cache::STREAM
            } else {
                "Pictures"
            };
            let added = rewrite.owner == Owner::NewPictures;
            let expected = if added && rewrite.before.is_empty() {
                None
            } else {
                Some(rewrite.before.as_ref())
            };
            if related.is_some() || editor.presentation_stream(stream) != expected {
                return Err(PackageError::Corrupted(
                    "PPT stream changed before publication".into(),
                )
                .into());
            }
            let path = editor.presentation_stream_path(stream);
            if added && rewrite.after.is_empty() {
                editor.undo_pictures_stream();
            } else {
                editor.replace_presentation_stream(stream, rewrite.after.to_vec())?;
            }
            related = Some((path, Cow::Borrowed(rewrite.after.as_ref())));
            continue;
        }
        let persist_id = owner_persist_id(snapshot, rewrite.owner)?;
        if rewrite.before.is_empty()
            && matches!(rewrite.owner, Owner::Persist(_))
            && matches!(
                crate::RecordType::from(crate::record_wire::record_type(&rewrite.after)?),
                crate::RecordType::Notes | crate::RecordType::ExternalOleObjectStg
            )
        {
            editor.insert_persisted_record(persist_id, rewrite.after.to_vec())?;
            continue;
        }
        if editor.persisted_record(persist_id)?.as_slice() != &*rewrite.before {
            return Err(PackageError::Corrupted(
                "PPT element record changed before publication".into(),
            )
            .into());
        }
        if rewrite.after.is_empty()
            && matches!(rewrite.owner, Owner::Persist(_))
            && crate::record_wire::record_type(&rewrite.before)?
                == crate::RecordType::ExternalOleObjectStg.as_u16()
        {
            editor.remove_persisted_record(persist_id)?;
        } else {
            editor.replace_persisted_record(persist_id, rewrite.after.to_vec())?;
        }
    }
    if !rewrites.iter().any(|r| r.owner == Owner::LinkCache)
        && let Some(document) = rewrites.iter().find(|r| r.owner == Owner::Document)
        && let Some(source) = editor.presentation_stream(super::link_cache::STREAM)
        && let Some(updated) =
            super::link_cache::update(source, &document.before, &document.after, &snapshot.limits)?
    {
        let path = editor.presentation_stream_path(super::link_cache::STREAM);
        editor.replace_presentation_stream(super::link_cache::STREAM, updated.clone())?;
        related = Some((path, Cow::Owned(updated)));
    }
    let bytes = editor.finish()?;
    if rewrites.iter().any(|r| r.owner == Owner::NewPictures) {
        // A first picture adds the Pictures stream. Its contents are
        // independently checked against the staged rewrite below.
        super::validate_unrelated_picture_publication(snapshot.bytes(), &bytes)?;
    } else {
        crate::font::validate_streams(
            snapshot.bytes(),
            &bytes,
            related
                .as_ref()
                .map(|(path, bytes)| (path.as_slice(), bytes.as_ref())),
        )?;
    }
    let published = Snapshot::from_bytes_with_options(bytes, snapshot.open_options())?;
    if published.document.slides() != snapshot.document.slides()
        && !same_outline_content(snapshot, &published)
    {
        return Err(PackageError::Corrupted(
            "PPT element publication changed the slide list".into(),
        )
        .into());
    }
    // One look at the stored records of the slides serves all of them.
    let mut stored = None;
    for rewrite in rewrites {
        let after = if matches!(rewrite.owner, Owner::Slide(_) | Owner::Persist(_))
            && !published.has_signature
        {
            let editor = match &mut stored {
                Some(editor) => editor,
                stored => stored.insert(super::records_of(&published)?),
            };
            let id = owner_persist_id(&published, rewrite.owner)?;
            if rewrite.after.is_empty() && editor.source_record(id).is_err() {
                continue;
            }
            editor.persisted_record(id)?
        } else {
            owner_record(&published, rewrite.owner)?
        };
        if after.as_slice() != &*rewrite.after {
            return Err(PackageError::Corrupted(
                "PPT element record did not read back exactly".into(),
            )
            .into());
        }
    }
    Ok(published)
}

/// The durable operation of one element change: each owner's record SHA-256
/// before the change and its replacement as a blob.
pub(crate) fn durable_operation(
    limits: litchi_core::patch::PatchLimits,
    change: &ElementChange,
    blobs: &mut litchi_core::patch::BlobBundle,
) -> std::result::Result<litchi_core::patch::PatchOperation, litchi_core::patch::PatchError> {
    let mut records = Vec::with_capacity(change.rewrites.len());
    for rewrite in &change.rewrites {
        let blob = blobs.insert_shared(Arc::clone(&rewrite.after))?;
        records.push(serde_json::json!({
            "owner": owner_label(rewrite.owner),
            "before_sha256": super::artifact_hash(&rewrite.before),
            "after": blob.as_hex(),
        }));
    }
    litchi_core::patch::PatchOperation::new(
        limits,
        "presentation.element-records.set",
        "records",
        std::collections::BTreeMap::new(),
        serde_json::Value::Array(records),
    )
}

fn owner_label(owner: Owner) -> String {
    match owner {
        Owner::LinkCache => "link-cache".to_owned(),
        Owner::Pictures => "pictures".to_owned(),
        Owner::NewPictures => "new-pictures".to_owned(),
        Owner::Document => "document".to_owned(),
        Owner::Slide(position) => format!("slide:{}", position.get()),
        Owner::Persist(persist_id) => format!("persist:{persist_id}"),
    }
}

fn parse_owner(label: &str) -> Result<Owner> {
    if label == "link-cache" {
        return Ok(Owner::LinkCache);
    }
    if label == "new-pictures" {
        return Ok(Owner::NewPictures);
    }
    if label == "pictures" {
        return Ok(Owner::Pictures);
    }
    if label == "document" {
        return Ok(Owner::Document);
    }
    if let Some(persist_id) = label.strip_prefix("persist:") {
        return persist_id
            .parse::<u32>()
            .ok()
            .map(Owner::Persist)
            .ok_or_else(|| super::invalid_durable_patch("element record owner is malformed"));
    }
    label
        .strip_prefix("slide:")
        .and_then(|position| position.parse::<usize>().ok())
        .map(|position| Owner::Slide(Position::new(position)))
        .ok_or_else(|| super::invalid_durable_patch("element record owner is malformed"))
}

/// Apply one durable element-record operation.
pub(crate) fn apply_durable(
    snapshot: &Snapshot,
    operation: &litchi_core::patch::PatchOperation,
    blobs: &litchi_core::patch::BlobBundle,
) -> Result<Snapshot> {
    if !operation.preconditions.is_empty() || operation.target != "records" {
        return Err(super::invalid_durable_patch(
            "element-record operation has an unexpected target or precondition",
        ));
    }
    let records = operation
        .value
        .as_array()
        .ok_or_else(|| super::invalid_durable_patch("element records must be an array"))?;
    let mut rewrites = Vec::with_capacity(records.len());
    for record in records {
        let field = |name: &str| {
            record
                .get(name)
                .and_then(serde_json::Value::as_str)
                .ok_or_else(|| super::invalid_durable_patch("element record field is missing"))
        };
        let owner = parse_owner(field("owner")?)?;
        let before = if matches!(owner, Owner::Persist(_))
            && field("before_sha256")? == super::artifact_hash(&[])
        {
            // Insertion checks that the identifier is absent.
            Vec::new()
        } else {
            owner_record(snapshot, owner)?
        };
        if super::artifact_hash(&before) != field("before_sha256")? {
            return Err(PackageError::InvalidFormat(
                "PPT durable element-record precondition does not match. Recreate the patch from the original presentation".into(),
            )
            .into());
        }
        let after = super::blob_by_hex(blobs, field("after")?)
            .ok_or_else(|| super::invalid_durable_patch("element record blob is missing"))?;
        rewrites.push(Rewrite {
            owner,
            before: Arc::from(before),
            after: Arc::from(after),
        });
    }
    if snapshot.has_signature {
        return Err(Error::Refused(super::Refusal::Signed));
    }
    publish(snapshot, &rewrites)
}

/// Bound the recursive relationship reader and writer before a structural
/// edit. Client data and text boxes contain nested PPT records even when
/// their OfficeArt headers describe atoms.
pub(super) fn check_drawing(drawing: &[u8], limits: crate::SourceLimits) -> Result<usize> {
    inspect_shape_atoms(drawing, limits, |_| Ok(()))
}

/// Visit every physical FSP, including group headers and the background,
/// under the same record and depth budget as structural admission.
pub(super) fn inspect_shape_atoms(
    drawing: &[u8],
    limits: crate::SourceLimits,
    mut visit: impl FnMut(&[u8]) -> Result<()>,
) -> Result<usize> {
    use crate::record_wire as wire;
    let mut stack = vec![(drawing, false)];
    let mut remaining = limits.max_events();
    let mut shapes = 0;
    while let Some((bytes, host)) = stack.pop() {
        if bytes.is_empty() {
            continue;
        }
        let payload = wire::payload(bytes)?;
        let ty = wire::record_type(bytes)?;
        let rest = &bytes[wire::HEADER_LEN + payload.len()..];
        remaining = remaining
            .checked_sub(1)
            .ok_or_else(|| PackageError::ResourceLimit("PPT structural drawing records".into()))?;
        if !host && ty == 0xf00a {
            visit(&bytes[..wire::HEADER_LEN + payload.len()])?;
            shapes += 1;
        }
        stack.push((rest, host));
        let embedded = !host && matches!(ty, 0xf00d | 0xf011);
        if embedded
            || (!host && wire::record_version(bytes)? == 15)
            || (host && ty == crate::RecordType::InteractiveInfo.as_u16())
        {
            if stack.len() > limits.max_depth().min(64) {
                return Err(
                    PackageError::ResourceLimit("PPT structural drawing depth".into()).into(),
                );
            }
            stack.push((payload, host || embedded));
        }
    }
    Ok(shapes)
}
