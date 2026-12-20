//! Photo album preferences in the live document's PowerPoint 10 tag.

use super::{Result, Transaction, records::Replacement};
use crate::{PhotoAlbumChange, RecordType, binary_tag_edit, package::Error, record_wire as wire};

impl Transaction {
    pub(crate) fn set_photo_album(&mut self, change: Option<PhotoAlbumChange>) -> Result<()> {
        self.stage_records(None, true, |view| {
            let document = view
                .document
                .ok_or_else(|| Error::Corrupted("missing live document".into()))?;
            let mut children = wire::child_list(document)?;
            let mut info = None;
            for (index, child) in children.iter().enumerate() {
                if wire::record_type(child)? == RecordType::DocInfoList.as_u16()
                    && info.replace(index).is_some()
                {
                    return Err(Error::Corrupted("duplicate DocInfoList containers".into()).into());
                }
            }
            // [MS-PPT] 2.4.1 places DocInfoList immediately after the master list.
            let empty;
            let index = if let Some(index) = info {
                index
            } else {
                if change.is_none() {
                    return Ok(Replacement::default());
                }
                let structure = view.snapshot.document.structure();
                let index = structure.master_list_child_index().map_or_else(
                    || {
                        structure
                            .slide_list_child_index()
                            .unwrap_or(structure.end_document_child_index)
                    },
                    |master| master + 1,
                );
                empty = wire::container(RecordType::DocInfoList.as_u16(), 0, &[])?;
                children.insert(index, &empty);
                index
            };
            let Some(updated) = update_list(children[index], change)? else {
                return Ok(Replacement::default());
            };
            children[index] = &updated;
            Ok(Replacement {
                document: Some(wire::rebuild(document, &children.concat())?),
                slide: None,
            })
        })
        .map(drop)
    }
}

fn update_list(list: &[u8], change: Option<PhotoAlbumChange>) -> Result<Option<Vec<u8>>> {
    const ALBUM: u16 = RecordType::PhotoAlbumInfo10Atom as u16;
    let tag = binary_tag_edit::locate(
        list,
        RecordType::DocInfoList.as_u16(),
        "___PPT10",
        "photo album",
    )?;
    let mut position = None;
    let mut data = [0; 6];
    for (i, record) in tag.records().iter().enumerate() {
        if wire::record_type(record)? != ALBUM {
            continue;
        }
        if position.replace(i).is_some() || record[..2] != [0, 0] || record.len() != 14 {
            return Err(
                Error::Corrupted("duplicate or malformed PhotoAlbumInfo10Atom".into()).into(),
            );
        }
        data.copy_from_slice(wire::payload(record)?);
    }
    let replacement = match change {
        Some(change) => {
            let before = data;
            change.apply_to(&mut data);
            if position.is_some() && data == before {
                return Ok(None);
            }
            Some(wire::encode(ALBUM, 0, 0, &data)?)
        },
        None if position.is_none() => return Ok(None),
        None => None,
    };
    let mut records: Vec<_> = tag.records().iter().map(|r| r.to_vec()).collect();
    // [MS-PPT] 2.4.23.6 puts a newly added album last in the tag.
    let start = position.unwrap_or(records.len());
    records.splice(start..start + usize::from(position.is_some()), replacement);
    tag.rebuild(list, &records, &[]).map(Some)
}
