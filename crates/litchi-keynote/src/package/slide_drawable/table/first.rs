//! Build a slide table from the presentation theme when there is no table to copy.

use super::{
    Error, OwnerGeometry, Request, TableUuid, Unsupported, Workspace, attach, engine, fresh, lift,
    reference, seed, storage_error, table_create,
};
use crate::package::Package;
use crate::slide::drawable::Refusal;
use litchi_iwa_table::structure::{Working, create};
use table_create::fresh as graph;

#[derive(Clone)]
pub(in crate::package::slide_drawable) enum Template {
    Existing(u64),
    Theme(Box<graph::Styles>),
}

impl Template {
    pub(in crate::package::slide_drawable) fn select(
        source: &Package,
        existing: Option<u64>,
    ) -> Result<Self, Error> {
        if let Some(info) = existing {
            return Ok(Self::Existing(info));
        }
        let missing = || {
            Error::Refused(Refusal::Unsupported {
                reason: Unsupported::TableTemplate,
            })
        };
        let show = source
            .root_show_identifier()
            .map_err(|_| Error::InvalidSource)?;
        let object = source.object(show).ok_or(Error::InvalidSource)?;
        let (_, payload) = super::super::inventory::unique_message(object, 2).map_err(lift)?;
        let theme = table_create::single_reference(payload, 2)
            .map_err(storage_error)?
            .ok_or_else(missing)?;
        let working = Working::new(source).map_err(|_| Error::InvalidSource)?;
        let styles = create::theme_styles(&working, theme)
            .map_err(|_| missing())?
            .ok_or_else(missing)?;
        Ok(Self::Theme(Box::new(styles)))
    }
}

pub(super) fn add(
    workspace: &mut Workspace<'_>,
    request: &Request<'_>,
    styles: &graph::Styles,
    placement: graph::Placement,
    shape: &table_create::Shape<'_>,
) -> Result<u64, Error> {
    let profile = graph::Profile::Bootstrap;
    let watermark = workspace.registry.last_object_identifier();
    let start = workspace.next_identifier();
    for _ in 0..graph::Ids::consecutive(0, profile).count() {
        workspace.allocate().map_err(lift)?;
    }
    let ids = graph::Ids::consecutive(start, profile);
    let owner = workspace.allocate().map_err(lift)?;
    let uuid = TableUuid::derive(seed(start, watermark));
    let objects = graph::table(
        &ids, placement, styles, shape, &uuid.text, ids.model, profile,
    )
    .map_err(storage_error)?;
    let member = workspace
        .component_of(engine(workspace)?.map_or(request.slide, |(id, _)| id))
        .ok_or(Error::InvalidSource)?;
    for object in objects {
        let mut built = fresh(
            workspace,
            object.identifier,
            None,
            object.message_type,
            object.payload,
            object.references,
        )?;
        built.archive_info.message_infos[0].versions = graph::OBJECT_VERSIONS.to_vec().into();
        workspace.insert(&member, built).map_err(lift)?;
    }
    for id in [ids.info, ids.model] {
        let object_uuid = workspace.clone_uuid(None, id).map_err(lift)?;
        let component = workspace
            .registry
            .component_for_member(&member)
            .ok_or(Error::InvalidSource)?
            .identifier;
        workspace
            .registry
            .component_mut(component)
            .ok_or(Error::InvalidSource)?
            .add_object_uuid(id, object_uuid);
    }
    for style in styles.objects() {
        reference(workspace, ids.model, style)?;
    }
    reference(workspace, ids.info, request.slide)?;
    let model = workspace
        .payload(ids.model, graph::TABLE_MODEL_MESSAGE_TYPE)
        .map_err(lift)?;
    let geometry =
        OwnerGeometry::of(model, request.rows, request.columns).map_err(storage_error)?;
    attach(workspace, request.slide, ids.info, owner, geometry, &uuid)?;
    Ok(ids.info)
}
