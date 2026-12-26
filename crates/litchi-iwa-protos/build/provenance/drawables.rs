use std::{error::Error, fs, path::Path};

use super::proto::proto_message_block;

pub(super) fn enforce_drawable_parent_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TSD_DRAWABLE_PARENT: &str = "optional .TSP.Reference parent = 2;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\npackage LitchiIwaProjection;\nmessage Reference {\nrequired uint64 identifier = 1;\noptional int32 deprecated_type = 2;\noptional bool deprecated_is_external = 3;\n}\nmessage DrawableArchive {\noptional .LitchiIwaProjection.Reference parent = 2;\n}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSDDrawableParentArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let Some(reference) = proto_message_block(&tsp, "Reference") else {
        return Err("TSP.Reference declaration disappeared from canonical schema".into());
    };
    let Some(drawable) = proto_message_block(&tsd, "DrawableArchive") else {
        return Err("TSD.DrawableArchive declaration disappeared from canonical schema".into());
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    if reference != TSP_REFERENCE
        || drawable.matches(TSD_DRAWABLE_PARENT).count() != 1
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !lib.contains("mod buffa_drawable_parent_generated {")
        || !lib.contains("/buffa-drawable-parent/iwa_drawable_parent_buffa_protos.rs")
    {
        return Err("derived TSD drawable-parent projection/codec drifted from TSD.DrawableArchive.parent or TSP.Reference, exceeded its source budget, exposed repeated storage, or added production encoding".into());
    }
    Ok(())
}

pub(super) fn enforce_drawable_container_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSP_REFERENCE: &str = "message Reference {\n  required uint64 identifier = 1;\n  optional int32 deprecated_type = 2;\n  optional bool deprecated_is_external = 3;\n}";
    const TSD_DRAWABLE_PARENT: &str = "optional .TSP.Reference parent = 2;";
    const TSD_CONTAINER_PARENT: &str = "optional .TSP.Reference parent = 2;";
    const TSD_CONTAINER_CHILDREN: &str = "repeated .TSP.Reference children = 3;";
    const TSD_GROUP_SUPER: &str = "required .TSD.DrawableArchive super = 1;";
    const TSD_GROUP_CHILDREN: &str = "repeated .TSP.Reference children = 2;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\npackage LitchiIwaProjection;\nmessage Reference {\nrequired uint64 identifier = 1;\noptional int32 deprecated_type = 2;\noptional bool deprecated_is_external = 3;\n}\nmessage DrawableArchive {\noptional .LitchiIwaProjection.Reference parent = 2;\n}\nmessage ContainerArchive {\noptional .LitchiIwaProjection.Reference parent = 2;\nrepeated .LitchiIwaProjection.Reference children = 3;\n}\nmessage GroupArchive {\nrequired .LitchiIwaProjection.DrawableArchive super = 1;\nrepeated .LitchiIwaProjection.Reference children = 2;\n}";

    let tsp = fs::read_to_string(proto_directory.join("TSPMessages.proto"))?;
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSDDrawableContainerArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let lib = fs::read_to_string("src/lib.rs")?;
    let Some(reference) = proto_message_block(&tsp, "Reference") else {
        return Err("TSP.Reference declaration disappeared from canonical schema".into());
    };
    let Some(container) = proto_message_block(&tsd, "ContainerArchive") else {
        return Err("TSD.ContainerArchive declaration disappeared from canonical schema".into());
    };
    let Some(drawable) = proto_message_block(&tsd, "DrawableArchive") else {
        return Err("TSD.DrawableArchive declaration disappeared from canonical schema".into());
    };
    let Some(group) = proto_message_block(&tsd, "GroupArchive") else {
        return Err("TSD.GroupArchive declaration disappeared from canonical schema".into());
    };
    if reference != TSP_REFERENCE
        || drawable.matches(TSD_DRAWABLE_PARENT).count() != 1
        || container.matches(TSD_CONTAINER_PARENT).count() != 1
        || container.matches(TSD_CONTAINER_CHILDREN).count() != 1
        || group.matches(TSD_GROUP_SUPER).count() != 1
        || group.matches(TSD_GROUP_CHILDREN).count() != 1
        || projection_schema != PROJECTION_SCHEMA
        || projection.len() > 2 * 1024
        || !lib.contains("mod buffa_drawable_container_generated {")
        || !lib.contains("/buffa-drawable-container/iwa_drawable_container_buffa_protos.rs")
    {
        return Err("derived TSD drawable-container projection/codec drifted from TSD.ContainerArchive/TSD.GroupArchive or TSP.Reference, exceeded its source budget, lost strict preflight before lazy Buffa views, exposed generated storage, or added production encoding".into());
    }
    Ok(())
}
