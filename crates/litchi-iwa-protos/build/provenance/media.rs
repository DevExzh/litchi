use std::{error::Error, fs, path::Path};

use super::proto::{proto_field, proto_message_block, sha256_hex};

pub(super) fn enforce_keynote_movie_caption_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const TSD_MOVIE: &str = "message MovieArchive {";
    const TSD_SUPER: &str = "required .TSD.DrawableArchive super = 1;";
    const TSD_TITLE: &str = "optional .TSP.Reference title = 10;";
    const TSD_CAPTION: &str = "optional .TSP.Reference caption = 11;";
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message Reference {\n\
required uint64 identifier = 1;\n\
}\n\
message DrawableArchive {\n\
optional .LitchiIwaProjection.Reference title = 10;\n\
optional .LitchiIwaProjection.Reference caption = 11;\n\
}\n\
message MovieArchive {\n\
required .LitchiIwaProjection.DrawableArchive super = 1;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_movie_caption_generated {",
        "\"/buffa-keynote-movie-caption/iwa_keynote_movie_caption_buffa_protos.rs\"",
    ];
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("KNMovieCaptionArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    if tsd.matches(TSD_MOVIE).count() != 1
        || !tsd
            .split_once(TSD_MOVIE)
            .is_some_and(|(_, movie)| movie.contains(TSD_SUPER))
        || tsd.matches(TSD_TITLE).count() != 1
        || tsd.matches(TSD_CAPTION).count() != 1
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Keynote movie-caption projection drifted from canonical TSD MovieArchive title/caption fields or exposed repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_movie_playback_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const CANONICAL_FIELDS: [&str; 7] = [
        "required .TSD.DrawableArchive super = 1;",
        "optional float startTime = 3;",
        "optional float endTime = 4;",
        "optional float posterTime = 5;",
        "optional uint32 loopOptionAsInteger = 6 [deprecated = true];",
        "optional float volume = 7;",
        "optional .TSD.MovieArchive.MovieLoopOption loop_option = 24 [default = None];",
    ];
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaProjection;\n\
message MoviePlaybackArchive {\n\
required bytes super = 1;\n\
optional float start_time = 3;\n\
optional float end_time = 4;\n\
optional float poster_time = 5;\n\
optional uint32 loop_option_as_integer = 6;\n\
optional float volume = 7;\n\
optional int32 loop_option = 24;\n\
}";
    const EXPECTED_PROJECTION_DIGEST: &str =
        "b42ebea4039c7bee3d049de00b2b7a997b6c8e5d18851aa8c6a916eb9a7986f5";
    const SHARED_MODULE_DECLARATION: &str = "mod buffa_movie_playback_generated {";
    const SHARED_MODULE_PATH: &str = "\"/buffa-movie-playback/iwa_movie_playback_buffa_protos.rs\"";

    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSDMoviePlaybackArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    let Some(movie) = proto_message_block(&tsd, "MovieArchive") else {
        return Err("movie playback provenance lost the canonical MovieArchive message".into());
    };
    let projection_digest = sha256_hex(&projection);
    if !CANONICAL_FIELDS
        .iter()
        .all(|declaration| proto_field(movie, declaration) == 1)
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection_digest != EXPECTED_PROJECTION_DIGEST
        || !lib.contains(&format!("#[doc(hidden)]\npub {SHARED_MODULE_DECLARATION}"))
        || lib.matches(SHARED_MODULE_PATH).count() != 1
    {
        return Err(
            "movie playback projection drifted from canonical TSD MovieArchive fields, lost its hidden module, or introduced repeated storage"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_image_adjustments_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaImageAdjustmentsProjection;\n\
message ImageAdjustmentsArchive {\n\
optional float exposure = 1;\n\
optional float saturation = 2;\n\
optional bool enhance = 13;\n\
}\n\
message ImageArchive {\n\
optional ImageAdjustmentsArchive image_adjustments = 14;\n\
}";
    const SHARED_MODULE_DECLARATION: &str = "mod buffa_image_adjustments_generated {";
    const SHARED_MODULE_PATH: &str =
        "\"/buffa-image-adjustments/iwa_image_adjustments_buffa_protos.rs\"";

    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection =
        fs::read_to_string(projection_directory.join("TSDImageAdjustmentsArchive.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let Some(image_archive) = proto_message_block(&tsd, "ImageArchive") else {
        return Err("image-adjustments provenance lost canonical ImageArchive".into());
    };
    let Some(adjustments_archive) = proto_message_block(&tsd, "ImageAdjustmentsArchive") else {
        return Err("image-adjustments provenance lost canonical ImageAdjustmentsArchive".into());
    };
    let projection_digest = sha256_hex(&projection);
    if proto_field(
        image_archive,
        "optional .TSD.ImageAdjustmentsArchive imageAdjustments = 14;",
    ) != 1
        || proto_field(adjustments_archive, "optional float exposure = 1;") != 1
        || proto_field(adjustments_archive, "optional float saturation = 2;") != 1
        || proto_field(
            adjustments_archive,
            "optional bool enhance = 13 [default = false];",
        ) != 1
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || projection_digest != "d6414c6f5a1259afa01e432865b1ac964ccc638c63d41b1f671827dd085a6136"
        || !lib.contains(&format!("#[doc(hidden)]\npub {SHARED_MODULE_DECLARATION}"))
        || lib.matches(SHARED_MODULE_PATH).count() != 1
    {
        return Err("image-adjustments projection drifted from canonical ImageArchive fields, lost its hidden module, or introduced repeated storage".into());
    }
    Ok(())
}

pub(super) fn enforce_keynote_movie_geometry_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\n\
package LitchiIwaKeynoteMovieGeometryProjection;\n\
message PointSizeArchive {\n\
required bytes position = 1;\n\
optional bytes size = 2;\n\
optional uint32 flags = 3;\n\
optional float angle = 4;\n\
}\n\
message DrawableArchive {\n\
required PointSizeArchive geometry = 1;\n\
}\n\
message MovieArchive {\n\
required DrawableArchive super = 1;\n\
}";
    const SHARED_MODULE_DECLARATIONS: [&str; 2] = [
        "#[doc(hidden)]\npub mod buffa_keynote_movie_geometry_generated {",
        "\"/buffa-keynote-movie-geometry/iwa_keynote_movie_geometry_buffa_protos.rs\"",
    ];
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let projection = fs::read_to_string(projection_directory.join("KNMovieGeometryArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    let movie = tsd
        .split_once("message MovieArchive {")
        .map(|(_, suffix)| suffix)
        .unwrap_or_default();
    if tsd.matches("message MovieArchive {").count() != 1
        || !movie.contains("required .TSD.DrawableArchive super = 1;")
        || tsd.matches("message DrawableArchive {").count() != 1
        || tsd
            .matches("optional .TSD.GeometryArchive geometry = 1;")
            .count()
            < 1
        || tsd.matches("message GeometryArchive {").count() != 1
        || tsd.matches("optional .TSP.Point position = 1;").count() != 1
        || tsd.matches("optional .TSP.Size size = 2;").count() != 1
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 2 * 1024
        || projection.contains("repeated ")
        || !SHARED_MODULE_DECLARATIONS
            .iter()
            .all(|declaration| lib.matches(declaration).count() == 1)
    {
        return Err(
            "derived Keynote movie-geometry projection drifted from canonical TSD MovieArchive geometry fields or lost its hidden module"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_media_properties_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_SCHEMA: &str = r#"
syntax = "proto2";
package LitchiIwaKeynoteMoviePropertiesProjection;
message DrawableArchive {
optional string hyperlink = 4;
optional bool locked = 5;
optional bool aspect_ratio_locked = 7;
optional string accessibility_description = 8;
}
message MovieArchive {
required DrawableArchive super = 1;
}
"#;
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let movie = proto_message_block(&tsd, "MovieArchive").unwrap_or_default();
    let drawable = proto_message_block(&tsd, "DrawableArchive").unwrap_or_default();
    let canonical_drawable_fields = [
        "optional string hyperlink_url = 4;",
        "optional bool locked = 5;",
        "optional bool aspect_ratio_locked = 7;",
        "optional string accessibility_description = 8;",
    ];
    let projection =
        fs::read_to_string(projection_directory.join("KNMoviePropertiesArchive.proto"))?;
    let normalize = |source: &str| {
        source
            .lines()
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with("//"))
            .collect::<Vec<_>>()
            .join("\n")
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    if proto_field(movie, "required .TSD.DrawableArchive super = 1;") != 1
        || !canonical_drawable_fields
            .iter()
            .all(|field| proto_field(drawable, field) == 1)
        || normalize(&projection) != normalize(PROJECTION_SCHEMA)
        || projection.len() > 1024
        || lib
            .matches("#[doc(hidden)]\npub mod buffa_keynote_media_properties_generated {")
            .count()
            != 1
        || lib
            .matches(
                "\"/buffa-keynote-media-properties/iwa_keynote_media_properties_buffa_protos.rs\"",
            )
            .count()
            != 1
    {
        return Err("derived Keynote media-properties projection drifted from canonical TSD MovieArchive drawable fields or lost its hidden module".into());
    }
    Ok(())
}

pub(super) fn enforce_keynote_media_creation_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\npackage LitchiIwaProjection;\nmessage Reference {\nrequired uint64 identifier = 1;\n}\nmessage DataReference {\nrequired uint64 identifier = 1;\n}\nmessage Point {\nrequired float x = 1;\nrequired float y = 2;\n}\nmessage Size {\nrequired float width = 1;\nrequired float height = 2;\n}\nmessage GeometryArchive {\noptional .LitchiIwaProjection.Point position = 1;\noptional .LitchiIwaProjection.Size size = 2;\noptional uint32 flags = 3;\noptional float angle = 4;\n}\nmessage ExteriorTextWrapArchive {\noptional uint32 type = 1;\noptional uint32 direction = 2;\noptional uint32 fit_type = 3;\noptional float margin = 4;\noptional float alpha_threshold = 5;\noptional bool is_html_wrap = 6;\n}\nmessage DrawableArchive {\noptional .LitchiIwaProjection.GeometryArchive geometry = 1;\noptional .LitchiIwaProjection.Reference parent = 2;\noptional .LitchiIwaProjection.ExteriorTextWrapArchive exterior_text_wrap = 3;\noptional bool locked = 5;\noptional bool aspect_ratio_locked = 7;\noptional .LitchiIwaProjection.Reference title = 10;\noptional .LitchiIwaProjection.Reference caption = 11;\noptional bool title_hidden = 12;\noptional bool caption_hidden = 13;\n}\nmessage MovieArchive {\nrequired .LitchiIwaProjection.DrawableArchive super = 1;\noptional .LitchiIwaProjection.DataReference movie_data = 14;\noptional float start_time = 3;\noptional float end_time = 4;\noptional float poster_time = 5;\noptional int32 loop_option = 24;\noptional float volume = 7;\noptional bool audio_only = 9;\noptional bool streaming = 18;\noptional bool plays_across_slides = 28;\noptional .LitchiIwaProjection.DataReference poster_image_data = 15;\noptional bool poster_image_generated_with_alpha_support = 23;\noptional uint32 flags = 13;\noptional .LitchiIwaProjection.Reference style = 19;\noptional .LitchiIwaProjection.Size original_size = 20;\noptional .LitchiIwaProjection.Size natural_size = 21;\n}";
    let projection =
        fs::read_to_string(projection_directory.join("TSDKeynoteMediaCreationArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let tsd = fs::read_to_string(proto_directory.join("TSDArchives.proto"))?;
    let lib = fs::read_to_string("src/lib.rs")?;
    let Some(movie) = proto_message_block(&tsd, "MovieArchive") else {
        return Err("TSD.MovieArchive declaration disappeared from canonical schema".into());
    };
    let Some(drawable) = proto_message_block(&tsd, "DrawableArchive") else {
        return Err("TSD.DrawableArchive declaration disappeared from canonical schema".into());
    };
    if projection_schema != PROJECTION_SCHEMA
        || projection.len() > 4 * 1024
        || projection.contains("repeated ")
        || drawable
            .matches("optional .TSP.Reference parent = 2;")
            .count()
            != 1
        || movie
            .matches("required .TSD.DrawableArchive super = 1;")
            .count()
            != 1
        || movie
            .matches("optional .TSP.DataReference movieData = 14;")
            .count()
            != 1
        || movie
            .matches("optional .TSP.DataReference posterImageData = 15;")
            .count()
            != 1
        || movie.matches("optional .TSP.Reference style = 19;").count() != 1
        || movie
            .matches("optional .TSP.Size originalSize = 20;")
            .count()
            != 1
        || movie
            .matches("optional .TSP.Size naturalSize = 21;")
            .count()
            != 1
        || !lib.contains("#[doc(hidden)]\npub mod buffa_keynote_media_creation_generated {")
        || !lib.contains("/buffa-keynote-media-creation/iwa_keynote_media_creation_buffa_protos.rs")
    {
        return Err(
            "Keynote media creation projection drifted from TSD.MovieArchive or widened its schema"
                .into(),
        );
    }
    Ok(())
}

pub(super) fn enforce_keynote_build_creation_projection_provenance(
    proto_directory: &Path,
    projection_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const PROJECTION_SCHEMA: &str = "syntax = \"proto2\";\npackage LitchiIwaProjection;\nmessage Reference {\nrequired uint64 identifier = 1;\n}\nmessage UUID {\nrequired uint64 lower = 1;\nrequired uint64 upper = 2;\n}\nmessage AnimationAttributesArchive {\noptional string animation_type = 1;\noptional string effect = 2;\noptional double duration = 3;\noptional double delay = 5;\noptional uint32 random_number_seed = 11;\noptional bool writing_direction_is_rtl = 16;\n}\nmessage BuildAttributesArchive {\noptional .LitchiIwaProjection.AnimationAttributesArchive animation_attributes = 18;\noptional uint32 event_trigger = 4;\noptional double chart_rotation_3_d = 17;\n}\nmessage BuildArchive {\noptional .LitchiIwaProjection.Reference drawable = 1;\nrequired string delivery = 2;\noptional double duration = 3;\nrequired .LitchiIwaProjection.BuildAttributesArchive attributes = 4;\noptional int32 chunk_id_seed = 5;\n}\nmessage BuildChunkIdentifierArchive {\noptional .LitchiIwaProjection.UUID build_id = 1;\noptional int32 build_chunk_id = 2;\n}\nmessage BuildChunkArchive {\noptional .LitchiIwaProjection.Reference build = 1;\noptional double delay = 3;\noptional double duration = 4;\noptional bool automatic = 5;\noptional bool referent = 6;\noptional .LitchiIwaProjection.BuildChunkIdentifierArchive build_chunk_identifier = 7;\noptional .LitchiIwaProjection.UUID build_id = 8;\n}";
    let projection =
        fs::read_to_string(projection_directory.join("KNKeynoteBuildCreationArchive.proto"))?;
    let projection_schema = projection
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with("//"))
        .collect::<Vec<_>>()
        .join("\n");
    let kn = fs::read_to_string(proto_directory.join("KNArchives.proto"))?;
    let Some(animation) = proto_message_block(&kn, "AnimationAttributesArchive") else {
        return Err(
            "KN.AnimationAttributesArchive declaration disappeared from canonical schema".into(),
        );
    };
    let Some(attributes) = proto_message_block(&kn, "BuildAttributesArchive") else {
        return Err(
            "KN.BuildAttributesArchive declaration disappeared from canonical schema".into(),
        );
    };
    let Some(build) = proto_message_block(&kn, "BuildArchive") else {
        return Err("KN.BuildArchive declaration disappeared from canonical schema".into());
    };
    let Some(chunk_identifier) = proto_message_block(&kn, "BuildChunkIdentifierArchive") else {
        return Err(
            "KN.BuildChunkIdentifierArchive declaration disappeared from canonical schema".into(),
        );
    };
    let Some(chunk) = proto_message_block(&kn, "BuildChunkArchive") else {
        return Err("KN.BuildChunkArchive declaration disappeared from canonical schema".into());
    };
    let lib = fs::read_to_string("src/lib.rs")?;
    if projection_schema != PROJECTION_SCHEMA
        || projection.len() > 4 * 1024
        || projection.contains("repeated ")
        || animation
            .matches("optional string animation_type = 1;")
            .count()
            != 1
        || animation.matches("optional string effect = 2;").count() != 1
        || animation.matches("optional double duration = 3;").count() != 1
        || animation.matches("optional double delay = 5;").count() != 1
        || animation
            .matches("optional uint32 random_number_seed = 11;")
            .count()
            != 1
        || animation
            .matches("optional bool writing_direction_is_rtl = 16;")
            .count()
            != 1
        || attributes
            .matches("optional .KN.AnimationAttributesArchive animationAttributes = 18;")
            .count()
            != 1
        || attributes
            .matches("optional uint32 eventTrigger = 4;")
            .count()
            != 1
        || attributes
            .matches("optional double ChartRotation3D = 17;")
            .count()
            != 1
        || build
            .matches("optional .TSP.Reference drawable = 1;")
            .count()
            != 1
        || build.matches("required string delivery = 2;").count() != 1
        || build
            .matches("optional double duration = 3 [deprecated = true];")
            .count()
            != 1
        || build
            .matches("required .KN.BuildAttributesArchive attributes = 4;")
            .count()
            != 1
        || build.matches("optional int32 chunk_id_seed = 5;").count() != 1
        || chunk_identifier
            .matches("optional .TSP.UUID build_id = 1;")
            .count()
            != 1
        || chunk_identifier
            .matches("optional int32 build_chunk_id = 2;")
            .count()
            != 1
        || chunk.matches("optional .TSP.Reference build = 1;").count() != 1
        || chunk.matches("optional double delay = 3;").count() != 1
        || chunk.matches("optional double duration = 4;").count() != 1
        || chunk.matches("optional bool automatic = 5;").count() != 1
        || chunk.matches("optional bool referent = 6;").count() != 1
        || chunk
            .matches("optional .KN.BuildChunkIdentifierArchive build_chunk_identifier = 7;")
            .count()
            != 1
        || chunk.matches("optional .TSP.UUID build_id = 8;").count() != 1
        || !lib.contains("#[doc(hidden)]\npub mod buffa_keynote_build_creation_generated {")
        || !lib.contains("/buffa-keynote-build-creation/iwa_keynote_build_creation_buffa_protos.rs")
    {
        return Err("Keynote build creation projection drifted from its reviewed schema or lost its hidden module".into());
    }
    Ok(())
}
