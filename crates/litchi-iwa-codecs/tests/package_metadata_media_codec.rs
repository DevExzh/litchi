use litchi_iwa_codecs::package::media::{
    ComponentDataReferenceSnapshot, ComponentSelector, ComponentSnapshot, DataInfoAddition,
    DataInfoRemoval, DataInfoSnapshot, DataReferenceOwnerAddition, DataReferenceOwnerCountUpdate,
    DataReferenceOwnerRemoval, DecodeError, DecodeLimit, DecodeOptions, InvalidReason,
    MediaRewriteBatch, OwnerSnapshot, PackageMetadataMediaVisitor, inspect_package_metadata_media,
    prepare_package_metadata_media_rewrite, rewrite_package_metadata_media,
    visit_package_metadata_media,
};

fn varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}

fn field_varint(output: &mut Vec<u8>, field: u32, value: u64) {
    varint(output, u64::from(field) << 3);
    varint(output, value);
}

fn field_bytes(output: &mut Vec<u8>, field: u32, payload: &[u8]) {
    varint(output, (u64::from(field) << 3) | 2);
    varint(
        output,
        u64::try_from(payload.len()).expect("test payload length fits in a varint"),
    );
    output.extend_from_slice(payload);
}

fn owner(object_identifier: u64, count: u32, unknown: bool) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, object_identifier);
    field_varint(&mut output, 2, u64::from(count));
    if unknown {
        field_varint(&mut output, 31, 0xfeed);
    }
    output
}

fn data_reference(data_identifier: u64, owners: &[(u64, u32)], unknown: bool) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, data_identifier);
    for &(object_identifier, count) in owners {
        field_bytes(&mut output, 2, &owner(object_identifier, count, unknown));
    }
    if unknown {
        field_varint(&mut output, 30, 0xbeef);
    }
    output
}

fn component(
    identifier: u64,
    preferred_locator: &str,
    locator: Option<&str>,
    references: &[(u64, &[(u64, u32)], bool)],
    unknown: bool,
) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, identifier);
    field_bytes(&mut output, 2, preferred_locator.as_bytes());
    if let Some(locator) = locator {
        field_bytes(&mut output, 3, locator.as_bytes());
    }
    for &(data_identifier, owners, reference_unknown) in references {
        field_bytes(
            &mut output,
            7,
            &data_reference(data_identifier, owners, reference_unknown),
        );
    }
    if unknown {
        field_varint(&mut output, 29, 0xabcd);
    }
    output
}

fn data_info(
    identifier: u64,
    digest: &[u8],
    preferred_file_name: &str,
    file_name: Option<&str>,
    materialized_length: Option<u64>,
    unknown: bool,
) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, identifier);
    field_bytes(&mut output, 2, digest);
    field_bytes(&mut output, 3, preferred_file_name.as_bytes());
    if let Some(file_name) = file_name {
        field_bytes(&mut output, 4, file_name.as_bytes());
    }
    if let Some(materialized_length) = materialized_length {
        field_varint(&mut output, 18, materialized_length);
    }
    if unknown {
        field_bytes(&mut output, 27, b"future-data-info");
    }
    output
}

fn package(
    last_object_identifier: u64,
    components: &[Vec<u8>],
    data_infos: &[Vec<u8>],
    unknown_root: bool,
) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, last_object_identifier);
    for component in components {
        field_bytes(&mut output, 3, component);
    }
    for data_info in data_infos {
        field_bytes(&mut output, 4, data_info);
    }
    if unknown_root {
        field_varint(&mut output, 25, 0xcafe);
    }
    output
}

fn digest(seed: u8) -> [u8; 20] {
    let mut digest = [0; 20];
    for (index, byte) in digest.iter_mut().enumerate() {
        *byte = seed.wrapping_add(u8::try_from(index).expect("digest index fits"));
    }
    digest
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
}

fn canonical_source() -> Vec<u8> {
    let first_digest = digest(0x10);
    let second_digest = digest(0x80);
    let first_owners = [(91, 1), (92, 2)];
    let second_owners = [(93, 1)];
    let components = [
        component(
            7,
            "Index/Document.iwa",
            None,
            &[(41, &first_owners, false), (42, &second_owners, false)],
            false,
        ),
        component(
            8,
            "Index/Metadata.iwa",
            Some("Index/Metadata.iwa"),
            &[],
            false,
        ),
    ];
    let data_infos = [
        data_info(
            41,
            &first_digest,
            "intro.m4a",
            Some("intro.m4a"),
            Some(4_096),
            false,
        ),
        data_info(42, &second_digest, "outro.m4a", None, None, false),
    ];
    package(200, &components, &data_infos, false)
}

fn source_with_unknowns() -> Vec<u8> {
    let first_digest = digest(0x20);
    let owners = [(91, 1)];
    let components = [component(
        7,
        "Index/Document.iwa",
        None,
        &[(41, &owners, true)],
        true,
    )];
    let data_infos = [data_info(
        41,
        &first_digest,
        "intro.m4a",
        Some("intro.m4a"),
        Some(4_096),
        true,
    )];
    package(200, &components, &data_infos, true)
}

#[derive(Default)]
struct Facts {
    data_infos: Vec<(u64, Vec<u8>, String, Option<String>, Option<u64>, bool)>,
    components: Vec<(u64, String, Option<String>, bool)>,
    references: Vec<(u64, u64, usize, bool)>,
    owners: Vec<(u64, u64, u32, bool)>,
}

impl PackageMetadataMediaVisitor for Facts {
    fn visit_data_info(&mut self, data_info: DataInfoSnapshot<'_>) -> Result<(), DecodeError> {
        self.data_infos.push((
            data_info.identifier(),
            data_info.digest().to_vec(),
            data_info.preferred_file_name().to_owned(),
            data_info.file_name().map(str::to_owned),
            data_info.materialized_length(),
            data_info.has_unknown_fields(),
        ));
        Ok(())
    }

    fn visit_component(&mut self, component: ComponentSnapshot<'_>) -> Result<(), DecodeError> {
        self.components.push((
            component.identifier(),
            component.preferred_locator().to_owned(),
            component.locator().map(str::to_owned),
            component.has_unknown_fields(),
        ));
        Ok(())
    }

    fn visit_data_reference(
        &mut self,
        component: ComponentSnapshot<'_>,
        data_reference: ComponentDataReferenceSnapshot<'_>,
    ) -> Result<(), DecodeError> {
        self.references.push((
            component.identifier(),
            data_reference.data_identifier(),
            data_reference.owner_count(),
            data_reference.has_unknown_fields(),
        ));
        Ok(())
    }

    fn visit_owner(
        &mut self,
        component: ComponentSnapshot<'_>,
        data_reference: ComponentDataReferenceSnapshot<'_>,
        owner: OwnerSnapshot<'_>,
    ) -> Result<(), DecodeError> {
        self.owners.push((
            component.identifier(),
            data_reference.data_identifier(),
            owner.count(),
            owner.has_unknown_fields(),
        ));
        Ok(())
    }
}

#[path = "package_metadata_media_codec/inspection.rs"]
mod inspection;
#[path = "package_metadata_media_codec/rewrite.rs"]
mod rewrite;
