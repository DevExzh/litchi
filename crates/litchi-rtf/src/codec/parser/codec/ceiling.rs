//! Fixed parser resource limits. Syntax errors are diagnosed separately.
use super::*;

#[derive(Clone, Copy)]
pub(super) struct Ceiling {
    resource: &'static str,
    maximum: usize,
}

impl Ceiling {
    pub(super) const fn new(resource: &'static str, maximum: usize) -> Self {
        Self { resource, maximum }
    }

    #[cold]
    pub(super) fn exceeded(self, observed: usize) -> crate::Error {
        crate::Error::LimitExceeded {
            resource: self.resource,
            observed,
            limit: self.maximum,
        }
    }

    #[inline]
    pub(super) fn check(self, observed: usize) -> crate::Result<()> {
        if observed > self.maximum {
            return Err(self.exceeded(observed));
        }
        Ok(())
    }
}

// Define and exercise both sides of every fixed ceiling from the same table.
macro_rules! ceilings {
    ($($name:ident: $resource:literal, $limit:expr;)+) => {
        $(pub(super) const $name: Ceiling = Ceiling::new($resource, $limit);)+

        #[test]
        fn all_fixed_limits_are_inclusive_and_identify_the_first_excess() {
            for item in [$($name,)+] {
                item.check(item.maximum).unwrap();
                if let Some(next) = item.maximum.checked_add(1) {
                    assert!(matches!(
                        item.check(next),
                        Err(crate::Error::LimitExceeded { resource, observed, limit })
                            if resource == item.resource && observed == next && limit == item.maximum
                    ));
                }
            }
        }
    }
}

ceilings! {
    BODY_SIZE: "body text positions", isize::MAX as usize;
    LIST_OVERRIDE_LEVELS: "list override levels", 256;
    PARAGRAPH_GROUPS: "paragraph group identifiers", u32::MAX as usize;

    AGGREGATE_DOCUMENT_VARIABLE_TEXT_BYTES: "aggregate document variable text bytes", MAX_DOCUMENT_VARIABLE_TEXT_BYTES;
    AGGREGATE_LEGACY_TEXT_BOX_TEXT: "aggregate legacy text-box text", crate::legacy_text_box::MAX_LEGACY_TEXT_BOX_TOTAL_BYTES;
    AGGREGATE_MATH_TEXT_BYTES: "aggregate math text bytes", crate::math::MAX_MATH_TOTAL_TEXT_BYTES;
    AGGREGATE_NAVIGATION_TEXT_BYTES: "aggregate navigation text bytes", MAX_NAVIGATION_ENTRY_TEXT_TOTAL_BYTES;
    AGGREGATE_NOTE_TEXT_BYTES: "aggregate note text bytes", crate::section::MAX_NOTE_TEXT_TOTAL_BYTES;
    AGGREGATE_REVISION_AUTHOR_TEXT: "RTF aggregate revision-author text", crate::annotation::MAX_REVISION_AUTHOR_TEXT_TOTAL_BYTES;
    AGGREGATE_REVISION_TEXT_BYTES: "aggregate revision text bytes", crate::annotation::MAX_REVISION_TEXT_TOTAL_BYTES;
    AGGREGATE_USER_PROPERTY_TEXT_BYTES: "aggregate user property text bytes", MAX_USER_PROPERTY_TEXT_BYTES;
    ALTERNATE_FONT_NAME: "RTF alternate font name", 4_096;
    ANNOTATION_COUNT: "annotation count", MAX_ANNOTATIONS;
    ANNOTATION_DESTINATION: "RTF annotation destination", MAX_BOOKMARK_NAME_BYTES;
    ANNOTATION_METADATA: "RTF annotation metadata", MAX_BOOKMARK_NAME_BYTES;
    ANNOTATION_RANGE_COUNT: "annotation range count", MAX_ANNOTATIONS;
    ANNOTATION_TEXT: "RTF annotation text", MAX_ANNOTATION_TEXT_BYTES;
    BOOKMARK_COUNT: "bookmark count", MAX_BOOKMARKS;
    BOOKMARK_NAME: "RTF bookmark name", MAX_BOOKMARK_NAME_BYTES;
    CUSTOM_XML_AGGREGATE_TEXT: "RTF custom XML aggregate text", crate::custom_xml::MAX_CUSTOM_XML_TOTAL_BYTES;
    CUSTOM_XML_ATTRIBUTE_COUNT: "custom XML attribute count", crate::custom_xml::MAX_CUSTOM_XML_ATTRIBUTES_PER_TAG;
    CUSTOM_XML_ATTRIBUTE_NAME: "RTF custom XML attribute name", crate::custom_xml::MAX_CUSTOM_XML_ATTRIBUTE_NAME_BYTES;
    CUSTOM_XML_NESTING_DEPTH: "RTF custom XML nesting depth", crate::custom_xml::MAX_CUSTOM_XML_DEPTH;
    CUSTOM_XML_TAG_COUNT: "custom XML tag count", crate::custom_xml::MAX_CUSTOM_XML_TAGS;
    CUSTOM_XML_TAG_NAME: "RTF custom XML tag name", crate::custom_xml::MAX_CUSTOM_XML_NAME_BYTES;
    DATAFIELD: "RTF datafield", crate::form_field::MAX_FORM_FIELD_DATA_BYTES;
    DATA_STORE_PAYLOAD: "RTF data-store payload", crate::data_store::MAX_DATA_STORE_BYTES;
    DECODED_SOURCE_RUN_TEXT: "RTF decoded source-run text", MAX_TEXT_INTERMEDIATE_BYTES;
    DECODED_TRANSPORT_TEXT: "RTF decoded transport text", MAX_TEXT_INTERMEDIATE_BYTES;
    DOCUMENT_VARIABLE_COUNT: "document variable count", MAX_DOCUMENT_VARIABLES;
    EDITABLE_REGION_COUNT: "editable-region count", crate::editable_region::MAX_EDITABLE_REGIONS;
    EMBEDDED_FONT_DATA: "RTF embedded font data", EmbeddedFont::MAX_DATA_BYTES;
    EMBEDDED_FONT_FILE_NAME: "RTF embedded font file name", EmbeddedFont::MAX_FILE_NAME_BYTES;
    EMBEDDED_OBJECT_COUNT: "embedded object count", MAX_OBJECTS;
    EMBEDDED_OBJECT_METADATA: "RTF embedded object metadata", MAX_OBJECT_TEXT_BYTES;
    EXTERNAL_DOCUMENT_REFERENCE: "RTF external document reference", crate::MAX_DOCUMENT_EXTERNAL_REFERENCE_BYTES;
    EXTERNAL_DOCUMENT_REFERENCE_TRANSPORT: "RTF external document reference transport", MAX_TEXT_INTERMEDIATE_BYTES;
    FILE_TABLE_NAME: "RTF file-table name", crate::file_table::MAX_FILE_NAME_BYTES;
    FONT_NAME: "RTF font name", 4_096;
    FORM_FIELD_AGGREGATE_TEXT: "RTF form-field aggregate text", crate::form_field::MAX_FORM_FIELD_TOTAL_BYTES;
    FORM_FIELD_COUNT: "form-field count", crate::form_field::MAX_FORM_FIELDS;
    FORM_FIELD_INSTRUCTION_OR_RESULT_BYTES: "RTF form-field instruction or result bytes", crate::form_field::MAX_FORM_FIELD_STRING_BYTES;
    FORM_FIELD_LIST_ENTRIES: "form-field list entries", crate::form_field::MAX_FORM_FIELD_LIST_ENTRIES;
    FORM_FIELD_STRING: "RTF form-field string", crate::form_field::MAX_FORM_FIELD_STRING_BYTES;
    GENERATED_LIST_MARKER: "RTF generated list marker", crate::generated_list_marker::MAX_GENERATED_LIST_MARKER_BYTES;
    GENERATED_LIST_MARKER_COUNT: "generated list-marker count", crate::generated_list_marker::MAX_GENERATED_LIST_MARKERS;
    GENERATED_LIST_MARKER_TEXT: "RTF generated list-marker text", crate::generated_list_marker::MAX_GENERATED_LIST_MARKER_TOTAL_BYTES;
    GENERATOR_VALUE: "RTF generator value", crate::generator::MAX_GENERATOR_BYTES;
    GENERIC_FIELD_COUNT: "generic field count", crate::field::MAX_GENERIC_FIELDS;
    GROUP_NESTING_DEPTH: "group nesting depth", MAX_GROUP_NESTING_DEPTH;
    INFO_TEXT: "RTF info text", MAX_INFO_TEXT_BYTES;
    KINSOKU_CHARACTER_SET: "RTF kinsoku character set", crate::kinsoku::MAX_KINSOKU_BYTES;
    LATENT_STYLE_EXCEPTION_COUNT: "latent-style exception count", crate::latent_style::MAX_LATENT_STYLE_EXCEPTIONS;
    LATENT_STYLE_EXCEPTION_NAME: "RTF latent-style exception name", crate::latent_style::MAX_LATENT_STYLE_NAME_BYTES;
    LATENT_STYLE_TEXT: "RTF latent-style text", crate::latent_style::MAX_LATENT_STYLE_TEXT_BYTES;
    LEGACY_DRAWING_AGGREGATE_POINT_COUNT: "legacy drawing aggregate point count", crate::MAX_LEGACY_DRAWING_TOTAL_POINTS;
    LEGACY_DRAWING_DEPTH: "legacy drawing depth", crate::MAX_LEGACY_DRAWING_DEPTH;
    LEGACY_DRAWING_POLYLINE_POINT_COUNT: "legacy drawing polyline point count", crate::MAX_LEGACY_DRAWING_POINTS;
    LEGACY_DRAWING_PRIMITIVE_COUNT: "legacy drawing primitive count", crate::MAX_LEGACY_DRAWING_PRIMITIVES;
    LEGACY_DRAWING_TOP_LEVEL_COUNT: "legacy drawing top-level count", crate::MAX_LEGACY_DRAWINGS;
    LEGACY_NUMBERING_TEXT_BYTES: "RTF legacy-numbering text bytes", crate::legacy_numbering::MAX_LEGACY_NUMBERING_TEXT_BYTES;
    LEGACY_TEXT_BOX_COUNT: "legacy text-box count", crate::legacy_text_box::MAX_LEGACY_TEXT_BOXES;
    LEGACY_TEXT_BOX_TEXT: "RTF legacy text-box text", crate::legacy_text_box::MAX_LEGACY_TEXT_BOX_BYTES;
    LEGACY_WRITE_RESERVATION_PAYLOAD: "RTF legacy write-reservation payload", crate::MAX_WRITE_RESERVATION_BYTES;
    LIST_COUNT: "list count", MAX_LISTS;
    LIST_LEVEL_COUNT: "list level count", MAX_LIST_LEVELS;
    LIST_LEVEL_TAB_STOPS: "list level tab stops", MAX_LIST_TABS;
    LIST_OVERRIDE_COUNT: "list override count", MAX_LISTS;
    LIST_PICTURE_RECORD_COUNT: "list-picture record count", 65_536;
    LIST_TEXT: "RTF list text", MAX_LIST_TEXT_BYTES;
    LOGICAL_TABLE_COUNT: "logical table count", MAX_LOGICAL_TABLES;
    LOGICAL_TABLE_ROW_COUNT: "logical table row count", MAX_LOGICAL_TABLE_ROWS;
    MAIL_MERGE_FIELD_MAPPING_COUNT: "mail-merge field-mapping count", crate::MAX_MAIL_MERGE_FIELD_MAPPINGS;
    MAIL_MERGE_NESTING_DEPTH: "RTF mail-merge nesting depth", crate::MAX_MAIL_MERGE_NESTING_DEPTH;
    MAIL_MERGE_RECIPIENT_DATA_COUNT: "mail-merge recipient-data count", crate::MAX_MAIL_MERGE_RECIPIENT_DATA;
    MAIL_MERGE_STRING: "RTF mail-merge string", crate::MAX_MAIL_MERGE_STRING_BYTES;
    MATH_MATRIX_COLUMN_COUNT: "math matrix column count", crate::math::MAX_MATH_OBJECTS_PER_CONTAINER;
    MATH_NESTING_DEPTH: "RTF math nesting depth", crate::math::MAX_MATH_DEPTH;
    MATH_OBJECT_COUNT: "math object count", crate::math::MAX_MATH_OBJECTS_PER_CONTAINER;
    MATH_PROPERTY_COUNT: "math property count", crate::math::MAX_MATH_PROPERTIES_PER_DESTINATION;
    MATH_PROPERTY_VALUE: "RTF math property value", crate::math::MAX_MATH_PROPERTY_VALUE_BYTES;
    MATH_RUN_TEXT: "RTF math run text", crate::math::MAX_MATH_RUN_TEXT_BYTES;
    MATH_ZONE_COUNT: "math zone count", crate::math::MAX_MATH_ZONES;
    MOVE_BOOKMARK_AGGREGATE_TEXT: "RTF move-bookmark aggregate text", crate::move_bookmark::MAX_MOVE_BOOKMARK_TOTAL_BYTES;
    MOVE_BOOKMARK_COUNT: "move-bookmark count", crate::move_bookmark::MAX_MOVE_BOOKMARKS;
    MOVE_BOOKMARK_TAG_BYTES: "move bookmark tag bytes", crate::move_bookmark::MAX_MOVE_BOOKMARK_TAG_BYTES;
    NAVIGATION_ENTRY_COUNT: "navigation entry count", MAX_NAVIGATION_ENTRIES;
    NAVIGATION_ENTRY_NESTING_DEPTH: "navigation entry nesting depth", MAX_NAVIGATION_ENTRY_DEPTH;
    NAVIGATION_ENTRY_TEXT_BYTES: "navigation entry text bytes", MAX_NAVIGATION_ENTRY_TEXT_BYTES;
    NESTED_SHAPE_GROUP_COUNT: "nested shape group count", MAX_GROUPS_PER_GROUP;
    NOTE_COUNT: "note count", crate::section::MAX_NOTES;
    NOTE_SEPARATOR_ELEMENTS: "note separator elements", crate::note_separator::MAX_NOTE_SEPARATOR_ELEMENTS;
    NOTE_SEPARATOR_NESTING: "RTF note-separator nesting", 16;
    NOTE_SEPARATOR_TEXT: "RTF note-separator text", crate::note_separator::MAX_NOTE_SEPARATOR_TEXT_BYTES;
    NOTE_STORY_GROUP_NESTING: "RTF note-story group nesting", MAX_STORY_GROUP_DEPTH;
    NOTE_TEXT_BYTES: "note text bytes", crate::section::MAX_NOTE_BODY_BYTES;
    OBJECT_RESULT_TEXT: "RTF object result text", MAX_OBJECT_TEXT_BYTES;
    PANOSE_PAYLOAD: "RTF panose payload", 64;
    PARAGRAPH_TAB_STOPS: "RTF paragraph tab stops", crate::MAX_PARAGRAPH_TAB_STOPS;
    PASSWORDHASH_PAYLOAD: "RTF passwordhash payload", crate::info::MAX_PASSWORD_HASH_BYTES;
    PN_DESTINATIONS: "RTF pn destinations", crate::MAX_LEGACY_PARAGRAPH_NUMBERING_RECORDS;
    PROTECTION_RANGE_COUNT: "protection-range count", crate::protection_range::MAX_PROTECTION_RANGES;
    PROTECTION_RANGE_IDENTIFIER: "RTF protection-range identifier", crate::protection_range::MAX_PROTECTION_RANGE_ID_BYTES;
    PROTECTION_USERNAME: "RTF protection username", crate::MAX_PROTECTION_USER_BYTES;
    PROTECTION_USER_AGGREGATE_TEXT: "RTF protection-user aggregate text", crate::MAX_PROTECTION_USER_TOTAL_BYTES;
    PROTECTION_USER_COUNT: "protection-user count", crate::MAX_PROTECTION_USERS;
    REVISION_AUTHOR: "RTF revision author", MAX_REVISION_AUTHOR_BYTES;
    REVISION_AUTHOR_COUNT: "revision author count", MAX_REVISION_AUTHORS;
    REVISION_COUNT: "revision count", MAX_REVISIONS;
    REVISION_SAVE_ID_COUNT: "revision-save ID count", crate::revision_save::MAX_REVISION_SAVE_IDS;
    REVISION_TEXT_BYTES: "revision text bytes", crate::annotation::MAX_REVISION_TEXT_BYTES;
    SECTION_COUNT: "section count", MAX_SECTIONS;
    SHAPE_COUNT: "shape count", MAX_SHAPES;
    SHAPE_GROUP_CHILD_COUNT: "shape group child count", MAX_SHAPES_PER_GROUP;
    SHAPE_GROUP_COUNT: "shape group count", MAX_SHAPE_GROUPS;
    SHAPE_GROUP_INFO_COUNT: "shape-group info count", 32;
    SHAPE_GROUP_NESTING: "RTF shape group nesting", MAX_SHAPE_GROUP_DEPTH;
    SHAPE_GROUP_PROPERTY_COUNT: "shape group property count", MAX_SHAPE_PROPERTIES;
    SHAPE_INFO_COUNT: "shape-info count", 32;
    SHAPE_PROPERTY: "RTF shape property", MAX_SHAPE_PROPERTY_BYTES;
    SHAPE_PROPERTY_COUNT: "shape property count", MAX_SHAPE_PROPERTIES;
    SHAPE_TEXT: "RTF shape text", MAX_SHAPE_TEXT_BYTES;
    SHPRSLT_CONTENT: "RTF shprslt content", 16 * 1_048_576;
    SHPRSLT_NESTING: "RTF shprslt nesting", 64;
    SHPTXT_NESTING: "RTF shptxt nesting", 64;
    SMARTTAG_AGGREGATE_TEXT: "RTF SmartTag aggregate text", crate::smart_tag::MAX_SMART_TAG_TOTAL_BYTES;
    SMARTTAG_ATTRIBUTE_COUNT: "SmartTag attribute count", crate::smart_tag::MAX_SMART_TAG_ATTRIBUTES_PER_TAG;
    SMARTTAG_COUNT: "SmartTag count", crate::smart_tag::MAX_SMART_TAGS;
    SMARTTAG_NESTING_DEPTH: "RTF SmartTag nesting depth", crate::smart_tag::MAX_SMART_TAG_DEPTH;
    SOURCE_RUN_TEXT: "RTF source-run text", MAX_TEXT_INTERMEDIATE_BYTES;
    STORY_SHAPES: "story shapes", MAX_SHAPES;
    STORY_SHAPE_GROUPS: "story shape groups", MAX_SHAPE_GROUPS;
    STYLE_COUNT: "style count", MAX_STYLES;
    STYLE_LIST_FILTER: "RTF style-list filter", 4;
    STYLE_NAME: "RTF style name", MAX_STYLE_NAME_BYTES;
    TABLE_CELL_DEFINITION_COUNT: "table cell definition count", crate::MAX_TABLE_CELLS_PER_ROW;
    TABLE_NESTING_DEPTH: "table nesting depth", crate::MAX_TABLE_NESTING_DEPTH;
    TABLE_ROW_CELL_COUNT: "table row cell count", crate::MAX_TABLE_CELLS_PER_ROW;
    TRANSPORT_TEXT: "RTF transport text", MAX_TEXT_INTERMEDIATE_BYTES;
    UNICODE_FALLBACK: "RTF Unicode fallback", MAX_TEXT_INTERMEDIATE_BYTES;
    UNICODE_FALLBACK_TEXT: "RTF Unicode fallback text", MAX_TEXT_INTERMEDIATE_BYTES;
    UPR_NESTING: "RTF upr nesting", 8;
    USER_PROPERTY_COUNT: "user property count", MAX_USER_PROPERTIES;
    WINDOW_CAPTION: "RTF window caption", crate::MAX_WINDOW_CAPTION_BYTES;
    WRITE_RESERVATION_HASH: "RTF write-reservation hash", crate::MAX_WRITE_RESERVATION_BYTES * 2;
    XML_NAMESPACE_AGGREGATE_TEXT: "RTF XML namespace aggregate text", crate::xml_namespace::MAX_XML_NAMESPACE_TOTAL_BYTES;
    XML_NAMESPACE_COUNT: "XML namespace count", crate::xml_namespace::MAX_XML_NAMESPACES;
    XML_NAMESPACE_IDENTIFIER: "RTF XML namespace identifier", crate::xml_namespace::MAX_XML_NAMESPACE_BYTES;
    XSL_TRANSFORM_LOCATION: "RTF XSL transform location", crate::MAX_DOCUMENT_XSL_TRANSFORM_LOCATION_BYTES;
}
