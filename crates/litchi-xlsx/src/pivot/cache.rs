#[derive(Debug, Clone)]
pub enum Item {
    Missing,
    Index(u32),
    Number(f64),
    Boolean(bool),
    Error(String),
    String(String),
    DateTime(String),
}

impl Item {
    #[must_use]
    pub fn as_string(&self) -> String {
        match self {
            Self::Missing => String::new(),
            Self::Index(index) => index.to_string(),
            Self::Number(n) => n.to_string(),
            Self::Boolean(b) => (if *b { "TRUE" } else { "FALSE" }).to_string(),
            Self::Error(e) => e.clone(),
            Self::String(s) => s.clone(),
            Self::DateTime(d) => d.clone(),
        }
    }
}

/// Value types present in an inline PivotCache field (ECMA-376 §18.10.1.90).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
#[non_exhaustive]
pub struct SharedItemTypes {
    /// The field contains text, Boolean or error values.
    pub text: bool,
    /// The field contains at least one number.
    pub number: bool,
    /// All numeric values are integers and at least one is present.
    pub integer: bool,
    /// The field contains a date or time.
    pub date: bool,
    /// The field contains a missing value.
    pub blank: bool,
    /// A string exceeds 255 UTF-16 code units.
    pub long_text: bool,
}

impl SharedItemTypes {
    /// Include a numeric value in the field's number and integer flags.
    pub fn include_number(&mut self, number: f64) {
        self.integer = (!self.number || self.integer) && number.fract() == 0.0;
        self.number = true;
    }

    /// Include a string in the field's text and long-text flags.
    pub fn include_string(&mut self, value: &str) {
        self.text = true;
        self.long_text |= value.encode_utf16().take(256).count() > 255;
    }

    pub(crate) fn include(&mut self, item: &Item) {
        match item {
            Item::Number(n) => self.include_number(*n),
            Item::String(s) => self.include_string(s),
            Item::Boolean(_) | Item::Error(_) => self.text = true,
            Item::DateTime(_) => self.date = true,
            Item::Missing => self.blank = true,
            Item::Index(_) => {},
        }
    }
}

#[derive(Debug, Clone)]
pub struct Field {
    pub name: String,
    pub num_fmt_id: Option<u32>,
    pub database_field: bool,
    pub caption: Option<String>,
    pub property_name: Option<String>,
    pub server_field: Option<bool>,
    pub unique_list: bool,
    pub level: Option<u32>,
    pub formula: Option<String>,
    pub sql_type: Option<i32>,
    pub hierarchy: Option<i32>,
    pub mapping_count: Option<u32>,
    pub member_property_field: Option<bool>,
    pub shared_items: Vec<Item>,
    /// The types of values stored directly in cache records when this field has no shared items.
    pub inline_value_types: Option<SharedItemTypes>,
}

impl Default for Field {
    fn default() -> Self {
        Self {
            name: String::new(),
            num_fmt_id: None,
            database_field: true,
            caption: None,
            property_name: None,
            server_field: None,
            unique_list: true,
            level: None,
            formula: None,
            sql_type: None,
            hierarchy: None,
            mapping_count: None,
            member_property_field: None,
            shared_items: Vec::new(),
            inline_value_types: None,
        }
    }
}

#[derive(Debug, Clone)]
pub struct Definition {
    pub id: Option<String>,
    pub invalid: bool,
    pub save_data: bool,
    pub refresh_on_load: bool,
    pub optimize_memory: Option<bool>,
    pub enable_refresh: bool,
    pub refreshed_by: Option<String>,
    pub refreshed_date: Option<f64>,
    pub refreshed_date_iso: Option<String>,
    pub background_query: bool,
    pub missing_items_limit: Option<u32>,
    pub created_version: u8,
    pub refreshed_version: u8,
    pub min_refreshable_version: u8,
    pub record_count: Option<u32>,
    pub upgrade_on_refresh: Option<bool>,
    pub tuples_cache: Option<bool>,
    pub supports_subquery: Option<bool>,
    pub supports_advanced_drill: Option<bool>,
    pub source_type: String,
    pub source_connection_id: Option<u32>,
    pub source_worksheet: Option<String>,
    pub source_ref: Option<String>,
    pub source_name: Option<String>,
    pub source_relationship_id: Option<String>,
    pub cache_fields: Vec<Field>,
}

impl Default for Definition {
    fn default() -> Self {
        Self {
            id: None,
            invalid: false,
            save_data: true,
            refresh_on_load: false,
            optimize_memory: None,
            enable_refresh: true,
            refreshed_by: None,
            refreshed_date: None,
            refreshed_date_iso: None,
            background_query: true,
            missing_items_limit: None,
            created_version: 3,
            refreshed_version: 3,
            min_refreshable_version: 3,
            record_count: None,
            upgrade_on_refresh: None,
            tuples_cache: None,
            supports_subquery: None,
            supports_advanced_drill: None,
            source_type: "worksheet".to_string(),
            source_connection_id: None,
            source_worksheet: None,
            source_ref: None,
            source_name: None,
            source_relationship_id: None,
            cache_fields: Vec::new(),
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct CacheRecord {
    pub values: Vec<Item>,
}

#[derive(Debug, Clone, Default)]
pub struct Records {
    pub records: Vec<CacheRecord>,
}
