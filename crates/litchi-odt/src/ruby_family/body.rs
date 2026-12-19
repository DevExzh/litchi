//! Style references from content.xml. Header automatic styles in styles.xml
//! belong to a separate scope. The body can use common styles from that part.

use std::collections::{BTreeMap, BTreeSet};

use super::{
    Alignment, Event, MAX_DEPTH, MAX_STYLES, MAX_XML, Ns, NsReader, Position, Properties, Result,
    Style, bad, codec::attributes, ns,
};

#[derive(Debug)]
struct Definition {
    style: Style,
    opaque: bool,
    unknown_position: bool,
}

#[derive(Debug, Default)]
pub(crate) struct BodyStyles {
    common: BTreeMap<String, Definition>,
    automatic: BTreeMap<String, Definition>,
    default: Option<Definition>,
    pub(crate) character: BTreeSet<String>,
}

impl BodyStyles {
    pub(crate) fn read(common: &str, content: &str) -> Result<Self> {
        let mut styles = Self::default();
        styles.scan(common, false)?;
        styles.scan(content, true)?;
        Ok(styles)
    }

    fn scan(&mut self, xml: &str, automatic: bool) -> Result<()> {
        if xml.len() > MAX_XML {
            return Err(bad("ruby styles XML is too large"));
        }
        let mut reader = NsReader::from_str(xml);
        reader.config_mut().expand_empty_elements = true;
        let mut depth = 0;
        let mut in_styles = false;
        let mut active: Option<Definition> = None;
        loop {
            let (resolved, event) = reader
                .read_resolved_event()
                .map_err(|e| bad(format!("invalid ODT styles: {e}")))?;
            let namespace = ns(&resolved);
            match event {
                Event::Start(tag) => {
                    depth += 1;
                    let local = tag.local_name();
                    let local = local.as_ref();
                    if depth == 2 {
                        in_styles = namespace == Ns::Office
                            && if automatic {
                                local == b"automatic-styles"
                            } else {
                                local == b"styles"
                            };
                    } else if let Some(def) = active.as_mut() {
                        if depth != 4
                            || namespace != Ns::Style
                            || local != b"ruby-properties"
                            || def.style.properties.is_some()
                        {
                            def.opaque = true;
                            continue;
                        }
                        let mut props = Properties::default();
                        let mut extension = None;
                        for (ns, key, value) in attributes(&reader, &tag)? {
                            match (ns, key.as_str()) {
                                (Ns::Style, "ruby-position") => {
                                    props.position = Some(Position::parse(&value)?)
                                },
                                (Ns::Style, "ruby-align") => {
                                    props.alignment = Some(Alignment::parse(&value)?)
                                },
                                (Ns::Loext, "ruby-position") => extension = Some(value),
                                _ => def.opaque = true,
                            }
                        }
                        // LibreOffice's extension supersedes the ODF fallback
                        // regardless of attribute order.
                        if let Some(value) = extension {
                            props.position = Position::parse(&value).ok();
                            def.unknown_position = props.position.is_none();
                            def.opaque |= def.unknown_position;
                        }
                        def.style.properties = Some(props);
                    } else if in_styles
                        && depth == 3
                        && namespace == Ns::Style
                        && matches!(local, b"style" | b"default-style")
                    {
                        let mut family = String::new();
                        let mut style = Style {
                            name: String::new(),
                            display_name: None,
                            parent_style_name: None,
                            properties: None,
                        };
                        let mut opaque = false;
                        for (ns, key, value) in attributes(&reader, &tag)? {
                            match (ns, key.as_str()) {
                                (Ns::Style, "family") => family = value,
                                (Ns::Style, "name") => style.name = value,
                                (Ns::Style, "parent-style-name") => {
                                    style.parent_style_name = Some(value)
                                },
                                (Ns::Style, "display-name") => style.display_name = Some(value),
                                _ => opaque = true,
                            }
                        }
                        match family.as_str() {
                            "text" if local == b"style" => {
                                self.character.insert(style.name);
                            },
                            "ruby" => {
                                active = Some(Definition {
                                    style,
                                    opaque,
                                    unknown_position: false,
                                })
                            },
                            _ => {},
                        }
                    }
                },
                Event::End(tag) => {
                    if depth == 3
                        && let Some(def) = active.take()
                    {
                        if tag.local_name().as_ref() == b"default-style" {
                            self.default = Some(def);
                        } else {
                            let map = if automatic {
                                &mut self.automatic
                            } else {
                                &mut self.common
                            };
                            if map.len() >= MAX_STYLES {
                                return Err(bad("too many ruby styles"));
                            }
                            map.insert(def.style.name.clone(), def);
                        }
                    }
                    depth -= 1;
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(())
    }

    fn definition(&self, name: &str) -> Option<&Definition> {
        self.automatic.get(name).or_else(|| self.common.get(name))
    }

    pub(crate) fn style(&self, name: &str) -> Option<&Style> {
        self.definition(name).map(|def| &def.style)
    }

    /// Resolve each property separately. A parent always names a common style.
    pub(crate) fn resolve(&self, name: Option<&str>) -> (Properties, bool) {
        let mut properties = Properties::default();
        let mut opaque = false;
        let mut position_set = false;
        let mut current = name.and_then(|name| self.definition(name));
        let mut default = self.default.as_ref();
        for _ in 0..MAX_DEPTH {
            let Some(def) = current.or_else(|| default.take()) else {
                return (properties, opaque);
            };
            opaque |= def.opaque;
            if let Some(props) = &def.style.properties {
                if !position_set {
                    properties.position = props.position;
                    position_set = def.unknown_position || props.position.is_some();
                }
                properties.alignment = properties.alignment.or(props.alignment);
            }
            current = def
                .style
                .parent_style_name
                .as_ref()
                .and_then(|parent| self.common.get(parent));
        }
        (properties, true)
    }
}
