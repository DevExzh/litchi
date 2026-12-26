use super::{CoreError, Document, Event, Result, invalid};

impl Document {
    /// Insert an empty common styles section before automatic styles, master
    /// styles or the body. Returns `None` if the section already exists.
    /// This gives a first named style a slot in the flat package projection.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid XML or a document over its input limit.
    #[cold]
    pub fn with_style_container(&self) -> Result<Option<Self>> {
        self.with_container("styles", &[b"automatic-styles", b"master-styles", b"body"])
    }

    /// Provide a slot for the first derived paragraph style in the flat projection.
    ///
    /// # Errors
    ///
    /// Returns an error for malformed XML or a document over its input limit.
    #[cold]
    pub fn with_automatic_style_container(&self) -> Result<Option<Self>> {
        self.with_container("automatic-styles", &[b"master-styles", b"body"])
    }

    /// Ensure the two style containers needed to create the first page
    /// layout exist. Return `None` if neither needs inserting.
    ///
    /// # Errors
    /// Returns an error for invalid XML or a document over its input limit.
    pub fn with_page_containers(&self) -> Result<Option<Self>> {
        let automatic = self.with_automatic_style_container()?;
        let masters = automatic
            .as_ref()
            .unwrap_or(self)
            .with_container("master-styles", &[b"body"])?;
        Ok(masters.or(automatic))
    }

    /// Prepare the shared font declarations of an edited flat list label.
    ///
    /// # Errors
    /// Returns an error for malformed XML or an oversized document.
    #[doc(hidden)]
    pub fn with_label_fonts(&self) -> Result<Option<Self>> {
        self.with_container(
            "font-face-decls",
            &[b"styles", b"automatic-styles", b"master-styles", b"body"],
        )
    }

    fn with_container(&self, name: &str, before: &[&[u8]]) -> Result<Option<Self>> {
        use crate::body::xml::{Ns, Prefixes};
        let xml = self.xml();
        let prefixes = Prefixes::of_root(xml);
        let offsets = crate::core::private::XmlOffsets::new(xml);
        let mut reader = quick_xml::Reader::from_str(xml);
        let mut depth = 0usize;
        loop {
            let start = offsets.position(reader.buffer_position())?;
            let event = reader
                .read_event()
                .map_err(|_| CoreError::InvalidFormat("invalid flat ODT style container".into()))?;
            match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if depth == 1
                        && let Some((Ns::Office, local)) = prefixes.resolve(tag.name().as_ref())
                    {
                        match local {
                            _ if local == name.as_bytes() => return Ok(None),
                            _ if before.contains(&local) => {
                                let tag = format!("<{}:{name}/>", prefixes.prefix(Ns::Office));
                                let length = xml.len() + tag.len();
                                if length > self.limits.max_document_bytes {
                                    return Err(self.limits.input_exceeded(length));
                                }
                                let mut out = Vec::with_capacity(length);
                                out.extend_from_slice(&xml.as_bytes()[..start]);
                                out.extend_from_slice(tag.as_bytes());
                                out.extend_from_slice(&xml.as_bytes()[start..]);
                                return Self::from_bytes_with_limits(out, self.limits).map(Some);
                            },
                            _ => {},
                        }
                    }
                    if matches!(event, Event::Start(_)) {
                        depth += 1;
                    }
                },
                Event::End(_) => depth = depth.saturating_sub(1),
                Event::Eof => return invalid("flat ODT has no office body"),
                _ => {},
            }
        }
    }
}
