use super::{DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MAX_RECURSION, size_of};

#[derive(Debug, Clone, Copy)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    formats: usize,
    conditions: usize,
    text_bytes: usize,
    allocations: usize,
    scratch_bytes: usize,
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        let hard = usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_| DecodeError::invalid())?;
        if options.max_message_bytes > hard {
            return Err(DecodeError::limited(DecodeLimit::InputBytes {
                observed: options.max_message_bytes,
                maximum: hard,
            }));
        }
        if source.len() > options.max_message_bytes {
            return Err(DecodeError::limited(DecodeLimit::InputBytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
            }));
        }
        if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION,
            }));
        }
        Ok(Self {
            options,
            input_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            references: 0,
            formats: 0,
            conditions: 0,
            text_bytes: 0,
            allocations: 0,
            scratch_bytes: 0,
        })
    }

    pub(super) fn for_iterator(source: &[u8]) -> Self {
        Self {
            options: DecodeOptions::for_source(source),
            input_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            references: 0,
            formats: 0,
            conditions: 0,
            text_bytes: 0,
            allocations: 0,
            scratch_bytes: 0,
        }
    }

    /// Account for one generated Buffa `RepeatedView` backing collection.
    ///
    /// Buffa 0.9.2 stores repeated borrowed byte values in a `Vec<&[u8]>`.
    /// The generated lazy decoder grows that vector with `push`, so its final
    /// capacity is not necessarily the exact item count.  A power-of-two
    /// capacity with the current non-zero minimum (four elements) is a
    /// conservative bound for the pinned Buffa/Rust implementation.  The
    /// collection is one logical allocation unit even when growth performs
    /// more than one allocator call; this is the same logical allocation
    /// accounting used by the prepared rewrite APIs.
    pub(super) fn repeated_view(&mut self, count: usize) -> Result<(), DecodeError> {
        if count == 0 {
            return Ok(());
        }
        let capacity = count
            .checked_next_power_of_two()
            .ok_or_else(DecodeError::invalid)?
            .max(4);
        let bytes = capacity
            .checked_mul(size_of::<&[u8]>())
            .ok_or_else(DecodeError::invalid)?;
        self.allocations = self
            .allocations
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
        self.scratch_bytes = self
            .scratch_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        Ok(())
    }

    pub(super) fn field(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: self.options.max_fields,
            })
        })?;
        self.work(bytes)?;
        self.max_depth = self.max_depth.max(depth);
        if self.fields > self.options.max_fields {
            return Err(DecodeError::limited(DecodeLimit::Fields {
                observed: self.fields,
                maximum: self.options.max_fields,
            }));
        }
        if depth > self.options.recursion_limit {
            return Err(DecodeError::limited(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        Ok(())
    }

    pub(super) fn work(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.work_bytes = self.work_bytes.checked_add(bytes).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: self.options.max_work_bytes,
            })
        })?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::limited(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: self.options.max_work_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn reference(&mut self) -> Result<(), DecodeError> {
        self.references = self.references.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::References {
                observed: usize::MAX,
                maximum: self.options.max_references,
            })
        })?;
        if self.references > self.options.max_references {
            return Err(DecodeError::limited(DecodeLimit::References {
                observed: self.references,
                maximum: self.options.max_references,
            }));
        }
        Ok(())
    }

    pub(super) fn format(&mut self) -> Result<(), DecodeError> {
        self.formats = self.formats.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Formats {
                observed: usize::MAX,
                maximum: self.options.max_items,
            })
        })?;
        if self.formats > self.options.max_items {
            return Err(DecodeError::limited(DecodeLimit::Formats {
                observed: self.formats,
                maximum: self.options.max_items,
            }));
        }
        Ok(())
    }

    pub(super) fn condition(&mut self) -> Result<(), DecodeError> {
        self.conditions = self.conditions.checked_add(1).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Conditions {
                observed: usize::MAX,
                maximum: self.options.max_items,
            })
        })?;
        if self.conditions > self.options.max_items {
            return Err(DecodeError::limited(DecodeLimit::Conditions {
                observed: self.conditions,
                maximum: self.options.max_items,
            }));
        }
        Ok(())
    }

    pub(super) fn text(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.text_bytes = self.text_bytes.checked_add(bytes).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Text {
                observed: usize::MAX,
                maximum: self.options.max_text_bytes,
            })
        })?;
        if self.text_bytes > self.options.max_text_bytes {
            return Err(DecodeError::limited(DecodeLimit::Text {
                observed: self.text_bytes,
                maximum: self.options.max_text_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn finish(self, output_bytes: usize) -> DecodeReport {
        DecodeReport {
            input_bytes: self.input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            formats: self.formats,
            conditions: self.conditions,
            text_bytes: self.text_bytes,
            allocations: self.allocations,
            retained_bytes: self.input_bytes.saturating_add(output_bytes),
            scratch_bytes: self.scratch_bytes,
        }
    }
}
