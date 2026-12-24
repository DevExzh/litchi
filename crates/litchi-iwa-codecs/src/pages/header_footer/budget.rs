use super::{DecodeError, DecodeOptions, DecodeReport, RewriteReport, WireResourceLimit};

pub(super) const fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            input_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            references: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
            max_references: options.max_references,
            max_depth: 0,
            max_nesting: options.recursion_limit,
            allocations: 0,
            retained_bytes: source.len(),
            scratch_bytes: 0,
        }
    }

    pub(super) fn charge_field(&mut self) -> Result<(), DecodeError> {
        self.charge_fields(1)
    }

    fn charge_fields(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(amount);
        if observed > self.max_fields {
            return Err(DecodeError::limit(WireResourceLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn ensure_fields(&self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.fields.saturating_add(amount);
        if observed > self.max_fields {
            return Err(DecodeError::limit(WireResourceLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        Ok(())
    }

    pub(super) fn charge_message(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeError> {
        self.charge_depth(depth)?;
        self.charge_work(bytes.saturating_mul(2))
    }

    pub(super) fn charge_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.max_nesting {
            return Err(DecodeError::limit(WireResourceLimit::Nesting {
                observed: depth,
                maximum: self.max_nesting,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(amount);
        if observed > self.max_work_bytes {
            return Err(DecodeError::limit(WireResourceLimit::WorkBytes {
                observed,
                maximum: self.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    pub(super) fn ensure_work(&self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.saturating_add(amount);
        if observed > self.max_work_bytes {
            return Err(DecodeError::limit(WireResourceLimit::WorkBytes {
                observed,
                maximum: self.max_work_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn charge_reference(&mut self, maximum: usize) -> Result<(), DecodeError> {
        let observed = self.references.saturating_add(1);
        if observed > maximum {
            return Err(DecodeError::limit(WireResourceLimit::References {
                observed,
                maximum,
            }));
        }
        self.references = observed;
        Ok(())
    }

    pub(super) fn ensure_references(&self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.references.saturating_add(amount);
        if observed > self.max_references {
            return Err(DecodeError::limit(WireResourceLimit::References {
                observed,
                maximum: self.max_references,
            }));
        }
        Ok(())
    }

    pub(super) fn ensure_depth(&self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.max_nesting {
            return Err(DecodeError::limit(WireResourceLimit::Nesting {
                observed: depth,
                maximum: self.max_nesting,
            }));
        }
        Ok(())
    }

    pub(super) fn record_allocation(&mut self, amount: usize) {
        self.allocations = self.allocations.saturating_add(1);
        self.retained_bytes = amount;
    }

    pub(super) const fn decode_report(&self) -> DecodeReport {
        DecodeReport {
            input_bytes: self.input_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    pub(super) const fn rewrite_report(
        &self,
        input_bytes: usize,
        output_bytes: usize,
        changed: bool,
    ) -> RewriteReport {
        RewriteReport {
            input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
            changed,
        }
    }
}

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) input_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) references: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
    pub(super) max_references: usize,
    pub(super) max_depth: u32,
    max_nesting: u32,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}
