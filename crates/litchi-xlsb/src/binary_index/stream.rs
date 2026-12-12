//! BIFF12 framing over pinned worksheet data or successive inflater writes.

use std::io::{self, Write};
use std::ops::ControlFlow;

use litchi_opc::PartView;

use crate::package::error::{Error, Result};
use crate::raw::{self, Record, Records};

pub(crate) enum WorksheetData<'a> {
    Pinned(&'a [u8]),
    Stream(PartView<'a>),
}

impl WorksheetData<'_> {
    pub(crate) fn visit<B>(
        self,
        limits: super::Limits,
        mut visit: impl FnMut(Record<'_>) -> Result<ControlFlow<B>>,
    ) -> Result<ControlFlow<B>> {
        match self {
            Self::Pinned(bytes) => {
                if bytes.len() > limits.source_bytes {
                    return Err(super::limit(
                        super::LimitKind::WorksheetBytes,
                        bytes.len(),
                        limits.source_bytes,
                    ));
                }
                for record in Records::bounded(bytes, limits.raw)? {
                    if let ControlFlow::Break(value) = visit(record?)? {
                        return Ok(ControlFlow::Break(value));
                    }
                }
                Ok(ControlFlow::Continue(()))
            },
            Self::Stream(part) => {
                let mut sink = RecordSink::new(limits, visit);
                part.stream_to(&mut sink)?;
                sink.finish()
            },
        }
    }
}

/// Only the record crossing a chunk boundary needs to survive the write.
/// After a visitor break or a BIFF12 error the part reader still finishes
/// checking the ZIP member, including its length and CRC.
struct RecordSink<B, F> {
    limits: super::Limits,
    offset: usize,
    pending: Vec<u8>,
    visit: F,
    outcome: Result<ControlFlow<B>>,
}

impl<B, F: FnMut(Record<'_>) -> Result<ControlFlow<B>>> RecordSink<B, F> {
    fn new(limits: super::Limits, visit: F) -> Self {
        Self {
            limits,
            offset: 0,
            pending: Vec::new(),
            visit,
            outcome: Ok(ControlFlow::Continue(())),
        }
    }

    fn finish(self) -> Result<ControlFlow<B>> {
        let flow = self.outcome?;
        if !self.pending.is_empty() && flow.is_continue() {
            // The final write ended in a partial record. Recover the exact
            // same stage, offset and length error as a contiguous read.
            if let Some(Err(error)) = Records::new(&self.pending, self.limits.raw).next() {
                return Err(raw::shift_error(error, self.offset).into());
            }
        }
        Ok(flow)
    }

    fn accept(&mut self, bytes: &[u8]) -> Result<ControlFlow<B>> {
        let actual = self
            .offset
            .saturating_add(self.pending.len())
            .saturating_add(bytes.len());
        if actual > self.limits.source_bytes {
            return Err(super::limit(
                super::LimitKind::WorksheetBytes,
                actual,
                self.limits.source_bytes,
            ));
        }
        self.pending
            .try_reserve(bytes.len())
            .map_err(|source| Error::Allocation {
                resource: "XLSB worksheet record buffer",
                source,
            })?;
        self.pending.extend_from_slice(bytes);
        let mut records = Records::new(&self.pending, self.limits.raw);
        for record in records.by_ref() {
            let record = match record {
                Ok(record) => record,
                Err(raw::Error::Truncated { .. }) => break,
                Err(error) => return Err(raw::shift_error(error, self.offset).into()),
            };
            if let ControlFlow::Break(value) = (self.visit)(record.at_base(self.offset))? {
                return Ok(ControlFlow::Break(value));
            }
        }
        let consumed = records.offset();
        self.offset += consumed;
        self.pending.drain(..consumed);
        Ok(ControlFlow::Continue(()))
    }
}

impl<B, F: FnMut(Record<'_>) -> Result<ControlFlow<B>>> Write for RecordSink<B, F> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        // Keep the buffer bounded even if an uncompressed member arrives in
        // one write. Header::parse checks the payload ceiling before growth.
        for chunk in bytes.chunks(64 * 1024) {
            if !matches!(self.outcome, Ok(ControlFlow::Continue(()))) {
                break;
            }
            self.outcome = self.accept(chunk);
        }
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::binary_index::Limits;

    #[test]
    fn record_offsets_and_values_survive_every_chunk_boundary() {
        let mut bytes = Vec::new();
        let mut writer = raw::Encoder::new(&mut bytes, raw::Limits::DEFAULT);
        writer
            .write_record(raw::kind::BEGIN_SHEET_DATA, &[])
            .unwrap();
        writer.write_record(raw::kind::CELL_ST, &[7; 160]).unwrap();
        writer.write_record(raw::kind::END_SHEET_DATA, &[]).unwrap();
        let expected = Records::new(&bytes, raw::Limits::DEFAULT)
            .map(|record| {
                let record = record.unwrap();
                (record.offset(), record.kind(), record.payload().to_vec())
            })
            .collect::<Vec<_>>();
        for split in 0..=bytes.len() {
            let mut values = Vec::new();
            let mut sink = RecordSink::new(Limits::DEFAULT, |record: Record<'_>| {
                values.push((record.offset(), record.kind(), record.payload().to_vec()));
                Ok(ControlFlow::<()>::Continue(()))
            });
            sink.write_all(&bytes[..split]).unwrap();
            sink.write_all(&bytes[split..]).unwrap();
            assert!(sink.finish().unwrap().is_continue());
            assert_eq!(values, expected);
        }
    }

    #[test]
    fn failed_or_stopped_streams_do_not_visit_the_tail() {
        let bytes = [0, 1, 0, 5, 8, 1];
        let mut sink = RecordSink::new(Limits::DEFAULT, |_| Ok(ControlFlow::<()>::Continue(())));
        for byte in bytes {
            sink.write_all(&[byte]).unwrap();
        }
        let expected = Records::new(&bytes, raw::Limits::DEFAULT)
            .nth(1)
            .unwrap()
            .unwrap_err();
        assert_eq!(
            sink.finish().unwrap_err().to_string(),
            Error::from(expected).to_string()
        );

        let mut sink = RecordSink::new(Limits::DEFAULT, |record: Record<'_>| {
            Ok(ControlFlow::Break(record.offset()))
        });
        sink.write_all(&bytes).unwrap();
        assert_eq!(sink.finish().unwrap(), ControlFlow::Break(0));
    }
}
