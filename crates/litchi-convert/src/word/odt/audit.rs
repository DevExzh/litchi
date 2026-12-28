//! Reopen the authored ODT under the caller's limits and compare its stories.

use crate::error::{Error, Result};
use crate::report::{Recorder, Story};
use crate::word::{model::*, record_story_loss, record_written_loss};
use litchi_core::FileFormat;
use litchi_odt::body::Kind;

pub(super) fn verify(source: &Document, output: &[u8], rec: &mut Recorder<'_>) -> Result<()> {
    use litchi_odf_common::{OpenOptions, SourceLimits};
    let limits = rec.options().reopen_limits;
    let max = SourceLimits::MAXIMUM;
    let bounded = SourceLimits::builder()
        .max_input_bytes(limits.max_input_bytes.min(max.max_input_bytes()))
        .and_then(|b| b.max_entry_bytes(limits.max_entry_bytes.min(max.max_entry_bytes())))
        .and_then(|b| {
            b.max_aggregate_bytes(limits.max_aggregate_bytes.min(max.max_aggregate_bytes()))
        })
        .and_then(|b| b.build())
        .map_err(write_error)?;
    let package = litchi_odt::Package::from_bytes_with_options(
        output,
        OpenOptions::new().source_limits(bounded),
    )
    .map_err(write_error)?;
    if !rec.options().verify_output {
        return Ok(());
    }
    let target = package.document().map_err(write_error)?;
    let body = target.body().map_err(write_error)?;
    let mut main = Expected::default();
    main.blocks(&source.body);
    let actual = body.root().text().map_err(write_error)?;
    record_written_loss(Story::Main, &main.text, &actual, rec)?;
    for (kind, story) in [
        (Kind::Footnote, Story::Footnote),
        (Kind::Endnote, Story::Endnote),
        (Kind::Annotation, Story::Comment),
        (Kind::TextBox, Story::TextBox),
    ] {
        let mut actual = String::new();
        for n in body.nodes().filter(|n| n.kind() == kind) {
            if matches!(story, Story::Footnote | Story::Endnote) {
                actual.push('\u{2}');
                note_paragraphs(n, &mut actual)?;
            } else {
                actual.push_str(&n.text().map_err(write_error)?);
                actual.push('\n');
            }
        }
        let mut expected = Expected::default();
        match story {
            Story::Footnote => {
                for note in &source.footnotes {
                    expected.text.push('\u{2}');
                    expected.blocks(&note.blocks);
                }
            },
            Story::Endnote => {
                for note in &source.endnotes {
                    expected.text.push('\u{2}');
                    expected.blocks(&note.blocks);
                }
            },
            Story::Comment => {
                for comment in &source.comments {
                    expected.blocks(&comment.blocks);
                }
            },
            _ => expected.text = std::mem::take(&mut main.boxes),
        }
        if matches!(story, Story::Footnote | Story::Endnote) {
            record_written_loss(story, &expected.text, &actual, rec)?;
        } else {
            // Annotations can appear in a different order at their anchors.
            record_story_loss(story, &expected.text, &actual, rec)?;
        }
    }
    use litchi_odt::body::{Parts, parts::RegionKind as Region};
    let parts = Parts::build(body).map_err(write_error)?;
    let regions: std::collections::HashMap<_, _> = parts
        .view(body)
        .regions()
        .map(|r| ((r.master_index(), r.kind()), r))
        .collect();
    for (i, s) in source.sections.iter().enumerate() {
        for (story, slot, kind) in [
            (Story::Header, &s.headers.default, Region::Header),
            (Story::Footer, &s.footers.default, Region::Footer),
            (Story::Header, &s.headers.first, Region::HeaderFirst),
            (Story::Footer, &s.footers.first, Region::FooterFirst),
            (Story::Header, &s.headers.even, Region::HeaderLeft),
            (Story::Footer, &s.footers.even, Region::FooterLeft),
        ] {
            if let Some(blocks) = slot {
                let mut expected = Expected::default();
                expected.blocks(blocks);
                let actual = regions
                    .get(&(i, kind))
                    .map(|r| r.text())
                    .transpose()
                    .map_err(write_error)?
                    .unwrap_or_default();
                record_written_loss(story, &expected.text, &actual, rec)?;
            }
        }
    }
    Ok(())
}

// The aggregate ODT text accessor collapses consecutive empty paragraphs.
fn note_paragraphs(node: litchi_odt::body::Node<'_>, out: &mut String) -> Result<()> {
    for child in node.children() {
        if matches!(child.kind(), Kind::Paragraph | Kind::Heading) {
            out.push_str(&child.text().map_err(write_error)?);
            out.push('\n');
        } else {
            note_paragraphs(child, out)?;
        }
    }
    Ok(())
}

fn write_error(e: impl Into<crate::LeafError>) -> Error {
    Error::write(FileFormat::Odt, e)
}

#[derive(Default)]
struct Expected {
    text: String,
    boxes: String,
    field_codes: Vec<bool>,
}

impl Expected {
    fn blocks(&mut self, blocks: &[Block]) {
        for b in blocks {
            match b {
                Block::Paragraph(p) => {
                    for inline in &p.inlines {
                        match inline {
                            Inline::FieldBegin(_) => self.field_codes.push(true),
                            Inline::FieldSeparator(_) => {
                                if let Some(v) = self.field_codes.last_mut() {
                                    *v = false;
                                }
                            },
                            Inline::FieldEnd(_) => {
                                self.field_codes.pop();
                            },
                            _ if self.field_codes.contains(&true) => {},
                            Inline::Text { text, props } if visible(props) => {
                                self.text.push_str(text)
                            },
                            Inline::Tab(p) if visible(p) => self.text.push('\t'),
                            Inline::Break { props, .. } if visible(props) => self.text.push('\n'),
                            Inline::NoBreakHyphen(p) if visible(p) => self.text.push('\u{2011}'),
                            Inline::SoftHyphen(p) if visible(p) => self.text.push('\u{ad}'),
                            Inline::Symbol {
                                character, props, ..
                            } if visible(props) => {
                                self.text.extend(char::from_u32((*character).into()))
                            },
                            Inline::TextBox { text, props, .. } if visible(props) => {
                                self.boxes.push_str(text);
                                self.boxes.push('\n');
                            },
                            _ => {},
                        }
                    }
                    self.text.push('\n');
                },
                Block::Table(t) => {
                    for row in &t.rows {
                        for cell in &row.cells {
                            self.blocks(&cell.blocks);
                        }
                    }
                },
            }
        }
    }
}

fn visible(p: &RunProps) -> bool {
    p.revision
        .as_ref()
        .is_none_or(|r| r.kind != RevisionKind::Deleted)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::word::odt::write;
    use crate::{Category, Location, OnLoss, Options, ReopenLimits};

    fn block(text: &str) -> Block {
        Block::Paragraph(Paragraph {
            inlines: vec![Inline::Text {
                text: text.into(),
                props: RunProps::default(),
            }],
            ..Default::default()
        })
    }

    #[test]
    fn missing_note_text_is_found_after_reopen_even_when_the_body_contains_it() {
        let source = Document {
            body: vec![block("body and note")],
            footnotes: vec![Note {
                blocks: vec![block("note")],
            }],
            ..Default::default()
        };
        let changed = Document {
            body: source.body.clone(),
            ..Default::default()
        };
        let options = Options::new();
        let output =
            write::write(&changed, &Default::default(), &mut Recorder::new(&options)).unwrap();
        let mut recorder = Recorder::new(&options);
        verify(&source, &output, &mut recorder).unwrap();
        assert!(
            recorder
                .finish(())
                .report
                .findings_in(Category::Text)
                .any(|f| matches!(
                    f.location,
                    Location::Paragraph {
                        story: Story::Footnote,
                        ..
                    }
                ))
        );
        let strict = Options::new().on_loss(OnLoss::Fail);
        assert!(matches!(
            verify(&source, &output, &mut Recorder::new(&strict)),
            Err(Error::LossRefused { .. })
        ));
        verify(
            &source,
            &output,
            &mut Recorder::new(&strict.verify_output(false)),
        )
        .unwrap();
    }

    #[test]
    fn both_modes_enforce_the_output_reopen_ceiling() {
        let options = Options::new();
        let source = Document {
            body: vec![block("hello")],
            ..Default::default()
        };
        let output =
            write::write(&source, &Default::default(), &mut Recorder::new(&options)).unwrap();
        for verify_output in [true, false] {
            let limited = Options::new()
                .verify_output(verify_output)
                .reopen_limits(ReopenLimits::new().max_entry_bytes(16));
            assert!(matches!(
                verify(&source, &output, &mut Recorder::new(&limited)),
                Err(Error::Write {
                    format: FileFormat::Odt,
                    ..
                })
            ));
        }
    }
}
