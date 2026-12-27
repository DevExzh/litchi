//! PPT <-> PPTX conversion.
//!
//! Each converter reads the typed source package and builds the target
//! from scratch with the target crate's writer, recording every construct
//! in a [`Report`](crate::Report) through the crate's recorder.

mod animation;
mod chart_preview;
mod geometry;
mod headers;
pub(crate) mod ir;
#[cfg(feature = "legacy-odp")]
pub(crate) mod legacy_odp;
mod metadata;
mod model;
mod objects;
mod powerpoint95;
mod ppt_read;
mod ppt_write;
mod pptx;
mod presets;
mod wave;

use litchi_core::FileFormat;

use crate::convert::write_limited;
use crate::error::{Error, Result, Unsupported};
use crate::options::Options;
use crate::report::{Converted, Recorder};

fn bounded_usize(value: u64) -> Result<usize> {
    usize::try_from(value).map_err(|_| {
        Error::read(
            FileFormat::Ppt,
            litchi_ppt::Error::InvalidFormat(
                "reopen limit exceeds the platform addressable range".to_owned(),
            ),
        )
    })
}

fn ppt_open_options(options: &Options) -> Result<litchi_ppt::OpenOptions<'static>> {
    let limits = &options.reopen_limits;
    let limits = litchi_ppt::SourceLimits::builder()
        .max_input_bytes(bounded_usize(limits.max_input_bytes)?)
        .map_err(|error| Error::read(FileFormat::Ppt, error))?
        .max_entry_bytes(bounded_usize(limits.max_entry_bytes)?)
        .map_err(|error| Error::read(FileFormat::Ppt, error))?
        .max_aggregate_bytes(bounded_usize(limits.max_aggregate_bytes)?)
        .map_err(|error| Error::read(FileFormat::Ppt, error))?
        .build()
        .map_err(|error| Error::read(FileFormat::Ppt, error))?;
    Ok(litchi_ppt::OpenOptions::default().source_limits(limits))
}

fn pptx_open_options(options: &Options) -> Result<litchi_pptx::OpenOptions> {
    let limits = &options.reopen_limits;
    let limits = litchi_pptx::SourceLimits::builder()
        .max_input_bytes(limits.max_input_bytes)
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?
        .max_entry_bytes(limits.max_entry_bytes)
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?
        .max_aggregate_bytes(limits.max_aggregate_bytes)
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?
        .build()
        .map_err(|error| {
            Error::read(
                FileFormat::Pptx,
                litchi_pptx::Error::Invalid(error.to_string()),
            )
        })?;
    Ok(litchi_pptx::OpenOptions::default().source_limits(limits))
}

/// Converts a PPT presentation into a PPTX package.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn ppt_to_pptx(
    source: &litchi_ppt::Package,
    options: &Options,
) -> Result<Converted<litchi_pptx::Package>> {
    let mut recorder = Recorder::new(options);
    let deck = ppt_read::read(source, &mut recorder)?;
    let output = pptx::write(deck, &mut recorder)?;
    Ok(recorder.finish(output))
}

/// Converts a `PowerPoint` 95 or `PowerPoint` 4.0 presentation into a PPTX
/// package: the text
/// of each slide and its notes with basic font formatting. Other styles, pictures, embedded objects,
/// drawings without text, the masters, backgrounds and transitions are
/// recorded as findings.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn powerpoint95_to_pptx(
    source: &litchi_ppt::powerpoint95::Presentation,
    options: &Options,
) -> Result<Converted<litchi_pptx::Package>> {
    let mut recorder = Recorder::new(options);
    let deck = powerpoint95::read(source, FileFormat::Pptx, &mut recorder)?;
    let output = pptx::write(deck.into(), &mut recorder)?;
    Ok(recorder.finish(output))
}

/// Byte publication needs the authored package and the OPC writer's
/// checks, but has no use for the editable owner's replay index.
pub(crate) fn legacy_pptx_bytes(
    source: &litchi_ppt::powerpoint95::Presentation,
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    let mut recorder = Recorder::new(options);
    let deck = powerpoint95::read(source, FileFormat::Pptx, &mut recorder)?;
    let opc = pptx::assemble(deck.into(), &mut recorder)?;
    let bytes = write_limited(
        options,
        |sink| litchi_opc::PackageWriter::write_to_with_fast_relationships(sink, &opc),
        |error| Error::write(FileFormat::Pptx, litchi_pptx::Error::from(error)),
    )?;
    Ok(recorder.finish(bytes))
}

/// Converts a PPTX package into a PPT presentation.
///
/// # Errors
///
/// [`Error::LossRefused`] under [`OnLoss::Fail`](crate::OnLoss::Fail) and
/// [`Error::Write`] when the target cannot be built.
pub fn pptx_to_ppt(
    source: &litchi_pptx::Package,
    options: &Options,
) -> Result<Converted<litchi_ppt::Package>> {
    let mut recorder = Recorder::new(options);
    let deck = pptx::read(source, FileFormat::Ppt, &mut recorder)?;
    let output = ppt_write::write(&deck, &mut recorder)?;
    Ok(recorder.finish(output))
}

/// Reads `input` as `source`, converts it and serializes it as `target`.
pub(crate) fn convert_bytes(
    source: FileFormat,
    target: FileFormat,
    input: &[u8],
    options: &Options,
) -> Result<Converted<Vec<u8>>> {
    match (source, target) {
        (FileFormat::Ppt, FileFormat::Pptx) => {
            let open = ppt_open_options(options)?;
            let converted = match litchi_ppt::Package::from_bytes_with_options(input, open) {
                Ok(package) => ppt_to_pptx(&package, options)?,
                // A release older than PowerPoint 97: a PowerPoint 95 or
                // PowerPoint 4.0 presentation has its own reader; any other
                // keeps the native reader's refusal.
                Err(error @ litchi_ppt::Error::UnsupportedVersion { .. }) => {
                    // One parse serves both legacy releases; a file that is
                    // neither keeps the native reader's refusal.
                    match litchi_ppt::powerpoint95::Presentation::from_bytes_with_options(
                        input, open,
                    ) {
                        Ok(presentation) => return legacy_pptx_bytes(&presentation, options),
                        Err(litchi_ppt::Error::InvalidFormat(_)) => {
                            return Err(Error::read(source, error));
                        },
                        Err(failure) => return Err(Error::read(source, failure)),
                    }
                },
                Err(error) => return Err(Error::read(source, error)),
            };
            converted.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        (FileFormat::Pptx, FileFormat::Ppt) => {
            let package =
                litchi_pptx::Package::from_bytes_with_options(input, pptx_open_options(options)?)
                    .map_err(|error| Error::read(source, error))?;
            pptx_to_ppt(&package, options)?.try_map(|output| {
                write_limited(
                    options,
                    |sink| output.write_to(sink),
                    |error| Error::write(target, error),
                )
            })
        },
        _ => Err(Error::Unsupported {
            from: source,
            to: target,
            reason: Unsupported::NotAPair,
        }),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn empty_presentations_convert_both_ways() {
        let mut builder = litchi_ppt::Builder::new();
        builder.add_slide().unwrap();
        let ppt = builder.build().unwrap();
        let pptx = ppt_to_pptx(&ppt, &Options::new()).unwrap().output;
        assert_eq!(pptx.presentation().unwrap().slide_count().unwrap(), 1);
        let back = pptx_to_ppt(&pptx, &Options::new()).unwrap().output;
        assert_eq!(back.presentation().unwrap().slide_count(), 1);
        let empty = litchi_pptx::Package::new().unwrap();
        let ppt = pptx_to_ppt(&empty, &Options::new()).unwrap().output;
        assert_eq!(ppt.presentation().unwrap().slide_count(), 0);
    }

    #[test]
    fn reopen_limits_reach_both_slide_readers() {
        let mut builder = litchi_ppt::Builder::new();
        builder.add_slide().unwrap();
        let ppt = builder.build().unwrap();
        let ppt_bytes = ppt.to_bytes().unwrap();
        let options = Options::new().reopen_limits(
            crate::ReopenLimits::new()
                .max_input_bytes(u64::MAX)
                .max_entry_bytes(1),
        );
        let error = convert_bytes(FileFormat::Ppt, FileFormat::Pptx, &ppt_bytes, &options)
            .expect_err("the selected PPT entry ceiling must be enforced");
        assert!(matches!(
            error,
            Error::Read {
                format: FileFormat::Ppt,
                ..
            }
        ));

        let pptx = litchi_pptx::Package::new().unwrap();
        let pptx_bytes = pptx.to_bytes().unwrap();
        let error = convert_bytes(FileFormat::Pptx, FileFormat::Ppt, &pptx_bytes, &options)
            .expect_err("the selected PPTX entry ceiling must be enforced");
        assert!(matches!(
            error,
            Error::Read {
                format: FileFormat::Pptx,
                ..
            }
        ));
    }

    /// A one-slide PPT whose text box carries a Fade `AnimationInfoAtom`.
    fn animated_ppt() -> Vec<u8> {
        let mut shape = litchi_pptx::authoring::Shape::new(
            7,
            litchi_pptx::authoring::ShapeKind::Shape { text_box: true },
        );
        shape.xfrm = Some(litchi_pptx::authoring::Xfrm {
            cx: 2_000_000,
            cy: 800_000,
            ..litchi_pptx::authoring::Xfrm::default()
        });
        shape.text = Some(litchi_pptx::authoring::TextBody::plain("Animated"));
        let mut timing = litchi_pptx::animations::Sequence::new();
        timing.add(litchi_pptx::animations::EffectInstance::new(
            7,
            litchi_pptx::animations::Effect::Fade,
        ));
        let mut deck = litchi_pptx::authoring::Deck {
            width: 9_144_000,
            height: 6_858_000,
            ..litchi_pptx::authoring::Deck::default()
        };
        let mut slide = litchi_pptx::authoring::Slide::new(vec![shape]);
        slide.timing = Some(timing);
        deck.slides.push(slide);
        let source = litchi_pptx::authoring::write(&deck).unwrap();
        pptx_to_ppt(&source, &Options::new())
            .unwrap()
            .output
            .to_bytes()
            .unwrap()
    }

    #[test]
    fn a_group_converts_to_ppt_in_place() {
        use litchi_pptx::authoring::{Shape, ShapeKind, TextBody, Xfrm};
        let mut member = Shape::new(8, ShapeKind::Shape { text_box: true });
        member.xfrm = Some(Xfrm {
            cx: 1_270_000,
            cy: 635_000,
            ..Xfrm::default()
        });
        member.text = Some(TextBody::plain("Member"));
        let mut group = Shape::new(
            7,
            ShapeKind::Group {
                children: vec![member],
                child: (0, 0, 2_540_000, 1_270_000),
            },
        );
        // 1in by 0.5in from the slide's top-left, 2in by 1in.
        group.xfrm = Some(Xfrm {
            x: 914_400,
            y: 457_200,
            cx: 1_828_800,
            cy: 914_400,
            ..Xfrm::default()
        });
        let mut deck = litchi_pptx::authoring::Deck {
            width: 9_144_000,
            height: 6_858_000,
            ..litchi_pptx::authoring::Deck::default()
        };
        deck.slides
            .push(litchi_pptx::authoring::Slide::new(vec![group]));
        let source = litchi_pptx::authoring::write(&deck).unwrap();
        let converted = pptx_to_ppt(&source, &Options::new()).unwrap();
        let presentation = converted.output.presentation().unwrap();
        let slides = presentation.slides().unwrap();
        let shapes = slides[0].shapes().unwrap();
        let litchi_ppt::shapes::ShapeEnum::Group(group) = &shapes[0] else {
            panic!("expected a group");
        };
        // Master units, 576 per inch.
        assert_eq!(
            (group.left(), group.top(), group.width(), group.height()),
            (576, 288, 1152, 576)
        );
        assert_eq!(group.children().len(), 1);
    }

    #[test]
    fn an_animation_record_that_does_not_decode_is_a_finding() {
        // Diamond with direction 0x02, which MS-PPT 2.8.2 does not allow and
        // the legacy reader refuses: the slide converts with its text, and
        // its animations are dropped as unreadable.
        let mut bytes = animated_ppt();
        let header = [0x01, 0x00, 0xF1, 0x0F, 0x1C, 0x00, 0x00, 0x00];
        let at = bytes
            .windows(header.len())
            .position(|window| window == header)
            .expect("AnimationInfoAtom header")
            + header.len();
        bytes[at + 21] = 0x11;
        bytes[at + 22] = 0x02;
        let source = litchi_ppt::Package::from_bytes_with_options(
            &bytes,
            ppt_open_options(&Options::new()).unwrap(),
        )
        .unwrap();
        assert!(
            source.presentation().unwrap().slides().unwrap()[0]
                .animations()
                .is_err()
        );
        let converted = ppt_to_pptx(&source, &Options::new()).unwrap();
        assert!(converted.report.findings().iter().any(|finding| {
            finding.category == crate::report::Category::Animations
                && finding.reason == crate::report::Reason::UnreadableSource
        }));
        let slide = converted
            .output
            .presentation()
            .unwrap()
            .slide(0)
            .unwrap()
            .unwrap();
        assert!(slide.text().unwrap().contains("Animated"));
    }

    #[test]
    fn fade_animation_round_trips_through_the_legacy_leaf_writer() {
        let mut shape = litchi_pptx::authoring::Shape::new(
            7,
            litchi_pptx::authoring::ShapeKind::Shape { text_box: true },
        );
        shape.xfrm = Some(litchi_pptx::authoring::Xfrm {
            cx: 2_000_000,
            cy: 800_000,
            ..litchi_pptx::authoring::Xfrm::default()
        });
        shape.text = Some(litchi_pptx::authoring::TextBody::plain("Animated"));
        shape.equation = Some(
            "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>".to_owned(),
        );
        let mut timing = litchi_pptx::animations::Sequence::new();
        timing.add(litchi_pptx::animations::EffectInstance::new(
            7,
            litchi_pptx::animations::Effect::Fade,
        ));
        let mut deck = litchi_pptx::authoring::Deck {
            width: 9_144_000,
            height: 6_858_000,
            ..litchi_pptx::authoring::Deck::default()
        };
        let mut slide = litchi_pptx::authoring::Slide::new(vec![shape]);
        slide.timing = Some(timing);
        deck.slides.push(slide);
        let source = litchi_pptx::authoring::write(&deck).unwrap();
        let constrained = Options::new()
            .on_loss(crate::OnLoss::Fail)
            .equation_limits(litchi_equation::Limits::new(1, 1, 1).unwrap());
        assert!(pptx_to_ppt(&source, &constrained).is_err());
        let converted = pptx_to_ppt(&source, &Options::new()).unwrap();
        let presentation = converted.output.presentation().unwrap();
        let slide = presentation.slides().unwrap().remove(0);
        let animations = slide.animations().unwrap();
        assert_eq!(animations.len(), 1);
        assert_eq!(
            animations[0].animation.legacy_atom.as_ref().unwrap().effect,
            litchi_ppt::animation::LegacyAnimationEffect::Fade
        );
        assert_eq!(presentation.equations().unwrap().len(), 1);
        let round_trip = ppt_to_pptx(&converted.output, &Options::new()).unwrap();
        assert_eq!(
            round_trip
                .output
                .presentation()
                .unwrap()
                .slide(0)
                .unwrap()
                .unwrap()
                .equations()
                .unwrap()
                .len(),
            1
        );
        let typed = litchi_pptx::authoring::read(&round_trip.output).unwrap();
        assert_eq!(typed.slides[0].timing.as_ref().unwrap().len(), 1);
        assert_eq!(
            typed.slides[0].timing.as_ref().unwrap().animations[0].effect,
            litchi_pptx::animations::Effect::Fade
        );
        assert!(
            typed.slides[0]
                .shapes
                .iter()
                .any(|shape| shape.equation.is_some())
        );
    }
}
