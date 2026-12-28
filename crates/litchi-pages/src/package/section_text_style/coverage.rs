//! Match requested character properties across all affected text runs.

use super::{CharacterProperties, Run, TextSpan};

/// Walk the read-back runs and the staged boundaries together. A missing
/// run boundary must not hide a different requested value inside a run.
pub(super) fn styles_match(runs: &[Run], spans: &[(TextSpan, CharacterProperties)]) -> bool {
    let Some(mut cursor) = spans.iter().map(|(span, _)| span.start()).min() else {
        return true;
    };
    let end = spans
        .iter()
        .map(|(span, _)| span.end())
        .max()
        .unwrap_or(cursor);
    for run in runs {
        if run.span.start() > cursor {
            return false;
        }
        while cursor < run.span.end() && cursor < end {
            let mut next = run.span.end().min(end);
            let mut requested = CharacterProperties::new();
            // The last edit wins independently for each property.
            for (span, style) in spans.iter().rev() {
                if span.start() > cursor {
                    next = next.min(span.start());
                } else if span.end() > cursor {
                    next = next.min(span.end());
                    requested.inherit(style);
                }
            }
            if !overrides_hold(&run.style, &requested) {
                return false;
            }
            cursor = next;
        }
        if cursor == end {
            return true;
        }
    }
    false
}

/// Compare only the properties explicitly requested for this interval.
fn overrides_hold(run: &CharacterProperties, requested: &CharacterProperties) -> bool {
    fn same<T: PartialEq>(run: Option<&T>, requested: Option<&T>) -> bool {
        requested.is_none() || run == requested
    }
    same(run.bold.as_ref(), requested.bold.as_ref())
        && same(run.italic.as_ref(), requested.italic.as_ref())
        && same(run.underline.as_ref(), requested.underline.as_ref())
        && same(run.strikethrough.as_ref(), requested.strikethrough.as_ref())
        && same(run.size.as_ref(), requested.size.as_ref())
        && same(run.font_name.as_ref(), requested.font_name.as_ref())
        && same(run.color.as_ref(), requested.color.as_ref())
}

#[cfg(test)]
mod verification_tests {
    use super::{CharacterProperties, Run, TextSpan, overrides_hold, styles_match};

    #[test]
    fn verification_requires_coverage_at_each_change_of_value() {
        let mut bold = CharacterProperties::new();
        bold.bold = Some(true);
        let mut plain = CharacterProperties::new();
        plain.bold = Some(false);
        let span = |start, end| TextSpan::from_utf16_indexes(start, end).unwrap();
        let requests = [(span(1, 6), bold.clone()), (span(3, 5), plain.clone())];
        let runs = [
            Run {
                span: span(0, 3),
                style: bold.clone(),
            },
            Run {
                span: span(3, 5),
                style: plain,
            },
            Run {
                span: span(5, 6),
                style: bold.clone(),
            },
        ];
        assert!(styles_match(&runs, &requests));
        assert!(!styles_match(&runs[1..], &requests));
        assert!(!styles_match(&runs[..2], &requests));
        assert!(!styles_match(&[], &requests));
        let merged = [Run {
            span: span(0, 6),
            style: bold,
        }];
        assert!(!styles_match(&merged, &requests));
    }

    #[test]
    fn a_different_value_cannot_satisfy_a_requested_override() {
        let mut requested = CharacterProperties::new();
        requested.bold = Some(false);
        requested.italic = Some(true);
        requested.size = Some(14.5);
        requested.font_name = Some("Helvetica".to_owned());
        requested.color = Some([20, 40, 60]);
        let mut actual = requested.clone();
        actual.underline = Some(false);
        assert!(overrides_hold(&actual, &requested));
        for change in [
            |s: &mut CharacterProperties| s.bold = Some(true),
            |s: &mut CharacterProperties| s.italic = Some(false),
            |s: &mut CharacterProperties| s.size = Some(14.0),
            |s: &mut CharacterProperties| s.font_name = Some("Courier".to_owned()),
            |s: &mut CharacterProperties| s.color = Some([20, 40, 59]),
        ] {
            let mut wrong = actual.clone();
            change(&mut wrong);
            assert!(!overrides_hold(&wrong, &requested));
        }
    }
}
