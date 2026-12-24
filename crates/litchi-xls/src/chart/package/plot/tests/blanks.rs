use super::*;
use crate::chart::wire::{SHT_PROPS, record};
use PlotChange::Blanks;

// The complete Excel payloads of the area (zero) and pie (gap) charts.
const ZERO: &[u8] = &[
    0x9e, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 10, 0, 0, 0, 0, 0, 5, 0, 2, 0, 0x5b, 0, 0, 0, 0, 0, 0, 0,
];
const GAP: &[u8] = &[
    0x9e, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 16, 0, 0, 0, 0, 0, 5, 0, 2, 0, 0x5b, 0, 0, 0, 6, 0,
    0x66, 0, 0x67, 0, 0, 0, 0, 0,
];

fn with_blanks(expected: &mut Records, n: u8, chain: &[u8]) {
    let i = index(expected, SHT_PROPS);
    expected[i].1 = vec![0x1b, 0, n, 0];
    let r = expected
        .iter_mut()
        .find(|r| r.0 == FRT && r.1[18] == 5)
        .unwrap();
    r.1 = chain.to_vec();
}

#[test]
fn excel_blank_tokens_follow_the_chart_family() {
    for sheet in [2, 3, 14, 15, 16] {
        let mut sample = Sample::open(FAMILIES, sheet);
        let mut expected = sample.records();
        let mut gap = GAP.to_vec();
        let mut zero = ZERO.to_vec();
        if sheet == 16 {
            // Preserve the complete wall, including its compressed shape
            // and the unused byte of XmlTkEnd. Excel placed blanks last.
            let r = sample.token(5);
            let body = &sample.stream[r.body_start..r.end];
            assert_eq!(&body[12..16], &[0xde, 7, 0, 0]);
            assert_eq!(
                &body[2020..],
                &[1, 0xa3, 89, 0, 6, 0xa3, 102, 0, 103, 0, 0, 0, 0, 0]
            );
            zero = body[..2024].to_vec();
            zero[12..16].copy_from_slice(&[0xd8, 7, 0, 0]);
            zero.extend([0; 4]);
            gap = body.to_vec();
            gap[2025] = 0; // Newly inserted token.
        }
        let original = sample.stream.clone();
        sample.set(Blanks(u8::from(sheet == 2)));
        assert!(original == sample.stream);
        for n in [1, 0, 1] {
            sample.set(Blanks(n));
            with_blanks(&mut expected, n, if n == 1 { &zero } else { &gap });
            assert_records(&sample, &expected);
            assert_eq!(sample.chart().details.blank_override, (n == 0).then_some(0));
        }
    }
}

#[test]
fn token_wins_and_setting_either_copy_repairs_a_disagreement() {
    for sheet in [1, 2] {
        let mut sample = Sample::open(FAMILIES, sheet);
        if sheet == 1 {
            let line = sample
                .ranges()
                .into_iter()
                .find(|r| r.kind == 0x1018)
                .unwrap();
            sample.stream[line.body_start] = 1; // stacked line
        }
        sample.set(Blanks(2));
        let mut span = GAP.to_vec();
        span[30] = 0x69;
        let mut expected = sample.records();
        with_blanks(&mut expected, 2, &span);
        assert_records(&sample, &expected);
        let r = sample.token(5);
        for (i, v) in [(17, 0x4b), (21, 0x51), (27, 0xa3), (35, 0x77)] {
            sample.stream[r.body_start + i] = v;
            span[i] = v;
        }
        let md = sample
            .ranges()
            .into_iter()
            .find(|r| r.kind == SHT_PROPS)
            .unwrap()
            .body_start
            + 2;
        sample.stream[md] = 0;
        assert_eq!(sample.chart().details.blank_override, Some(2));
        sample.set(Blanks(2));
        with_blanks(&mut expected, 2, &span);
        assert_records(&sample, &expected);
        sample.stream[md] = 0;
        sample.set(Blanks(0));
        span[30] = 0x67;
        with_blanks(&mut expected, 0, &span);
        assert_records(&sample, &expected);
    }
}

#[test]
fn continued_and_ambiguous_chains_are_not_partially_edited() {
    for continued in [false, true] {
        let mut sample = Sample::open(FAMILIES, 3);
        let r = sample.token(5);
        let mut replacement = Vec::new();
        if continued {
            let mut first = GAP[..28].to_vec();
            first.extend([0; 4]);
            replacement.extend(record(FRT, &first).unwrap());
            let mut rest = vec![0x9f, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
            rest.extend(&GAP[28..32]);
            replacement.extend(record(0x89f, &rest).unwrap());
        } else {
            replacement.extend(record(FRT, GAP).unwrap());
            replacement.extend(record(FRT, GAP).unwrap());
        }
        sample.replace(r.start..r.end, &replacement);
        assert_eq!(sample.chart().details.blank_override, Some(0));
        assert!(matches!(
            plot_replacement(&sample.package, &sample.stream, &sample.location, Blanks(1)),
            Err(Error::Refused(_))
        ));
    }
}
