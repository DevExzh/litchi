use super::*;
use std::fmt::Write as _;

struct Generator(u64);

impl Generator {
    fn pick(&mut self, count: usize) -> usize {
        self.0 = self.0.wrapping_mul(6364136223846793005).wrapping_add(1);
        (self.0 >> 32) as usize % count
    }

    fn children(&mut self, xml: &mut String, depth: usize) {
        for _ in 0..=self.pick(4) {
            let (open, close) = match self.pick(if depth == 0 { 8 } else { 16 }) {
                0 => ("<p a='1' b = \"2\" />", ""),
                1 => ("<t:n a:k='a'/>", ""),
                2 => ("<p a:k='x' t:k='y'></p>", ""),
                3 => ("<p v='a&#x9;b &amp; c'/>", ""),
                4 => ("<q:ignore/>", ""),
                5 => ("<p/>text&amp;<!--note--><![CDATA[here]]>", ""),
                6 => (
                    "<wide a='0' b='1' c='2' d='3' e='4' f='5' g='6' h='7' i='8'/>",
                    "",
                ),
                7 => ("<t:é a:属性='字'/>", ""),
                8 => ("<p>", "</p>"),
                9 => ("<p xmlns:t='urn:a'>", "</p>"),
                10 => ("<w xmlns:q='urn:other' mc:Ignorable='q'>", "</w>"),
                11 => ("<q:unwrap>", "</q:unwrap>"),
                12 => ("<q:keep q:kept='1' q:dropped='2'>", "</q:keep>"),
                13 => ("<a:opaque>", "</a:opaque>"),
                14 => (
                    "<mc:AlternateContent><mc:Choice Requires='a'><q:ignore/></mc:Choice><mc:Fallback xmlns:z='urn:z'><z:e>",
                    "</z:e></mc:Fallback></mc:AlternateContent>",
                ),
                _ => ("<p xmlns='urn:q'>", "</p>"),
            };
            xml.push_str(open);
            if !close.is_empty() {
                self.children(xml, depth - 1);
                xml.push_str(close);
            }
        }
    }
}

#[test]
fn generated_parts_match_the_full_processor_in_bytes_reports_offsets_and_errors() {
    let mut generator = Generator(181);
    for sample in 0..1024 {
        let namespace = if sample % 2 == 0 {
            NAMESPACE.to_owned()
        } else {
            NAMESPACE.replace('h', "&#104;")
        };
        let mut xml = format!(
            "<r xmlns:mc='{namespace}' xmlns:q='urn:q' xmlns:a='urn:a' xmlns:t='urn:t' mc:Ignorable='q' mc:ProcessContent='q:unwrap' mc:PreserveElements='q:keep' mc:PreserveAttributes='q:kept'>"
        );
        generator.children(&mut xml, 3);
        match generator.pick(9) {
            0 => xml.push_str("<p v='&unknown;'/>"),
            1 => xml.push_str("<p a='1' a='2'/>"),
            2 => xml.push_str("<p xmlns:t='urn:a' a:k='x' t:k='y'/>"),
            3 => xml.push_str("<unbound:x/>"),
            _ => {},
        }
        xml.push_str("</r>");
        let mut caps = Capabilities::new();
        if sample % 2 == 0 {
            caps.understand_namespace("urn:a");
        }
        if sample % 3 == 0 {
            caps.preserve_extension_element(Name {
                namespace: "urn:a".into(),
                local_name: "opaque".into(),
            });
        }
        let mut limits = Limits::default();
        match generator.pick(10) {
            0 => limits.max_depth = generator.pick(8),
            1 => limits.max_output_bytes = generator.pick(xml.len() + 1),
            2 => limits.max_attributes_per_element = generator.pick(12),
            3 => limits.max_namespace_bindings = generator.pick(7),
            4 => limits.max_directive_tokens = generator.pick(7),
            5 => limits.max_choices_per_alternate = 0,
            _ => {},
        }
        let offsets: Vec<_> = xml.match_indices('<').map(|(i, _)| i as u32).collect();
        let mut fast = OffsetObserver::new(&offsets, vec![false; offsets.len()]).unwrap();
        let mut full = OffsetObserver::new(&offsets, vec![false; offsets.len()]).unwrap();
        let run = |out: R<Output<'_>>| {
            out.map(|out| (out.xml.into_owned(), out.report))
                .map_err(|e| format!("{e:?}"))
        };
        assert_eq!(
            run(process_bound_xml::<true>(
                xml.as_bytes(),
                &caps,
                &limits,
                Some(&mut fast),
                true
            )),
            run(process_bound_xml::<false>(
                xml.as_bytes(),
                &caps,
                &limits,
                Some(&mut full),
                true
            )),
            "{xml}"
        );
        assert_eq!(fast.selected, full.selected, "{xml}");
    }
}

#[test]
fn unbound_parts_borrow_the_entire_original_document() {
    for number in 0..32 {
        let mut xml = String::from("\u{feff}<?xml version='1.0'?>\n<!--prolog--><r>");
        for index in 0..number {
            write!(xml, "<x v = 'a&amp;b{index}' />").unwrap();
        }
        xml.push_str("</r>\n");
        let processed = process_ooxml(xml.as_bytes()).unwrap();
        assert!(matches!(processed, Cow::Borrowed(bytes) if std::ptr::eq(bytes, xml.as_bytes())));
    }
}
