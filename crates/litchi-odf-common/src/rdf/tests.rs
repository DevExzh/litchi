use super::{Graph, Object, Subject, Triple, codec};

#[test]
fn codec_round_trips_contextual_rdf_values() {
    let triple = Triple {
        subject: Subject::Iri("#anchor".to_string()),
        predicate: "https://example.invalid/schema#label".to_string(),
        object: Object::Literal {
            value: "value".to_string(),
            datatype: None,
            language: Some("en".to_string()),
        },
    };
    let xml = codec::serialize_graph(std::slice::from_ref(&triple))
        .unwrap_or_else(|error| panic!("RDF fixture serialization must succeed: {error}"));
    let parsed = codec::parse("metadata.rdf", &xml)
        .unwrap_or_else(|error| panic!("RDF fixture parsing must succeed: {error}"));

    assert_eq!(
        parsed.graph,
        Graph {
            path: "metadata.rdf".to_string(),
            base: None,
            prefixes: vec![("rdf".to_string(), codec::RDF.to_string())],
            triples: vec![triple],
        }
    );
}

#[test]
fn codec_rejects_entity_expansion() {
    let xml = r#"<?xml version="1.0"?><!DOCTYPE rdf:RDF [<!ENTITY x "bad">]><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"/>"#;
    assert!(codec::parse("metadata.rdf", xml).is_err());
}

#[test]
fn literal_references_survive_a_serialize_parse_round_trip() {
    let triple = Triple {
        subject: Subject::Iri("#anchor".to_string()),
        predicate: "https://example.invalid/schema#label".to_string(),
        object: Object::Literal {
            value: "Fish & chips < café".to_string(),
            datatype: None,
            language: None,
        },
    };
    let xml = codec::serialize_graph(std::slice::from_ref(&triple))
        .unwrap_or_else(|error| panic!("RDF fixture serialization must succeed: {error}"));
    assert!(xml.contains("&amp;") && xml.contains("&lt;"), "{xml}");
    let parsed = codec::parse("metadata.rdf", &xml)
        .unwrap_or_else(|error| panic!("RDF fixture parsing must succeed: {error}"));
    assert_eq!(parsed.graph.triples, std::slice::from_ref(&triple));

    // A producer that writes the accented letter as a character reference.
    let referenced = xml.replace("café", "caf&#233;");
    assert_ne!(referenced, xml);
    let parsed = codec::parse("metadata.rdf", &referenced)
        .unwrap_or_else(|error| panic!("RDF character references must parse: {error}"));
    assert_eq!(parsed.graph.triples, [triple]);

    let undeclared = xml.replace("café", "caf&eacute;");
    assert!(codec::parse("metadata.rdf", &undeclared).is_err());
}

#[test]
fn resource_property_rejects_referenced_text() {
    let xml = r##"<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#" xmlns:ex="https://example.invalid/schema#"><rdf:Description rdf:about="#a"><ex:link rdf:resource="https://example.invalid/b">&amp;</ex:link></rdf:Description></rdf:RDF>"##;
    assert!(codec::parse("metadata.rdf", xml).is_err());
    let whitespace = xml.replace("&amp;", "&#32;");
    assert!(codec::parse("metadata.rdf", &whitespace).is_ok());
}
