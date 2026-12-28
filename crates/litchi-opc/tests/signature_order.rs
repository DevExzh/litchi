#![cfg(feature = "sign")]
use litchi_opc::{BlobPart, OpcPackage, PackURI};
const SIGNATURE: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";

#[test]
fn first_orphan_and_stray_edge_are_stable() {
    for _ in 0..32 {
        let mut opc = OpcPackage::new();
        for name in ["/_xmlsignatures/z.xml", "/_xmlsignatures/a.xml"] {
            opc.add_part(Box::new(BlobPart::new(
                PackURI::new(name).unwrap(),
                "application/xml".into(),
                Vec::new(),
            )));
        }
        let error = opc.signatures().unwrap_err();
        assert!(
            error.to_string().contains("/_xmlsignatures/a.xml"),
            "{error}"
        );
        let mut opc = OpcPackage::new();
        for id in ["z", "a"] {
            opc.rels_mut()
                .add_relationship(SIGNATURE.into(), "unused".into(), id.into(), false);
        }
        let error = opc.signatures().unwrap_err();
        assert!(error.to_string().ends_with("relationship a"), "{error}");
    }
}

#[test]
fn stray_part_relationships_use_owner_then_id() {
    use litchi_opc::Part;
    for _ in 0..24 {
        let mut opc = OpcPackage::new();
        for name in ["/z.xml", "/a.xml"] {
            let mut part = BlobPart::new(
                PackURI::new(name).unwrap(),
                "application/xml".into(),
                Vec::new(),
            );
            for id in ["z", "a"] {
                part.rels_mut().add_relationship(
                    SIGNATURE.into(),
                    "missing".into(),
                    id.into(),
                    false,
                );
            }
            opc.add_part(Box::new(part));
        }
        let error = opc.signatures().unwrap_err();
        assert!(
            error
                .to_string()
                .contains("part /a.xml owns stray signature relationship a"),
            "{error}"
        );
    }
}
