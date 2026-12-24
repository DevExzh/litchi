//! Reversible edits across shared and independent owners.

use litchi_opc::patch::{GraphPatch, PatchError, Staged};
use litchi_opc::{BlobPart, OpcPackage, PackURI};

fn package() -> (OpcPackage, PackURI) {
    let mut source = OpcPackage::new();
    let name = PackURI::new("/custom/Stored.bin").unwrap();
    source.add_part(Box::new(BlobPart::new(
        name.clone(),
        "application/octet-stream".into(),
        vec![1],
    )));
    source.relate_to("custom/Stored.bin", "urn:payload");
    (source, name)
}

#[test]
fn replay_checks_unchanged_owners_and_rejects_divergent_payloads() {
    let (source, name) = package();
    let mut edited = source.clone();
    edited.get_part_mut(&name).unwrap().set_blob(vec![2]);
    let patch = GraphPatch::between(&source, &edited).unwrap();
    let mut recipient = source.clone();
    recipient.relate_to_external("https://example.org", "urn:outside");
    assert!(matches!(patch.check(&recipient), Err(PatchError::Conflict)));

    let mut recipient = source.clone();
    patch.check(&recipient).unwrap();
    patch.apply_to(&mut recipient).unwrap();
    assert_eq!(recipient.get_part(&name).unwrap().blob(), &[2]);
    assert!(matches!(patch.check(&recipient), Err(PatchError::Conflict)));
    let inverse = patch.inverse();
    inverse.check(&recipient).unwrap();
    inverse.apply_to(&mut recipient).unwrap();
    assert!(GraphPatch::between(&source, &recipient).unwrap().is_noop());
}

#[test]
fn a_refusal_never_detaches_or_widens_the_write_set() {
    let (source, name) = package();
    let alias = PackURI::new("/custom/stored.bin").unwrap();
    let mut staged = Staged::default();
    assert!(staged.opc_mut(&source, |_| Err(())).is_err());
    assert!(staged.is_shared());
    staged
        .update(&source, Some(&alias), |candidate| {
            assert!(candidate.remove_part(&name));
            Ok::<_, ()>(())
        })
        .unwrap();
    let rejected = staged.update(&source, None, |candidate| {
        candidate.relate_to_external("https://example.org", "urn:outside");
        Err::<(), _>(())
    });
    assert!(rejected.is_err());
    let (candidate, names) = staged.finish().unwrap();
    assert!(candidate.rels().same_entries(source.rels()));
    assert_eq!(source.get_part(&alias).unwrap().partname(), &name);
    assert!(!candidate.contains_part(&name));
    assert_eq!(names.unwrap(), [name.as_str().to_owned()].into());
}
