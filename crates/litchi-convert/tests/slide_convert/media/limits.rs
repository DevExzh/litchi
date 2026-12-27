use super::*;
use litchi_convert::{Limits, slide::pptx_to_ppt};

fn shared(data: Vec<u8>, count: usize) -> litchi_pptx::Package {
    let key = "/ppt/media/shared.wav";
    let mut assets = authoring::MediaAssets::default();
    assets.parts.insert(key.into(), data.into());
    let mut slides = vec![Slide::new(vec![audio(2, WAV, None)])];
    for i in 0..count {
        // Put the first two references on different slides, then fill
        // several slides without reaching the per-slide media ceiling.
        if i % 1000 == 1 {
            slides.push(Slide::new(Vec::new()));
        }
        let mut frame = audio(3, &[], Some(key));
        frame.id += (i % 1000) as u32;
        frame.name = Some(format!("Clip {i}"));
        slides.last_mut().unwrap().shapes.push(frame);
    }
    let deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        slides,
        ..Deck::default()
    };
    let mut opc = authoring::assemble_with_media(deck, assets).unwrap();
    // A click can point to the very same part as a frame in the source.
    let uri = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    let xml = std::str::from_utf8(opc.get_part(&uri).unwrap().blob()).unwrap();
    let id = xml
        .rsplit_once("<a:audioFile r:link=\"")
        .unwrap()
        .1
        .split('"')
        .next()
        .unwrap();
    let button = format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="9" name="Button"><a:hlinkClick r:id=""><a:snd r:embed="{id}" name="Click"/></a:hlinkClick></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr></p:sp>"#
    );
    let xml = xml.replace("</p:spTree>", &format!("{button}</p:spTree>"));
    opc.replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    litchi_pptx::Package::from_opc_package(opc).unwrap()
}

fn check_losses(source: &litchi_pptx::Package, count: usize, reason: &str) {
    let options = Options::new().limits(Limits::new().max_findings(count + 10));
    let result = pptx_to_ppt(source, &options).unwrap();
    let pres = result.output.presentation().unwrap();
    let sounds = pres.embedded_sounds().unwrap().unwrap();
    assert_eq!(sounds.sounds.len(), 1);
    assert_eq!(sounds.get(1).unwrap().data, WAV);
    let mut losses: Vec<_> = result
        .report
        .findings_in(Category::Media)
        .map(ToString::to_string)
        .collect();
    assert_eq!(losses.len(), count + 1);
    let click = losses.remove(1);
    assert!(
        click.contains("Click (shape 9)") && click.contains("Slide(0)") && click.contains(reason),
        "{click}"
    );
    for (i, loss) in losses.iter().enumerate() {
        assert!(
            loss.contains(&format!("Clip {i} (")) && loss.contains(reason),
            "{loss}"
        );
        assert!(
            loss.contains(&format!("Slide({})", i.div_ceil(1000))),
            "{loss}"
        );
    }
    assert!(
        matches!(pptx_to_ppt(source,&options.on_loss(OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::Media)
    );
}

#[test]
fn every_frame_sharing_an_oversized_wave_is_named() {
    let mut data = WAV.to_vec();
    let size = 64 * 1024 * 1024 + 2u32;
    data.resize(size as usize, 0);
    data[4..8].copy_from_slice(&(size - 8).to_le_bytes());
    data[40..44].copy_from_slice(&(size - 44).to_le_bytes());
    check_losses(&shared(data, 2), 2, "64 MiB");
}

#[test]
fn every_frame_that_exceeds_the_object_budget_is_named() {
    check_losses(&shared(WAV.to_vec(), 4097), 4097, "document limit");
}
