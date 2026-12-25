use super::*;
use litchi_docx::run_effects::{
    Color as Stored, CompoundLine, Effect, Fill, LineCap, LineDash, LineJoin, PenAlignment,
    RgbColor, TextOutline,
};

fn round(kind: EffectKind, input: &str) -> String {
    let mut run = direct::Run::default();
    apply(&mut run, kind, Some(Scalar::Text(input))).unwrap_or_else(|e| panic!("{input}: {e}"));
    let Some(Value::Text(text)) = read(&run.text_effects, kind) else {
        panic!("{input} is not read");
    };
    let before = run.clone();
    apply(&mut run, kind, Some(Scalar::Text(&text))).unwrap();
    assert!(run == before, "{input} -> {text}");
    assert!(replays(&run.text_effects, kind), "{input} -> {text}");
    text.into_owned()
}

fn refused(kind: EffectKind, input: &str) -> Code {
    let mut run = direct::Run::default();
    let error = apply(&mut run, kind, Some(Scalar::Text(input))).expect_err(input);
    assert!(run == direct::Run::default());
    error.code()
}

#[test]
fn values_are_read_as_officecli_writes_them() {
    use EffectKind as K;
    for (kind, input, output) in [
        (K::TextOutline, "0.5pt;FF0000", "0.5pt;#FF0000"),
        (K::TextOutline, "1", "1pt;#000000"),
        (K::TextOutline, "1pt-FF0000", "1pt;#FF0000"),
        (
            K::TextOutline,
            "2pt;accent1+lumMod75;SYSDOT;round",
            "2pt;accent1+lumMod75;sysDot;round",
        ),
        (
            K::TextOutline,
            "1pt;red,rgb(0,0,255),90;square",
            "1pt;#FF0000,#0000FF,90;square",
        ),
        (K::TextFill, "red;blue", "#FF0000;#0000FF;0"),
        (K::TextFill, "FF0000-0000FF-90", "#FF0000;#0000FF;90"),
        (
            K::TextFill,
            "radial:FF0000;0000FF",
            "radial:#FF0000;#0000FF",
        ),
        (
            K::TextFill,
            "red;000000;123456;45",
            "#FF0000;#000000;#123456;45",
        ),
        (
            K::TextFill,
            "red@0;blue@30;lime@100;12.5",
            "#FF0000@0;#0000FF@30;#00FF00@100;12.5",
        ),
        (K::TextFill, "#FF000080", "#FF0000+alpha=50196"),
        (K::TextFill, "80FF0000", "#FF0000+alpha=50196"),
        (K::TextFill, "accent2+alpha40", "accent2+alpha40"),
        (K::TextFill, "nofill", "noFill"),
        (K::Shadow, "000000", "#000000;4;45;3;40"),
        (K::Shadow, "tx1;4pt;315;1.5;25%", "text1;4;315;1.5;25"),
        (K::Glow, "4472C4;8;75", "#4472C4;8;75"),
        (K::Glow, "#4472C480", "#4472C4;8;50.196"),
        (K::Reflection, "true", "half"),
        (K::Reflection, "SMALL", "tight"),
        (K::Reflection, "35", "35"),
    ] {
        assert_eq!(round(kind, input), output, "{input}");
    }
}

#[test]
fn what_an_effect_cannot_say_is_refused() {
    use EffectKind as K;
    for (kind, input) in [
        (K::TextOutline, "wide"),
        (K::TextOutline, "1pt;red;wavy"),
        (K::TextOutline, "1pt;red;dash;dot"),
        (K::TextOutline, "-1pt;red"),
        (K::TextOutline, "1pt;;dash"),
        (K::TextFill, "bogus"),
        (K::TextFill, "red;blue;400"),
        (K::TextFill, "radial:red"),
        (K::TextFill, "radial:red;blue;90"),
        (K::TextFill, "red@120;blue"),
        (K::Shadow, "red;1;2;3;4;5"),
        (K::Shadow, "red;inf"),
        (K::Shadow, "red;1e2"),
        (K::Glow, "red;8;101"),
        (K::Glow, "#FF000080;8;50"),
        (K::Reflection, "huge"),
        (K::Reflection, "0"),
    ] {
        assert_eq!(refused(kind, input), Code::InvalidValue, "{input}");
    }
    let many = vec!["red"; 11].join(";");
    assert_eq!(refused(K::TextFill, &many), Code::UnsupportedProperty);
    assert_eq!(
        refused(K::TextFill, "red+hueOff5"),
        Code::UnsupportedProperty
    );
}

#[test]
fn an_edit_keeps_what_the_value_does_not_name() {
    let mut run = direct::Run::default();
    let line = TextOutline {
        fill: Some(Fill::Solid(Some(Stored::Rgb(RgbColor::new([255, 0, 0]))))),
        join: Some(LineJoin::Bevel),
        compound: Some(CompoundLine::Double),
        dash: Some(LineDash::Solid),
        width: Some(9_525),
        cap: Some(LineCap::Flat),
        alignment: Some(PenAlignment::Center),
    };
    run.text_effects
        .set(Effect::TextOutline(line.clone()))
        .unwrap();
    let kind = EffectKind::TextOutline;
    let before = run.text_effects.element(kind);
    apply(&mut run, kind, Some(Scalar::Text("2pt;blue;dash"))).unwrap();
    let Some(Effect::TextOutline(edited)) = run.text_effects.get(kind) else {
        panic!("the outline is gone");
    };
    assert_eq!((edited.join, edited.compound), (line.join, line.compound));
    assert!(!replays(&run.text_effects, kind));
    apply(&mut run, kind, Some(Scalar::Text("0.75pt;#FF0000"))).unwrap();
    assert_eq!(run.text_effects.element(kind), before);
}

#[test]
fn none_removes_an_effect_or_overrides_an_inherited_one() {
    for (name, kind) in KEYS {
        let set = |run: &mut direct::Run, text: &str| {
            apply(run, kind, Some(Scalar::Text(text))).unwrap();
        };
        let mut run = direct::Run::default();
        let value = if kind == EffectKind::Reflection {
            "half"
        } else {
            "2;red"
        };
        set(
            &mut run,
            if kind == EffectKind::TextFill
                || kind == EffectKind::Shadow
                || kind == EffectKind::Glow
            {
                "red"
            } else {
                value
            },
        );
        set(&mut run, "none");
        assert!(run == direct::Run::default(), "{name}");
        set(&mut run, "none\0Loud");
        assert!(run == direct::Run::default(), "{name}");
        run.style = Some("Loud".into());
        set(&mut run, "none\0Calm\0Loud");
        assert!(run.text_effects.states(kind), "{name}");
        let off = run.clone();
        set(&mut run, "none\0*");
        assert!(run == off, "{name}");
        let read = read(&run.text_effects, kind);
        let expected = if kind == EffectKind::TextFill {
            "#000000"
        } else {
            "none"
        };
        assert!(
            matches!(read, Some(Value::Text(text)) if text == expected),
            "{name}"
        );
        assert!(replays(&run.text_effects, kind), "{name}");
        apply(&mut run, kind, None).unwrap();
        assert!(!run.text_effects.states(kind), "{name}");
    }
}
