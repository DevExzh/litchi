//! Direct PPTX object reads. Values belong to the first text run of a
//! shape, or to the addressed run. The size precedes normAutofit scaling.
//! A local property already shown verbatim needs no effective duplicate.

mod cache;
mod color;
pub(super) use cache::Cache;

use super::node::{Item, Node};
use super::spec::{Kind, PRESENTATION_PROPS, ParagraphKey, ROOT_READ, RunKey};
use super::text;
use crate::node::Value;
use crate::value::{Color, Length, Scheme};
use litchi_drawingml::text::body::{ParagraphProperties, RunProperties, Spacing};
use litchi_drawingml::theme::Theme;
use litchi_pptx::opened::TextStyles;
use litchi_pptx::presentation_properties::metadata::color_map::Map;
use std::borrow::Cow;

pub(super) type Values = Vec<Option<Value<'static>>>;

fn string(s: &str) -> Option<Value<'static>> {
    (!s.is_empty()).then(|| Value::Text(Cow::Owned(s.to_owned())))
}

fn font(theme: &Theme, major: bool, script: &str) -> Option<Value<'static>> {
    let face = if major {
        theme.fonts.major()
    } else {
        theme.fonts.minor()
    };
    string(match script {
        "ea" => &face.east_asian,
        "cs" => &face.complex_script,
        _ => &face.latin,
    })
}

// Keep the cascade and its temporary values out of the shared projection
// used by every query result and every child of a view.
#[cold]
#[inline(never)]
pub(super) fn read(node: &Node<'_>) -> Values {
    let file = node.file();
    let (tree, paragraph, run, cell) = match node.item() {
        Item::Presentation => {
            let named = file.named_theme();
            let theme = named.map(|v| &v.0);
            let app = file.application();
            return vec![
                theme.and_then(|v| string(&v.name)),
                theme.and_then(|v| string(v.colors.name())),
                theme.and_then(|v| string(v.fonts.name())),
                named.and_then(|v| string(v.1.as_deref()?)),
                app.and_then(|a| a.lines).map(|n| Value::Int(n.into())),
                app.and_then(|a| a.paragraphs).map(|n| Value::Int(n.into())),
                app.and_then(|a| string(a.app_version.as_deref()?)),
            ];
        },
        Item::Tree(tree) if tree.kind == Kind::Shape => {
            let body = tree.body().ok().flatten();
            if body.is_none() && tree.handle.view().placeholder().is_none() {
                return vec![];
            }
            let paragraph = body.and_then(|body| {
                body.paragraphs
                    .iter()
                    .find(|p| p.runs.iter().any(|r| r.is_text()))
                    .or_else(|| body.paragraphs.first())
            });
            let run = paragraph.and_then(|p| {
                p.runs
                    .iter()
                    .find(|r| r.is_text())
                    .map(|r| &r.properties)
                    .or(p.end_properties.as_deref())
            });
            (tree, paragraph, run, None)
        },
        Item::Run(t) => (
            &t.shape,
            t.paragraph(),
            t.run().map(|r| &r.properties),
            t.cell.get(),
        ),
        _ => return vec![],
    };
    let local = match cell {
        Some((row, col)) => tree
            .handle
            .table()
            .ok()
            .and_then(|table| table.cell(row as usize, col as usize).ok().flatten())
            .and_then(|cell| TextStyles::cell(cell).ok()),
        None => tree
            .handle
            .view()
            .self_contained_xml()
            .ok()
            .and_then(|xml| TextStyles::read(&xml).ok()),
    }
    .unwrap_or_default()
    .local;
    let p = paragraph.map(|p| &p.properties);
    let level = p.and_then(|p| p.level).unwrap_or(0);
    let mut values = vec![None; COUNT * 2 + 2];
    values[COUNT * 2] = local.index.map(|idx| Value::Int(idx.into()));
    cache::with_styles(file, tree, &mut |cx| {
        let layout = cx.layout.layout_placeholder(&local);
        if layout.is_some() {
            values[COUNT * 2 + 1] = Some(Value::Token("layout"));
        }
        let identity = layout.unwrap_or(&local);
        let master = cx.master.master_placeholder(identity);
        let idx = identity.master_index();
        let style = [
            "/slideMaster/txStyles/titleStyle",
            "/slideMaster/txStyles/bodyStyle",
            "/slideMaster/txStyles/otherStyle",
        ][idx];
        let mut layers = Vec::new();
        if let Some(run) = run {
            layers.push(("/run", None, Some(run)));
        }
        if let Some(p) = p {
            layers.push(("/paragraph/pPr", Some(p), p.default_run.as_deref()));
        }
        for (path, layer) in [
            ("/shape/txBody/lstStyle", Some(&local)),
            ("/slideLayout/placeholder", layout),
            ("/slideMaster/placeholder", master),
            (style, Some(&cx.master.master[idx])),
            ("/presentation/defaultTextStyle", Some(&cx.defaults.local)),
        ] {
            let Some(layer) = layer else { continue };
            for para in layer.paragraphs(level) {
                layers.push((path, Some(para), para.default_run.as_deref()));
            }
            if let Some(r) = layer.reference.as_deref() {
                let from = match path {
                    "/slideLayout/placeholder" => "/slideLayout/placeholder/style/fontRef",
                    "/slideMaster/placeholder" => "/slideMaster/placeholder/style/fontRef",
                    _ => "/shape/style/fontRef",
                };
                layers.push((from, None, Some(r)));
            }
        }
        let theme = cx.theme.as_ref().map(|t| &t.0);
        let mut size = None;
        for i in 0..COUNT {
            let mut source = "/theme";
            let mut raw = None;
            for &(path, para, character) in &layers {
                raw = value(i, para, character, size.as_ref());
                if raw.is_some() || i == COLOR && character.is_some_and(|r| r.fill.is_some()) {
                    source = path;
                    break;
                }
            }
            if i == SIZE {
                size = raw.clone();
            }
            let rendered = match (&raw, theme) {
                (Some(Value::Text(name)), Some(t)) if i <= 3 && name.starts_with('+') => {
                    match name[1..].split_once('-') {
                        Some((face @ ("mj" | "mn"), script @ ("lt" | "ea" | "cs"))) => {
                            font(t, face == "mj", script)
                        },
                        _ => raw.clone(),
                    }
                },
                (Some(Value::Color(c)), _) => color::resolve(c, theme, cx.colors)
                    .map(Value::Color)
                    .or_else(|| raw.clone()),
                (None, Some(t)) if source == "/theme" && i <= 3 => {
                    font(t, idx == 0, ["lt", "lt", "ea", "cs"][i])
                },
                (None, Some(_)) if source == "/theme" && i == COLOR => {
                    color::resolve(&Color::scheme(Scheme::Text1), theme, cx.colors)
                        .map(Value::Color)
                },
                _ => raw.clone(),
            };
            let direct = source == "/run"
                && !(RUN.get(i) == Some(&RunKey::Underline) && raw == Some(Value::Token("none")))
                || source == "/paragraph/pPr"
                    && i >= RUN.len()
                    && matches!(node.item(), Item::Tree(_));
            if rendered.is_some() && (!direct || rendered != raw) {
                values[i] = rendered;
                values[COUNT + i] = Some(Value::Token(source));
            }
        }
    });
    values
}

const RUN: [RunKey; 10] = [
    RunKey::FontLatin,
    RunKey::FontLatin,
    RunKey::FontEa,
    RunKey::FontCs,
    RunKey::Size,
    RunKey::Color,
    RunKey::Bold,
    RunKey::Italic,
    RunKey::Underline,
    RunKey::Strike,
];
const PARA: [ParagraphKey; 5] = [
    ParagraphKey::Align,
    ParagraphKey::Direction,
    ParagraphKey::LineSpacing,
    ParagraphKey::SpaceBefore,
    ParagraphKey::SpaceAfter,
];
const COUNT: usize = RUN.len() + PARA.len();
const SIZE: usize = 4;
const COLOR: usize = 5;

#[inline(never)]
fn value(
    i: usize,
    para: Option<&ParagraphProperties>,
    character: Option<&RunProperties>,
    size: Option<&Value<'_>>,
) -> Option<Value<'static>> {
    if let Some(&key) = RUN.get(i) {
        let run = character?;
        if key == RunKey::Color
            && let Some(litchi_drawingml::color::Value::Unknown(fragment)) = run.color()
        {
            return text::drawing_color(&fragment.display_color()?).map(Value::Color);
        }
        if key == RunKey::Underline
            && run.underline == Some(litchi_drawingml::text::Underline::None)
        {
            return Some(Value::Token("none"));
        }
        return text::run_value(run, key).map(Value::into_owned);
    }
    let p = para?;
    let key = PARA[i - RUN.len()];
    let spacing = match key {
        ParagraphKey::SpaceBefore => p.space_before,
        ParagraphKey::SpaceAfter => p.space_after,
        _ => None,
    };
    if let Some(Spacing::Percent(n)) = spacing
        && let Some(Value::Length(size)) = size
    {
        return Some(Value::Length(Length::from_emu(
            (size.emu() * i64::from(n) + 50_000) / 100_000,
        )));
    }
    text::paragraph_properties_value(p, key)
}

pub(super) fn is_key(name: &str) -> bool {
    name.starts_with("effective.")
        || matches!(name, "phIndex" | "inheritedFrom")
        || ROOT_READ[PRESENTATION_PROPS.len()..]
            .iter()
            .any(|p| p.name == name)
}

pub(super) fn table(node: &Node<'_>) -> Option<&'static [crate::node::spec::PropSpec]> {
    let kind = match node.item() {
        Item::Presentation => Kind::Presentation,
        Item::Run(_) => Kind::Run,
        Item::Tree(tree) if tree.kind == Kind::Shape => {
            if tree.handle.view().placeholder().is_some() {
                Kind::Placeholder
            } else {
                Kind::Shape
            }
        },
        _ => return None,
    };
    Some(kind.spec().props)
}
