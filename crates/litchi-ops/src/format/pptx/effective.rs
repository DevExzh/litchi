//! Direct PPTX object reads. Values belong to the first text run of a
//! shape, or to the addressed run. The size precedes normAutofit scaling.
//! A local property already shown verbatim needs no effective duplicate.

mod cache;
mod color;
pub(super) use cache::Cache;

use super::node::{Item, Node, Props};
use super::spec::{Kind, PRESENTATION_PROPS, ParagraphKey, ROOT_READ, RunKey, ShapeKey};
use super::text;
use crate::node::Value;
use crate::value::Length;
use litchi_drawingml::color::{Scheme, Value as Paint};
use litchi_drawingml::text::body::{ParagraphProperties, RunProperties, Spacing};
use litchi_drawingml::theme::FontSet;
use litchi_pptx::presentation_properties::metadata::color_map::Map;
use std::borrow::Cow;

pub(super) type Values = Vec<Option<Value<'static>>>;

fn string(s: &str) -> Option<Value<'static>> {
    (!s.is_empty()).then(|| Value::Text(Cow::Owned(s.to_owned())))
}

fn font(theme: &FontSet, major: bool, script: &str) -> Option<Value<'static>> {
    let face = if major { theme.major() } else { theme.minor() };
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
pub(super) fn read(node: &Node<'_>, props: &Props<'_>) -> Values {
    let file = node.file();
    let (tree, paragraph, run, cell, position) = match node.item() {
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
            let position = body.and_then(|b| {
                b.paragraphs.iter().enumerate().find_map(|(p, para)| {
                    para.runs.iter().position(|r| r.is_text()).map(|r| (p, r))
                })
            });
            let (p, r) = position.unwrap_or_default();
            let paragraph = body.and_then(|body| body.paragraphs.get(p));
            let run = paragraph.and_then(|para| {
                position
                    .map(|_| &para.runs[r].properties)
                    .or(para.end_properties.as_deref())
            });
            (tree, paragraph, run, None, (p, r))
        },
        Item::Run(t) => (
            &t.shape,
            t.paragraph(),
            t.run().map(|r| &r.properties),
            t.cell.get(),
            (t.paragraph as usize, t.run as usize),
        ),
        _ => return vec![],
    };
    let p = paragraph.map(|p| &p.properties);
    let level = p.and_then(|p| p.level).unwrap_or(0);
    let mut values = vec![None; COUNT * 2 + 2];
    // Layout and master placeholders own an index even without a slide
    // context. Do not resolve their text against an unrelated slide.
    if tree.container.slide().is_none() && node.is_placeholder() {
        values[COUNT * 2] = cache::shape_style(tree)
            .and_then(|s| s.local.index)
            .map(|i| Value::Int(i.into()));
        return values;
    }
    cache::with_styles(file, tree, cell, &mut |cx| {
        let local = cx.local;
        values[COUNT * 2] = local.index.map(|idx| Value::Int(idx.into()));
        let layout = cx.layout.layout_placeholder(local);
        if layout.is_some() {
            values[COUNT * 2 + 1] = Some(Value::Token("layout"));
        }
        let identity = layout.unwrap_or(local);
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
        let mut fallback = [
            (style, Some(&cx.master.master[idx])),
            ("/presentation/defaultTextStyle", Some(&cx.defaults.local)),
        ];
        if local.kind.is_none() {
            fallback.swap(0, 1);
        }
        let local_path = if cell.is_some() {
            "/tc/txBody/lstStyle"
        } else {
            "/shape/txBody/lstStyle"
        };
        for (path, layer) in [
            (local_path, Some(local)),
            ("/slideLayout/placeholder", layout),
            ("/slideMaster/placeholder", master),
            fallback[0],
            fallback[1],
        ] {
            let Some(layer) = layer else { continue };
            for para in layer.paragraphs(level) {
                layers.push((path, Some(para), para.default_run.as_deref()));
            }
            if path == "/tc/txBody/lstStyle"
                && let Some((row, col)) = cell
                && let Some(table) = cx.table
                && let Some(styles) = &table.styles
            {
                if let Some(regions) =
                    styles.cell(&table.properties, (row as usize, col as usize), table.size)
                {
                    for (name, run) in regions {
                        layers.push((name, None, Some(run)));
                    }
                } else {
                    layers.push(("", None, None));
                }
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
        let mut size = None;
        'properties: for i in 0..COUNT {
            let mut source = "/theme";
            let mut rendered = None;
            for &(path, para, character) in &layers {
                // A missing table style can override these character values only.
                if path.is_empty() && matches!(i,0..=3|5..=7) {
                    continue 'properties;
                }
                if i == COLOR
                    && let Some(run) = character
                {
                    if run.hyperlink.is_some() || local.has_hover(position.0, position.1) {
                        source = path;
                        break;
                    }
                    if let Some(fill) = &run.fill {
                        rendered = fill
                            .solid_color()
                            .and_then(|v| color::resolve(v, cx.palette, cx.colors))
                            .map(Value::Color);
                        source = path;
                        break;
                    }
                    continue;
                }
                rendered = value(i, para, character, size.as_ref());
                if rendered.is_some() {
                    source = path;
                    break;
                }
            }
            if i == SIZE {
                size = rendered.clone();
            }
            if i < 4 {
                if let Some(Value::Text(name)) = &rendered
                    && name.starts_with('+')
                {
                    rendered = match name[1..].split_once('-') {
                        Some((face @ ("mj" | "mn"), script @ ("lt" | "ea" | "cs"))) => {
                            cx.fonts.and_then(|f| font(f, face == "mj", script))
                        },
                        _ => None,
                    };
                } else if source == "/theme" {
                    rendered = cx
                        .fonts
                        .and_then(|f| font(f, idx == 0, ["lt", "lt", "ea", "cs"][i]));
                }
            } else if i == COLOR && source == "/theme" {
                rendered = color::resolve(&Paint::Scheme(Scheme::Text), cx.palette, cx.colors)
                    .map(Value::Color);
            }
            let direct = if matches!(node.item(), Item::Tree(_)) {
                Some(SHAPE[i] as usize)
            } else {
                RUN.get(i).map(|key| *key as usize)
            };
            if rendered.is_some() && direct.and_then(|key| props.get(key)) != rendered {
                values[i] = rendered;
                values[COUNT + i] = Some(if source.starts_with('/') {
                    Value::Token(source)
                } else {
                    Value::Text(Cow::Owned(format!("/tableStyle/{source}")))
                });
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
const SHAPE: [ShapeKey; COUNT] = [
    ShapeKey::Font,
    ShapeKey::FontLatin,
    ShapeKey::FontEa,
    ShapeKey::FontCs,
    ShapeKey::Size,
    ShapeKey::Color,
    ShapeKey::Bold,
    ShapeKey::Italic,
    ShapeKey::Underline,
    ShapeKey::Strike,
    ShapeKey::Align,
    ShapeKey::Direction,
    ShapeKey::LineSpacing,
    ShapeKey::SpaceBefore,
    ShapeKey::SpaceAfter,
];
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

/// An example run can already have the requested value while a slide
/// inherits a different one. Do not materialize missing defaults or
/// replace a theme font reference with the example's literal typeface.
pub(super) fn different_default(
    tree: &super::node::TreeItem,
    key: &str,
    current: &Value<'_>,
) -> bool {
    use super::node::TreeContainer;
    use super::spec::{PARAGRAPH_WRITE_TABLE, RUN_WRITE_TABLE};
    let run_key = if key == "font" { "font.latin" } else { key };
    let run = RUN_WRITE_TABLE
        .lookup(run_key)
        .and_then(|(i, _)| RunKey::at(i));
    let paragraph = PARAGRAPH_WRITE_TABLE
        .lookup(key)
        .and_then(|(i, _)| ParagraphKey::at(i));
    // A custom bullet's character depends on its typeface. Its character
    // alone cannot prove a mismatch with a named list style.
    if paragraph == Some(ParagraphKey::List)
        && matches!(current, Value::Text(marker) if marker.chars().count() == 1)
    {
        return false;
    }
    let Some(shape) = cache::shape_style(tree) else {
        return false;
    };
    let family = shape.local.master_index();
    // Date, footer and number fields can have their own example fonts.
    if family == 2 {
        return false;
    }
    // The projection describes the first level. A deeper level can
    // intentionally have a different indent.
    fn first(
        style: &litchi_pptx::opened::TextStyle,
        run: Option<RunKey>,
        paragraph: Option<ParagraphKey>,
    ) -> Option<Value<'_>> {
        style.paragraphs(0).find_map(|p| {
            if let Some(key) = run {
                text::run_value(p.default_run.as_deref()?, key)
            } else {
                text::paragraph_properties_value(p, paragraph?)
            }
        })
    }
    let owner;
    let mut default = first(&shape.local, run, paragraph);
    match tree.container {
        TreeContainer::Master(_) => {
            let scene = tree.handle.scene();
            let Ok(styles) =
                litchi_pptx::opened::TextStyles::read(litchi_pptx::shape::owned::raw::xml(&scene))
            else {
                return false;
            };
            owner = styles;
            default = default.or_else(|| first(&owner.master[family], run, paragraph));
        },
        // A missing layout property must keep following future changes
        // to the master.
        TreeContainer::Layout { .. } => {},
        _ => return false,
    }
    default
        .is_some_and(|v| !matches!(&v, Value::Text(font) if font.starts_with('+')) && &v != current)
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
