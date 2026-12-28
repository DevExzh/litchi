//! The typed node of an object tree.

use std::borrow::Cow;

use litchi_core::FileFormat;

use super::children::Children;
use super::tree::Item;
use super::{At, Iwork};
use crate::error::Result;
use crate::node::{
    Children as ViewChildren, Format, NodePath, Preview, Project, Source, Value, ViewOptions,
};

pub(crate) fn chart_length(points: f32) -> Result<crate::value::Length> {
    let emu = f64::from(points) * 12_700.0;
    let rounded = emu.round();
    // `i64::MAX as f64` rounds to 2^63, and Rust's float-to-int cast would
    // saturate that boundary back to i64::MAX.  Reject the rounded 2^63
    // value explicitly instead of admitting a silent saturation.
    let max_emu_exclusive = (1_u64 << 63) as f64;
    if !emu.is_finite() || rounded <= 0.0 || rounded >= max_emu_exclusive {
        return Err(crate::error::Error::new(
            crate::error::Code::LimitExceeded,
            "chart font size is outside the unified length range",
        )
        .with_property_wire("font.size".to_owned()));
    }
    Ok(crate::value::Length::from_emu(rounded as i64))
}

/// One element of an Apple Pages document, Keynote presentation or Numbers
/// workbook: a borrowed position in the handle's object tree.
#[derive(Clone, Copy)]
pub struct Node<'f> {
    file: &'f Iwork,
    at: At,
}

impl<'f> Node<'f> {
    pub(crate) const fn new(file: &'f Iwork, at: At) -> Self {
        Self { file, at }
    }

    /// Where the node's item lives.
    pub(crate) const fn at(&self) -> At {
        self.at
    }

    pub(crate) fn item(&self) -> &'f Item {
        self.file.item(self.at)
    }

    /// The kind ordinal, without materializing a lazily built item.
    pub(crate) fn kind_ordinal(&self) -> u8 {
        self.file.kind_at(self.at)
    }

    /// The node's children, every kind.
    #[cfg(any(feature = "pages", feature = "keynote"))]
    pub(crate) fn child_nodes(&self) -> impl Iterator<Item = Node<'f>> + 'f {
        let file = self.file;
        file.kids(self.at)
            .iter()
            .map(move |child| Node::new(file, child))
    }

    /// The OfficeCLI type name.
    #[must_use]
    pub fn kind(&self) -> &'static str {
        self.item().type_name()
    }

    /// The format of the node's document.
    #[must_use]
    pub fn file_format(&self) -> FileFormat {
        self.file.format()
    }

    /// The canonical positional path.
    #[must_use]
    pub fn path(&self) -> NodePath<'f> {
        NodePath::new(self.item().path())
    }

    /// The element's text, if it has any.
    ///
    /// # Errors
    ///
    /// None: the text was read at open; the `Result` keeps node reads
    /// uniform across formats.
    pub fn text(&self) -> Result<Option<Cow<'f, str>>> {
        Ok(self.item().text().map(Cow::Borrowed))
    }

    /// The value of property `key`, if set.
    pub fn value(&self, key: &str) -> Result<Option<&'f Value<'static>>> {
        let item = self.item();
        if item.type_name() == "chart" && key == "font.size" {
            let values = self.chart_values(item)?;
            let index = item
                .props()
                .iter()
                .position(|property| property.name == key);
            return Ok(index.and_then(|index| values.get(index)?.as_ref()));
        }
        Ok(item.value(key))
    }

    /// Resolve the chart's deferred point-size property only when a view
    /// requests the chart format.  Tree construction therefore discovers
    /// chart nodes without scanning every chart's style graph, while a
    /// focused leaf refusal still reaches the caller as a typed error.
    fn chart_values(&self, item: &'f Item) -> Result<&'f [Option<Value<'static>>]> {
        if item.type_name() != "chart" {
            return Ok(item.values());
        }
        item.lazy_values()
            .get_or_init(|| self.read_chart(item).map_err(Box::new))
            .as_deref()
            .map_err(|error| (**error).clone())
    }

    fn read_chart(&self, item: &Item) -> Result<Box<[Option<Value<'static>>]>> {
        let leaf = item.leaf();
        let value = match self.file.owner() {
            #[cfg(feature = "pages")]
            super::Owner::Pages(package) => chart_length(
                package
                    .body_chart_font_size(litchi_pages::BodyChartSelector::index(leaf[0] as usize))
                    .map_err(|error| {
                        super::leaf_error(
                            super::LeafError::PagesChartFont(error),
                            FileFormat::Pages,
                        )
                    })?
                    .points(),
            )
            .map(Value::Length),
            #[cfg(feature = "keynote")]
            super::Owner::Keynote(package) => chart_length(
                package
                    .slide_chart_font_size(
                        litchi_keynote::SlideSelector::index(leaf[0] as usize),
                        litchi_keynote::ChartSelector::index(leaf[2] as usize),
                    )
                    .map_err(|error| {
                        super::leaf_error(
                            super::LeafError::KeynoteChartFont(error),
                            FileFormat::Keynote,
                        )
                    })?
                    .points(),
            )
            .map(Value::Length),
            #[cfg(feature = "numbers")]
            super::Owner::Numbers(package) => {
                let property = package
                    .sheet_chart_font(
                        litchi_numbers::SheetSelector::index(leaf[0] as usize),
                        litchi_numbers::ChartSelector::index(leaf[1] as usize),
                        litchi_numbers::sheet::chart::font::PropertyKind::Size,
                    )
                    .map_err(|error| {
                        super::leaf_error(
                            super::LeafError::NumbersChartFont(error),
                            FileFormat::Numbers,
                        )
                    })?;
                match property {
                    litchi_numbers::sheet::chart::font::Property::Size(size) => {
                        chart_length(size.points()).map(Value::Length)
                    },
                    litchi_numbers::sheet::chart::font::Property::Font(_) => {
                        Err(super::leaf_error(
                            super::LeafError::NumbersChartFont(
                                litchi_numbers::sheet::chart::font::Error::InvalidSource,
                            ),
                            FileFormat::Numbers,
                        ))
                    },
                    _ => Err(super::leaf_error(
                        super::LeafError::NumbersChartFont(
                            litchi_numbers::sheet::chart::font::Error::InvalidSource,
                        ),
                        FileFormat::Numbers,
                    )),
                }
            },
        }?;
        let mut values = item.values().to_vec().into_boxed_slice();
        let index = item
            .props()
            .iter()
            .position(|property| property.name == "font.size")
            .ok_or_else(|| {
                crate::error::Error::new(
                    crate::error::Code::InternalError,
                    "chart font-size property is missing",
                )
            })?;
        values[index] = Some(value);
        Ok(values)
    }

    /// Resolve deferred chart reads and check the node budget before
    /// streaming JSON. No serialized data needs to be buffered.
    ///
    /// # Errors
    /// Returns the same budget and read failures as rendering the view.
    pub fn preflight_view(&self, options: ViewOptions) -> Result<()> {
        if options.depth > crate::node::MAX_VIEW_DEPTH {
            return Err(crate::Error::new(
                crate::Code::MaxDepthExceeded,
                "view depth exceeds the supported recursion limit",
            ));
        }
        // Reading section children switches Pages to its complete tree.
        // Select it before visiting body tables so the renderer can reuse them.
        #[cfg(feature = "pages")]
        if options.depth > 1
            && self.at == At::ROOT
            && self.file.pages().is_some_and(|p| !p.sections().is_empty())
        {
            self.file.expand_all();
        }
        self.preflight(
            options.depth,
            &mut (options.max_nodes as usize),
            options.max_nodes,
        )
    }

    fn preflight(&self, depth: u32, left: &mut usize, limit: u32) -> Result<()> {
        let exceeded = || {
            crate::Error::new(
                crate::Code::OutputTooLarge,
                format!("the node view exceeds its budget of {limit} nodes"),
            )
            .with_suggestion("lower `depth` or raise `max_nodes` in the view options")
        };
        *left = left.checked_sub(1).ok_or_else(exceeded)?;
        let item = self.item();
        if item.type_name() == "chart" {
            Project::format(self)?;
        }
        if depth != 0 {
            let kids = self.file.kids(self.at);
            self.file.check_expansion(self.at)?;
            // Table rows contain only cells. Numbers tables contain cells
            // and merge ranges. All are leaves with finite scalar values.
            if matches!(item.type_name(), "tr" | "row")
                || (item.type_name() == "table" && self.file.format() == FileFormat::Numbers)
            {
                *left = left.checked_sub(kids.len()).ok_or_else(exceeded)?;
            } else {
                for child in kids.iter() {
                    Self::new(self.file, child).preflight(depth - 1, left, limit)?;
                }
            }
        }
        Ok(())
    }
}

impl Iwork {
    /// First optional property omitted while rendering views of this snapshot.
    #[must_use]
    pub fn view_warning(&self) -> Option<&crate::Error> {
        self.0.view_warning.get()
    }
}

impl std::fmt::Debug for Node<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("iwork::Node")
            .field("kind", &self.kind())
            .finish_non_exhaustive()
    }
}

impl<'f> Project<'f> for Node<'f> {
    fn kind(&self) -> crate::vocab::ElementKind {
        self.item().element_kind()
    }

    fn file_format(&self) -> FileFormat {
        Node::file_format(self)
    }

    fn path(&self) -> NodePath<'_> {
        Node::path(self)
    }

    fn text(&self) -> Result<Option<Cow<'_, str>>> {
        Node::text(self)
    }

    fn preview(&self) -> Result<Option<Preview<'_>>> {
        Ok(self
            .item()
            .text()
            .map(|text| Preview::Prefix(Cow::Borrowed(text))))
    }

    fn child_count(&self, _: &ViewOptions) -> Result<Option<u32>> {
        Ok(Some(
            u32::try_from(self.file.kids(self.at).len()).unwrap_or(u32::MAX),
        ))
    }

    fn format(&self) -> Result<Format<'_>> {
        let item = self.item();
        // Only font.size is deferred. Keep focused reads fallible and
        // never turn a resource or internal failure into a partial view.
        let values = match self.chart_values(item) {
            Ok(values) => values,
            Err(error)
                if matches!(
                    error.code(),
                    crate::Code::InvalidInput
                        | crate::Code::UnsupportedCapability
                        | crate::Code::UnsupportedProperty
                        | crate::Code::UnsupportedType
                        | crate::Code::NotFound
                ) =>
            {
                self.file.0.view_warning.get_or_init(|| {
                    crate::Error::new(
                        crate::Code::UnsupportedProperty,
                        "Omitted font.size where a chart has no readable uniform font size",
                    )
                    .with_property_wire("font.size")
                    .with_format(self.file.format())
                });
                item.values()
            },
            Err(error) => return Err(error),
        };
        Ok(Format::new(item.props(), Source::Tree(values)))
    }

    fn children(&self, _: &ViewOptions) -> ViewChildren<'_, 'f> {
        ViewChildren::iwork(Children::filtered(self.file, self.at, u128::MAX))
    }
}

const _: () = {
    const fn assert_send_sync<T: Send + Sync>() {}
    assert_send_sync::<Node<'static>>();
    assert!(size_of::<Node<'static>>() <= 16);
};

#[cfg(test)]
mod tests {
    use super::chart_length;
    use crate::error::Code;

    #[test]
    fn chart_length_rejects_unrepresentable_positive_sizes() {
        assert_eq!(chart_length(12.0).expect("normal size").emu(), 152_400);
        assert_eq!(
            chart_length(0.000_001).unwrap_err().code(),
            Code::LimitExceeded
        );
        assert_eq!(
            chart_length(f32::MAX).unwrap_err().code(),
            Code::LimitExceeded
        );
        let threshold = (2_f64.powi(63) / 12_700.0) as f32;
        for points in [
            f32::from_bits(threshold.to_bits().saturating_sub(1)),
            threshold,
            f32::from_bits(threshold.to_bits().saturating_add(1)),
        ] {
            let rounded = (f64::from(points) * 12_700.0).round();
            let expected = rounded.is_finite() && rounded > 0.0 && rounded < 2_f64.powi(63);
            assert_eq!(chart_length(points).is_ok(), expected, "{points:?}");
        }
    }

    #[cfg(feature = "keynote")]
    #[test]
    fn unrelated_chart_values_do_not_force_a_refused_font_read() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/iwork/keynote/chart-data-native.key");
        let bytes = std::fs::read(path).expect("Keynote chart fixture");
        let leaf = litchi_keynote::Package::from_bytes(&bytes).expect("Keynote leaf source");
        assert!(matches!(
            leaf.slide_chart_font_size(0usize, 0usize),
            Err(litchi_keynote::chart::font::size::Error::InvalidSource)
        ));

        let file = crate::open_bytes(bytes).expect("unified Keynote source");
        let crate::node::Node::Iwork(node) = file.get("/slide[1]/chart[1]").expect("chart path")
        else {
            panic!("expected iWork node");
        };
        assert_eq!(
            node.value("name").expect("name read"),
            node.item().value("name")
        );
        assert_eq!(node.value("x").expect("frame read"), node.item().value("x"));
        assert_eq!(
            node.value("zorder").expect("z-order read"),
            node.item().value("zorder")
        );
        assert_eq!(
            node.value("font.size")
                .expect_err("font read must retain the typed refusal")
                .code(),
            Code::InvalidInput
        );
    }
}
