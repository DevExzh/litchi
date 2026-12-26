//! Replay siblings in paint order. Connections use the target's replay
//! path because its native drawing ID is allocated by the new deck.
use super::{Command, ElementKind, Node, Omissions, Out, Props, Result, children};
use crate::Key;
use std::collections::HashMap;

// Connectors may be horizontal or vertical. A picture, shape or group
// with a zero extent would be refused by its add command.
pub(super) fn has_frame(node: &Node<'_>) -> bool {
    node.kind() == ElementKind::Connector
        || node
            .as_pptx()
            .and_then(|p| p.shape()?.view().bounds())
            .is_some_and(|b| b.width() > 0 && b.height() > 0)
}

#[derive(Default)]
pub(super) struct Siblings {
    connectors: usize,
    groups: usize,
    ids: HashMap<u32, (ElementKind, usize)>,
    ends: Vec<(usize, [u32; 4])>,
    pub(super) omitted: bool,
    pub(super) connected: bool,
}

pub(super) fn place(out: &mut Out, order: Option<i64>) {
    if let Some(order) = order
        && let Some(props) = out.items.last_mut().and_then(|i| i.props.as_mut())
    {
        props.push(Key::wire("zorder"), order);
    }
}

impl Siblings {
    pub(super) fn drawings(&self) -> usize {
        self.groups + self.connectors
    }

    pub(super) fn placeholders(&mut self, targets: &[(u32, usize, usize)]) {
        if self.connected {
            for &(id, slot, _) in targets {
                self.ids.insert(id, (ElementKind::Shape, slot));
            }
        }
    }

    pub(super) fn record(&mut self, node: &Node<'_>, index: usize) {
        if self.connected
            && let Some(id) = node.as_pptx().and_then(|p| p.shape()?.view().id())
        {
            self.ids.insert(id, (node.kind(), index));
        }
    }

    pub(super) fn connector(&mut self, out: &mut Out, node: &Node<'_>, path: &str) -> Result<()> {
        let mut props = out.props(node, ElementKind::Connector, Command::Add, &["zorder"])?;
        // The line writer accepts RGB. An unstyled connector already
        // has the theme's text colour.
        props.retain(&mut |key, value| {
            if key == "color"
                && let Some(color) = value.as_text()
                && !color.starts_with('#')
                && color != "none"
            {
                self.omitted |= color != "text1";
                return false;
            }
            true
        });
        let mut ends = [0; 4];
        for prop in node.view().format()? {
            if let Some(i) = ["startShape", "startIdx", "endShape", "endIdx"]
                .iter()
                .position(|n| *n == prop.key())
            {
                ends[i] = prop.to_string().parse().unwrap_or_default();
            }
        }
        out.add(path, ElementKind::Connector, props);
        self.connectors += 1;
        if ends[0] != 0 || ends[2] != 0 {
            self.ends.push((self.connectors, ends));
        }
        Ok(())
    }

    pub(super) fn attach(&mut self, out: &mut Out, path: &str) {
        for (index, ends) in &self.ends {
            let mut props = Props::new();
            for (i, reference, site) in [(0, "from", "fromIdx"), (2, "to", "toIdx")] {
                let id = ends[i];
                if id == 0 {
                    continue;
                }
                let Some(&(kind, n)) = self.ids.get(&id) else {
                    self.omitted = true;
                    continue;
                };
                if i == 2 && id == ends[0] {
                    self.omitted = true;
                    continue;
                }
                props.push(Key::wire(reference), format!("{path}/{kind}[{n}]"));
                props.push(Key::wire(site), i64::from(ends[i + 1]));
            }
            out.set(&format!("{path}/connector[{index}]"), props);
        }
    }

    // A group takes the position of its last member. Build a nested group
    // while its members still have ordinary slide paths.
    pub(super) fn group(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        shapes: usize,
        other: usize,
        loss: &mut Omissions,
    ) -> Result<bool> {
        let mut inner = Self {
            connectors: self.connectors,
            groups: self.groups,
            connected: true,
            ..Self::default()
        };
        let first = other + self.groups + self.connectors + 1;
        let mut count = shapes;
        let mut members = String::new();
        let mut n = 0;
        for child in children(node) {
            let child = child?;
            if !has_frame(&child) {
                return Ok(false);
            }
            match child.kind() {
                ElementKind::Shape => {
                    count += 1;
                    inner.record(&child, count);
                    super::add_shape(out, loss, &child, path, count, None)?;
                },
                ElementKind::Connector => inner.connector(out, &child, path)?,
                ElementKind::Group => {
                    if !inner.group(out, &child, path, count, other + count - shapes, loss)? {
                        return Ok(false);
                    }
                },
                _ => return Ok(false),
            }
            if n > 0 {
                members.push(',');
            }
            members.push_str(&(first + n).to_string());
            n += 1;
        }
        if n < 2 {
            return Ok(false);
        }
        inner.attach(out, path);
        self.omitted |= inner.omitted;
        let mut props = out.props(
            node,
            ElementKind::Group,
            Command::Add,
            &["zorder", "link", "tooltip"],
        )?;
        props.push(Key::wire("shapes"), members);
        out.add(path, ElementKind::Group, props);
        self.groups += 1;
        self.record(node, self.groups);
        Ok(true)
    }
}
