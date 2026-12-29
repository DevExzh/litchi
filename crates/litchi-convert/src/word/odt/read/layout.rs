use super::*;
use litchi_odt::elements::text::ListContinuation;

fn number_format(value: &str) -> Option<NumberFormat> {
    Some(NumberFormat(match value {
        "1" => 0,
        "I" => 1,
        "i" => 2,
        "A" => 3,
        "a" => 4,
        "" => 255,
        _ => return None,
    }))
}

fn list_text(text: &mut Vec<LevelText>, item: LevelText, budget: &mut Budget) -> Result<()> {
    budget.reserve(text, 1)?;
    if let LevelText::Literal(s) = &item {
        budget.charge(s.capacity())?;
    }
    text.push(item);
    Ok(())
}

fn list_level(level: u8, budget: &mut Budget) -> Result<ListLevel> {
    let mut text = Vec::new();
    list_text(&mut text, LevelText::Level(level), budget)?;
    list_text(&mut text, LevelText::Literal(".".into()), budget)?;
    Ok(ListLevel {
        start: 1,
        format: NumberFormat::DECIMAL,
        text,
        alignment: LevelAlignment::Left,
        suffix: LevelSuffix::Tab,
        restart_after: None,
        legal: false,
        style: None,
        paragraph: ParaProps::default(),
        run: RunProps::default(),
    })
}

// A single ODF list can continue with a different style. DOCX binds a
// concrete instance to one definition, so retain the sequence independently
// and seed a new instance only on style changes or explicit restarts.
#[derive(Clone, Copy)]
pub(super) struct ListPosition {
    definition: usize,
    sequence: usize,
    identity: usize,
    level: u8,
}

#[derive(Default)]
pub(super) struct Sequence {
    counters: litchi_odt::elements::text::ListCounters,
    instances: [Option<usize>; 9],
    restart: bool,
}

#[derive(Default)]
pub(super) struct ListHistory<'a> {
    ids: HashMap<&'a str, usize>,
    continuation: ListContinuation,
    note_sequences: HashMap<usize, usize>,
    // (identity, number of open lists) including suspended body lists.
    anonymous: Vec<(usize, usize)>,
}

#[derive(Default)]
pub(super) struct ListStory<'a> {
    pub(super) history: ListHistory<'a>,
    pub(super) first_instance: usize,
    outline: Option<ListPosition>,
    pub(super) header: bool,
}

pub(super) enum Marker {
    Native(NumberingRef),
    Text(String),
    None,
}

impl<'a> Reader<'a, '_, '_> {
    pub(super) fn list_definition(&mut self, name: &'a str, n: Element<'a>) -> Result<()> {
        n.consume();
        let mut levels = Vec::new();
        for c in n.children().filter(Element::is_element) {
            let Some(level) = c
                .attribute((TEXTNS, "level"))
                .and_then(|v| v.parse::<u8>().ok())
                .filter(|v| (1..=9).contains(v))
                .map(|v| v - 1)
            else {
                self.loss(Category::Numbering)?;
                continue;
            };
            while levels.len() <= usize::from(level) {
                self.budget.reserve(&mut levels, 1)?;
                let mut default = list_level(levels.len() as u8, &mut self.budget)?;
                if n.has_tag_name((TEXTNS, "outline-style")) {
                    default.format = NumberFormat(255);
                    default.text.clear();
                }
                levels.push(default);
            }
            let l = &mut levels[usize::from(level)];
            l.start = c
                .attribute((TEXTNS, "start-value"))
                .and_then(|v| v.parse().ok())
                .unwrap_or(1)
                .min(32767);
            if c.has_tag_name((TEXTNS, "list-level-style-bullet")) {
                c.consume();
                l.format = NumberFormat(23);
                l.text.clear();
                list_text(
                    &mut l.text,
                    LevelText::Literal(
                        c.attribute((TEXTNS, "bullet-char"))
                            .unwrap_or("•")
                            .to_owned(),
                    ),
                    &mut self.budget,
                )?;
            } else if c.has_tag_name((TEXTNS, "list-level-style-number"))
                || c.has_tag_name((TEXTNS, "outline-level-style"))
            {
                c.consume();
                l.format = match number_format(c.attribute((STYLENS, "num-format")).unwrap_or("1"))
                {
                    Some(v) => v,
                    None => {
                        self.loss(Category::Numbering)?;
                        NumberFormat::DECIMAL
                    },
                };
                l.text.clear();
                if let Some(prefix) = c.attribute((STYLENS, "num-prefix")) {
                    list_text(
                        &mut l.text,
                        LevelText::Literal(prefix.into()),
                        &mut self.budget,
                    )?;
                }
                let mut ancestors = c
                    .attribute((TEXTNS, "display-levels"))
                    .and_then(|v| v.parse::<u8>().ok())
                    .unwrap_or(1);
                if ancestors > 1
                    && let Some(template) = c.raw.attribute((LOEXTNS, "num-list-format"))
                    && template
                        .strip_prefix(c.raw.attribute((STYLENS, "num-prefix")).unwrap_or(""))
                        .and_then(|v| {
                            v.strip_suffix(c.raw.attribute((STYLENS, "num-suffix")).unwrap_or(""))
                        })
                        .and_then(|v| v.strip_prefix('%'))
                        .and_then(|v| v.strip_suffix('%'))
                        .and_then(|v| v.parse::<u8>().ok())
                        == Some(level + 1)
                {
                    c.attribute((LOEXTNS, "num-list-format"));
                    ancestors = 1;
                }
                for index in (level + 1).saturating_sub(ancestors)..=level {
                    list_text(&mut l.text, LevelText::Level(index), &mut self.budget)?;
                    if index < level {
                        list_text(
                            &mut l.text,
                            LevelText::Literal(".".into()),
                            &mut self.budget,
                        )?;
                    }
                }
                if let Some(suffix) = c.attribute((STYLENS, "num-suffix")) {
                    list_text(
                        &mut l.text,
                        LevelText::Literal(suffix.into()),
                        &mut self.budget,
                    )?;
                }
            } else {
                self.loss(Category::Numbering)?;
            }
            self.level_labels
                .push((self.doc.numbering.definitions.len(), usize::from(level), c));
            let l = &mut levels[usize::from(level)];
            if let Some(p) = child(c, STYLENS, "list-level-properties") {
                l.alignment = match p.attribute((FONS, "text-align")) {
                    Some("end" | "right") => LevelAlignment::Right,
                    Some("center") => LevelAlignment::Center,
                    _ => LevelAlignment::Left,
                };
                if let Some(a) = child(p, STYLENS, "list-level-label-alignment") {
                    if p.raw
                        .attribute((TEXTNS, "list-level-position-and-space-mode"))
                        == Some("label-alignment")
                    {
                        p.attribute((TEXTNS, "list-level-position-and-space-mode"));
                    }
                    l.suffix = match a.attribute((TEXTNS, "label-followed-by")) {
                        Some("space") => LevelSuffix::Space,
                        Some("nothing") => LevelSuffix::Nothing,
                        _ => LevelSuffix::Tab,
                    };
                    if let Some(position) = a
                        .attribute((TEXTNS, "list-tab-stop-position"))
                        .and_then(twips)
                    {
                        self.budget.reserve(&mut l.paragraph.tabs, 1)?;
                        l.paragraph.tabs.push(TabStop {
                            position,
                            alignment: TabAlignment::Left,
                            leader: TabLeader::None,
                        });
                    }
                    l.paragraph.indent_left = a.attribute((FONS, "margin-left")).and_then(twips);
                    l.paragraph.indent_first_line =
                        a.attribute((FONS, "text-indent")).and_then(twips);
                } else {
                    levels::width_and_position(p, l);
                }
            }
        }
        self.charge(name.len())?;
        self.budget
            .reserve(&mut self.doc.numbering.definitions, 1)?;
        let index = self.doc.numbering.definitions.len();
        if matches!(
            n.raw.attribute((TEXTNS, "consecutive-numbering")),
            Some("true" | "1")
        ) {
            self.budget.insert(&mut self.consecutive, index, ())?;
        }
        self.doc.numbering.definitions.push(ListDefinition {
            id: index as u32 + 1,
            template: None,
            kind: ListKind::Multi,
            levels,
            name: Some(name.into()),
        });
        if n.has_tag_name((TEXTNS, "outline-style")) {
            return Ok(());
        }
        insert_definition(
            &mut self.budget,
            &mut self.list_defs,
            name,
            index,
            Category::Numbering,
            self.rec,
        )?;
        Ok(())
    }

    pub(super) fn list_instance(
        &mut self,
        n: Element<'a>,
        parent: Option<ListPosition>,
        structural_parent: bool,
    ) -> Result<ListPosition> {
        let name = n.attribute((TEXTNS, "style-name"));
        let numbered = n.has_tag_name((TEXTNS, "numbered-paragraph"));
        let level = if numbered {
            n.attribute((TEXTNS, "level"))
                .and_then(|v| v.parse::<u8>().ok())
                .unwrap_or(1)
                .saturating_sub(1)
        } else {
            parent.map_or(0, |v| v.level + 1)
        };
        if level > 8 {
            self.loss(Category::Numbering)?;
        }
        let def = name
            .and_then(|v| self.list_defs.get(v).copied())
            .or_else(|| parent.map(|p| p.definition));
        let def = match def {
            Some(i) => i,
            None => {
                self.loss(Category::Numbering)?;
                let i = self.doc.numbering.definitions.len();
                let mut levels = Vec::new();
                self.budget.reserve(&mut levels, 9)?;
                for level in 0..9 {
                    levels.push(list_level(level, &mut self.budget)?);
                }
                self.charge(name.map_or(0, str::len))?;
                self.budget
                    .reserve(&mut self.doc.numbering.definitions, 1)?;
                self.doc.numbering.definitions.push(ListDefinition {
                    id: i as u32 + 1,
                    template: None,
                    kind: ListKind::Multi,
                    levels,
                    name: name.map(str::to_owned),
                });
                i
            },
        };
        let id = if numbered {
            n.attribute((TEXTNS, "list-id"))
        } else {
            n.attribute((XMLNS, "id"))
        };
        let reference = if numbered {
            id
        } else {
            n.attribute((TEXTNS, "continue-list"))
        };
        let resume = n.attribute((TEXTNS, "continue-numbering"));
        let (identity, sequence) = if let Some(parent) = parent {
            let state = &mut self.sequences[parent.sequence];
            if !structural_parent && !matches!(resume, Some("true" | "1")) && level <= 9 {
                let at = usize::from(level);
                state.restart |= state.counters.value(at + 1).is_some();
                state.counters.reset(at + 1);
                state.instances[at..].fill(None);
            }
            (parent.identity, parent.sequence)
        } else {
            let named = reference
                .filter(|_| !matches!(resume, Some("false" | "0")))
                .and_then(|name| {
                    self.lists
                        .history
                        .ids
                        .get(name.trim_start_matches('#'))
                        .copied()
                });
            let continued = self.lists.history.continuation.resolve(
                def,
                reference.is_none() && matches!(resume, Some("true" | "1")),
                named,
            );
            let note = matches!(self.story, Story::Footnote | Story::Endnote);
            let identity = if let Some(i) = continued {
                i
            } else if note && id.is_none() {
                // Reuse only unnamed note sequences. An open body list
                // may still be emitting items on the other side of a note.
                if let Some(&(i, _)) = self
                    .lists
                    .history
                    .anonymous
                    .iter()
                    .find(|(_, users)| *users == 0)
                {
                    self.sequences[i] = Sequence::default();
                    if let Some(&seq) = self.lists.history.note_sequences.get(&i) {
                        self.sequences[seq] = Sequence::default();
                    }
                    i
                } else {
                    let i = self.new_sequence()?;
                    self.budget.reserve(&mut self.lists.history.anonymous, 1)?;
                    self.lists.history.anonymous.push((i, 0));
                    i
                }
            } else {
                self.new_sequence()?
            };
            self.lists.history.continuation.remember(def, identity);
            // IDs and implicit eligibility follow document order. Each
            // identity can own separate native sequences in body and notes.
            let sequence = if !note {
                identity
            } else if let Some(&seq) = self.lists.history.note_sequences.get(&identity) {
                seq
            } else {
                let seq = self.new_sequence()?;
                self.budget
                    .insert(&mut self.lists.history.note_sequences, identity, seq)?;
                seq
            };
            (identity, sequence)
        };
        if let Some(id) = id {
            self.lists.history.anonymous.retain(|&(i, _)| i != identity);
            self.budget
                .insert(&mut self.lists.history.ids, id, identity)?;
        } else if let Some((_, users)) = self
            .lists
            .history
            .anonymous
            .iter_mut()
            .find(|(i, _)| *i == identity)
        {
            *users += 1;
        }
        Ok(ListPosition {
            definition: def,
            sequence,
            identity,
            level,
        })
    }

    pub(super) fn finish_list(&mut self, position: ListPosition) {
        if let Some((_, users)) = self
            .lists
            .history
            .anonymous
            .iter_mut()
            .find(|(i, _)| *i == position.identity)
        {
            *users -= 1;
        }
    }

    pub(super) fn item_style(&self, mut pos: ListPosition, item: Element<'a>) -> ListPosition {
        if let Some(name) = item.attribute((TEXTNS, "style-override"))
            && let Some(def) = self.list_defs.get(name)
        {
            pos.definition = *def;
        }
        pos
    }

    fn new_sequence(&mut self) -> Result<usize> {
        self.budget.reserve(&mut self.sequences, 1)?;
        self.sequences.push(Sequence::default());
        Ok(self.sequences.len() - 1)
    }

    pub(super) fn heading_numbering(&mut self, n: Element<'a>, level: u8) -> Result<Marker> {
        let Some(outline) = self.outline else {
            return Ok(Marker::None);
        };
        if matches!(n.attribute((TEXTNS, "is-list-header")), Some("true" | "1"))
            || n.attribute((TEXTNS, "style-name"))
                .and_then(|name| self.styles.node(n, "paragraph", name))
                .is_some_and(|style| style.raw.attribute((STYLENS, "list-style-name")) == Some(""))
        {
            return Ok(Marker::None);
        }
        let mut pos = if let Some(pos) = self.lists.outline {
            pos
        } else {
            if !outline.children().any(|c| {
                c.has_tag_name((TEXTNS, "outline-level-style"))
                    && (c.raw.attribute((STYLENS, "num-format")) != Some("")
                        || ["num-prefix", "num-suffix"].iter().any(|key| {
                            c.raw
                                .attribute((STYLENS, *key))
                                .is_some_and(|s| !s.is_empty())
                        }))
            }) {
                self.outline = None;
                return Ok(Marker::None);
            }
            let definition = self.doc.numbering.definitions.len();
            self.list_definition(
                outline.attribute((STYLENS, "name")).unwrap_or("Outline"),
                outline,
            )?;
            self.level_labels()?;
            let sequence = self.new_sequence()?;
            let pos = ListPosition {
                definition,
                sequence,
                identity: sequence,
                level,
            };
            self.lists.outline = Some(pos);
            pos
        };
        pos.level = level;
        let restart = matches!(
            n.attribute((TEXTNS, "restart-numbering")),
            Some("true" | "1")
        );
        let start = restart.then(|| {
            n.attribute((TEXTNS, "start-value"))
                .and_then(|v| v.parse().ok())
                .unwrap_or(0)
        });
        self.advance_list(pos, start)
    }

    pub(super) fn advance_list(&mut self, pos: ListPosition, start: Option<u32>) -> Result<Marker> {
        let ListPosition {
            definition,
            sequence,
            level,
            ..
        } = pos;
        let at = usize::from(level);
        let state = &mut self.sequences[sequence];
        let def = &self.doc.numbering.definitions[definition];
        let outline = self.lists.outline.is_some_and(|o| o.sequence == sequence);
        let name = if outline {
            None
        } else {
            Some(def.name.as_deref().unwrap_or(""))
        };
        let marker =
            self.list_styles
                .advance(&mut state.counters, name, at + 1, start, self.paragraph);
        let Some(label) = marker else {
            state.restart = true;
            return Ok(Marker::None);
        };
        let levels = &def.levels;
        let value = state.counters.value(at + 1).unwrap_or(1);
        // Word's alphabetic numbering repeats the letter after Z. It has
        // nine levels, no consecutive counter across levels, and no list
        // properties inside the flattened text-box string.
        let literal = self.story == Story::TextBox
            || at >= 9
            // A bullet never displays the shared counter. Keep its
            // native glyph, font, and list membership.
            || (!label.bullet && (self.consecutive.contains_key(&definition) || value == 0))
            || levels.get(at).is_none_or(|current| {
                current.format == NumberFormat(255)
                    || (label.bullet && current.format != NumberFormat(23))
                    || current.text.iter().any(|part| {
                        let LevelText::Level(i) = part else {
                            return false;
                        };
                        let i = usize::from(*i);
                        let Some(l) = levels.get(i) else { return true };
                        let n = state.counters.value(i + 1).unwrap_or(l.start);
                        matches!(l.format.0, 23 | 255)
                            || n == 0
                            || (matches!(l.format.0, 3 | 4) && n > 26)
                            || (matches!(l.format.0, 1 | 2) && n > 3999)
                    })
            });
        if literal {
            state.restart = true;
            // A native first marker is replaced by the note citation.
            // A literal marker would otherwise appear beside it.
            if matches!(self.story, Story::Footnote | Story::Endnote) && self.paragraph == 0 {
                return Ok(Marker::None);
            }
            self.rec.degraded(
                Category::Numbering,
                self.location(),
                Reason::FlattenedToText,
            )?;
            return Ok(Marker::Text(if label.bullet {
                label.plain_marker().into()
            } else {
                label.text
            }));
        }
        let restart = std::mem::take(&mut state.restart);
        let current = state.instances[..=at]
            .iter()
            .rev()
            .flatten()
            .next()
            .copied();
        let instances = &mut self.doc.numbering.instances;
        // A note can interrupt a numbered body paragraph without displacing
        // its native instance. Only another list in the same story can do so.
        let note = self.target == FileFormat::Docx
            && matches!(self.story, Story::Footnote | Story::Endnote);
        let last_instances = &mut self.last_instance[usize::from(note)];
        let last = last_instances.get(&definition).copied();
        // Writer can join two w:num records with one abstractNum. Never
        // resume a displaced instance without seeding its current counters.
        let instance = if let Some(id) = current
            && Some(id) == last
            // Word starts an instance over at a note boundary. A continued
            // sequence needs a fresh instance seeded at its resolved values.
            && id >= self.lists.first_instance
            && !restart
            && start.is_none()
        {
            id
        } else {
            let mut start_overrides = Vec::new();
            for (i, l) in levels.iter().take(at + 1).enumerate() {
                let v = state.counters.value(i + 1).unwrap_or(l.start);
                if v != l.start
                    || (!note && i == at && (start.is_some() || restart || last.is_some()))
                {
                    self.budget.reserve(&mut start_overrides, 1)?;
                    start_overrides.push((i as u8, v));
                }
            }
            if note && !start_overrides.is_empty() {
                self.budget.reserve(&mut self.note_restarts, 1)?;
                self.note_restarts.push(instances.len());
            }
            self.budget.reserve(instances, 1)?;
            instances.push(ListInstance {
                definition,
                start_overrides,
            });
            let id = instances.len() - 1;
            self.budget.insert(last_instances, definition, id)?;
            id
        };
        state.instances[at] = Some(instance);
        state.instances[at + 1..].fill(None);
        Ok(Marker::Native(NumberingRef {
            instance: Some(instance),
            level,
        }))
    }

    // Writer ignores w:startOverride in notes. Instances can share an
    // abstractNum when the source style and all effective starts match.
    // Append definitions after lowering so body IDs remain unchanged.
    pub(super) fn materialize_note_starts(&mut self) -> Result<()> {
        let numbering = &mut self.doc.numbering;
        let mut materialized = HashMap::new();
        for &id in &self.note_restarts {
            let instance = &mut numbering.instances[id];
            let source = &numbering.definitions[instance.definition];
            // The overrides contain only non-default starts, in level order.
            let key = (
                instance.definition,
                std::mem::take(&mut instance.start_overrides),
            );
            if let Some(&definition) = materialized.get(&key) {
                instance.definition = definition;
                continue;
            }
            self.budget.charge(
                source.name.as_ref().map_or(0, String::len)
                    + source
                        .levels
                        .iter()
                        .map(retained::level_bytes)
                        .sum::<usize>(),
            )?;
            let mut definition = source.clone();
            for &(level, start) in &key.1 {
                definition.levels[usize::from(level)].start = start;
            }
            self.budget.reserve(&mut numbering.definitions, 1)?;
            instance.definition = numbering.definitions.len();
            self.budget
                .insert(&mut materialized, key, instance.definition)?;
            definition.id = instance.definition as u32 + 1;
            numbering.definitions.push(definition);
        }
        Ok(())
    }

    pub(super) fn mark_section(&mut self, n: Element<'a>, name: &'a str, at: usize) -> Result<()> {
        let selection = self
            .styles
            .node(n, "paragraph", name)
            .and_then(|s| s.attribute((STYLENS, "master-page-name")));
        if at == 0 {
            self.first_master = selection;
        }
        let master = selection.and_then(|s| {
            self.masters
                .iter()
                .copied()
                .find(|m| m.attribute((STYLENS, "name")) == Some(s))
        });
        if let Some(m) = master {
            let first_page = self
                .styles
                .node(n, "paragraph", name)
                .and_then(formatting::first_page_number);
            self.section_start(SectionStarting {
                at,
                master: Some(m),
                region: n.ancestors().find(|a| a.has_tag_name((TEXTNS, "section"))),
                first_page,
            })?;
        }
        Ok(())
    }

    pub(super) fn region(&mut self, at: usize, region: Option<Element<'a>>) -> Result<()> {
        let master = self
            .section_starts
            .last()
            .and_then(|v| v.master)
            .or_else(|| self.masters.first().copied());
        self.section_start(SectionStarting {
            at,
            master,
            region,
            first_page: None,
        })
    }

    fn section_start(&mut self, start: SectionStarting<'a>) -> Result<()> {
        if let Some(last) = self.section_starts.last_mut()
            && last.at == start.at
        {
            let first_page = start.first_page.or(last.first_page);
            *last = SectionStarting {
                first_page,
                ..start
            };
        } else {
            self.budget.reserve(&mut self.section_starts, 1)?;
            self.section_starts.push(start);
        }
        Ok(())
    }

    pub(super) fn sections(&mut self) -> Result<()> {
        let mut starts = std::mem::take(&mut self.section_starts);
        if !self.doc.body.is_empty() && starts.last().is_some_and(|v| v.at == self.doc.body.len()) {
            starts.pop();
        }
        if starts.first().is_none_or(|v| v.at > 0) {
            self.budget.reserve(&mut starts, 1)?;
            starts.insert(
                0,
                SectionStarting {
                    at: 0,
                    master: self.masters.first().copied(),
                    region: None,
                    first_page: None,
                },
            );
        }
        for (i, start) in starts.iter().enumerate() {
            let SectionStarting { master, region, .. } = *start;
            let mut s = Section {
                end: starts.get(i + 1).map_or(self.doc.body.len(), |v| v.at),
                // Writer's default page style uses two centimetre margins.
                props: SectionProps {
                    page_width: 12240,
                    page_height: 15840,
                    margin_top: 1134,
                    margin_bottom: 1134,
                    margin_left: 1134,
                    margin_right: 1134,
                    header_distance: 0,
                    footer_distance: 0,
                    page_number_start: start.first_page,
                    line_numbering: self.line_numbering,
                    ..Default::default()
                },
                headers: Default::default(),
                footers: Default::default(),
            };
            if let Some(page) = master {
                page.consume();
            }
            let layout = master
                .and_then(|m| m.attribute((STYLENS, "page-layout-name")))
                .and_then(|name| self.layouts.get(name))
                .copied();
            if let Some(page) = layout {
                page.consume();
            }
            if let Some(p) = layout.and_then(|l| child(l, STYLENS, "page-layout-properties")) {
                let len = |ns, attr| p.attribute((ns, attr)).and_then(twips);
                // The permissive fallback to the first master does not
                // establish which page style Writer applies to the body.
                let selected = self.first_master.unwrap_or("Standard");
                let applied = !selected.is_empty()
                    && master.and_then(|m| m.attribute((STYLENS, "name"))) == Some(selected);
                self.rendering.defaults.page_size = applied
                    && self.masters.len() == 1
                    && self.layouts.len() == 1
                    && len(FONS, "page-width").is_some_and(|n| n > 0)
                    && len(FONS, "page-height").is_some_and(|n| n > 0);
                self.rendering.defaults.direction =
                    p.attribute((STYLENS, "writing-mode")) == Some("lr-tb");
                let props = &mut s.props;
                if let Some(v) = len(FONS, "page-width") {
                    props.page_width = v.max(1) as u32;
                }
                if let Some(v) = len(FONS, "page-height") {
                    props.page_height = v.max(1) as u32;
                }
                if let Some(gutter) = len(LOEXTNS, "margin-gutter") {
                    props.gutter = gutter.max(0) as u32;
                    if gutter < 0 {
                        self.loss(Category::Sections)?;
                    }
                }
                let margin = len(FONS, "margin");
                // Consumers resolve mixed shorthand and side margins
                // differently. Keep the existing permissive precedence,
                // but only an unambiguous set establishes the source box.
                let sides = ["margin-left", "margin-right", "margin-top", "margin-bottom"];
                self.rendering.defaults.margins = if p.raw.has_attribute((FONS, "margin")) {
                    margin.is_some() && sides.iter().all(|&name| !p.raw.has_attribute((FONS, name)))
                } else {
                    sides.iter().all(|&name| len(FONS, name).is_some())
                };
                if let Some(v) = len(FONS, "margin-left").or(margin) {
                    props.margin_left = v.max(0) as u32;
                }
                if let Some(v) = len(FONS, "margin-right").or(margin) {
                    props.margin_right = v.max(0) as u32;
                }
                if let Some(v) = len(FONS, "margin-top").or(margin) {
                    props.margin_top = v;
                }
                if let Some(v) = len(FONS, "margin-bottom").or(margin) {
                    props.margin_bottom = v;
                }
                props.landscape = p.attribute((STYLENS, "print-orientation")) == Some("landscape");
                props.right_to_left = p.attribute((STYLENS, "writing-mode")) == Some("rl-tb");
                props.page_number_format =
                    p.attribute((STYLENS, "num-format")).and_then(number_format);
                formatting::grid(p, props);
                if let Some(c) = child(p, STYLENS, "columns") {
                    props.columns = self.columns(c)?;
                }
            }
            if let Some(c) = region
                .and_then(|n| {
                    self.styles
                        .node(n, "section", n.attribute((TEXTNS, "style-name"))?)
                })
                .and_then(|n| child(n, STYLENS, "section-properties"))
                .and_then(|n| child(n, STYLENS, "columns"))
            {
                s.props.columns = self.columns(c)?;
            }
            if i > 0 && starts[i - 1].master == master && start.first_page.is_none() {
                s.props.start = SectionStart::Continuous;
            }
            for n in master
                .into_iter()
                .flat_map(|m| m.children())
                .filter(Element::is_element)
            {
                let (slot, story) = match tag(n) {
                    (STYLENS, "header") => (&mut s.headers.default, Story::Header),
                    (STYLENS, "footer") => (&mut s.footers.default, Story::Footer),
                    (STYLENS, "header-first") => (&mut s.headers.first, Story::Header),
                    (STYLENS, "footer-first") => (&mut s.footers.first, Story::Footer),
                    (STYLENS, "header-left") => (&mut s.headers.even, Story::Header),
                    (STYLENS, "footer-left") => (&mut s.footers.even, Story::Footer),
                    _ => {
                        self.loss(Category::HeadersFooters)?;
                        continue;
                    },
                };
                if n.attribute((STYLENS, "display")) != Some("false") {
                    *slot = Some(self.substory(n.consume(), story)?);
                }
            }
            s.props.title_page = s.headers.first.is_some() || s.footers.first.is_some();
            self.doc.settings.even_and_odd_headers |=
                s.headers.even.is_some() || s.footers.even.is_some();
            if let Some(l) = layout {
                for (family, active, margin, distance) in [
                    (
                        "header-style",
                        !s.headers.is_empty(),
                        &mut s.props.margin_top,
                        &mut s.props.header_distance,
                    ),
                    (
                        "footer-style",
                        !s.footers.is_empty(),
                        &mut s.props.margin_bottom,
                        &mut s.props.footer_distance,
                    ),
                ] {
                    if active {
                        *distance = margin.unsigned_abs();
                        if let Some(p) = child(l, STYLENS, family)
                            .and_then(|v| child(v, STYLENS, "header-footer-properties"))
                        {
                            *margin = margin.saturating_add(
                                p.attribute((FONS, "min-height"))
                                    .and_then(twips)
                                    .unwrap_or(0),
                            );
                        }
                    }
                }
            }
            if self.mixed_widths && self.target == FileFormat::Docx {
                formatting::table_widths(&mut self.doc.body[start.at..s.end], &mut s);
            }
            self.charge(s.props.columns.explicit.capacity() * size_of::<(u32, u32)>())?;
            self.budget.reserve(&mut self.doc.sections, 1)?;
            self.doc.sections.push(s);
        }
        Ok(())
    }

    fn columns(&mut self, c: Element<'_>) -> Result<Columns> {
        let cols = Columns {
            count: c
                .attribute((FONS, "column-count"))
                .and_then(|s| s.parse().ok())
                .unwrap_or(1),
            space: c
                .attribute((FONS, "column-gap"))
                .and_then(twips)
                .unwrap_or(0)
                .max(0) as u32,
            separator: child(c, STYLENS, "column-sep").is_some(),
            ..Default::default()
        };
        if child(c, STYLENS, "column").is_some() {
            self.loss(Category::Sections)?;
        }
        Ok(cols)
    }

    // Measure the second occurrence: the first can load shared image data
    // which subsequent cells reference by index.
    fn check_copies(&self, before: (usize, usize), remaining: usize) -> Result<()> {
        for (kind, current, initial) in [
            (SemanticLimitKind::ContentBytes, self.budget.used, before.0),
            (SemanticLimitKind::TextBytes, self.spaces, before.1),
        ] {
            let needed = current.saturating_add((current - initial).saturating_mul(remaining));
            SemanticLimits::DEFAULT
                .check_usize(kind, needed)
                .map_err(read_error)?;
        }
        Ok(())
    }

    pub(super) fn table(&mut self, t: Element<'a>) -> Result<Table> {
        t.consume();
        let mut table = crate::word::cells::table();
        if let Some(style) = self.table_style(t, "table") {
            formatting::table(style, &mut table.props);
        }
        let mut vertical = HashMap::<usize, (usize, u16)>::new();
        for n in t.descendants().filter(|n| {
            n.is_element()
                && n.ancestors()
                    .skip(1)
                    .find(|a| a.has_tag_name((TABLENS, "table")))
                    == Some(t)
        }) {
            if n.has_tag_name((TABLENS, "table-column")) {
                n.consume();
                let count = repeat(n, "number-columns-repeated")?;
                self.grid_columns = self.grid_columns.saturating_add(count);
                SemanticLimits::DEFAULT
                    .check_usize(SemanticLimitKind::Units, self.grid_columns)
                    .map_err(read_error)?;
                self.budget.reserve(&mut table.grid, count)?;
                let width = self
                    .table_style(n, "table-column")
                    .and_then(|p| p.attribute((STYLENS, "column-width")))
                    .and_then(twips)
                    .unwrap_or(0);
                table.grid.extend(std::iter::repeat_n(width, count));
            } else if n.has_tag_name((TABLENS, "table-row")) {
                n.consume();
                let repeat_rows = repeat(n, "number-rows-repeated")?;
                self.budget.reserve(&mut table.rows, repeat_rows)?;
                for row_index in 0..repeat_rows {
                    let before_row = (self.budget.used, self.spaces);
                    let mut row = Row::default();
                    row.props.header = n
                        .ancestors()
                        .any(|v| v.has_tag_name((TABLENS, "table-header-rows")));
                    if let Some(s) = self.table_style(n, "table-row") {
                        row.props.cant_split =
                            s.attribute((FONS, "keep-together")) == Some("always");
                        row.props.height = s
                            .attribute((STYLENS, "row-height"))
                            .and_then(twips)
                            .and_then(|v| v.try_into().ok())
                            .map(RowHeight::Exact)
                            .or_else(|| {
                                s.attribute((STYLENS, "min-row-height"))
                                    .and_then(twips)?
                                    .try_into()
                                    .ok()
                                    .map(RowHeight::AtLeast)
                            });
                    }
                    let mut column = 0usize;
                    for c in n.children().filter(Element::is_element) {
                        let count = repeat(c, "number-columns-repeated")?;
                        self.budget.reserve(&mut row.cells, count)?;
                        for cell_index in 0..count {
                            let before_cell = (self.budget.used, self.spaces);
                            if c.has_tag_name((TABLENS, "covered-table-cell")) {
                                c.consume();
                                if let Some(&(last, span)) = vertical.get(&column)
                                    && last >= table.rows.len()
                                {
                                    self.charge(size_of::<Block>())?;
                                    row.cells.push(Cell {
                                        props: CellProps {
                                            grid_span: span,
                                            vertical_merge: Some(VerticalMerge::Continue),
                                            ..Default::default()
                                        },
                                        blocks: vec![Block::Paragraph(Paragraph::default())],
                                    });
                                }
                            } else if c.has_tag_name((TABLENS, "table-cell")) {
                                let mut cell = Cell {
                                    blocks: self.blocks(c, None)?,
                                    ..Default::default()
                                };
                                let span = repeat(c, "number-columns-spanned")?;
                                cell.props.grid_span = span
                                    .try_into()
                                    .map_err(|_| invalid("ODT cell span exceeds Word grid"))?;
                                let height = repeat(c, "number-rows-spanned")?;
                                if height > 1 {
                                    cell.props.vertical_merge = Some(VerticalMerge::Restart);
                                    self.budget.insert(
                                        &mut vertical,
                                        column,
                                        (
                                            table.rows.len().saturating_add(height - 1),
                                            cell.props.grid_span,
                                        ),
                                    )?;
                                }
                                cell.props.width = table
                                    .grid
                                    .get(column..column.saturating_add(span))
                                    .and_then(|v| v.iter().try_fold(0i32, |a, b| a.checked_add(*b)))
                                    .filter(|v| *v > 0);
                                if let Some(p) = self.table_style(c, "table-cell") {
                                    formatting::cell(p, &mut cell.props);
                                }
                                if cell.blocks.is_empty() {
                                    self.budget.reserve(&mut cell.blocks, 1)?;
                                    cell.blocks.push(Block::Paragraph(Paragraph::default()));
                                }
                                if let [Block::Paragraph(p)] = cell.blocks.as_mut_slice()
                                    && p.inlines.is_empty()
                                    && let Some(style) = c.raw.attribute((TABLENS, "style-name"))
                                    && let Some(kind) = c.raw.attribute((OFFICENS, "value-type"))
                                    && let Some(raw) = c.raw.attribute((
                                        OFFICENS,
                                        if kind == "date" {
                                            "date-value"
                                        } else {
                                            "value"
                                        },
                                    ))
                                    && let Some(value) = self.value_styles.cell(style, kind, raw)
                                {
                                    self.budget.text(&mut p.inlines, &value, &p.mark)?;
                                }
                                row.cells.push(cell);
                            } else {
                                self.loss(Category::Tables)?;
                            }
                            if cell_index == 1 && count > 2 {
                                self.check_copies(before_cell, count - 2)?;
                            }
                            column += 1;
                        }
                    }
                    if row_index == 1 && repeat_rows > 2 {
                        self.check_copies(before_row, repeat_rows - 2)?;
                    }
                    table.rows.push(row);
                }
            }
        }
        // Without widths, ODF fills the text area with equal columns. Word
        // fits them to their content unless the layout is fixed.
        if !table.grid.is_empty() && table.grid.iter().all(|width| *width == 0) {
            table.props.width.get_or_insert(Width::Percent(5000));
            table.props.fixed_layout = true;
        } else if table.grid.contains(&0) {
            self.mixed_widths = true;
        }
        crate::word::cells::check_widths(&table, self.rec)?;
        Ok(table)
    }

    fn table_style(&self, n: Element<'a>, family: &'a str) -> Option<Element<'a>> {
        let style = self
            .styles
            .node(n, family, n.attribute((TABLENS, "style-name"))?)?;
        child(style, STYLENS, &format!("{family}-properties"))
    }
}

fn repeat(n: Element<'_>, name: &str) -> Result<usize> {
    let value = n
        .attribute((TABLENS, name))
        .unwrap_or("1")
        .parse::<usize>()
        .map_err(|_| invalid("invalid ODT table repeat or span"))?;
    SemanticLimits::DEFAULT
        .check_usize(SemanticLimitKind::Units, value)
        .map_err(read_error)?;
    Ok(value.max(1))
}
