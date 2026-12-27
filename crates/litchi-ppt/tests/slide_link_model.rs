//! Check destinations by slide identity, independently of on-disk numbering.
use litchi_core::Position;
use litchi_ppt::{
    Package, TextRange,
    hyperlink::{Click, Target},
    text_edit::Target as Shape,
    writer,
};

#[derive(Clone, Copy, Debug)]
enum Step {
    Insert(usize),
    Copy(usize),
    Move(usize, usize),
    Remove(usize),
    Set(Option<usize>),
}
use Step::*;

fn source(text: bool, ordinal: bool) -> Package {
    let mut w = writer::Builder::new();
    let id = ordinal.then(|| w.add_hyperlink(writer::Hyperlink::slide(3)));
    for label in ["Owner", "Other", "Target"] {
        let at = w.add_slide().unwrap();
        w.add_textbox(at, 10, 10, 200, 40, label).unwrap();
        if at == 0
            && let Some(id) = id
        {
            if text {
                w.set_last_shape_text_hyperlink(at, TextRange::new(0, 5).unwrap(), id)
                    .unwrap();
            } else {
                w.set_last_shape_hyperlink(at, id).unwrap();
            }
        }
    }
    let mut bytes = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut w, &mut bytes).unwrap();
    let deck = Package::from_bytes(bytes.get_ref()).unwrap();
    if ordinal {
        return deck;
    }
    let mut edit = deck.edit().unwrap();
    set(&mut edit, text, 0, Some(2));
    edit.commit().unwrap().into_package()
}

fn set(edit: &mut litchi_ppt::package::edit::Edit, text: bool, owner: usize, to: Option<usize>) {
    let shape = Shape::new(Position::new(owner), Position::new(0));
    let click = to.map(|n| Click {
        target: Target::Slide(Position::new(n)),
        tooltip: None,
    });
    if text {
        edit.set_text_hyperlink(shape, 0, 5, click.as_ref())
            .unwrap();
    } else {
        edit.set_shape_hyperlink(shape, click.as_ref()).unwrap();
    }
}

#[derive(Clone, Debug)]
struct Model {
    order: Vec<usize>,
    links: Vec<Option<usize>>,
}

impl Model {
    fn new() -> Self {
        Self {
            order: vec![0, 1, 2],
            links: vec![Some(2), None, None],
        }
    }
    fn at(&self, id: usize) -> usize {
        self.order.iter().position(|x| *x == id).unwrap()
    }
    fn advance(&mut self, step: Step) {
        match step {
            Insert(at) | Copy(at) => {
                self.order.insert(at, self.links.len());
                self.links.push(if matches!(step, Copy(_)) {
                    self.links[0]
                } else {
                    None
                });
            },
            Move(i, j) => {
                let id = self.order.remove(i);
                self.order.insert(j, id);
            },
            Remove(i) => {
                self.order.remove(i);
            },
            Set(to) => self.links[0] = to.map(|at| self.order[at]),
        }
    }
    fn blocked(&self) -> bool {
        self.order
            .iter()
            .filter_map(|&id| self.links[id])
            .any(|target| !self.order.contains(&target))
    }
    fn check(&self, bytes: &[u8], text: bool, steps: &[Step]) {
        let deck = Package::from_bytes(bytes).unwrap();
        let v = deck.presentation().unwrap();
        assert_eq!(v.slide_directory().entries().len(), self.order.len());
        for (at, &id) in self.order.iter().enumerate() {
            let slide = v.slide_at(at).unwrap().unwrap();
            if id < 3 {
                assert_eq!(slide.slide_id(), 256 + id as u32);
            }
            if id >= 3 {
                assert_ne!(slide.slide_id(), 258, "reused the original destination");
            }
            let shapes = slide.shapes().unwrap();
            let got = shapes.first().and_then(|s| {
                if text {
                    let runs = slide.shape_text_runs(s.id()).unwrap()?;
                    let range = runs.links().first()?;
                    Some(v.resolve_click(&range.interaction).unwrap().unwrap())
                } else {
                    v.shape_click(at, s.id()).unwrap()
                }
            });
            assert_eq!(
                got.map(|click| click.target),
                self.links[id].map(|target| Target::Slide(Position::new(self.at(target)))),
                "case {steps:?}, slide {at}, text={text}"
            );
        }
    }
}

fn run(deck: &Package, text: bool, steps: &[Step]) {
    let before = deck.to_bytes().unwrap();
    let mut model = Model::new();
    let mut edit = deck.edit().unwrap();
    let p = Position::new;
    for &step in steps {
        let owner = model.at(0);
        match step {
            Insert(i) => edit.insert_slide(p(i)).unwrap(),
            Copy(i) => edit.duplicate_slide(p(owner), p(i)).unwrap(),
            Move(i, j) => edit.move_slide(p(i), p(j)).unwrap(),
            Remove(i) => edit.remove_slide(p(i)).unwrap(),
            Set(to) => set(&mut edit, text, owner, to),
        }
        model.advance(step);
    }
    let result = edit.commit();
    if model.blocked() {
        let error = result
            .expect_err("replacement must not inherit a link")
            .to_string();
        assert!(
            error.contains("hyperlink ") && error.contains("before deleting slide "),
            "{steps:?}: {error}"
        );
        assert!(deck.to_bytes().unwrap() == before);
    } else {
        let result = result.unwrap_or_else(|e| panic!("case {steps:?}: {e:?}"));
        let bytes = result.package().to_bytes().unwrap();
        model.check(&bytes, text, steps);
        assert!(
            result
                .package()
                .apply(&result.patch().inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap()
                == before
        );
    }
}

#[test]
fn replacing_a_destination_does_not_redirect_surviving_links() {
    for text in [false, true] {
        let deck = source(text, true);
        for replacement in [Insert(1), Copy(1)] {
            run(&deck, text, &[Remove(2), replacement]);
            run(&deck, text, &[Remove(2), Set(None), replacement]);
            run(&deck, text, &[Set(Some(1)), Remove(1), replacement]);
        }
    }
}

#[test]
fn retarget_after_reorder_compares_the_intended_slides() {
    for text in [false, true] {
        let deck = source(text, true);
        for at in [2, 1] {
            run(&deck, text, &[Move(2, 1), Set(Some(at))]);
            run(&deck, text, &[Remove(2), Insert(1), Set(Some(at))]);
            run(&deck, text, &[Insert(1), Set(Some(at)), Move(at, 0)]);
        }
    }
}

fn sequence(mut seed: u32) -> Vec<Step> {
    let mut draw = |n: usize| {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        (seed >> 8) as usize % n
    };
    let mut model = Model::new();
    let mut steps = Vec::new();
    for _ in 0..6 {
        let n = model.order.len();
        let i = draw(n);
        let step = match draw(6) {
            0 => Insert(draw(n + 1)),
            1 => Copy(draw(n + 1)),
            2 => Move(i, draw(n)),
            // Newly inserted slides cannot be removed before publication.
            3 if matches!(model.order[i], 1 | 2) => Remove(i),
            4 => Set(None),
            _ => Set(Some(i)),
        };
        model.advance(step);
        steps.push(step);
    }
    steps
}

#[test]
fn mixed_operations_follow_links_across_projected_orders() {
    for text in [false, true] {
        for ordinal in [false, true] {
            let deck = source(text, ordinal);
            for seed in 0..24 {
                run(&deck, text, &sequence(seed));
            }
        }
    }
}
