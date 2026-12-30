//! The unified write surface: the pieces the write
//! verbs of [`crate::file::File`] share, the [`Commit`] result of
//! `edit`, `batch` and `apply`, and the [`Edit`] transaction.
//!
//! Every verb converts its Python arguments to owned Rust values once, with
//! the GIL held, then runs the Rust verb with the GIL released. A verb never
//! changes the `File` it is called on: it returns a new one.
//!
//! # Transactions
//!
//! A Rust `litchi::transaction::Edit` lives only inside the closure
//! `litchi::File::edit` calls, so a Python object cannot hold it across
//! calls without `unsafe`. [`Edit`] therefore stages the operations
//! `set`, `remove`, `move` and `swap` and runs the staged run in one
//! `litchi::File::edit` call when it must: before `add` (which returns the
//! new element's path), before a read (`get`, `find`, `query`), and at
//! `commit`. Consecutive staged sets share the Rust transaction's native
//! coalescing, as in Rust, where reads and structural commands also close
//! a run. Every run works on an immutable snapshot, so the transaction is
//! atomic: nothing is visible until `commit`, and the `File` the
//! transaction started from never changes. The first failure poisons it:
//! its exception names the zero-based operation (`item`), and every later
//! call raises it again.

use std::borrow::Cow;
use std::sync::{Mutex, PoisonError};

use litchi::common::Position;
use litchi::{BatchItem, BatchMode, NewNode, Placement, Props};
use pyo3::prelude::*;
use pyo3::pybacked::{PyBackedBytes, PyBackedStr};
use pyo3::types::{PyDict, PyList};

use crate::errors::Failure;
use crate::file::{File, view_options};
use crate::ints;
use crate::paths::{Kind, Path, PathArg, SelectorArg, TargetArg};
use crate::props::PropsArg;
use crate::{nodes, pyde};

pub(crate) fn warn(py: Python<'_>, message: &str) -> PyResult<()> {
    let category = py.get_type::<pyo3::exceptions::PyUserWarning>();
    let message = std::ffi::CString::new(message.replace('\0', " "))?;
    PyErr::warn(py, &category, &message, 1)
}

pub(crate) fn set(
    py: Python<'_>,
    file: litchi::File,
    target: TargetArg,
    props: Props<'_>,
) -> PyResult<File> {
    let (next, notice) = py.detach(|| {
        if matches!(file, litchi::File::Ppt(_)) {
            file.edit(|edit| {
                edit.set(target.as_str(), &props)?;
                Ok(edit.preview_warning())
            })
            .map(|commit| {
                let (file, _, notice) = commit.into_parts();
                (file, notice)
            })
        } else {
            file.set(target.as_str(), &props).map(|file| (file, None))
        }
        .map_err(|error| Failure::read(&error))
    })?;
    if let Some(message) = notice {
        warn(py, message)?;
    }
    Ok(File::new(next))
}

/// Registers `Commit`, `Patch` and `Edit`.
pub fn register(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_class::<Commit>()?;
    m.add_class::<Patch>()?;
    m.add_class::<Edit>()?;
    Ok(())
}

/// Where `add` inserts an element or `move` puts one: OfficeCLI's `to`,
/// `index`, `after` and `before`, owned.
#[derive(Debug, Default)]
pub(crate) struct Where {
    pub(crate) to: Option<String>,
    pub(crate) index: Option<i64>,
    pub(crate) after: Option<String>,
    pub(crate) before: Option<String>,
}

impl Where {
    /// The placement, by the batch executor's rules: at most one of
    /// `index`, `after` and `before`; `to` (moves only) names the new
    /// parent, with an optional `index` in it; nothing means the end.
    pub(crate) fn placement(&self) -> Result<Placement<'_>, Failure> {
        let anchors = usize::from(self.index.is_some())
            + usize::from(self.after.is_some())
            + usize::from(self.before.is_some());
        if anchors > 1 {
            return Err(Failure::argument(
                "only one of index, after or before is allowed",
            ));
        }
        let position = self
            .index
            .map(|index| {
                usize::try_from(index).map(Position::new).map_err(|_| {
                    Failure::argument(format!("index must not be negative, got {index}"))
                })
            })
            .transpose()?;
        let read = |error: litchi::Error| Failure::read(&error);
        if let Some(parent) = &self.to {
            if self.after.is_some() || self.before.is_some() {
                return Err(Failure::new(
                    litchi::Code::UnsupportedCapability,
                    "a move to another parent cannot also name after or before",
                )
                .with_suggestion("pass to with an index, or after/before without to"));
            }
            return match position {
                Some(position) => Placement::inside_at(parent.as_str(), position).map_err(read),
                None => Placement::inside(parent.as_str()).map_err(read),
            };
        }
        if let Some(position) = position {
            return Ok(Placement::Position(position));
        }
        if let Some(path) = &self.after {
            return Placement::after(path.as_str()).map_err(read);
        }
        if let Some(path) = &self.before {
            return Placement::before(path.as_str()).map_err(read);
        }
        Ok(Placement::End)
    }
}

/// The new element of `add`: its type, properties and placement.
pub(crate) fn new_node<'a>(
    kind: Option<&'a str>,
    from: Option<&'a str>,
    props: &'a Props<'static>,
    place: &'a Where,
) -> Result<NewNode<'a>, Failure> {
    let placement = place.placement()?;
    match (kind, from) {
        (Some(kind), None) => NewNode::wire(kind),
        (None, Some(path)) => NewNode::copy_from(path),
        _ => return Err(Failure::argument("pass exactly one of type and from_")),
    }
    .with_props(props)
    .map(|node| node.at(placement))
    .map_err(|error| Failure::read(&error))
}

/// `add`'s new element as owned Python arguments.
pub(crate) struct AddArgs {
    pub(crate) parent: String,
    pub(crate) kind: Option<String>,
    pub(crate) from: Option<String>,
    pub(crate) props: Props<'static>,
    pub(crate) place: Where,
}

// ---------------------------------------------------------------------------
// Batches
// ---------------------------------------------------------------------------

/// Batch items as `File.batch` received them: a sequence of dicts, or
/// OfficeCLI JSON text (`str` or `bytes`) holding the array.
pub(crate) enum ItemsArg<'py> {
    Text(PyBackedStr),
    Bytes(PyBackedBytes),
    Items(Vec<Bound<'py, PyAny>>),
}

/// The three forms, tried in order; anything else is `invalid_argument`.
#[derive(FromPyObject)]
enum ItemsForm<'py> {
    Text(PyBackedStr),
    Bytes(PyBackedBytes),
    Items(Vec<Bound<'py, PyAny>>),
}

impl<'a, 'py> FromPyObject<'a, 'py> for ItemsArg<'py> {
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        match object.extract::<ItemsForm<'py>>() {
            Ok(ItemsForm::Text(text)) => Ok(Self::Text(text)),
            Ok(ItemsForm::Bytes(bytes)) => Ok(Self::Bytes(bytes)),
            Ok(ItemsForm::Items(items)) => Ok(Self::Items(items)),
            Err(_) => Err(Failure::argument(
                "batch items must be a list of dicts, or JSON text holding an array",
            )
            .into()),
        }
    }
}

/// Batch items ready to run: dicts already converted, or OfficeCLI JSON
/// text, decoded with the GIL released.
pub(crate) enum Items {
    Converted(Vec<BatchItem<'static>>),
    Json(Json),
}

/// JSON text kept as Python owns it, without a copy.
pub(crate) enum Json {
    Text(PyBackedStr),
    Bytes(PyBackedBytes),
}

impl Json {
    fn bytes(&self) -> &[u8] {
        match self {
            Self::Text(text) => text.as_bytes(),
            Self::Bytes(bytes) => bytes,
        }
    }
}

impl Items {
    /// The items of the argument; each dict is converted now, with the GIL
    /// held, and a malformed one is `corrupt_batch` naming its index.
    pub(crate) fn of(items: ItemsArg<'_>) -> Result<Self, Failure> {
        match items {
            ItemsArg::Text(text) => Ok(Self::Json(Json::Text(text))),
            ItemsArg::Bytes(bytes) => Ok(Self::Json(Json::Bytes(bytes))),
            ItemsArg::Items(items) => items
                .iter()
                .enumerate()
                .map(|(index, item)| item_of(item).map_err(|failure| failure.with_item(index)))
                .collect::<Result<Vec<_>, _>>()
                .map(Self::Converted),
        }
    }

    /// Run the batch on `file`; call with the GIL released.
    pub(crate) fn run(
        self,
        file: &litchi::File,
        mode: BatchMode,
    ) -> Result<litchi::BatchCommit, Failure> {
        let read = |error: litchi::Error| Failure::read(&error);
        match self {
            Self::Converted(items) => file.batch(items, mode).map_err(read),
            Self::Json(json) => {
                let items = litchi::batch::from_bytes(
                    json.bytes(),
                    &litchi::batch::SourceLimits::default(),
                )
                .map_err(read)?;
                file.batch(items, mode).map_err(read)
            },
        }
    }
}

/// One batch item from a dict, through `BatchItem`'s own wire rules.
pub(crate) fn item_of(value: &Bound<'_, PyAny>) -> Result<BatchItem<'static>, Failure> {
    if !value.is_instance_of::<PyDict>() {
        return Err(Failure::new(
            litchi::Code::CorruptBatch,
            "a batch item must be a dict",
        ));
    }
    serde::Deserialize::deserialize(pyde::Value(value))
        .map_err(|error: pyde::Error| Failure::new(litchi::Code::CorruptBatch, error.0))
}

// ---------------------------------------------------------------------------
// Commit
// ---------------------------------------------------------------------------

/// The result of a write verb that commits: the new File and what the
/// change did.
///
/// ``file`` is the new File; the File the change started from is
/// unchanged. ``changed`` says whether the document changed (False for a
/// change that wrote what was already there). ``operations`` counts the
/// successful operations. ``results`` lists one ``ItemResult`` per batch
/// item (None otherwise). ``value`` is the verb's own result: what
/// ``edit``'s callable returned, the summary of ``import_csv``, ``merge``
/// and ``refresh``, the ``AddedPart`` of ``add_part``, the ``RawSetResult``
/// of ``raw_set``, and None for ``batch``, ``apply`` and ``Edit.commit``;
/// ``Commit[T]`` types it. ``patch`` is the change's reversible Patch.
#[pyclass(frozen, generic, module = "litchi_py")]
pub struct Commit {
    file: Py<File>,
    patch: Option<Py<Patch>>,
    changed: bool,
    operations: usize,
    results: Option<Py<PyList>>,
    value: Py<PyAny>,
}

impl Commit {
    pub(crate) fn from_batch(py: Python<'_>, commit: litchi::BatchCommit) -> PyResult<Self> {
        let results = crate::results::item_results(py, commit.value())?;
        let diagnostics = *commit.diagnostics();
        let (file, patch, _) = commit.into_parts();
        Commit::new(
            py,
            file,
            Some(Patch::one(patch)),
            diagnostics.changed(),
            diagnostics.operations(),
            Some(results),
            None,
        )
    }

    /// A Commit; `patch` is None for the raw-layer verbs, which are not
    /// transaction steps.
    pub(crate) fn new(
        py: Python<'_>,
        file: litchi::File,
        patch: Option<Patch>,
        changed: bool,
        operations: usize,
        results: Option<Bound<'_, PyList>>,
        value: Option<Py<PyAny>>,
    ) -> PyResult<Self> {
        Ok(Self {
            file: Py::new(py, File::new(file))?,
            patch: patch.map(|patch| Py::new(py, patch)).transpose()?,
            changed,
            operations,
            results: results.map(Bound::unbind),
            value: value.unwrap_or_else(|| py.None()),
        })
    }
}

#[pymethods]
impl Commit {
    /// The new File; the File the change started from is unchanged.
    #[getter]
    fn file(&self, py: Python<'_>) -> Py<File> {
        self.file.clone_ref(py)
    }

    /// Whether the document changed.
    #[getter]
    fn changed(&self) -> bool {
        self.changed
    }

    /// How many operations succeeded.
    #[getter]
    fn operations(&self) -> usize {
        self.operations
    }

    /// One ``ItemResult`` per batch item, in input order; None for the
    /// other verbs.
    #[getter]
    fn results(&self, py: Python<'_>) -> Option<Py<PyList>> {
        self.results.as_ref().map(|results| results.clone_ref(py))
    }

    /// The verb's own result (see the class).
    #[getter]
    fn value(&self, py: Python<'_>) -> Py<PyAny> {
        self.value.clone_ref(py)
    }

    /// The change's reversible Patch; None for ``File.add_part`` and
    /// ``File.raw_set``, which are not transaction steps.
    #[getter]
    fn patch(&self, py: Python<'_>) -> Option<Py<Patch>> {
        self.patch.as_ref().map(|patch| patch.clone_ref(py))
    }

    fn __repr__(&self) -> String {
        format!(
            "<Commit: changed={}, operations={}>",
            if self.changed { "True" } else { "False" },
            self.operations
        )
    }
}

// ---------------------------------------------------------------------------
// Patch
// ---------------------------------------------------------------------------

/// The reversible record of one change: ``Commit.patch``.
///
/// ``apply(file)`` replays the change on the File it started from (or the
/// same File object again) and returns the changed File. ``inverse()`` is
/// the Patch that undoes it: applied to the changed File it gives the
/// original back. A same-format independently opened copy is accepted after
/// its published base passes the bounded content proof; changed content,
/// protected state and stale sources remain typed failures. A Patch lives
/// only in this process; it is not a file format.
///
/// Example:
///     >>> commit = doc.edit(lambda tx: tx.set("/body/p[1]", {"bold": True}))
///     >>> undone = commit.patch.inverse().apply(commit.file)
///     >>> assert undone.to_bytes() == doc.to_bytes()
#[pyclass(frozen, module = "litchi_py")]
pub struct Patch {
    /// The Rust patches, in application order. An ``Edit`` runs one Rust
    /// transaction per staged run, and each run's patch starts from the
    /// previous one's result.
    steps: Vec<litchi::transaction::Patch>,
}

impl Patch {
    /// The Patch of one Rust transaction.
    pub(crate) fn one(patch: litchi::transaction::Patch) -> Self {
        Self { steps: vec![patch] }
    }
}

#[pymethods]
impl Patch {
    /// Whether the change kept the document as it was.
    fn is_noop(&self) -> bool {
        self.steps.iter().all(litchi::transaction::Patch::is_noop)
    }

    /// The Patch that undoes this one.
    fn inverse(&self) -> Self {
        Self {
            steps: self
                .steps
                .iter()
                .rev()
                .map(litchi::transaction::Patch::inverse)
                .collect(),
        }
    }

    /// Replay the change on ``file``; return the changed File.
    ///
    /// The GIL is released while the patch applies.
    ///
    /// Args:
    ///     file: The original File, a clone, or a same-format equal-content
    ///         File reopened from the published base
    ///
    /// Returns:
    ///     The changed File; ``file`` is unchanged
    ///
    /// Raises:
    ///     LitchiError: A typed patch-conflict, protection or source failure
    fn apply(&self, py: Python<'_>, file: PyRef<'_, File>) -> PyResult<File> {
        let mut current = file.handle()?;
        let steps = &self.steps;
        let result = py.detach(|| {
            for step in steps {
                current = step
                    .apply(&current)
                    .map_err(|error| Failure::read(&error))?;
            }
            Ok::<_, Failure>(current)
        })?;
        Ok(File::new(result))
    }

    fn __repr__(&self) -> String {
        format!(
            "<Patch: noop={}>",
            if self.is_noop() { "True" } else { "False" }
        )
    }
}

// ---------------------------------------------------------------------------
// Edit
// ---------------------------------------------------------------------------

/// A staged operation of an [`Edit`].
enum Op {
    Set {
        target: String,
        props: Props<'static>,
    },
    Remove {
        target: String,
    },
    Move {
        path: String,
        place: Where,
    },
    Swap {
        first: String,
        second: String,
    },
}

/// Where an [`Edit`] is in its life.
///
/// ```text
/// Open       --run fails----------------> Failed
/// Open       --discard------------------> Discarded
/// Open       --commit: run succeeds-----> Committing
/// Committing --the Commit is built------> Committed
/// Committing --building it fails--------> Open
/// ```
///
/// Only `Open` accepts operations. `Failed`, `Discarded` and `Committed` are
/// final.
enum Phase {
    Open {
        /// Whether a Rust transaction ran yet: the first run happens even
        /// with nothing staged, so the file's admission (locked, signed) is
        /// checked as Rust's `File::edit` checks it.
        ran: bool,
    },
    Failed(Failure),
    Discarded,
    /// Run and closed to operations while its `Commit` is being built with
    /// the lock released. The patches stay in the state until then.
    Committing,
    Committed(Py<Commit>),
}

/// The state of an [`Edit`], behind its lock.
struct State {
    /// The snapshot every staged run so far produced.
    current: litchi::File,
    /// Operations staged since the last run.
    staged: Vec<Op>,
    /// The operation index of `staged[0]`.
    first: usize,
    /// Whether a run changed the document.
    changed: bool,
    /// Preserve the notice across intermediate reads and emit it only at commit.
    preview_warning: Option<&'static str>,
    /// The patch of every run so far, in order.
    patches: Vec<litchi::transaction::Patch>,
    phase: Phase,
}

impl State {
    /// Fails unless the transaction is open.
    fn check(&self) -> Result<(), Failure> {
        match &self.phase {
            Phase::Open { .. } => Ok(()),
            Phase::Failed(failure) => Err(failure.clone()),
            Phase::Discarded => Err(Failure::new(
                litchi::Code::InvalidArgument,
                "the edit was discarded",
            )
            .with_suggestion("start a new one with File.edit()")),
            Phase::Committing | Phase::Committed(_) => Err(Failure::new(
                litchi::Code::InvalidArgument,
                "the edit is already committed",
            )
            .with_suggestion("start a new one with File.edit()")),
        }
    }

    /// Stages `op`.
    fn stage(&mut self, op: Op) -> Result<(), Failure> {
        self.check()?;
        self.staged.push(op);
        Ok(())
    }

    /// Runs the staged operations, then `add` if given, in one Rust
    /// transaction on the current snapshot; returns `add`'s path. A failure
    /// poisons the transaction.
    fn run(&mut self, add: Option<&AddArgs>) -> Result<Option<String>, Failure> {
        self.check()?;
        if matches!(self.phase, Phase::Open { ran: true })
            && self.staged.is_empty()
            && add.is_none()
        {
            return Ok(None);
        }
        let staged = std::mem::take(&mut self.staged);
        let result = self.current.edit(|edit| {
            for op in &staged {
                match op {
                    Op::Set { target, props } => {
                        edit.set(target.as_str(), props)?;
                        self.preview_warning =
                            self.preview_warning.or_else(|| edit.preview_warning());
                    },
                    Op::Remove { target } => edit.remove(target.as_str())?,
                    Op::Move { path, place } => {
                        let placement = place.placement().map_err(Failure::into_error)?;
                        edit.move_to(path.as_str(), placement)?;
                    },
                    Op::Swap { first, second } => edit.swap(first.as_str(), second.as_str())?,
                }
            }
            match add {
                Some(add) => {
                    let node = new_node(
                        add.kind.as_deref(),
                        add.from.as_deref(),
                        &add.props,
                        &add.place,
                    )
                    .map_err(Failure::into_error)?;
                    let path = edit.add(add.parent.as_str(), node)?;
                    Ok(Some(path.to_string()))
                },
                None => Ok(None),
            }
        });
        let count = staged.len() + usize::from(add.is_some());
        match result {
            Ok(commit) => {
                self.phase = Phase::Open { ran: true };
                self.changed |= commit.diagnostics().changed();
                let (file, patch, value) = commit.into_parts();
                self.current = file;
                self.patches.push(patch);
                self.first += count;
                Ok(value)
            },
            Err(error) => {
                let failure = Failure::read(&error);
                let failure = match error.item() {
                    Some(index) => failure.with_item(self.first + index),
                    None => failure,
                };
                self.phase = Phase::Failed(failure.clone());
                Err(failure)
            },
        }
    }
}

/// A transaction: operations that apply together or not at all.
///
/// ``File.edit()`` returns one. Use it as a context manager, which commits
/// when the block ends normally and discards the operations when it raises,
/// or call ``commit()`` yourself. ``File.edit(fn)`` calls ``fn`` with one
/// and commits it.
///
/// ``set``, ``remove``, ``move`` and ``swap`` are staged and run together:
/// consecutive property sets share one native edit, as in Rust. ``add`` and
/// the reads (``get``, ``find``, ``query``) first run what is staged, so
/// ``add`` can return the new element's path and the reads see every
/// operation before them. An error of a staged operation is raised by the
/// call that runs it (``add``, a read or ``commit``); its ``item`` names the
/// operation (zero-based, in call order). The first failure ends the
/// transaction: every later call raises it again, and the File it started
/// from is unchanged, as it always is.
///
/// An Edit can be shared between threads; calls on it run one at a time.
///
/// Example:
///     >>> with doc.edit() as tx:
///     ...     path = tx.add("/body", "paragraph", {"text": "Hello"})
///     ...     tx.set(path, {"align": "center"})
///     >>> doc = tx.commit().file
#[pyclass(frozen, module = "litchi_py")]
pub struct Edit {
    state: Mutex<State>,
}

impl Edit {
    pub(crate) fn new(file: litchi::File) -> Self {
        Self {
            state: Mutex::new(State {
                current: file,
                staged: Vec::new(),
                first: 0,
                changed: false,
                preview_warning: None,
                patches: Vec::new(),
                phase: Phase::Open { ran: false },
            }),
        }
    }

    /// Runs `f` on the state with the GIL released, so a thread waiting for
    /// the lock never holds the GIL.
    fn with<T: Send>(
        &self,
        py: Python<'_>,
        f: impl FnOnce(&mut State) -> Result<T, Failure> + Send,
    ) -> Result<T, Failure> {
        py.detach(|| f(&mut self.state.lock().unwrap_or_else(PoisonError::into_inner)))
    }

    /// The current snapshot after running what is staged, for a read.
    fn snapshot(&self, py: Python<'_>) -> Result<litchi::File, Failure> {
        self.with(py, |state| {
            state.run(None)?;
            Ok(state.current.clone())
        })
    }

    /// Commits the transaction with `value` as the commit's value.
    pub(crate) fn commit_with(
        &self,
        py: Python<'_>,
        value: Option<Py<PyAny>>,
    ) -> PyResult<Py<Commit>> {
        if let Some(commit) = self.committed(py) {
            return Ok(commit);
        }
        let (file, patch, changed, operations, notice) = self.with(py, |state| {
            state.run(None)?;
            state.phase = Phase::Committing;
            // A clone shares the patches; the state keeps its own until the
            // Commit exists, so a failed build can reopen the transaction.
            let patch = Patch {
                steps: state.patches.clone(),
            };
            Ok((
                state.current.clone(),
                patch,
                state.changed,
                state.first,
                state.preview_warning,
            ))
        })?;
        let built = (|| {
            if let Some(message) = notice {
                warn(py, message)?;
            }
            Py::new(
                py,
                Commit::new(py, file, Some(patch), changed, operations, None, value)?,
            )
        })();
        // Holding the GIL while locking is safe: no thread holds the lock
        // while it waits for the GIL (`with` locks with the GIL released).
        let mut state = self.state.lock().unwrap_or_else(PoisonError::into_inner);
        match built {
            Ok(commit) => {
                state.patches = Vec::new();
                state.phase = Phase::Committed(commit.clone_ref(py));
                Ok(commit)
            },
            Err(error) => {
                // Nothing was committed: the run stands and commit can be
                // called again.
                state.phase = Phase::Open { ran: true };
                Err(error)
            },
        }
    }

    /// The commit of a committed transaction.
    fn committed(&self, py: Python<'_>) -> Option<Py<Commit>> {
        let state = self.state.lock().unwrap_or_else(PoisonError::into_inner);
        match &state.phase {
            Phase::Committed(commit) => Some(commit.clone_ref(py)),
            _ => None,
        }
    }

    /// Discards the transaction unless it is already committed or failed.
    pub(crate) fn discard(&self, py: Python<'_>) {
        let _ = self.with(py, |state| {
            if matches!(state.phase, Phase::Open { .. }) {
                state.staged.clear();
                state.phase = Phase::Discarded;
            }
            Ok(())
        });
    }
}

#[pymethods]
impl Edit {
    /// Stage setting ``props`` on the element(s) ``target`` names.
    ///
    /// Args:
    ///     target: An OfficeCLI path, or a selector scoped to a path
    ///     props: The properties, as a dict ({"font.bold": True}) or a
    ///         list of "key=value" strings; None clears where allowed
    ///
    /// Raises:
    ///     PropertyError: (a ValueError) If props is not a dict or list
    ///     LitchiError: If the transaction already failed, was committed or
    ///         was discarded
    fn set(&self, py: Python<'_>, target: TargetArg, props: PropsArg) -> PyResult<()> {
        let target = target.into_string();
        let props = props.0;
        Ok(self.with(py, move |state| state.stage(Op::Set { target, props }))?)
    }

    /// Run what is staged, then add an element; return its path.
    ///
    /// Args:
    ///     parent: The path of the new element's parent
    ///     type: The element type: "paragraph", "run", "sheet", "slide", ...
    ///     props: The new element's properties
    ///     from_: Copy a PPTX slide or drawing at this path. Omit type.
    ///     index: Insert at this zero-based position among the children
    ///     after: Insert right after the element at this path
    ///     before: Insert right before the element at this path
    ///
    /// Returns:
    ///     The new element's canonical path
    #[pyo3(signature = (parent, r#type = None, props = None, *, from_ = None, index = None, after = None, before = None))]
    fn add(
        &self,
        py: Python<'_>,
        parent: PathArg,
        r#type: Option<Kind>,
        props: Option<PropsArg>,
        from_: Option<PathArg>,
        #[pyo3(from_py_with = ints::index)] index: Option<i64>,
        after: Option<PathArg>,
        before: Option<PathArg>,
    ) -> PyResult<Path> {
        let add = AddArgs {
            parent: parent.into_string(),
            kind: r#type.map(|kind| kind.as_str().to_owned()),
            from: from_.map(PathArg::into_string),
            props: PropsArg::or_empty(props),
            place: Where {
                to: None,
                index,
                after: after.map(PathArg::into_string),
                before: before.map(PathArg::into_string),
            },
        };
        new_node(
            add.kind.as_deref(),
            add.from.as_deref(),
            &add.props,
            &add.place,
        )?;
        let path = self.with(py, move |state| state.run(Some(&add)))?;
        let path =
            path.ok_or_else(|| Failure::new(litchi::Code::InternalError, "add returned no path"))?;
        Ok(Path::from_text(&path)?)
    }

    /// ``add`` for a kind known only at run time, as ``File.add_dynamic``.
    #[pyo3(signature = (parent, r#type, props = None, *, index = None, after = None, before = None))]
    fn add_dynamic(
        &self,
        py: Python<'_>,
        parent: PathArg,
        r#type: Kind,
        props: Option<PropsArg>,
        #[pyo3(from_py_with = ints::index)] index: Option<i64>,
        after: Option<PathArg>,
        before: Option<PathArg>,
    ) -> PyResult<Path> {
        self.add(py, parent, Some(r#type), props, None, index, after, before)
    }

    /// Stage removing the element(s) ``target`` names.
    fn remove(&self, py: Python<'_>, target: TargetArg) -> PyResult<()> {
        let target = target.into_string();
        Ok(self.with(py, move |state| state.stage(Op::Remove { target }))?)
    }

    /// Stage moving the element at ``path``.
    ///
    /// Args:
    ///     path: The element to move
    ///     to: The new parent; None keeps the parent
    ///     index: The zero-based position to move to
    ///     after: Move right after the element at this path
    ///     before: Move right before the element at this path
    #[pyo3(name = "move", signature = (path, to = None, *, index = None, after = None, before = None))]
    fn move_(
        &self,
        py: Python<'_>,
        path: PathArg,
        to: Option<PathArg>,
        #[pyo3(from_py_with = ints::index)] index: Option<i64>,
        after: Option<PathArg>,
        before: Option<PathArg>,
    ) -> PyResult<()> {
        let path = path.into_string();
        let place = Where {
            to: to.map(PathArg::into_string),
            index,
            after: after.map(PathArg::into_string),
            before: before.map(PathArg::into_string),
        };
        // Refuse a malformed placement now, not when the run executes it.
        place.placement()?;
        Ok(self.with(py, move |state| state.stage(Op::Move { path, place }))?)
    }

    /// Stage swapping the elements at ``path`` and ``path2``.
    fn swap(&self, py: Python<'_>, path: PathArg, path2: PathArg) -> PyResult<()> {
        let (first, second) = (path.into_string(), path2.into_string());
        Ok(self.with(py, move |state| state.stage(Op::Swap { first, second }))?)
    }

    /// The node view at ``path`` in the transaction's current state, as
    /// ``File.get``.
    #[pyo3(signature = (path, depth = 1, *, max_nodes = 100_000, dense = None))]
    fn get<'py>(
        &self,
        py: Python<'py>,
        path: PathArg,
        #[pyo3(from_py_with = ints::depth)] depth: i64,
        #[pyo3(from_py_with = ints::max_nodes)] max_nodes: i64,
        #[pyo3(from_py_with = ints::dense)] dense: Option<i64>,
    ) -> PyResult<Bound<'py, PyDict>> {
        let options = view_options(depth, max_nodes, dense)?;
        let file = self.snapshot(py)?;
        nodes::get(py, &file, path.as_str(), options)
    }

    /// As ``get``, or None when nothing is there.
    #[pyo3(signature = (path, depth = 1, *, max_nodes = 100_000, dense = None))]
    fn find<'py>(
        &self,
        py: Python<'py>,
        path: PathArg,
        #[pyo3(from_py_with = ints::depth)] depth: i64,
        #[pyo3(from_py_with = ints::max_nodes)] max_nodes: i64,
        #[pyo3(from_py_with = ints::dense)] dense: Option<i64>,
    ) -> PyResult<Option<Bound<'py, PyDict>>> {
        let options = view_options(depth, max_nodes, dense)?;
        let file = self.snapshot(py)?;
        nodes::find(py, &file, path.as_str(), options)
    }

    /// The node views ``selector`` matches in the transaction's current
    /// state, as ``File.query``.
    #[pyo3(signature = (selector, limit = None, depth = 0, *, max_nodes = 100_000, dense = None))]
    fn query<'py>(
        &self,
        py: Python<'py>,
        selector: SelectorArg,
        #[pyo3(from_py_with = ints::limit)] limit: Option<i64>,
        #[pyo3(from_py_with = ints::depth)] depth: i64,
        #[pyo3(from_py_with = ints::max_nodes)] max_nodes: i64,
        #[pyo3(from_py_with = ints::dense)] dense: Option<i64>,
    ) -> PyResult<Bound<'py, PyList>> {
        let options = view_options(depth, max_nodes, dense)?;
        let limit = crate::file::limit_of(limit)?;
        let file = self.snapshot(py)?;
        nodes::query(py, &file, selector.as_str(), limit, options)
    }

    /// Run what is staged and finish the transaction.
    ///
    /// Returns:
    ///     A Commit whose ``file`` holds every operation; calling commit
    ///     again returns the same Commit
    ///
    /// Raises:
    ///     LitchiError: The first failed operation's error, with its
    ///         ``item``; the transaction is then over
    fn commit(&self, py: Python<'_>) -> PyResult<Py<Commit>> {
        self.commit_with(py, None)
    }

    fn __enter__(slf: Bound<'_, Self>) -> PyResult<Bound<'_, Self>> {
        let py = slf.py();
        slf.get().with(py, |state| state.check())?;
        Ok(slf)
    }

    fn __exit__(
        &self,
        py: Python<'_>,
        exc_type: Option<Bound<'_, PyAny>>,
        exc_value: Option<Bound<'_, PyAny>>,
        traceback: Option<Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        // Returns None: the exception, if any, propagates.
        let _ = (exc_value, traceback);
        if exc_type.is_some() {
            self.discard(py);
        } else {
            self.commit_with(py, None)?;
        }
        Ok(())
    }

    fn __repr__(&self) -> Cow<'static, str> {
        let state = self.state.lock().unwrap_or_else(PoisonError::into_inner);
        match state.phase {
            Phase::Open { .. } => format!("<Edit: {} staged>", state.staged.len()).into(),
            Phase::Failed(_) => "<Edit: failed>".into(),
            Phase::Discarded => "<Edit: discarded>".into(),
            Phase::Committing | Phase::Committed(_) => "<Edit: committed>".into(),
        }
    }
}
