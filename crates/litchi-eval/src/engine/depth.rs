//! The stack one evaluation uses.
//!
//! Evaluation recurses once per nested call and once per formula cell on a
//! chain. The caller's thread may have a small stack of unknown size, so
//! evaluation uses only a part of it. A pass that needs more runs again on a
//! thread whose stack follows the longest chain the caller allows.

use litchi_core::sheet::{Error, LimitKind, Result};
use std::cell::Cell;

/// What an evaluation uses of the calling thread's stack, enough for about
/// 80 active calls in an optimized build.
const CALLER: usize = 128 << 10;
/// The part of the evaluation thread's stack left for the work between two
/// checks, such as loading a worksheet the formula refers to.
const RESERVE: usize = 1 << 20;
/// Stack for each cell of the longest chain the caller allows. A call takes
/// one to two KiB in an optimized build, and Excel nests 64 calls.
const PER_CELL: usize = 1 << 20;
const SMALLEST: usize = 64 << 20;
#[cfg(target_pointer_width = "64")]
const LARGEST: usize = 1 << 30;
#[cfg(not(target_pointer_width = "64"))]
const LARGEST: usize = 128 << 20;

thread_local! {
    /// The lowest address the running evaluation may use, or 0 without one.
    /// The stacks of the supported platforms grow down.
    static LOWEST: Cell<usize> = const { Cell::new(0) };
    static EXHAUSTED: Cell<bool> = const { Cell::new(false) };
}

/// Ends an evaluation, also when it panics.
struct End;

impl Drop for End {
    fn drop(&mut self) {
        LOWEST.set(0);
    }
}

#[inline]
fn address() -> usize {
    let local = 0_u8;
    std::ptr::from_ref(std::hint::black_box(&local)).addr()
}

fn within(available: usize, pass: &dyn Fn()) {
    LOWEST.set(address().saturating_sub(available).max(1));
    let _end = End;
    pass();
}

/// Whether this thread is evaluating within [`run`].
#[inline]
pub(crate) fn is_running() -> bool {
    LOWEST.get() != 0
}

/// Run one evaluation pass, and run it again on a thread with a larger stack
/// when it needs more than its share of this one. `cells` is the longest
/// chain of formula cells the caller allows.
pub(crate) fn run(cells: usize, pass: &(dyn Fn() + Sync)) {
    // A workbook can evaluate another workbook while it supplies a cell. The
    // enclosing evaluation then repeats the pass.
    if is_running() {
        return pass();
    }
    EXHAUSTED.set(false);
    within(CALLER, pass);
    if !EXHAUSTED.replace(false) {
        return;
    }
    let size = cells.saturating_mul(PER_CELL).clamp(SMALLEST, LARGEST);
    std::thread::scope(|scope| {
        let thread = std::thread::Builder::new()
            .stack_size(size)
            .spawn_scoped(scope, || within(size - RESERVE, pass));
        match thread {
            Ok(thread) => {
                if let Err(panic) = thread.join() {
                    std::panic::resume_unwind(panic);
                }
            },
            // Without a thread, the last attempt has the same share as the
            // first one.
            Err(_) => within(CALLER, pass),
        }
    });
}

/// Refuse to go deeper than the stack allows. `cells` is the number of
/// formula cells on the current chain.
#[inline]
pub(super) fn check(cells: impl FnOnce() -> usize) -> Result<()> {
    if address() >= LOWEST.get() {
        return Ok(());
    }
    EXHAUSTED.set(true);
    let observed = cells().max(1);
    Err(Error::Limit {
        kind: LimitKind::Depth,
        observed,
        maximum: observed - 1,
    })
}

#[cfg(test)]
mod tests;
