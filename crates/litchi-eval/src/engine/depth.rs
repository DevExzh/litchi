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

#[derive(Clone, Copy)]
struct Stack {
    /// The address of a local variable of the outermost frame.
    base: usize,
    available: usize,
}

thread_local! {
    static ACTIVE: Cell<Option<Stack>> = const { Cell::new(None) };
    static EXHAUSTED: Cell<bool> = const { Cell::new(false) };
}

/// Restores the enclosing evaluation when this one ends or panics.
struct Restore(Option<Stack>);

impl Drop for Restore {
    fn drop(&mut self) {
        ACTIVE.set(self.0);
    }
}

fn address() -> usize {
    let local = 0_u8;
    std::ptr::from_ref(std::hint::black_box(&local)).addr()
}

fn within<T>(available: usize, pass: impl FnOnce() -> T) -> T {
    let _restore = Restore(ACTIVE.replace(Some(Stack {
        base: address(),
        available,
    })));
    pass()
}

/// Run one evaluation pass, and run it again on a thread with a larger stack
/// when it needs more than its share of this one. `cells` is the longest
/// chain of formula cells the caller allows.
pub(crate) fn run<T: Send>(cells: usize, pass: impl Fn() -> T + Sync) -> T {
    // A workbook can evaluate another workbook while it supplies a cell. The
    // enclosing evaluation then repeats the pass.
    if ACTIVE.get().is_some() {
        return pass();
    }
    EXHAUSTED.set(false);
    let result = within(CALLER, &pass);
    if !EXHAUSTED.replace(false) {
        return result;
    }
    let size = cells.saturating_mul(PER_CELL).clamp(SMALLEST, LARGEST);
    std::thread::scope(|scope| {
        let thread = std::thread::Builder::new()
            .stack_size(size)
            .spawn_scoped(scope, || within(size - RESERVE, &pass));
        match thread.map(std::thread::ScopedJoinHandle::join) {
            Ok(Ok(result)) => result,
            Ok(Err(panic)) => std::panic::resume_unwind(panic),
            // No thread: report the limit the first pass met.
            Err(_) => result,
        }
    })
}

/// Refuse to go deeper than the stack allows. `cells` is the number of
/// formula cells on the current chain.
#[inline]
pub(super) fn check(cells: impl FnOnce() -> usize) -> Result<()> {
    match ACTIVE.get() {
        Some(stack) if stack.base.abs_diff(address()) > stack.available => {
            EXHAUSTED.set(true);
            let observed = cells().max(1);
            Err(Error::Limit {
                kind: LimitKind::Depth,
                observed,
                maximum: observed - 1,
            })
        },
        _ => Ok(()),
    }
}

#[cfg(test)]
mod tests;
