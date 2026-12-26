//! What a dump of many list paragraphs holds in memory.
#![cfg(feature = "docx")]

use std::alloc::{GlobalAlloc, Layout, System};
use std::sync::atomic::{AtomicUsize, Ordering};

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, batch};

/// Counts the bytes in use and the most that were in use at once.
struct Counter;

static USED: AtomicUsize = AtomicUsize::new(0);
static MOST: AtomicUsize = AtomicUsize::new(0);

fn taken(size: usize) {
    let used = USED.fetch_add(size, Ordering::Relaxed) + size;
    MOST.fetch_max(used, Ordering::Relaxed);
}

// SAFETY: every request goes to the system allocator unchanged.
unsafe impl GlobalAlloc for Counter {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        taken(layout.size());
        // SAFETY: the caller keeps the contract of `alloc`.
        unsafe { System.alloc(layout) }
    }

    unsafe fn dealloc(&self, pointer: *mut u8, layout: Layout) {
        USED.fetch_sub(layout.size(), Ordering::Relaxed);
        // SAFETY: the caller keeps the contract of `dealloc`.
        unsafe { System.dealloc(pointer, layout) }
    }
}

#[global_allocator]
static ALLOCATOR: Counter = Counter;

const PARAGRAPHS: usize = 3000;

/// A document whose paragraphs each have two properties more than a text.
/// A new document defines list 1.
fn document(first: &str, second: &str) -> File {
    let paragraph = format!(
        r#"{{"command":"add","parent":"/body","type":"p","props":{{"text":"a","{first}":"1","{second}":"1"}}}}"#
    );
    let items = vec![paragraph; PARAGRAPHS];
    let items = format!("[{}]", items.join(","));
    let items = batch::from_bytes(items.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let blank = litchi_ops::create(FileFormat::Docx).unwrap();
    let outcome = blank.batch(&items, BatchMode::Atomic).unwrap();
    litchi_ops::open_bytes(outcome.file().to_bytes().unwrap()).unwrap()
}

/// The most that a dump uses beyond what is in use before it.
fn most(file: &File) -> usize {
    drop(file.dump().unwrap());
    let before = USED.load(Ordering::Relaxed);
    MOST.store(before, Ordering::Relaxed);
    let dump = file.dump().unwrap();
    assert!(dump.items().len() > PARAGRAPHS);
    MOST.load(Ordering::Relaxed) - before
}

/// The definitions come before the paragraphs, which are in the item list
/// already. They must not need a second list.
#[test]
fn the_lists_of_a_dump_take_no_second_item_list() {
    let other = document("spaceBefore", "spaceAfter");
    let lists = document("numId", "numLevel");
    let (other, lists) = (most(&other), most(&lists));
    let list = PARAGRAPHS * size_of::<batch::BatchItem<'static>>();
    assert!(
        lists < other + list / 2,
        "{lists} bytes with lists, {other} without, {list} for the items"
    );
}
