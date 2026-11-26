//! Thread-safe opaque handle registry for stateful Rust structs across Excel cells.
//!
//! When a UDF returns a rich struct (e.g. `Mack`, `OdpFit`, `ExhibitBundle`) in
//! `handle` mode, it inserts an `Arc<T>` here and returns a compact string token
//! such as `"rk#1"`. Downstream getter formulas (`=RK.MACK.TOTAL_SE(A1)`) look
//! up the handle in O(1) without recomputing the kernel.
//!
//! All handles are cleared automatically on `xlAutoClose`.

use core::any::Any;
use core::sync::atomic::{AtomicU64, Ordering};
use std::collections::HashMap;
use std::sync::{Arc, OnceLock, RwLock};

use crate::error::AbiError;

type AnyArc = Arc<dyn Any + Send + Sync>;

struct HandleRegistry {
    next_id: AtomicU64,
    entries: RwLock<HashMap<String, AnyArc>>,
}

impl HandleRegistry {
    fn new() -> Self {
        Self {
            next_id: AtomicU64::new(1),
            entries: RwLock::new(HashMap::new()),
        }
    }
}

fn registry() -> &'static HandleRegistry {
    static REGISTRY: OnceLock<HandleRegistry> = OnceLock::new();
    REGISTRY.get_or_init(HandleRegistry::new)
}

/// Insert a Rust value into the global handle store and return its Excel token (`"<prefix>#<id>"`).
pub fn insert<T: Send + Sync + 'static>(prefix: &str, value: T) -> String {
    let reg = registry();
    let id = reg.next_id.fetch_add(1, Ordering::SeqCst);
    let key = format!("{prefix}#{id}");
    let arc: AnyArc = Arc::new(value);
    let mut guard = reg
        .entries
        .write()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    guard.insert(key.clone(), arc);
    key
}

/// Look up a handle and downcast to `Arc<T>`.
pub fn get<T: Send + Sync + 'static>(
    handle: &str,
    expected_type: &'static str,
) -> Result<Arc<T>, AbiError> {
    let reg = registry();
    let guard = reg
        .entries
        .read()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    let entry = guard.get(handle).ok_or_else(|| AbiError::UnknownHandle {
        handle: handle.to_string(),
    })?;
    let cloned = Arc::clone(entry);
    drop(guard);
    cloned
        .downcast::<T>()
        .map_err(|_| AbiError::HandleTypeMismatch {
            handle: handle.to_string(),
            expected: expected_type,
        })
}

/// Remove a single handle from the store. Returns `true` if the key existed.
#[must_use]
pub fn remove(handle: &str) -> bool {
    let reg = registry();
    let mut guard = reg
        .entries
        .write()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    guard.remove(handle).is_some()
}

/// Clear all handles and reset the counter to `1` (called on `xlAutoClose`).
pub fn clear() {
    let reg = registry();
    let mut guard = reg
        .entries
        .write()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    guard.clear();
    reg.next_id.store(1, Ordering::SeqCst);
}

/// Return the number of currently stored object handles.
#[must_use]
pub fn len() -> usize {
    let reg = registry();
    let guard = reg
        .entries
        .read()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    guard.len()
}

/// Return `true` when no handles are stored.
#[must_use]
pub fn is_empty() -> bool {
    len() == 0
}
