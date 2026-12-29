//! Thread-safe opaque handle registry for stateful Rust structs across Excel cells.
//!
//! When a UDF returns a rich struct (e.g. `Mack`, `OdpFit`, `ExhibitBundle`) in
//! `handle` mode, it inserts an `Arc<T>` here and returns a compact string token
//! such as `"rk#1"`. Downstream getter formulas (`=RK.MACK.TOTAL_SE(A1)`) look
//! up the handle in O(1) without recomputing the kernel.
//!
//! All handles are cleared automatically on `xlAutoClose`.

use core::any::Any;
use std::collections::HashMap;
use std::sync::{Arc, LazyLock, RwLock, RwLockWriteGuard};

use crate::error::AbiError;

type AnyArc = Arc<dyn Any + Send + Sync>;

#[derive(Default)]
struct HandleRegistry {
    last_id: u64,
    entries: HashMap<String, AnyArc>,
}

static REGISTRY: LazyLock<RwLock<HandleRegistry>> = LazyLock::new(RwLock::default);

fn write_registry() -> RwLockWriteGuard<'static, HandleRegistry> {
    REGISTRY
        .write()
        .unwrap_or_else(std::sync::PoisonError::into_inner)
}

/// Insert a Rust value into the global handle store and return its Excel token (`"<prefix>#<id>"`).
pub fn insert<T: Send + Sync + 'static>(prefix: &str, value: T) -> String {
    let mut reg = write_registry();
    reg.last_id += 1;
    let key = format!("{prefix}#{}", reg.last_id);
    reg.entries.insert(key.clone(), Arc::new(value));
    key
}

/// Look up a handle and downcast to `Arc<T>`.
pub fn get<T: Send + Sync + 'static>(
    handle: &str,
    expected_type: &'static str,
) -> Result<Arc<T>, AbiError> {
    let cloned = REGISTRY
        .read()
        .unwrap_or_else(std::sync::PoisonError::into_inner)
        .entries
        .get(handle)
        .cloned()
        .ok_or_else(|| AbiError::UnknownHandle {
            handle: handle.to_owned(),
        })?;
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
    let removed = write_registry().entries.remove(handle);
    removed.is_some()
}

/// Clear all handles and reset the counter to `1` (called on `xlAutoClose`).
pub fn clear() {
    // Drop user objects after releasing the lock. Their destructors may use the registry.
    let old = std::mem::take(&mut *write_registry());
    drop(old);
}

/// Return the number of currently stored object handles.
#[must_use]
pub fn len() -> usize {
    REGISTRY
        .read()
        .unwrap_or_else(std::sync::PoisonError::into_inner)
        .entries
        .len()
}

/// Return `true` when no handles are stored.
#[must_use]
pub fn is_empty() -> bool {
    len() == 0
}
