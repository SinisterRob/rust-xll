//! Optional wrapper cache. Cargo, PE verification and manifest collection still run.

use std::fs;
use std::io::Write;
use std::path::{Component, Path, PathBuf};

use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use xll_codegen::GeneratedCrate;

const STAMP: &str = ".rust-xll-cache.json";

#[derive(Serialize, Deserialize)]
pub struct Wrapper {
    pub generated: GeneratedCrate,
    pub functions: usize,
    pub structs: usize,
}

#[derive(Default)]
pub struct Sources {
    paths: Vec<PathBuf>,
    hash: Sha256,
    bytes: usize,
}

impl Sources {
    pub fn observe(&mut self, path: &Path, text: Option<&str>) {
        self.paths.push(path.to_owned());
        // Distinguish absent module candidates from empty files and preserve boundaries.
        self.hash
            .update(text.map_or(u64::MAX, |s| s.len() as u64).to_le_bytes());
        if let Some(src) = text {
            self.bytes += src.len();
            self.hash.update(src);
        }
    }

    fn digest(&self, key: &impl Serialize, wrapper: &Wrapper) -> Option<String> {
        let mut hash = self.hash.clone();
        hash.update(serde_json::to_vec(&(key, &self.paths, wrapper)).ok()?);
        // A local rebuild can change code generation without a version bump.
        hash.update(fs::read(std::env::current_exe().ok()?).ok()?);
        Some(format!("{:x}", hash.finalize()))
    }

    pub fn load(dir: &Path, root: &Path, key: &impl Serialize) -> Option<Wrapper> {
        let data = fs::read(dir.join(STAMP)).ok()?;
        let (paths, wrapper, digest): (Vec<PathBuf>, Wrapper, String) =
            serde_json::from_slice(&data).ok()?;
        let mut sources = Self::default();
        for path in &paths {
            if !local_source(path) {
                return None;
            }
            let file = root.join(path);
            let text = file
                .is_file()
                .then(|| fs::read_to_string(file))
                .transpose()
                .ok()?;
            sources.observe(path, text.as_deref());
        }
        (sources.digest(key, &wrapper)? == digest).then_some(wrapper)
    }

    pub fn save(self, dir: &Path, key: &impl Serialize, wrapper: &Wrapper) -> Option<()> {
        // On small crates hashing the CLI costs more than parsing the source.
        if self.bytes < 128 * 1024 || !self.paths.iter().all(|p| local_source(p)) {
            return None;
        }
        let digest = self.digest(key, wrapper)?;
        let data = serde_json::to_vec(&(self.paths, wrapper, digest)).ok()?;
        let path = dir.join(STAMP);
        let _ = fs::remove_file(&path);
        fs::File::create_new(path).ok()?.write_all(&data).ok()
    }
}

fn local_source(path: &Path) -> bool {
    path.starts_with("src")
        && path.extension().is_some_and(|ext| ext == "rs")
        && path.components().all(|c| matches!(c, Component::Normal(_)))
}
