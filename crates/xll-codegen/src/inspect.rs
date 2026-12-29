//! `syn`-based Rust crate AST inspector for public functions, structs, and doc comments.
//!
//! Walks a target crate starting from `src/lib.rs`, following `mod` declarations
//! deterministically to collect public functions, associated functions, public
//! named-field structs, and cleaned doc-comment summaries for Excel's Function Wizard.

use std::collections::BTreeMap;
use std::fs;
use std::path::Path;

use syn::{Attribute, Expr, FnArg, Item, Lit, Meta, Pat, ReturnType, Type, Visibility};

use crate::error::CodegenError;

/// Extracted parameter metadata from a Rust function signature.
#[derive(Debug, Clone)]
pub struct FnParam {
    /// Parameter identifier.
    pub name: String,
    /// Parsed `syn` type AST.
    pub ty: Type,
}

/// Extracted public Rust function metadata.
#[derive(Debug, Clone)]
pub struct InspectedFn {
    /// Crate-relative Rust path (e.g. `"ldf::volume_weighted"` or `"add"`).
    pub rust_path: String,
    /// Enclosing module path (e.g. `"ldf"` or `""` for crate root).
    pub module_path: String,
    /// Extracted parameters.
    pub params: Vec<FnParam>,
    /// Return type (`None` means `()`).
    pub return_type: Option<Type>,
    /// Concise single-line summary extracted from `///` doc attributes.
    pub doc_summary: String,
    /// Full doc text for optional parameter help extraction.
    pub doc_full: String,
}

/// Extracted public field on a named-field struct.
#[derive(Debug, Clone)]
pub struct InspectedField {
    /// Field identifier.
    pub name: String,
    /// Parsed `syn` type AST.
    pub ty: Type,
    /// Concise doc summary for the field.
    pub doc_summary: String,
}

/// Extracted public struct definition.
#[derive(Debug, Clone)]
pub struct InspectedStruct {
    /// Crate-relative Rust path (e.g. `"mack::Mack"`).
    pub rust_path: String,
    /// Short struct identifier (e.g. `"Mack"`).
    pub ident: String,
    /// Public named fields in declaration order.
    pub fields: Vec<InspectedField>,
}

/// Complete AST index of a target Rust library crate.
#[derive(Debug, Clone, Default)]
pub struct CrateIndex {
    /// Public functions keyed by crate-relative `rust_path`.
    pub functions: BTreeMap<String, InspectedFn>,
    /// Public structs keyed by crate-relative `rust_path`.
    pub structs: BTreeMap<String, InspectedStruct>,
    /// Short struct name -> list of matching crate-relative struct paths.
    pub structs_by_ident: BTreeMap<String, Vec<String>>,
    /// Public type aliases (`pub type Alias = Target;`) keyed by crate-relative path and short ident.
    pub type_aliases: BTreeMap<String, String>,
}

impl CrateIndex {
    /// Inspect a Rust library crate rooted at `crate_root` (expects `src/lib.rs`).
    pub fn inspect_crate(crate_root: &Path) -> Result<Self, CodegenError> {
        Self::inspect_with_sources(crate_root, |_, _| {})
    }

    /// Inspect the crate, reporting the exact text parsed for each file and
    /// absent module candidates that could change resolution if created.
    pub fn inspect_with_sources(
        crate_root: &Path,
        mut observe: impl FnMut(&Path, Option<&str>),
    ) -> Result<Self, CodegenError> {
        let lib_rs = crate_root.join("src/lib.rs");
        let mut index = Self::default();
        index.visit_file(&lib_rs, "", true, &mut observe)?;
        Ok(index)
    }

    /// Resolve a struct by exact path, type alias, or short identifier (preferring the same module).
    #[must_use]
    pub fn resolve_struct(&self, name: &str, module_hint: &str) -> Option<&InspectedStruct> {
        self.resolve_struct_depth(name, module_hint, 0)
    }

    fn resolve_struct_depth(
        &self,
        name: &str,
        module_hint: &str,
        depth: usize,
    ) -> Option<&InspectedStruct> {
        if depth > 4 {
            return None;
        }
        if let Some(exact) = self.structs.get(name) {
            return Some(exact);
        }
        if !module_hint.is_empty() {
            let scoped = format!("{module_hint}::{name}");
            if let Some(in_mod) = self.structs.get(&scoped) {
                return Some(in_mod);
            }
            if let Some(target) = self.type_aliases.get(&scoped) {
                return self.resolve_struct_depth(target, module_hint, depth + 1);
            }
        }
        if let Some(target) = self.type_aliases.get(name) {
            return self.resolve_struct_depth(target, module_hint, depth + 1);
        }
        let short = name.rsplit("::").next().unwrap_or(name);
        if let Some(candidates) = self.structs_by_ident.get(short) {
            if candidates.len() == 1 {
                return self.structs.get(&candidates[0]);
            }
            if !module_hint.is_empty() {
                let prefix = format!("{module_hint}::");
                if let Some(matched) = candidates.iter().find(|p| p.starts_with(&prefix)) {
                    return self.structs.get(matched);
                }
            }
        }
        None
    }

    fn visit_file(
        &mut self,
        file_path: &Path,
        module_path: &str,
        is_mod_root: bool,
        observe: &mut dyn FnMut(&Path, Option<&str>),
    ) -> Result<(), CodegenError> {
        let src = fs::read_to_string(file_path).map_err(|source| CodegenError::Io {
            path: file_path.to_path_buf(),
            source,
        })?;
        observe(file_path, Some(&src));
        let parsed = syn::parse_file(&src).map_err(|err| CodegenError::SynParse {
            path: file_path.to_path_buf(),
            message: err.to_string(),
        })?;
        let parent_dir = file_path.parent().unwrap_or_else(|| Path::new("."));
        let mod_stem = file_path
            .file_stem()
            .and_then(|s| s.to_str())
            .unwrap_or_default();
        let module_dir = if is_mod_root {
            parent_dir.to_owned()
        } else {
            parent_dir.join(mod_stem)
        };
        self.visit_items(&parsed.items, parent_dir, &module_dir, module_path, observe)
    }

    fn visit_items(
        &mut self,
        items: &[Item],
        parent_dir: &Path,
        module_dir: &Path,
        module_path: &str,
        observe: &mut dyn FnMut(&Path, Option<&str>),
    ) -> Result<(), CodegenError> {
        for item in items {
            match item {
                Item::Fn(f) if is_public(&f.vis) => {
                    self.record_function(module_path, None, &f.sig, &f.attrs);
                }
                Item::Impl(block) if block.trait_.is_none() => {
                    let Type::Path(ty) = &*block.self_ty else {
                        continue;
                    };
                    let Some(owner) = ty.path.segments.last() else {
                        continue;
                    };
                    for item in &block.items {
                        if let syn::ImplItem::Fn(method) = item {
                            if is_public(&method.vis) && method.sig.receiver().is_none() {
                                self.record_function(
                                    module_path,
                                    Some(&owner.ident),
                                    &method.sig,
                                    &method.attrs,
                                );
                            }
                        }
                    }
                }
                Item::Struct(item_struct) if is_public(&item_struct.vis) => {
                    if let syn::Fields::Named(named) = &item_struct.fields {
                        let ident = item_struct.ident.to_string();
                        let rust_path = join_path(module_path, &ident);
                        let mut fields = Vec::new();
                        for field in &named.named {
                            if !is_public(&field.vis) {
                                continue;
                            }
                            if let Some(field_ident) = &field.ident {
                                let (doc_summary, _) = extract_docs(&field.attrs);
                                fields.push(InspectedField {
                                    name: field_ident.to_string(),
                                    ty: field.ty.clone(),
                                    doc_summary,
                                });
                            }
                        }
                        self.structs_by_ident
                            .entry(ident.clone())
                            .or_default()
                            .push(rust_path.clone());
                        self.structs.insert(
                            rust_path.clone(),
                            InspectedStruct {
                                rust_path,
                                ident,
                                fields,
                            },
                        );
                    }
                }
                Item::Type(item_type) if is_public(&item_type.vis) => {
                    if matches!(&*item_type.ty, Type::Path(_)) {
                        let target = crate::types::render_type(&item_type.ty);
                        let alias_ident = item_type.ident.to_string();
                        let scoped = join_path(module_path, &alias_ident);
                        self.type_aliases.insert(scoped, target.clone());
                        self.type_aliases.entry(alias_ident).or_insert(target);
                    }
                }
                Item::Mod(item_mod) => {
                    if is_cfg_test(&item_mod.attrs) {
                        continue;
                    }
                    let sub_name = item_mod.ident.to_string();
                    let sub_path = join_path(module_path, &sub_name);
                    let child_dir = module_dir.join(&sub_name);
                    if let Some((_, inline_items)) = &item_mod.content {
                        self.visit_items(inline_items, &child_dir, &child_dir, &sub_path, observe)?;
                    } else {
                        let explicit = string_attrs(&item_mod.attrs, "path").next();
                        let file = if let Some(path) = &explicit {
                            parent_dir.join(path)
                        } else {
                            let direct = module_dir.join(format!("{sub_name}.rs"));
                            if direct.is_file() {
                                direct
                            } else {
                                observe(&direct, None);
                                child_dir.join("mod.rs")
                            }
                        };
                        if file.is_file() {
                            let root = explicit.is_some() || file.ends_with("mod.rs");
                            self.visit_file(&file, &sub_path, root, observe)?;
                        } else {
                            observe(&file, None);
                        }
                    }
                }
                _ => {}
            }
        }
        Ok(())
    }

    fn record_function(
        &mut self,
        module: &str,
        owner: Option<&syn::Ident>,
        sig: &syn::Signature,
        attrs: &[Attribute],
    ) {
        if !sig.generics.params.is_empty() {
            return;
        }
        let name = match owner {
            Some(ty) => format!("{ty}::{}", sig.ident),
            None => sig.ident.to_string(),
        };
        let rust_path = join_path(module, &name);
        let (doc_summary, doc_full) = extract_docs(attrs);
        let return_type = match &sig.output {
            ReturnType::Default => None,
            ReturnType::Type(_, ty) => Some((**ty).clone()),
        };
        self.functions.insert(
            rust_path.clone(),
            InspectedFn {
                rust_path,
                module_path: module.to_owned(),
                params: extract_params(sig.inputs.iter()),
                return_type,
                doc_summary,
                doc_full,
            },
        );
    }
}

fn is_public(vis: &Visibility) -> bool {
    matches!(vis, Visibility::Public(_))
}

fn is_cfg_test(attrs: &[Attribute]) -> bool {
    attrs.iter().any(|attr| {
        if !attr.path().is_ident("cfg") {
            return false;
        }
        let mut found = false;
        let _ = attr.parse_nested_meta(|meta| {
            if meta.path.is_ident("test") {
                found = true;
            }
            Ok(())
        });
        found
    })
}

fn string_attrs<'a>(
    attrs: &'a [Attribute],
    name: &'static str,
) -> impl Iterator<Item = String> + 'a {
    attrs.iter().filter_map(move |attr| {
        let Meta::NameValue(nv) = &attr.meta else {
            return None;
        };
        let Expr::Lit(expr) = &nv.value else {
            return None;
        };
        let Lit::Str(value) = &expr.lit else {
            return None;
        };
        nv.path.is_ident(name).then(|| value.value())
    })
}

fn join_path(prefix: &str, name: &str) -> String {
    if prefix.is_empty() {
        name.to_string()
    } else {
        format!("{prefix}::{name}")
    }
}

fn extract_params<'a>(inputs: impl Iterator<Item = &'a FnArg>) -> Vec<FnParam> {
    let mut out = Vec::new();
    for (idx, arg) in inputs.enumerate() {
        if let FnArg::Typed(pat_type) = arg {
            let name = match &*pat_type.pat {
                Pat::Ident(ident) => ident.ident.to_string(),
                _ => format!("arg{idx}"),
            };
            out.push(FnParam {
                name,
                ty: (*pat_type.ty).clone(),
            });
        }
    }
    out
}

fn extract_docs(attrs: &[Attribute]) -> (String, String) {
    let lines: Vec<_> = string_attrs(attrs, "doc")
        .map(|line| line.trim().to_owned())
        .collect();
    let full = lines.join("\n");
    let paragraph = lines
        .iter()
        .skip_while(|s| s.is_empty())
        .take_while(|s| !s.is_empty())
        .map(String::as_str)
        .collect::<Vec<_>>()
        .join(" ");
    let summary = clean_markdown_inline(&paragraph);
    (summary, full)
}

fn clean_markdown_inline(text: &str) -> String {
    let out = text.replace(['`', '[', ']'], "");
    out.split_whitespace().collect::<Vec<_>>().join(" ")
}
