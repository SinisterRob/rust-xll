//! `syn`-based Rust crate AST inspector for public functions, structs, and doc comments.
//!
//! Walks a target crate starting from `src/lib.rs`, following `mod` declarations
//! deterministically to collect public functions, associated functions, public
//! named-field structs, and cleaned doc-comment summaries for Excel's Function Wizard.

use std::collections::BTreeMap;
use std::fs;
use std::path::{Path, PathBuf};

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
        let lib_rs = crate_root.join("src").join("lib.rs");
        let mut index = Self::default();
        index.visit_file(&lib_rs, "", true)?;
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
    ) -> Result<(), CodegenError> {
        let src = fs::read_to_string(file_path).map_err(|source| CodegenError::Io {
            path: file_path.to_path_buf(),
            source,
        })?;
        let parsed = syn::parse_file(&src).map_err(|err| CodegenError::SynParse {
            path: file_path.to_path_buf(),
            message: err.to_string(),
        })?;
        let parent_dir = file_path.parent().unwrap_or_else(|| Path::new("."));
        let mod_stem = file_path
            .file_stem()
            .and_then(|s| s.to_str())
            .unwrap_or_default();
        self.visit_items(
            &parsed.items,
            parent_dir,
            mod_stem,
            module_path,
            is_mod_root,
        )
    }

    fn visit_items(
        &mut self,
        items: &[Item],
        parent_dir: &Path,
        mod_stem: &str,
        module_path: &str,
        is_mod_root: bool,
    ) -> Result<(), CodegenError> {
        for item in items {
            match item {
                Item::Fn(item_fn)
                    if is_public(&item_fn.vis) && item_fn.sig.generics.params.is_empty() =>
                {
                    let fn_name = item_fn.sig.ident.to_string();
                    let rust_path = join_path(module_path, &fn_name);
                    let params = extract_params(item_fn.sig.inputs.iter());
                    let return_type = match &item_fn.sig.output {
                        ReturnType::Default => None,
                        ReturnType::Type(_, ty) => Some((**ty).clone()),
                    };
                    let (doc_summary, doc_full) = extract_docs(&item_fn.attrs);
                    self.functions.insert(
                        rust_path.clone(),
                        InspectedFn {
                            rust_path,
                            module_path: module_path.to_string(),
                            params,
                            return_type,
                            doc_summary,
                            doc_full,
                        },
                    );
                }
                Item::Impl(item_impl) if item_impl.trait_.is_none() => {
                    if let Type::Path(tp) = &*item_impl.self_ty {
                        if let Some(seg) = tp.path.segments.last() {
                            let struct_name = seg.ident.to_string();
                            for impl_item in &item_impl.items {
                                if let syn::ImplItem::Fn(method) = impl_item {
                                    if !is_public(&method.vis)
                                        || !method.sig.generics.params.is_empty()
                                        || method.sig.receiver().is_some()
                                    {
                                        continue;
                                    }
                                    let method_name = method.sig.ident.to_string();
                                    let qualified = format!("{struct_name}::{method_name}");
                                    let rust_path = join_path(module_path, &qualified);
                                    let params = extract_params(method.sig.inputs.iter());
                                    let return_type = match &method.sig.output {
                                        ReturnType::Default => None,
                                        ReturnType::Type(_, ty) => Some((**ty).clone()),
                                    };
                                    let (doc_summary, doc_full) = extract_docs(&method.attrs);
                                    self.functions.insert(
                                        rust_path.clone(),
                                        InspectedFn {
                                            rust_path,
                                            module_path: module_path.to_string(),
                                            params,
                                            return_type,
                                            doc_summary,
                                            doc_full,
                                        },
                                    );
                                }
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
                    if let Type::Path(tp) = &*item_type.ty {
                        let target = tp
                            .path
                            .segments
                            .iter()
                            .map(|s| s.ident.to_string())
                            .collect::<Vec<_>>()
                            .join("::");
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
                    if let Some((_, inline_items)) = &item_mod.content {
                        self.visit_items(inline_items, parent_dir, &sub_name, &sub_path, false)?;
                    } else if let Some(child_file) = resolve_mod_file(
                        parent_dir,
                        mod_stem,
                        &sub_name,
                        is_mod_root,
                        &item_mod.attrs,
                    ) {
                        let child_is_mod_root =
                            child_file.file_name().and_then(|n| n.to_str()) == Some("mod.rs");
                        self.visit_file(&child_file, &sub_path, child_is_mod_root)?;
                    }
                }
                _ => {}
            }
        }
        Ok(())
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

fn extract_path_attr(attrs: &[Attribute]) -> Option<String> {
    for attr in attrs {
        if !attr.path().is_ident("path") {
            continue;
        }
        if let Meta::NameValue(nv) = &attr.meta {
            if let Expr::Lit(expr_lit) = &nv.value {
                if let Lit::Str(s) = &expr_lit.lit {
                    return Some(s.value());
                }
            }
        }
    }
    None
}

fn resolve_mod_file(
    parent_dir: &Path,
    mod_stem: &str,
    sub_name: &str,
    is_mod_root: bool,
    attrs: &[Attribute],
) -> Option<PathBuf> {
    if let Some(explicit) = extract_path_attr(attrs) {
        let candidate = parent_dir.join(explicit);
        if candidate.is_file() {
            return Some(candidate);
        }
    }
    let search_base = if is_mod_root {
        parent_dir.to_path_buf()
    } else {
        parent_dir.join(mod_stem)
    };
    let direct = search_base.join(format!("{sub_name}.rs"));
    if direct.is_file() {
        return Some(direct);
    }
    let nested = search_base.join(sub_name).join("mod.rs");
    if nested.is_file() {
        return Some(nested);
    }
    None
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
    let mut lines = Vec::new();
    for attr in attrs {
        if !attr.path().is_ident("doc") {
            continue;
        }
        if let Meta::NameValue(nv) = &attr.meta {
            if let Expr::Lit(expr_lit) = &nv.value {
                if let Lit::Str(s) = &expr_lit.lit {
                    lines.push(s.value().trim().to_string());
                }
            }
        }
    }
    let full = lines.join("\n");
    let mut paragraph = Vec::new();
    for line in &lines {
        if line.is_empty() {
            if !paragraph.is_empty() {
                break;
            }
            continue;
        }
        paragraph.push(line.as_str());
    }
    let summary = clean_markdown_inline(&paragraph.join(" "));
    (summary, full)
}

fn clean_markdown_inline(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        if ch == '`' || ch == '[' || ch == ']' {
            continue;
        }
        out.push(ch);
    }
    out.split_whitespace().collect::<Vec<_>>().join(" ")
}
