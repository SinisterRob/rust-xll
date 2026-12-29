//! Deterministic Rust XLL wrapper crate emitter (`Cargo.toml`, `build.rs`, `exports.def`, `src/lib.rs`).

use std::fmt::Write as _;
use std::fs;
use std::path::Path;

use serde::{Deserialize, Serialize};

use crate::config::{
    BlankPolicyConfig, ErrorModeConfig, ExportSpec, ReturnMode, VectorOrientationConfig, XllConfig,
    sanitize_ident,
};
use crate::error::CodegenError;
use crate::inspect::CrateIndex;
use crate::types::{
    BaseReturnType, FieldValueType, ParamType, ResolvedField, ReturnSpec, ScalarType,
    classify_param, classify_return,
};

/// Mandatory Excel XLL lifecycle export symbols.
pub const LIFECYCLE_EXPORTS: &[&str] = &[
    "xlAddInManagerInfo12",
    "xlAutoClose",
    "xlAutoFree12",
    "xlAutoOpen",
    "xlAutoRemove",
];

/// Machine-readable record describing one emitted Excel UDF.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ExportedUdfRecord {
    /// Exported unmangled C symbol name in the `.xll` PE export table.
    pub c_name: String,
    /// Formula name registered with Excel (e.g. `"RK.MACK"`).
    pub excel_name: String,
    /// `xlfRegister` type string (e.g. `"QQQ$"`).
    pub type_text: String,
    /// Ordered argument names.
    pub arg_names: Vec<String>,
    /// Excel Function Wizard category.
    pub category: String,
    /// Function description shown in Excel.
    pub function_help: String,
    /// Underlying Rust function or struct field source.
    pub rust_source: String,
}

/// Complete generated wrapper crate ready to be written to disk or inspected in `--dry-run` mode.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct GeneratedCrate {
    /// Generated `Cargo.toml`.
    pub cargo_toml: String,
    /// Generated `build.rs` that passes `/DEF:exports.def` on MSVC targets.
    pub build_rs: String,
    /// Generated `.def` module-definition file listing all exported symbols.
    pub exports_def: String,
    /// Generated `src/lib.rs` containing `xlAuto*` lifecycle entry points and UDF shims.
    pub lib_rs: String,
    /// Structured metadata for every exported UDF (including handle field getters).
    pub udfs: Vec<ExportedUdfRecord>,
    /// All required PE export symbol names (lifecycle + UDFs), sorted deterministically.
    pub expected_pe_exports: Vec<String>,
}

impl GeneratedCrate {
    /// Write all generated wrapper crate files to `out_dir`.
    pub fn write_to_dir(&self, out_dir: &Path) -> Result<(), CodegenError> {
        let src_dir = out_dir.join("src");
        fs::create_dir_all(&src_dir).map_err(|source| CodegenError::Io {
            path: src_dir.clone(),
            source,
        })?;
        write_text(&out_dir.join("Cargo.toml"), &self.cargo_toml)?;
        write_text(&out_dir.join("build.rs"), &self.build_rs)?;
        write_text(&out_dir.join("exports.def"), &self.exports_def)?;
        write_text(&src_dir.join("lib.rs"), &self.lib_rs)?;

        let metadata_json = serde_json::to_string_pretty(&self.udfs).map_err(|err| {
            CodegenError::InvalidConfig(format!("failed serializing metadata JSON: {err}"))
        })?;
        write_text(&out_dir.join("xll_metadata.json"), &metadata_json)?;
        Ok(())
    }
}

fn write_text(path: &Path, content: &str) -> Result<(), CodegenError> {
    fs::write(path, content).map_err(|source| CodegenError::Io {
        path: path.to_path_buf(),
        source,
    })
}

struct PlannedParam {
    name: String,
    kind: ParamType,
    excel_arg_start: usize,
}

struct PlannedUdf {
    record: ExportedUdfRecord,
    arg_helps: Vec<String>,
    rust_fn_body: String,
    param_count: usize,
}

/// How a generated wrapper crate should depend on `xll-abi`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum AbiDependency<'a> {
    /// Local path dependency (workspace dev runs, CI, or explicit `--xll-abi-path`).
    Path(&'a Path),
    /// Published `crates.io` version requirement (used by standalone `cargo install xll-cli`).
    Version(&'a str),
}

/// Transpile `config` against the inspected `index` into a deterministic [`GeneratedCrate`],
/// referencing `xll-abi` via a local filesystem path.
pub fn generate_wrapper_crate(
    config: &XllConfig,
    index: &CrateIndex,
    target_crate_abs: &Path,
    xll_abi_abs: &Path,
) -> Result<GeneratedCrate, CodegenError> {
    generate_wrapper_crate_with_abi(
        config,
        index,
        target_crate_abs,
        AbiDependency::Path(xll_abi_abs),
    )
}

/// Transpile `config` against the inspected `index` into a deterministic [`GeneratedCrate`]
/// using the specified [`AbiDependency`] strategy for `xll-abi`.
pub fn generate_wrapper_crate_with_abi(
    config: &XllConfig,
    index: &CrateIndex,
    target_crate_abs: &Path,
    xll_abi: AbiDependency<'_>,
) -> Result<GeneratedCrate, CodegenError> {
    config.validate()?;

    let mut planned: Vec<PlannedUdf> = Vec::new();
    let error_mode_expr = error_mode_tokens(config.addin.error_mode);

    for exp in &config.exports {
        let inspected =
            index
                .functions
                .get(&exp.rust_path)
                .ok_or_else(|| CodegenError::FunctionNotFound {
                    crate_name: config.target.crate_name.clone(),
                    rust_path: exp.rust_path.clone(),
                })?;

        let mut params = Vec::with_capacity(inspected.params.len());
        let mut arg_names = Vec::new();
        let mut arg_helps = Vec::new();

        for p in &inspected.params {
            let kind = classify_param(
                &p.ty,
                config,
                index,
                &inspected.module_path,
                &exp.rust_path,
                &p.name,
            )?;
            let excel_arg_start = arg_names.len();
            match &kind {
                ParamType::StructAdapter { adapter_key, .. } => {
                    let adapter = config.struct_adapters.get(adapter_key).ok_or_else(|| {
                        CodegenError::InvalidConfig(format!(
                            "missing struct_adapter '{adapter_key}'"
                        ))
                    })?;
                    for field in &adapter.fields {
                        let sc = parse_scalar_type_name(&field.ty).ok_or_else(|| {
                            CodegenError::UnsupportedType {
                                function: exp.rust_path.clone(),
                                context: format!("struct_adapter.{adapter_key}.{}", field.name),
                                ty: field.ty.clone(),
                            }
                        })?;
                        arg_names.push(field.name.clone());
                        let help = if let Some(def) = &field.default {
                            format!(
                                "{} (optional {}, default {})",
                                field.name,
                                sc.wizard_hint(),
                                def
                            )
                        } else {
                            format!("{} ({})", field.name, sc.wizard_hint())
                        };
                        arg_helps.push(help);
                    }
                }
                ParamType::EnumAdapter { adapter_key } => {
                    let adapter = config.enum_adapters.get(adapter_key).ok_or_else(|| {
                        CodegenError::InvalidConfig(format!("missing enum_adapter '{adapter_key}'"))
                    })?;
                    let choices = adapter
                        .variants
                        .keys()
                        .cloned()
                        .collect::<Vec<_>>()
                        .join("|");
                    arg_names.push(p.name.clone());
                    let help = if let Some(def) = &adapter.default_variant {
                        format!("{} (optional: {choices}; default {def})", p.name)
                    } else {
                        format!("{} ({choices})", p.name)
                    };
                    arg_helps.push(help);
                }
                _ => {
                    arg_names.push(p.name.clone());
                    arg_helps.push(format!("{} ({})", p.name, kind.wizard_hint()));
                }
            }
            params.push(PlannedParam {
                name: p.name.clone(),
                kind,
                excel_arg_start,
            });
        }

        let ret_spec = classify_return(
            inspected.return_type.as_ref(),
            index,
            &inspected.module_path,
            &exp.rust_path,
        )?;

        let c_name = config.resolve_c_name(exp);
        let excel_name = config.resolve_excel_name(exp);
        let category = exp
            .category
            .as_deref()
            .unwrap_or(&config.addin.category)
            .to_string();
        let thread_safe = exp.thread_safe.unwrap_or(config.addin.thread_safe);
        let vector_orientation = exp
            .vector_orientation
            .unwrap_or(config.addin.default_vector_orientation);
        let blank_policy = exp
            .blank_policy
            .unwrap_or(config.addin.default_blank_policy);
        let help = exp
            .help
            .clone()
            .filter(|h| !h.trim().is_empty())
            .unwrap_or_else(|| {
                if inspected.doc_summary.is_empty() {
                    format!("Calls {}::{}.", config.target.crate_name, exp.rust_path)
                } else {
                    inspected.doc_summary.clone()
                }
            });

        let excel_param_count = arg_names.len();
        let type_text = build_type_text(excel_param_count, thread_safe);

        let (body, handle_getters) = emit_udf_body(
            config,
            exp,
            &params,
            &ret_spec,
            blank_policy,
            vector_orientation,
            error_mode_expr,
            &c_name,
            &excel_name,
            &category,
            thread_safe,
        )?;

        planned.push(PlannedUdf {
            record: ExportedUdfRecord {
                c_name,
                excel_name,
                type_text,
                arg_names,
                category,
                function_help: help,
                rust_source: format!("{}::{}", config.target.crate_name, exp.rust_path),
            },
            arg_helps,
            rust_fn_body: body,
            param_count: excel_param_count,
        });
        planned.extend(handle_getters);
    }

    let cargo_toml = emit_cargo_toml(config, target_crate_abs, xll_abi);
    let build_rs = emit_build_rs();

    let mut expected_pe_exports: Vec<String> =
        LIFECYCLE_EXPORTS.iter().map(|s| (*s).to_string()).collect();
    for u in &planned {
        expected_pe_exports.push(u.record.c_name.clone());
    }
    expected_pe_exports.sort();
    expected_pe_exports.dedup();

    let exports_def = emit_exports_def(&config.addin.name, &expected_pe_exports);
    let lib_rs = emit_lib_rs(config, &planned);
    let udfs = planned.into_iter().map(|p| p.record).collect();

    Ok(GeneratedCrate {
        cargo_toml,
        build_rs,
        exports_def,
        lib_rs,
        udfs,
        expected_pe_exports,
    })
}

fn build_type_text(n_args: usize, thread_safe: bool) -> String {
    let mut s = String::with_capacity(n_args + 2);
    // Return type: Q (LPXLOPER12)
    s.push('Q');
    // Each argument: Q (LPXLOPER12, auto-coerced from references by Excel)
    for _ in 0..n_args {
        s.push('Q');
    }
    if thread_safe {
        s.push('$');
    }
    s
}

#[allow(clippy::too_many_arguments)]
fn emit_udf_body(
    config: &XllConfig,
    exp: &ExportSpec,
    params: &[PlannedParam],
    ret_spec: &ReturnSpec,
    blank_policy: BlankPolicyConfig,
    vector_orientation: VectorOrientationConfig,
    error_mode_expr: &str,
    c_name: &str,
    excel_name: &str,
    category: &str,
    thread_safe: bool,
) -> Result<(String, Vec<PlannedUdf>), CodegenError> {
    let mut body = String::new();
    let _ = writeln!(
        body,
        "    xll_abi::catch_udf({error_mode_expr}, || -> Result<xll_abi::OwnedXloper12, xll_abi::AbiError> {{"
    );

    let mut call_args = Vec::with_capacity(params.len());
    for (idx, param) in params.iter().enumerate() {
        let val_ident = format!("val_{idx}");
        emit_param_extract(
            &mut body,
            config,
            param,
            param.excel_arg_start,
            &val_ident,
            blank_policy,
        );
        call_args.push(param_call_expr(&param.kind, &val_ident));
    }

    let fn_call = format!(
        "{}::{}({})",
        config.target.crate_name,
        exp.rust_path,
        call_args.join(", ")
    );
    if ret_spec.is_result {
        let _ = writeln!(
            body,
            "        let raw_result = {fn_call}.map_err(|e| xll_abi::AbiError::DomainError(e.to_string()))?;"
        );
    } else {
        let _ = writeln!(body, "        let raw_result = {fn_call};");
    }

    if ret_spec.is_option {
        let _ = writeln!(
            body,
            "        let Some(result) = raw_result else {{ return Ok(xll_abi::OwnedXloper12::err(xll_abi::XlErr::Na)); }};"
        );
    } else {
        let _ = writeln!(body, "        let result = raw_result;");
    }

    let mut getters = Vec::new();
    let orient_expr = vector_orient_tokens(vector_orientation);

    match &ret_spec.base {
        BaseReturnType::Scalar(scalar) => {
            let expr = emit_scalar_to_xloper(*scalar, "result");
            let _ = writeln!(body, "        Ok({expr})");
        }
        BaseReturnType::VecF64 => {
            let _ = writeln!(
                body,
                "        xll_abi::convert::to_xloper_vec_f64(&result, {orient_expr})"
            );
        }
        BaseReturnType::VecUsize => {
            let _ = writeln!(
                body,
                "        xll_abi::convert::to_xloper_vec_usize(&result, {orient_expr})"
            );
        }
        BaseReturnType::Struct {
            rust_path,
            ident,
            fields,
        } => {
            let selected = select_struct_fields(exp, ident, fields)?;
            let effective_mode = resolve_return_mode(exp.return_mode, &selected);
            match effective_mode {
                ReturnMode::Field => {
                    let target_name = exp.field.as_deref().unwrap_or("");
                    let field = fields
                        .iter()
                        .find(|f| f.name == target_name)
                        .ok_or_else(|| CodegenError::InvalidStructField {
                            function: exp.rust_path.clone(),
                            struct_name: ident.clone(),
                            field: target_name.to_string(),
                            reason: "field not found or not Excel-mappable".to_string(),
                        })?;
                    let expr =
                        emit_field_to_xloper(field, &format!("result.{}", field.name), orient_expr);
                    let _ = writeln!(body, "        {expr}");
                }
                ReturnMode::KeyValue => {
                    let scalar_fields: Vec<&ResolvedField> = selected
                        .iter()
                        .filter(|f| matches!(f.ty, FieldValueType::Scalar(_)))
                        .collect();
                    if scalar_fields.is_empty() {
                        return Err(CodegenError::InvalidStructField {
                            function: exp.rust_path.clone(),
                            struct_name: ident.clone(),
                            field: "*".to_string(),
                            reason: "key_value mode requires at least one scalar field".to_string(),
                        });
                    }
                    let _ = writeln!(body, "        let rows = vec![");
                    for f in scalar_fields {
                        if let FieldValueType::Scalar(sc) = f.ty {
                            let val_expr = emit_scalar_to_xloper(sc, &format!("result.{}", f.name));
                            let _ = writeln!(body, "            ({:?}, {val_expr}),", f.name);
                        }
                    }
                    let _ = writeln!(body, "        ];");
                    let _ = writeln!(
                        body,
                        "        xll_abi::convert::to_xloper_key_value_table(rows)"
                    );
                }
                ReturnMode::Table | ReturnMode::Auto => {
                    let vec_fields: Vec<&ResolvedField> = selected
                        .iter()
                        .filter(|f| {
                            matches!(f.ty, FieldValueType::VecF64 | FieldValueType::VecUsize)
                        })
                        .collect();
                    if vec_fields.is_empty() {
                        // Fall back to key-value if no vector fields are selected.
                        let _ = writeln!(body, "        let rows = vec![");
                        for f in &selected {
                            if let FieldValueType::Scalar(sc) = f.ty {
                                let val_expr =
                                    emit_scalar_to_xloper(sc, &format!("result.{}", f.name));
                                let _ = writeln!(body, "            ({:?}, {val_expr}),", f.name);
                            }
                        }
                        let _ = writeln!(body, "        ];");
                        let _ = writeln!(
                            body,
                            "        xll_abi::convert::to_xloper_key_value_table(rows)"
                        );
                    } else {
                        let _ = writeln!(body, "        let mut columns = Vec::new();");
                        let mut hdrs = Vec::with_capacity(vec_fields.len());
                        for f in &vec_fields {
                            hdrs.push(format!("{:?}", f.name));
                            match f.ty {
                                FieldValueType::VecF64 => {
                                    let _ = writeln!(
                                        body,
                                        "        columns.push(result.{}.iter().map(|&v| xll_abi::convert::to_xloper_f64_table_cell(v)).collect());",
                                        f.name
                                    );
                                }
                                FieldValueType::VecUsize => {
                                    let _ = writeln!(
                                        body,
                                        "        columns.push(result.{}.iter().map(|&v| xll_abi::convert::to_xloper_usize(v)).collect());",
                                        f.name
                                    );
                                }
                                FieldValueType::Scalar(_) => {}
                            }
                        }
                        if exp.headers {
                            let _ = writeln!(
                                body,
                                "        xll_abi::convert::to_xloper_column_table(Some(&[{}]), columns)",
                                hdrs.join(", ")
                            );
                        } else {
                            let _ = writeln!(
                                body,
                                "        xll_abi::convert::to_xloper_column_table(None, columns)"
                            );
                        }
                    }
                }
                ReturnMode::Handle => {
                    let _ = writeln!(
                        body,
                        "        let handle_key = xll_abi::handles::insert({:?}, result);",
                        config.addin.handle_prefix
                    );
                    let _ = writeln!(body, "        xll_abi::convert::to_xloper_str(&handle_key)");

                    let full_struct_path = format!("{}::{rust_path}", config.target.crate_name);
                    for f in &selected {
                        let getter_c = format!("{c_name}_{}", sanitize_ident(&f.name));
                        let getter_excel = format!("{excel_name}.{}", f.name.to_ascii_uppercase());
                        let getter_help = if f.doc_summary.is_empty() {
                            format!("Extract field '{}' from {} handle.", f.name, ident)
                        } else {
                            f.doc_summary.clone()
                        };
                        let mut g_body = String::new();
                        let _ = writeln!(
                            g_body,
                            "    xll_abi::catch_udf({error_mode_expr}, || -> Result<xll_abi::OwnedXloper12, xll_abi::AbiError> {{"
                        );
                        let _ = writeln!(
                            g_body,
                            "        let key = xll_abi::convert::from_xloper_string(arg0, \"handle\")?;"
                        );
                        let _ = writeln!(
                            g_body,
                            "        let obj = xll_abi::handles::get::<{full_struct_path}>(&key, {:?})?;",
                            ident
                        );
                        let ret_expr =
                            emit_field_to_xloper(f, &format!("obj.{}", f.name), orient_expr);
                        let _ = writeln!(g_body, "        {ret_expr}");
                        let _ = writeln!(g_body, "    }})");

                        getters.push(PlannedUdf {
                            record: ExportedUdfRecord {
                                c_name: getter_c,
                                excel_name: getter_excel,
                                type_text: build_type_text(1, thread_safe),
                                arg_names: vec!["handle".to_string()],
                                category: category.to_string(),
                                function_help: getter_help,
                                rust_source: format!("{full_struct_path}::{}", f.name),
                            },
                            arg_helps: vec![format!("Object handle returned by {excel_name}")],
                            rust_fn_body: g_body,
                            param_count: 1,
                        });
                    }
                }
            }
        }
    }

    let _ = writeln!(body, "    }})");
    Ok((body, getters))
}

fn select_struct_fields(
    exp: &ExportSpec,
    struct_ident: &str,
    available: &[ResolvedField],
) -> Result<Vec<ResolvedField>, CodegenError> {
    if exp.return_mode == ReturnMode::Field {
        return Ok(available.to_vec());
    }
    if exp.fields.is_empty() {
        return Ok(available.to_vec());
    }
    let mut selected = Vec::with_capacity(exp.fields.len());
    for req in &exp.fields {
        let Some(found) = available.iter().find(|f| &f.name == req) else {
            return Err(CodegenError::InvalidStructField {
                function: exp.rust_path.clone(),
                struct_name: struct_ident.to_string(),
                field: req.clone(),
                reason: "requested field does not exist or is not Excel-mappable".to_string(),
            });
        };
        selected.push(found.clone());
    }
    Ok(selected)
}

fn resolve_return_mode(mode: ReturnMode, selected: &[ResolvedField]) -> ReturnMode {
    if mode != ReturnMode::Auto {
        return mode;
    }
    if selected
        .iter()
        .any(|f| matches!(f.ty, FieldValueType::VecF64 | FieldValueType::VecUsize))
    {
        ReturnMode::Table
    } else {
        ReturnMode::KeyValue
    }
}

fn parse_scalar_type_name(name: &str) -> Option<ScalarType> {
    match name {
        "f64" => Some(ScalarType::F64),
        "i64" => Some(ScalarType::I64),
        "i32" => Some(ScalarType::I32),
        "u32" => Some(ScalarType::U32),
        "u64" => Some(ScalarType::U64),
        "usize" => Some(ScalarType::Usize),
        "bool" => Some(ScalarType::Bool),
        "String" => Some(ScalarType::String),
        _ => None,
    }
}

fn emit_param_extract(
    body: &mut String,
    config: &XllConfig,
    param: &PlannedParam,
    arg_start: usize,
    val_ident: &str,
    blank_policy: BlankPolicyConfig,
) {
    let raw_ident = format!("arg{arg_start}");
    let bp = blank_policy_tokens(blank_policy);
    match &param.kind {
        ParamType::Scalar(sc) => {
            let parser = scalar_parser_fn(*sc);
            let _ = writeln!(
                body,
                "        let {val_ident} = {parser}({raw_ident}, {:?})?;",
                param.name
            );
        }
        ParamType::StrRef => {
            let _ = writeln!(
                body,
                "        let {val_ident} = xll_abi::convert::from_xloper_string({raw_ident}, {:?})?;",
                param.name
            );
        }
        ParamType::SliceF64 | ParamType::VecF64 => {
            let _ = writeln!(
                body,
                "        let {val_ident} = xll_abi::convert::from_xloper_vec_f64({raw_ident}, {:?}, {bp})?;",
                param.name
            );
        }
        ParamType::SliceUsize | ParamType::VecUsize => {
            let _ = writeln!(
                body,
                "        let {val_ident} = xll_abi::convert::from_xloper_vec_usize({raw_ident}, {:?})?;",
                param.name
            );
        }
        ParamType::GridAdapter { adapter_key, .. } => {
            if let Some(adapter) = config.grid_adapters.get(adapter_key) {
                let grid_bp = blank_policy_tokens(adapter.blank_policy.unwrap_or(blank_policy));
                let _ = writeln!(
                    body,
                    "        let {val_ident}_grid = xll_abi::convert::from_xloper_grid2d({raw_ident}, {:?}, {grid_bp})?;",
                    param.name
                );
                let data_expr = if adapter.borrowed_slice {
                    format!("&{val_ident}_grid.data")
                } else {
                    format!("{val_ident}_grid.data")
                };
                let _ = writeln!(
                    body,
                    "        let {val_ident} = {} {{ {}: {val_ident}_grid.rows, {}: {val_ident}_grid.cols, {}: {data_expr} }};",
                    adapter.rust_path, adapter.rows_field, adapter.cols_field, adapter.data_field
                );
            }
        }
        ParamType::EnumAdapter { adapter_key } => {
            if let Some(adapter) = config.enum_adapters.get(adapter_key) {
                if let Some(default_variant) = &adapter.default_variant {
                    let _ = writeln!(
                        body,
                        "        let {val_ident}_raw = xll_abi::convert::from_xloper_option({raw_ident}, {:?}, xll_abi::convert::from_xloper_string)?;",
                        param.name
                    );
                    let _ = writeln!(body, "        let {val_ident} = match {val_ident}_raw {{");
                    let _ = writeln!(
                        body,
                        "            None => {}::{default_variant},",
                        adapter.rust_path
                    );
                    let _ = writeln!(
                        body,
                        "            Some(label) => match label.trim().to_ascii_lowercase().as_str() {{"
                    );
                    for (label, variant) in &adapter.variants {
                        let _ = writeln!(
                            body,
                            "                {:?} => {}::{variant},",
                            label.to_ascii_lowercase(),
                            adapter.rust_path
                        );
                    }
                    let _ = writeln!(
                        body,
                        "                other => return Err(xll_abi::AbiError::DomainError(format!(\"unknown {} value '{{other}}' for argument '{}'\"))),",
                        adapter_key, param.name
                    );
                    let _ = writeln!(body, "            }},");
                    let _ = writeln!(body, "        }};");
                } else {
                    let _ = writeln!(
                        body,
                        "        let {val_ident}_raw = xll_abi::convert::from_xloper_string({raw_ident}, {:?})?;",
                        param.name
                    );
                    let _ = writeln!(
                        body,
                        "        let {val_ident} = match {val_ident}_raw.trim().to_ascii_lowercase().as_str() {{"
                    );
                    for (label, variant) in &adapter.variants {
                        let _ = writeln!(
                            body,
                            "            {:?} => {}::{variant},",
                            label.to_ascii_lowercase(),
                            adapter.rust_path
                        );
                    }
                    let _ = writeln!(
                        body,
                        "            other => return Err(xll_abi::AbiError::DomainError(format!(\"unknown {} value '{{other}}' for argument '{}'\"))),",
                        adapter_key, param.name
                    );
                    let _ = writeln!(body, "        }};");
                }
            }
        }
        ParamType::StructAdapter { adapter_key, .. } => {
            if let Some(adapter) = config.struct_adapters.get(adapter_key) {
                let mut field_inits = Vec::with_capacity(adapter.fields.len());
                for (offset, field) in adapter.fields.iter().enumerate() {
                    let arg_var = format!("arg{}", arg_start + offset);
                    let f_var = format!("{val_ident}_f{offset}");
                    if let Some(sc) = parse_scalar_type_name(&field.ty) {
                        let parser = scalar_parser_fn(sc);
                        if let Some(default_expr) = &field.default {
                            let _ = writeln!(
                                body,
                                "        let {f_var} = xll_abi::convert::from_xloper_option({arg_var}, {:?}, {parser})?.unwrap_or({default_expr});",
                                field.name
                            );
                        } else {
                            let _ = writeln!(
                                body,
                                "        let {f_var} = {parser}({arg_var}, {:?})?;",
                                field.name
                            );
                        }
                        field_inits.push(format!("{}: {f_var}", field.name));
                    }
                }
                let _ = writeln!(
                    body,
                    "        let {val_ident} = {} {{ {} }};",
                    adapter.rust_path,
                    field_inits.join(", ")
                );
            }
        }
        ParamType::HandleInput { struct_rust_path } => {
            let full_ty = format!("{}::{struct_rust_path}", config.target.crate_name);
            let _ = writeln!(
                body,
                "        let {val_ident}_key = xll_abi::convert::from_xloper_string({raw_ident}, {:?})?;",
                param.name
            );
            let _ = writeln!(
                body,
                "        let {val_ident} = xll_abi::handles::get::<{full_ty}>(&{val_ident}_key, {:?})?;",
                struct_rust_path
            );
        }
        ParamType::Option(inner) => match &**inner {
            ParamType::Scalar(sc) => {
                let parser = scalar_parser_fn(*sc);
                let _ = writeln!(
                    body,
                    "        let {val_ident} = xll_abi::convert::from_xloper_option({raw_ident}, {:?}, {parser})?;",
                    param.name
                );
            }
            ParamType::StrRef => {
                let _ = writeln!(
                    body,
                    "        let {val_ident} = xll_abi::convert::from_xloper_option({raw_ident}, {:?}, xll_abi::convert::from_xloper_string)?;",
                    param.name
                );
            }
            ParamType::SliceF64 | ParamType::VecF64 => {
                let _ = writeln!(
                    body,
                    "        let {val_ident} = xll_abi::convert::from_xloper_option({raw_ident}, {:?}, |p, a| xll_abi::convert::from_xloper_vec_f64(p, a, {bp}))?;",
                    param.name
                );
            }
            ParamType::SliceUsize | ParamType::VecUsize => {
                let _ = writeln!(
                    body,
                    "        let {val_ident} = xll_abi::convert::from_xloper_option({raw_ident}, {:?}, xll_abi::convert::from_xloper_vec_usize)?;",
                    param.name
                );
            }
            _ => {
                let _ = writeln!(body, "        let {val_ident} = None;");
            }
        },
    }
}

fn param_call_expr(kind: &ParamType, val_ident: &str) -> String {
    match kind {
        ParamType::Scalar(_)
        | ParamType::VecF64
        | ParamType::VecUsize
        | ParamType::EnumAdapter { .. } => val_ident.to_string(),
        ParamType::StrRef => format!("{val_ident}.as_str()"),
        ParamType::SliceF64 | ParamType::SliceUsize => format!("{val_ident}.as_slice()"),
        ParamType::GridAdapter { pass_by_ref, .. }
        | ParamType::StructAdapter { pass_by_ref, .. } => {
            if *pass_by_ref {
                format!("&{val_ident}")
            } else {
                val_ident.to_string()
            }
        }
        ParamType::HandleInput { .. } => format!("{val_ident}.as_ref()"),
        ParamType::Option(inner) => match &**inner {
            ParamType::StrRef => format!("{val_ident}.as_deref()"),
            ParamType::SliceF64 | ParamType::SliceUsize => format!("{val_ident}.as_deref()"),
            _ => val_ident.to_string(),
        },
    }
}

fn scalar_parser_fn(sc: ScalarType) -> &'static str {
    match sc {
        ScalarType::F64 => "xll_abi::convert::from_xloper_f64",
        ScalarType::I64 => "xll_abi::convert::from_xloper_i64",
        ScalarType::I32 => "xll_abi::convert::from_xloper_i32",
        ScalarType::U32 => "xll_abi::convert::from_xloper_u32",
        ScalarType::U64 => "xll_abi::convert::from_xloper_u64",
        ScalarType::Usize => "xll_abi::convert::from_xloper_usize",
        ScalarType::Bool => "xll_abi::convert::from_xloper_bool",
        ScalarType::String => "xll_abi::convert::from_xloper_string",
    }
}

fn emit_scalar_to_xloper(sc: ScalarType, expr: &str) -> String {
    match sc {
        ScalarType::F64 => format!("xll_abi::convert::to_xloper_f64({expr})"),
        ScalarType::I64 => format!("xll_abi::convert::to_xloper_i64({expr})"),
        ScalarType::I32 => format!("xll_abi::convert::to_xloper_i64(i64::from({expr}))"),
        ScalarType::U32 => format!("xll_abi::convert::to_xloper_u64(u64::from({expr}))"),
        ScalarType::U64 => format!("xll_abi::convert::to_xloper_u64({expr})"),
        ScalarType::Usize => format!("xll_abi::convert::to_xloper_usize({expr})"),
        ScalarType::Bool => format!("xll_abi::convert::to_xloper_bool({expr})"),
        ScalarType::String => format!("xll_abi::convert::to_xloper_str(&{expr})?"),
    }
}

fn emit_field_to_xloper(field: &ResolvedField, access_expr: &str, orient_expr: &str) -> String {
    match field.ty {
        FieldValueType::Scalar(ScalarType::String) => {
            format!("xll_abi::convert::to_xloper_str(&{access_expr})")
        }
        FieldValueType::Scalar(sc) => {
            let conv = emit_scalar_to_xloper(sc, access_expr);
            format!("Ok({conv})")
        }
        FieldValueType::VecF64 => {
            format!("xll_abi::convert::to_xloper_vec_f64(&{access_expr}, {orient_expr})")
        }
        FieldValueType::VecUsize => {
            format!("xll_abi::convert::to_xloper_vec_usize(&{access_expr}, {orient_expr})")
        }
    }
}

fn error_mode_tokens(mode: ErrorModeConfig) -> &'static str {
    match mode {
        ErrorModeConfig::ExcelError => "xll_abi::ErrorMode::ExcelError",
        ErrorModeConfig::ErrorString => "xll_abi::ErrorMode::ErrorString",
    }
}

fn blank_policy_tokens(policy: BlankPolicyConfig) -> &'static str {
    match policy {
        BlankPolicyConfig::Nan => "xll_abi::BlankPolicy::Nan",
        BlankPolicyConfig::Error => "xll_abi::BlankPolicy::Error",
        BlankPolicyConfig::Zero => "xll_abi::BlankPolicy::Zero",
    }
}

fn vector_orient_tokens(orient: VectorOrientationConfig) -> &'static str {
    match orient {
        VectorOrientationConfig::Column => "xll_abi::VectorOrientation::Column",
        VectorOrientationConfig::Row => "xll_abi::VectorOrientation::Row",
    }
}

fn emit_cargo_toml(
    config: &XllConfig,
    target_crate_abs: &Path,
    xll_abi: AbiDependency<'_>,
) -> String {
    let target_path = escape_toml_path(target_crate_abs);
    let abi_dep_line = match xll_abi {
        AbiDependency::Path(path) => {
            format!("xll-abi = {{ path = \"{}\" }}", escape_toml_path(path))
        }
        AbiDependency::Version(version) => format!("xll-abi = \"{version}\""),
    };
    let pkg_name = format!("{}_xll", config.addin.name);
    let features_clause = if config.target.features.is_empty() {
        String::new()
    } else {
        let joined = config
            .target
            .features
            .iter()
            .map(|f| format!("{f:?}"))
            .collect::<Vec<_>>()
            .join(", ");
        format!(", features = [{joined}]")
    };

    format!(
        r#"# Generated automatically by rust-xll. Do not edit manually.
[workspace]

[package]
name = "{pkg_name}"
version = "0.1.0"
edition = "2024"
publish = false

[lib]
name = "{pkg_name}"
crate-type = ["cdylib", "rlib"]

[dependencies]
{abi_dep_line}
{target_pkg} = {{ path = "{target_path}"{features_clause} }}

[profile.release]
opt-level = 3
lto = "thin"
codegen-units = 1
# Keep unwind enabled so xll_abi::catch_udf intercepts panics instead of terminating Excel.
panic = "unwind"
"#,
        target_pkg = config.target.package,
    )
}

pub(crate) fn escape_toml_path(path: &Path) -> String {
    let raw = path.to_string_lossy();
    let stripped = if let Some(rest) = raw.strip_prefix(r"\\?\UNC\") {
        format!(r"\\{rest}")
    } else if let Some(rest) = raw.strip_prefix(r"\\?\") {
        rest.to_string()
    } else if let Some(rest) = raw.strip_prefix("//?/UNC/") {
        format!("//{rest}")
    } else if let Some(rest) = raw.strip_prefix("//?/") {
        rest.to_string()
    } else {
        raw.into_owned()
    };
    stripped.replace('\\', "/")
}

fn emit_build_rs() -> String {
    r#"// Generated automatically by rust-xll.
use std::env;
use std::path::PathBuf;

fn main() {
    println!("cargo:rerun-if-changed=exports.def");
    let target_os = env::var("CARGO_CFG_TARGET_OS").unwrap_or_default();
    let target_env = env::var("CARGO_CFG_TARGET_ENV").unwrap_or_default();
    if target_os == "windows" && target_env == "msvc" {
        let manifest_dir = PathBuf::from(env::var("CARGO_MANIFEST_DIR").unwrap_or_default());
        let def_path = manifest_dir.join("exports.def");
        println!("cargo:rustc-cdylib-link-arg=/DEF:{}", def_path.display());
    }
}
"#
    .to_string()
}

fn emit_exports_def(addin_name: &str, sorted_exports: &[String]) -> String {
    let mut out = String::new();
    let _ = writeln!(out, "; Generated automatically by rust-xll.");
    let _ = writeln!(out, "LIBRARY \"{addin_name}\"");
    let _ = writeln!(out, "EXPORTS");
    for sym in sorted_exports {
        let _ = writeln!(out, "    {sym}");
    }
    out
}

fn emit_lib_rs(config: &XllConfig, planned: &[PlannedUdf]) -> String {
    let mut out = String::new();
    let _ = writeln!(
        out,
        "//! Generated automatically by rust-xll. Do not edit manually."
    );
    let _ = writeln!(out, "#![allow(clippy::all)]");
    let _ = writeln!(out, "#![allow(unused_variables)]");
    let _ = writeln!(out, "#![allow(dead_code)]");
    let _ = writeln!(out);
    let _ = writeln!(out, "use xll_abi::{{UdfSpec, Xloper12}};");
    let _ = writeln!(out);
    let _ = writeln!(
        out,
        "const ADDIN_DISPLAY_NAME: &str = {:?};",
        config.addin.display_name
    );
    let _ = writeln!(out);
    let _ = writeln!(out, "/// Static Excel UDF registration table.");
    let _ = writeln!(out, "pub const UDF_SPECS: &[UdfSpec] = &[");
    for udf in planned {
        let arg_names_joined = udf.record.arg_names.join(", ");
        let helps_joined = udf
            .arg_helps
            .iter()
            .map(|h| format!("{h:?}"))
            .collect::<Vec<_>>()
            .join(", ");
        let _ = writeln!(out, "    UdfSpec {{");
        let _ = writeln!(out, "        c_name: {:?},", udf.record.c_name);
        let _ = writeln!(out, "        excel_name: {:?},", udf.record.excel_name);
        let _ = writeln!(out, "        type_text: {:?},", udf.record.type_text);
        let _ = writeln!(out, "        arg_names: {:?},", arg_names_joined);
        let _ = writeln!(out, "        category: {:?},", udf.record.category);
        let _ = writeln!(
            out,
            "        function_help: {:?},",
            udf.record.function_help
        );
        let _ = writeln!(out, "        arg_helps: &[{helps_joined}],");
        let _ = writeln!(out, "    }},");
    }
    let _ = writeln!(out, "];");
    let _ = writeln!(out);

    // Lifecycle exports.
    let _ = writeln!(
        out,
        r#"#[unsafe(no_mangle)]
pub extern "system" fn xlAutoOpen() -> i32 {{
    match xll_abi::register_udfs(UDF_SPECS) {{
        Ok(_) => 1,
        Err(_) => 0,
    }}
}}

#[unsafe(no_mangle)]
pub extern "system" fn xlAutoClose() -> i32 {{
    let _ = xll_abi::unregister_all();
    1
}}

#[unsafe(no_mangle)]
pub extern "system" fn xlAutoRemove() -> i32 {{
    let _ = xll_abi::unregister_all();
    1
}}

#[unsafe(no_mangle)]
pub unsafe extern "system" fn xlAutoFree12(px_free: *mut Xloper12) {{
    unsafe {{ xll_abi::free_dll_xloper(px_free) }};
}}

#[unsafe(no_mangle)]
pub extern "system" fn xlAddInManagerInfo12(px_action: *const Xloper12) -> *mut Xloper12 {{
    xll_abi::addin_manager_info(px_action, ADDIN_DISPLAY_NAME)
}}
"#
    );

    for udf in planned {
        let args_sig = (0..udf.param_count)
            .map(|i| format!("arg{i}: *const Xloper12"))
            .collect::<Vec<_>>()
            .join(", ");
        let _ = writeln!(out, "#[unsafe(no_mangle)]");
        let _ = writeln!(
            out,
            "pub extern \"system\" fn {}({args_sig}) -> *mut Xloper12 {{",
            udf.record.c_name
        );
        out.push_str(&udf.rust_fn_body);
        let _ = writeln!(out, "}}");
        let _ = writeln!(out);
    }

    out
}
