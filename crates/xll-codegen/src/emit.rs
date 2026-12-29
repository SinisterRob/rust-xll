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
    classify_param, classify_return, parse_scalar_type_name,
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
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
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
    // Preserve mtimes so Cargo can reuse an unchanged wrapper in a shared target directory.
    if fs::read(path).is_ok_and(|old| old == content.as_bytes()) {
        return Ok(());
    }
    fs::write(path, content).map_err(|source| CodegenError::Io {
        path: path.to_path_buf(),
        source,
    })
}

/// Excel arguments can outnumber Rust parameters when a struct is flattened.
#[derive(Default)]
struct Inputs {
    names: Vec<String>,
    helps: Vec<String>,
    args: Vec<String>,
    code: String,
}

struct PlannedUdf {
    record: ExportedUdfRecord,
    arg_helps: Vec<String>,
    rust_fn_body: String,
}

/// How a generated wrapper crate should depend on `xll-abi`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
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
    let mut names = config.validate_names()?;

    let mut planned: Vec<PlannedUdf> = Vec::new();

    for exp in &config.exports {
        let inspected =
            index
                .functions
                .get(&exp.rust_path)
                .ok_or_else(|| CodegenError::FunctionNotFound {
                    crate_name: config.target.crate_name.clone(),
                    rust_path: exp.rust_path.clone(),
                })?;

        let mut inputs = Inputs::default();
        let blank_policy = exp
            .blank_policy
            .unwrap_or(config.addin.default_blank_policy);
        for p in &inspected.params {
            let kind = classify_param(
                &p.ty,
                config,
                index,
                &inspected.module_path,
                &exp.rust_path,
                &p.name,
            )?;
            inputs.push(config, exp, &p.name, &kind, blank_policy)?;
        }
        let ret_spec = classify_return(
            inspected.return_type.as_ref(),
            index,
            &inspected.module_path,
            &exp.rust_path,
        )?;

        let thread_safe = exp.thread_safe.unwrap_or(config.addin.thread_safe);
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

        let record = ExportedUdfRecord {
            c_name: config.resolve_c_name(exp),
            excel_name: config.resolve_excel_name(exp),
            type_text: build_type_text(inputs.names.len(), thread_safe),
            arg_names: inputs.names,
            category: exp
                .category
                .clone()
                .unwrap_or_else(|| config.addin.category.clone()),
            function_help: help,
            rust_source: format!("{}::{}", config.target.crate_name, exp.rust_path),
        };
        let (body, handle_getters) =
            emit_udf_body(config, exp, &record, &ret_spec, inputs.code, &inputs.args)?;
        planned.push(PlannedUdf {
            record,
            arg_helps: inputs.helps,
            rust_fn_body: body,
        });
        for getter in handle_getters {
            names.insert(&getter.record.excel_name, &getter.record.c_name)?;
            planned.push(getter);
        }
    }

    let cargo_toml = emit_cargo_toml(config, target_crate_abs, xll_abi);
    let build_rs = emit_build_rs();

    let expected_pe_exports: Vec<_> = names.symbols.into_iter().collect();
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
    // Q describes both the XLOPER12 return value and each argument.
    let mut s = "Q".repeat(n_args + 1);
    if thread_safe {
        s.push('$');
    }
    s
}

fn emit_udf_body(
    config: &XllConfig,
    exp: &ExportSpec,
    record: &ExportedUdfRecord,
    ret_spec: &ReturnSpec,
    inputs: String,
    args: &[String],
) -> Result<(String, Vec<PlannedUdf>), CodegenError> {
    let error_mode_expr = error_mode_tokens(config.addin.error_mode);
    let vector_orientation = exp
        .vector_orientation
        .unwrap_or(config.addin.default_vector_orientation);
    let mut body = format!(
        "    xll_abi::catch_udf({error_mode_expr}, || -> Result<xll_abi::OwnedXloper12, xll_abi::AbiError> {{\n{inputs}"
    );
    let fn_call = format!("{}({})", record.rust_source, args.join(", "));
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
                    let _ = writeln!(body, "        let rows = vec![");
                    let mut has_scalar = false;
                    for f in selected {
                        if let FieldValueType::Scalar(sc) = f.ty {
                            has_scalar = true;
                            let value = emit_scalar_to_xloper(sc, &format!("result.{}", f.name));
                            let _ = writeln!(body, "            ({:?}, {value}),", f.name);
                        }
                    }
                    if !has_scalar && exp.return_mode != ReturnMode::Table {
                        return Err(CodegenError::InvalidStructField {
                            function: exp.rust_path.clone(),
                            struct_name: ident.clone(),
                            field: "*".to_string(),
                            reason: "key_value mode requires at least one scalar field".to_string(),
                        });
                    }
                    let _ = writeln!(
                        body,
                        "        ];\n        xll_abi::convert::to_xloper_key_value_table(rows)"
                    );
                }
                ReturnMode::Table | ReturnMode::Auto => {
                    let _ = writeln!(body, "        let mut columns = Vec::new();");
                    let mut headers = Vec::new();
                    for f in selected {
                        let convert = match f.ty {
                            FieldValueType::VecF64 => "to_xloper_f64_table_cell",
                            FieldValueType::VecUsize => "to_xloper_usize",
                            FieldValueType::Scalar(_) => continue,
                        };
                        headers.push(format!("{:?}", f.name));
                        let _ = writeln!(
                            body,
                            "        columns.push(result.{}.iter().map(|&v| xll_abi::convert::{convert}(v)).collect());",
                            f.name
                        );
                    }
                    let labels = if exp.headers {
                        format!("Some(&[{}])", headers.join(", "))
                    } else {
                        "None".into()
                    };
                    let _ = writeln!(
                        body,
                        "        xll_abi::convert::to_xloper_column_table({labels}, columns)"
                    );
                }
                ReturnMode::Handle => {
                    let _ = writeln!(
                        body,
                        "        let handle_key = xll_abi::handles::insert({:?}, result);",
                        config.addin.handle_prefix
                    );
                    let _ = writeln!(body, "        xll_abi::convert::to_xloper_str(&handle_key)");

                    let c_name = &record.c_name;
                    let excel_name = &record.excel_name;
                    let full_struct_path = format!("{}::{rust_path}", config.target.crate_name);
                    for f in &selected {
                        let getter_c = format!("{c_name}_{}", sanitize_ident(&f.name));
                        let getter_excel = format!("{excel_name}.{}", f.name.to_ascii_uppercase());
                        let getter_help = if f.doc_summary.is_empty() {
                            format!("Extract field '{}' from {} handle.", f.name, ident)
                        } else {
                            f.doc_summary.clone()
                        };
                        let ret_expr =
                            emit_field_to_xloper(f, &format!("obj.{}", f.name), orient_expr);
                        let g_body = format!(
                            r#"    xll_abi::catch_udf({error_mode_expr}, || -> Result<xll_abi::OwnedXloper12, xll_abi::AbiError> {{
        let key = xll_abi::convert::from_xloper_string(arg0, "handle")?;
        let obj = xll_abi::handles::get::<{full_struct_path}>(&key, {ident:?})?;
        {ret_expr}
    }})
"#
                        );
                        getters.push(PlannedUdf {
                            record: ExportedUdfRecord {
                                c_name: getter_c,
                                excel_name: getter_excel,
                                type_text: build_type_text(
                                    1,
                                    exp.thread_safe.unwrap_or(config.addin.thread_safe),
                                ),
                                arg_names: vec!["handle".to_string()],
                                category: record.category.clone(),
                                function_help: getter_help,
                                rust_source: format!("{full_struct_path}::{}", f.name),
                            },
                            arg_helps: vec![format!("Object handle returned by {excel_name}")],
                            rust_fn_body: g_body,
                        });
                    }
                }
            }
        }
    }

    let _ = writeln!(body, "    }})");
    Ok((body, getters))
}

fn select_struct_fields<'a>(
    exp: &ExportSpec,
    struct_ident: &str,
    available: &'a [ResolvedField],
) -> Result<Vec<&'a ResolvedField>, CodegenError> {
    if exp.return_mode == ReturnMode::Field || exp.fields.is_empty() {
        return Ok(available.iter().collect());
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
        selected.push(found);
    }
    Ok(selected)
}

fn resolve_return_mode(mode: ReturnMode, selected: &[&ResolvedField]) -> ReturnMode {
    match mode {
        ReturnMode::Auto | ReturnMode::Table
            if selected
                .iter()
                .all(|f| matches!(f.ty, FieldValueType::Scalar(_))) =>
        {
            ReturnMode::KeyValue
        }
        ReturnMode::Auto => ReturnMode::Table,
        _ => mode,
    }
}

impl Inputs {
    fn push(
        &mut self,
        config: &XllConfig,
        exp: &ExportSpec,
        name: &str,
        kind: &ParamType,
        blank_policy: BlankPolicyConfig,
    ) -> Result<(), CodegenError> {
        let arg_start = self.names.len();
        let val_ident = format!("val_{}", self.args.len());
        let raw_ident = format!("arg{arg_start}");
        let body = &mut self.code;
        self.args.push(param_call_expr(kind, &val_ident));
        if !matches!(kind, ParamType::StructAdapter { .. }) {
            self.names.push(name.to_owned());
            if !matches!(kind, ParamType::EnumAdapter { .. }) {
                self.helps.push(format!("{name} ({})", kind.wizard_hint()));
            }
        }
        // classify_param resolves each adapter key against this same configuration.
        match kind {
            ParamType::Scalar(_)
            | ParamType::StrRef
            | ParamType::SliceF64
            | ParamType::VecF64
            | ParamType::SliceUsize
            | ParamType::VecUsize
            | ParamType::Option(_) => {
                let bp = blank_policy_tokens(blank_policy);
                let (kind, optional) = match kind {
                    ParamType::Option(inner) => (inner.as_ref(), true),
                    other => (other, false),
                };
                let parser = match kind {
                    ParamType::Scalar(sc) => scalar_parser_fn(*sc),
                    ParamType::StrRef => scalar_parser_fn(ScalarType::String),
                    ParamType::SliceUsize | ParamType::VecUsize => {
                        "xll_abi::convert::from_xloper_vec_usize"
                    }
                    ParamType::SliceF64 | ParamType::VecF64 => {
                        "xll_abi::convert::from_xloper_vec_f64"
                    }
                    _ => {
                        return Err(CodegenError::InvalidConfig(format!(
                            "unsupported optional argument '{name}'"
                        )));
                    }
                };
                let args = format!("{raw_ident}, {:?}", name);
                let numeric_range = matches!(kind, ParamType::SliceF64 | ParamType::VecF64);
                let call = match (optional, numeric_range) {
                    (true, true) => format!(
                        "xll_abi::convert::from_xloper_option({args}, |p, a| {parser}(p, a, {bp}))"
                    ),
                    (true, false) => {
                        format!("xll_abi::convert::from_xloper_option({args}, {parser})")
                    }
                    (false, true) => format!("{parser}({args}, {bp})"),
                    (false, false) => format!("{parser}({args})"),
                };
                let _ = writeln!(body, "        let {val_ident} = {call}?;");
            }
            ParamType::GridAdapter { adapter_key, .. } => {
                let adapter = &config.grid_adapters[adapter_key];
                let grid_bp = blank_policy_tokens(adapter.blank_policy.unwrap_or(blank_policy));
                let _ = writeln!(
                    body,
                    "        let {val_ident}_grid = xll_abi::convert::from_xloper_grid2d({raw_ident}, {:?}, {grid_bp})?;",
                    name
                );
                let borrow = if adapter.borrowed_slice { "&" } else { "" };
                let _ = writeln!(
                    body,
                    "        let {val_ident} = {} {{ {}: {val_ident}_grid.rows, {}: {val_ident}_grid.cols, {}: {borrow}{val_ident}_grid.data }};",
                    adapter.rust_path, adapter.rows_field, adapter.cols_field, adapter.data_field
                );
            }
            ParamType::EnumAdapter { adapter_key } => {
                let adapter = &config.enum_adapters[adapter_key];
                let path = &adapter.rust_path;
                let choices = adapter
                    .variants
                    .keys()
                    .map(String::as_str)
                    .collect::<Vec<_>>()
                    .join("|");
                let indent = if let Some(default) = &adapter.default_variant {
                    self.helps
                        .push(format!("{name} (optional: {choices}; default {default})"));
                    let _ = writeln!(body,
                        "        let {val_ident}_raw = xll_abi::convert::from_xloper_option({raw_ident}, {name:?}, xll_abi::convert::from_xloper_string)?;
        let {val_ident} = match {val_ident}_raw {{
            None => {path}::{default},
            Some(label) => match label.trim().to_ascii_lowercase().as_str() {{"
                    );
                    "                "
                } else {
                    self.helps.push(format!("{name} ({choices})"));
                    let _ = writeln!(body,
                        "        let {val_ident}_raw = xll_abi::convert::from_xloper_string({raw_ident}, {name:?})?;
        let {val_ident} = match {val_ident}_raw.trim().to_ascii_lowercase().as_str() {{"
                    );
                    "            "
                };
                for (label, variant) in &adapter.variants {
                    let _ = writeln!(
                        body,
                        "{indent}{:?} => {path}::{variant},",
                        label.to_ascii_lowercase()
                    );
                }
                let _ = writeln!(
                    body,
                    "{indent}other => return Err(xll_abi::AbiError::DomainError(format!(\"unknown {} value '{{other}}' for argument '{}'\"))),",
                    adapter_key, name
                );
                if adapter.default_variant.is_some() {
                    let _ = writeln!(body, "            }},");
                }
                let _ = writeln!(body, "        }};");
            }
            ParamType::StructAdapter { adapter_key, .. } => {
                let adapter = &config.struct_adapters[adapter_key];
                let mut field_inits = Vec::with_capacity(adapter.fields.len());
                for (offset, field) in adapter.fields.iter().enumerate() {
                    let arg_var = format!("arg{}", arg_start + offset);
                    let f_var = format!("{val_ident}_f{offset}");
                    let sc = parse_scalar_type_name(&field.ty).ok_or_else(|| {
                        CodegenError::UnsupportedType {
                            function: exp.rust_path.clone(),
                            context: format!("struct_adapter.{adapter_key}.{}", field.name),
                            ty: field.ty.clone(),
                        }
                    })?;
                    let parser = scalar_parser_fn(sc);
                    let hint = sc.wizard_hint();
                    self.names.push(field.name.clone());
                    if let Some(default) = &field.default {
                        self.helps.push(format!(
                            "{} (optional {hint}, default {default})",
                            field.name
                        ));
                        let _ = writeln!(
                            body,
                            "        let {f_var} = xll_abi::convert::from_xloper_option({arg_var}, {:?}, {parser})?.unwrap_or({default});",
                            field.name
                        );
                    } else {
                        self.helps.push(format!("{} ({hint})", field.name));
                        let _ = writeln!(
                            body,
                            "        let {f_var} = {parser}({arg_var}, {:?})?;",
                            field.name
                        );
                    }
                    field_inits.push(format!("{}: {f_var}", field.name));
                }
                let _ = writeln!(
                    body,
                    "        let {val_ident} = {} {{ {} }};",
                    adapter.rust_path,
                    field_inits.join(", ")
                );
            }
            ParamType::HandleInput { struct_rust_path } => {
                let full_ty = format!("{}::{struct_rust_path}", config.target.crate_name);
                let _ = writeln!(
                    body,
                    "        let {val_ident}_key = xll_abi::convert::from_xloper_string({raw_ident}, {name:?})?;
        let {val_ident} = xll_abi::handles::get::<{full_ty}>(&{val_ident}_key, {struct_rust_path:?})?;"
                );
            }
        }
        Ok(())
    }
}

fn param_call_expr(kind: &ParamType, val_ident: &str) -> String {
    match kind {
        ParamType::StrRef => format!("{val_ident}.as_str()"),
        ParamType::SliceF64 | ParamType::SliceUsize => format!("{val_ident}.as_slice()"),
        ParamType::GridAdapter {
            pass_by_ref: true, ..
        }
        | ParamType::StructAdapter {
            pass_by_ref: true, ..
        } => format!("&{val_ident}"),
        ParamType::HandleInput { .. } => format!("{val_ident}.as_ref()"),
        ParamType::Option(inner)
            if matches!(
                **inner,
                ParamType::StrRef | ParamType::SliceF64 | ParamType::SliceUsize
            ) =>
        {
            format!("{val_ident}.as_deref()")
        }
        _ => val_ident.to_owned(),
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
        format!(", features = {:?}", config.target.features)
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
    let mut out = format!(
        r#"//! Generated automatically by rust-xll. Do not edit manually.
#![allow(clippy::all)]
#![allow(unused_variables)]
#![allow(dead_code)]

use xll_abi::{{UdfSpec, Xloper12}};

const ADDIN_DISPLAY_NAME: &str = {:?};

/// Static Excel UDF registration table.
pub const UDF_SPECS: &[UdfSpec] = &[
"#,
        config.addin.display_name
    );
    for udf in planned {
        let record = &udf.record;
        let _ = writeln!(
            out,
            r#"    UdfSpec {{
        c_name: {:?},
        excel_name: {:?},
        type_text: {:?},
        arg_names: {:?},
        category: {:?},
        function_help: {:?},
        arg_helps: &{:?},
    }},"#,
            record.c_name,
            record.excel_name,
            record.type_text,
            record.arg_names.join(", "),
            record.category,
            record.function_help,
            udf.arg_helps
        );
    }
    out.push_str("];\n\n");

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
        let args_sig = (0..udf.record.arg_names.len())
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
