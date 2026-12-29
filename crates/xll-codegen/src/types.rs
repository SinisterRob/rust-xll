//! Excel-mappable Rust type classification over `syn::Type`.

use syn::{GenericArgument, PathArguments, Type};

use crate::config::XllConfig;
use crate::error::CodegenError;
use crate::inspect::{CrateIndex, InspectedStruct};

/// Supported scalar Rust primitives.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ScalarType {
    /// `f64`
    F64,
    /// `i64`
    I64,
    /// `i32`
    I32,
    /// `u32`
    U32,
    /// `u64`
    U64,
    /// `usize`
    Usize,
    /// `bool`
    Bool,
    /// `String`
    String,
}

impl ScalarType {
    /// Human-readable Excel Function Wizard type hint.
    #[must_use]
    pub const fn wizard_hint(self) -> &'static str {
        match self {
            Self::F64 => "number",
            Self::I64 | Self::I32 | Self::U32 | Self::U64 | Self::Usize => "integer",
            Self::Bool => "boolean",
            Self::String => "text",
        }
    }
}

/// Supported parameter type kinds across the Excel ABI boundary.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ParamType {
    /// Scalar primitive.
    Scalar(ScalarType),
    /// Borrowed string slice (`&str`).
    StrRef,
    /// 1D slice (`&[f64]`).
    SliceF64,
    /// Owned 1D vector (`Vec<f64>`).
    VecF64,
    /// 1D integer slice (`&[usize]`).
    SliceUsize,
    /// Owned 1D integer vector (`Vec<usize>`).
    VecUsize,
    /// 2D grid mapped through a configured `grid_adapters` entry.
    GridAdapter {
        /// Key into `XllConfig::grid_adapters`.
        adapter_key: String,
        /// Whether the Rust function parameter expects `&Adapter` vs owned `Adapter`.
        pass_by_ref: bool,
    },
    /// Enum mapped from an Excel text label through `enum_adapters`.
    EnumAdapter {
        /// Key into `XllConfig::enum_adapters`.
        adapter_key: String,
    },
    /// Flat scalar config struct expanded into positional Excel arguments via `struct_adapters`.
    StructAdapter {
        /// Key into `XllConfig::struct_adapters`.
        adapter_key: String,
        /// Whether the Rust function expects `&Adapter` vs owned `Adapter`.
        pass_by_ref: bool,
    },
    /// Opaque handle input (`&T` for a known public struct in the target crate).
    HandleInput {
        /// Crate-relative Rust path to the struct (`"ldf::DevelopmentFactors"`).
        struct_rust_path: String,
    },
    /// Optional parameter (`Option<T>`).
    Option(Box<ParamType>),
}

impl ParamType {
    /// Human-readable Excel Function Wizard type hint.
    #[must_use]
    pub fn wizard_hint(&self) -> String {
        match self {
            Self::Scalar(s) => s.wizard_hint().to_string(),
            Self::StrRef => "text".to_string(),
            Self::SliceF64 | Self::VecF64 => "1D numeric range".to_string(),
            Self::SliceUsize | Self::VecUsize => "1D integer range".to_string(),
            Self::GridAdapter { adapter_key, .. } => format!("2D range ({adapter_key})"),
            Self::EnumAdapter { adapter_key } => format!("enum text ({adapter_key})"),
            Self::StructAdapter { adapter_key, .. } => format!("config ({adapter_key})"),
            Self::HandleInput { struct_rust_path } => format!("handle ({struct_rust_path})"),
            Self::Option(inner) => format!("optional {}", inner.wizard_hint()),
        }
    }
}

/// Supported field type on a returned Rust struct.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum FieldValueType {
    /// Scalar field.
    Scalar(ScalarType),
    /// `Vec<f64>` column.
    VecF64,
    /// `Vec<usize>` column.
    VecUsize,
}

/// Resolved return field ready for spill or handle-getter emission.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ResolvedField {
    /// Rust struct field identifier.
    pub name: String,
    /// Classified Excel-mappable type.
    pub ty: FieldValueType,
    /// Doc comment summary.
    pub doc_summary: String,
}

/// Supported return value kinds (inside optional `Result` / `Option` wrappers).
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum BaseReturnType {
    /// Single scalar value.
    Scalar(ScalarType),
    /// 1D `Vec<f64>` dynamic-array spill.
    VecF64,
    /// 1D `Vec<usize>` dynamic-array spill.
    VecUsize,
    /// Public named-field struct from the target crate.
    Struct {
        /// Crate-relative path to the struct (`"mack::Mack"`).
        rust_path: String,
        /// Short struct identifier.
        ident: String,
        /// All Excel-mappable public fields in declaration order.
        fields: Vec<ResolvedField>,
    },
}

/// Top-level return type wrapper.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ReturnSpec {
    /// Whether the Rust function returns `Result<T, E>`.
    pub is_result: bool,
    /// Whether the inner return type is `Option<T>`.
    pub is_option: bool,
    /// Underlying Excel-mappable value type.
    pub base: BaseReturnType,
}

/// Classify a Rust parameter type according to the Excel ABI algebra and configured adapters.
pub fn classify_param(
    ty: &Type,
    config: &XllConfig,
    index: &CrateIndex,
    module_hint: &str,
    fn_path: &str,
    param_name: &str,
) -> Result<ParamType, CodegenError> {
    let unsupported = || CodegenError::UnsupportedType {
        function: fn_path.to_owned(),
        context: format!("parameter '{param_name}'"),
        ty: render_type(ty),
    };
    let (inner, pass_by_ref) = match ty {
        Type::Reference(r) if r.mutability.is_none() => (r.elem.as_ref(), true),
        _ => (ty, false),
    };
    if let Type::Slice(slice) = inner {
        return match (pass_by_ref, classify_scalar(&slice.elem)) {
            (true, Some(ScalarType::F64)) => Ok(ParamType::SliceF64),
            (true, Some(ScalarType::Usize)) => Ok(ParamType::SliceUsize),
            _ => Err(unsupported()),
        };
    }
    let Type::Path(tp) = inner else {
        return Err(unsupported());
    };
    let ident = last_ident(tp);
    if pass_by_ref {
        if ident == "str" {
            return Ok(ParamType::StrRef);
        }
    } else if let Some(scalar) = classify_scalar(inner) {
        return Ok(ParamType::Scalar(scalar));
    } else if ident == "Vec" {
        return match first_generic_type(tp).and_then(classify_scalar) {
            Some(ScalarType::F64) => Ok(ParamType::VecF64),
            Some(ScalarType::Usize) => Ok(ParamType::VecUsize),
            _ => Err(unsupported()),
        };
    } else if ident == "Option" {
        let arg = first_generic_type(tp).ok_or_else(unsupported)?;
        let kind = classify_param(arg, config, index, module_hint, fn_path, param_name)?;
        // The optional parser consumes one Excel argument and owns its backing storage.
        return match kind {
            ParamType::Scalar(_)
            | ParamType::StrRef
            | ParamType::SliceF64
            | ParamType::VecF64
            | ParamType::SliceUsize
            | ParamType::VecUsize => Ok(ParamType::Option(Box::new(kind))),
            _ => Err(unsupported()),
        };
    }
    if config.grid_adapters.contains_key(&ident) {
        return Ok(ParamType::GridAdapter {
            adapter_key: ident,
            pass_by_ref,
        });
    }
    if !pass_by_ref && config.enum_adapters.contains_key(&ident) {
        return Ok(ParamType::EnumAdapter { adapter_key: ident });
    }
    if config.struct_adapters.contains_key(&ident) {
        return Ok(ParamType::StructAdapter {
            adapter_key: ident,
            pass_by_ref,
        });
    }
    if pass_by_ref {
        if let Some(st) = index.resolve_struct(&render_type(inner), module_hint) {
            return Ok(ParamType::HandleInput {
                struct_rust_path: st.rust_path.clone(),
            });
        }
    }
    Err(unsupported())
}

/// Classify a Rust function's return type.
pub fn classify_return(
    ty: Option<&Type>,
    index: &CrateIndex,
    module_hint: &str,
    fn_path: &str,
) -> Result<ReturnSpec, CodegenError> {
    let Some(ty) = ty else {
        return Err(CodegenError::UnsupportedType {
            function: fn_path.to_string(),
            context: "return type".to_string(),
            ty: "()".to_string(),
        });
    };

    let ok = wrapped_type(ty, "Result");
    let inner = ok.unwrap_or(ty);
    let some = wrapped_type(inner, "Option");
    Ok(ReturnSpec {
        is_result: ok.is_some(),
        is_option: some.is_some(),
        base: classify_base_return(some.unwrap_or(inner), index, module_hint, fn_path)?,
    })
}

fn wrapped_type<'a>(ty: &'a Type, wrapper: &str) -> Option<&'a Type> {
    let Type::Path(path) = ty else { return None };
    if path.path.segments.last()?.ident == wrapper {
        first_generic_type(path)
    } else {
        None
    }
}

fn classify_base_return(
    ty: &Type,
    index: &CrateIndex,
    module_hint: &str,
    fn_path: &str,
) -> Result<BaseReturnType, CodegenError> {
    match classify_field_type(ty) {
        Some(FieldValueType::Scalar(sc)) => return Ok(BaseReturnType::Scalar(sc)),
        Some(FieldValueType::VecF64) => return Ok(BaseReturnType::VecF64),
        Some(FieldValueType::VecUsize) => return Ok(BaseReturnType::VecUsize),
        None => {}
    }
    let full_path = render_type(ty);
    if !matches!(ty, Type::Path(_)) || wrapped_type(ty, "Vec").is_some() {
        return Err(CodegenError::UnsupportedType {
            function: fn_path.to_owned(),
            context: "return type".into(),
            ty: full_path,
        });
    }
    let st = index
        .resolve_struct(&full_path, module_hint)
        .ok_or_else(|| CodegenError::StructNotFound {
            function: fn_path.to_owned(),
            struct_name: full_path,
        })?;
    Ok(BaseReturnType::Struct {
        rust_path: st.rust_path.clone(),
        ident: st.ident.clone(),
        fields: resolve_struct_fields(st),
    })
}

fn resolve_struct_fields(st: &InspectedStruct) -> Vec<ResolvedField> {
    let mut out = Vec::new();
    for f in &st.fields {
        if let Some(ft) = classify_field_type(&f.ty) {
            out.push(ResolvedField {
                name: f.name.clone(),
                ty: ft,
                doc_summary: f.doc_summary.clone(),
            });
        }
    }
    out
}

fn classify_field_type(ty: &Type) -> Option<FieldValueType> {
    if let Some(scalar) = classify_scalar(ty) {
        return Some(FieldValueType::Scalar(scalar));
    }
    match classify_scalar(wrapped_type(ty, "Vec")?)? {
        ScalarType::F64 => Some(FieldValueType::VecF64),
        ScalarType::Usize => Some(FieldValueType::VecUsize),
        _ => None,
    }
}

fn classify_scalar(ty: &Type) -> Option<ScalarType> {
    let Type::Path(tp) = ty else {
        return None;
    };
    if tp.qself.is_some() {
        return None;
    }
    parse_scalar_type_name(&last_ident(tp))
}

pub(crate) fn parse_scalar_type_name(name: &str) -> Option<ScalarType> {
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

fn last_ident(tp: &syn::TypePath) -> String {
    tp.path
        .segments
        .last()
        .map(|s| s.ident.to_string())
        .unwrap_or_default()
}

fn first_generic_type(tp: &syn::TypePath) -> Option<&Type> {
    let seg = tp.path.segments.last()?;
    let PathArguments::AngleBracketed(args) = &seg.arguments else {
        return None;
    };
    for arg in &args.args {
        if let GenericArgument::Type(ty) = arg {
            return Some(ty);
        }
    }
    None
}

/// Render a `syn::Type` concisely for error diagnostics.
#[must_use]
pub fn render_type(ty: &Type) -> String {
    match ty {
        Type::Path(tp) => tp
            .path
            .segments
            .iter()
            .map(|s| s.ident.to_string())
            .collect::<Vec<_>>()
            .join("::"),
        Type::Reference(r) => {
            if r.mutability.is_some() {
                format!("&mut {}", render_type(&r.elem))
            } else {
                format!("&{}", render_type(&r.elem))
            }
        }
        Type::Slice(s) => format!("[{}]", render_type(&s.elem)),
        _ => "<complex type>".to_string(),
    }
}
