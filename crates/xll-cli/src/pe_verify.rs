//! Pure-Rust PE32+ (64-bit Windows DLL) export-table parser and offline `.xll` verifier.
//!
//! Validates compiled `.xll` binaries natively on Linux without requiring Windows
//! or external binutils: checks MZ/PE headers, AMD64 machine type (`0x8664`),
//! `IMAGE_FILE_DLL` characteristic (`0x2000`), PE32+ magic (`0x020B`), and every
//! exported symbol name in the PE export directory.

use std::collections::BTreeSet;
use std::fs;
use std::path::Path;

use serde::{Deserialize, Serialize};
use xll_codegen::LIFECYCLE_EXPORTS;

use crate::error::CliError;

const IMAGE_FILE_MACHINE_AMD64: u16 = 0x8664;
const IMAGE_FILE_DLL: u16 = 0x2000;
const PE32_PLUS_MAGIC: u16 = 0x020B;

/// Summary extracted from a PE32+ binary's headers, export directory, and import directory.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PeExportReport {
    /// COFF machine constant (`0x8664` for 64-bit x86_64).
    pub machine: u16,
    /// `true` if the `IMAGE_FILE_DLL` characteristic bit is set.
    pub is_dll: bool,
    /// `true` if Optional Header magic is PE32+ (`0x020B`).
    pub is_pe32_plus: bool,
    /// Internal DLL name recorded in the export directory.
    pub dll_name: String,
    /// Exported symbol names sorted lexicographically.
    pub exports: Vec<String>,
    /// Imported Windows DLL names sorted lexicographically.
    #[serde(default)]
    pub imports: Vec<String>,
}

/// Parse a PE32+ file from disk and extract its header metadata and export names.
pub fn inspect_pe_exports(path: &Path) -> Result<PeExportReport, CliError> {
    let bytes = fs::read(path).map_err(|source| CliError::Io {
        path: path.to_path_buf(),
        source,
    })?;
    parse_pe_exports_bytes(&bytes).map_err(|reason| CliError::PeVerificationFailed {
        path: path.to_path_buf(),
        reason,
    })
}

/// Verify that `path` is a valid 64-bit Windows DLL exporting all mandatory
/// Excel XLL lifecycle symbols plus every symbol in `required_exports`.
pub fn verify_xll_binary(
    path: &Path,
    required_exports: &[String],
) -> Result<PeExportReport, CliError> {
    let report = inspect_pe_exports(path)?;

    if report.machine != IMAGE_FILE_MACHINE_AMD64 {
        return Err(CliError::PeVerificationFailed {
            path: path.to_path_buf(),
            reason: format!(
                "expected AMD64 machine 0x{IMAGE_FILE_MACHINE_AMD64:04X}, got 0x{:04X}",
                report.machine
            ),
        });
    }
    if !report.is_dll {
        return Err(CliError::PeVerificationFailed {
            path: path.to_path_buf(),
            reason: "IMAGE_FILE_DLL characteristic bit is not set".to_string(),
        });
    }
    if !report.is_pe32_plus {
        return Err(CliError::PeVerificationFailed {
            path: path.to_path_buf(),
            reason: "binary is not PE32+ (64-bit)".to_string(),
        });
    }

    let present: BTreeSet<&str> = report.exports.iter().map(String::as_str).collect();
    let mut missing = Vec::new();
    for sym in LIFECYCLE_EXPORTS {
        if !present.contains(*sym) {
            missing.push((*sym).to_string());
        }
    }
    for sym in required_exports {
        if !present.contains(sym.as_str()) {
            missing.push(sym.clone());
        }
    }
    missing.sort();
    missing.dedup();

    if !missing.is_empty() {
        return Err(CliError::PeVerificationFailed {
            path: path.to_path_buf(),
            reason: format!("missing required PE exports: {}", missing.join(", ")),
        });
    }

    Ok(report)
}

#[derive(Debug, Clone, Copy)]
struct Section {
    virtual_address: u32,
    virtual_size: u32,
    raw_offset: u32,
    raw_size: u32,
}

impl Section {
    fn contains_rva(&self, rva: u32) -> bool {
        let span = self.virtual_size.max(self.raw_size);
        rva >= self.virtual_address && rva < self.virtual_address.saturating_add(span)
    }

    fn rva_to_offset(&self, rva: u32) -> Option<usize> {
        let delta = rva.checked_sub(self.virtual_address)?;
        if delta >= self.raw_size {
            return None;
        }
        usize::try_from(self.raw_offset.checked_add(delta)?).ok()
    }
}

/// Parse raw PE32+ bytes and extract all named exports.
pub fn parse_pe_exports_bytes(bytes: &[u8]) -> Result<PeExportReport, String> {
    if bytes.len() < 0x40 || &bytes[0..2] != b"MZ" {
        return Err("missing MZ DOS header".to_string());
    }
    let pe_offset = read_u32(bytes, 0x3C)? as usize;
    let sig = bytes
        .get(pe_offset..pe_offset.saturating_add(4))
        .ok_or_else(|| "PE signature offset out of bounds".to_string())?;
    if sig != b"PE\0\0" {
        return Err("invalid PE\\0\\0 signature".to_string());
    }

    let coff_offset = pe_offset + 4;
    let machine = read_u16(bytes, coff_offset)?;
    let num_sections = read_u16(bytes, coff_offset + 2)? as usize;
    let opt_header_size = read_u16(bytes, coff_offset + 16)? as usize;
    let characteristics = read_u16(bytes, coff_offset + 18)?;
    let is_dll = (characteristics & IMAGE_FILE_DLL) != 0;

    let opt_offset = coff_offset + 20;
    if opt_header_size < 120 || opt_offset + opt_header_size > bytes.len() {
        return Err("optional header truncated or too small for PE32+".to_string());
    }
    let magic = read_u16(bytes, opt_offset)?;
    let is_pe32_plus = magic == PE32_PLUS_MAGIC;
    if !is_pe32_plus {
        return Ok(PeExportReport {
            machine,
            is_dll,
            is_pe32_plus,
            dll_name: String::new(),
            exports: Vec::new(),
            imports: Vec::new(),
        });
    }

    // PE32+ NumberOfRvaAndSizes is at OptionalHeader + 108 (0x6C);
    // DataDirectory[0] (Export Table) at + 112 (0x70), DataDirectory[1] (Import Table) at + 120 (0x78).
    let num_data_dirs = read_u32(bytes, opt_offset + 108)?;
    if num_data_dirs == 0 {
        return Ok(PeExportReport {
            machine,
            is_dll,
            is_pe32_plus,
            dll_name: String::new(),
            exports: Vec::new(),
            imports: Vec::new(),
        });
    }
    let export_rva = read_u32(bytes, opt_offset + 112)?;
    let export_size = read_u32(bytes, opt_offset + 116)?;
    let (import_rva, import_size) = if num_data_dirs >= 2 && opt_header_size >= 128 {
        (
            read_u32(bytes, opt_offset + 120)?,
            read_u32(bytes, opt_offset + 124)?,
        )
    } else {
        (0, 0)
    };

    let sec_table_offset = opt_offset + opt_header_size;
    let mut sections = Vec::with_capacity(num_sections);
    for idx in 0..num_sections {
        let base = sec_table_offset + idx * 40;
        if base + 40 > bytes.len() {
            return Err("section header table out of bounds".to_string());
        }
        sections.push(Section {
            virtual_size: read_u32(bytes, base + 8)?,
            virtual_address: read_u32(bytes, base + 12)?,
            raw_size: read_u32(bytes, base + 16)?,
            raw_offset: read_u32(bytes, base + 20)?,
        });
    }

    let imports = parse_import_dlls(bytes, &sections, import_rva, import_size)?;

    if export_rva == 0 || export_size == 0 {
        return Ok(PeExportReport {
            machine,
            is_dll,
            is_pe32_plus,
            dll_name: String::new(),
            exports: Vec::new(),
            imports,
        });
    }

    let export_dir_off = rva_to_file_offset(&sections, export_rva)
        .ok_or_else(|| format!("could not map export directory RVA 0x{export_rva:08X}"))?;
    let name_rva = read_u32(bytes, export_dir_off + 12)?;
    let num_names = read_u32(bytes, export_dir_off + 24)? as usize;
    let addr_of_names_rva = read_u32(bytes, export_dir_off + 32)?;

    let dll_name = if let Some(off) = rva_to_file_offset(&sections, name_rva) {
        read_c_string(bytes, off)?
    } else {
        String::new()
    };

    let mut exports = Vec::with_capacity(num_names);
    if num_names > 0 {
        let names_off = rva_to_file_offset(&sections, addr_of_names_rva)
            .ok_or_else(|| format!("could not map AddressOfNames RVA 0x{addr_of_names_rva:08X}"))?;
        for idx in 0..num_names {
            let entry_rva = read_u32(bytes, names_off + idx * 4)?;
            let str_off = rva_to_file_offset(&sections, entry_rva)
                .ok_or_else(|| format!("could not map export name RVA 0x{entry_rva:08X}"))?;
            exports.push(read_c_string(bytes, str_off)?);
        }
    }
    exports.sort();

    Ok(PeExportReport {
        machine,
        is_dll,
        is_pe32_plus,
        dll_name,
        exports,
        imports,
    })
}

fn parse_import_dlls(
    bytes: &[u8],
    sections: &[Section],
    import_rva: u32,
    import_size: u32,
) -> Result<Vec<String>, String> {
    if import_rva == 0 || import_size == 0 {
        return Ok(Vec::new());
    }
    let Some(mut off) = rva_to_file_offset(sections, import_rva) else {
        return Ok(Vec::new());
    };
    let mut dlls = Vec::new();
    // Each IMAGE_IMPORT_DESCRIPTOR is 20 bytes; terminated by an all-zero descriptor.
    while off + 20 <= bytes.len() {
        let orig_first_thunk = read_u32(bytes, off)?;
        let time_date = read_u32(bytes, off + 4)?;
        let forwarder = read_u32(bytes, off + 8)?;
        let name_rva = read_u32(bytes, off + 12)?;
        let first_thunk = read_u32(bytes, off + 16)?;
        if orig_first_thunk == 0
            && time_date == 0
            && forwarder == 0
            && name_rva == 0
            && first_thunk == 0
        {
            break;
        }
        if name_rva != 0 {
            if let Some(name_off) = rva_to_file_offset(sections, name_rva) {
                dlls.push(read_c_string(bytes, name_off)?);
            }
        }
        off += 20;
    }
    dlls.sort();
    dlls.dedup();
    Ok(dlls)
}

fn rva_to_file_offset(sections: &[Section], rva: u32) -> Option<usize> {
    for sec in sections {
        if sec.contains_rva(rva) {
            return sec.rva_to_offset(rva);
        }
    }
    None
}

fn read_u16(bytes: &[u8], offset: usize) -> Result<u16, String> {
    let slice = bytes
        .get(offset..offset.saturating_add(2))
        .ok_or_else(|| format!("u16 read out of bounds at offset 0x{offset:X}"))?;
    Ok(u16::from_le_bytes([slice[0], slice[1]]))
}

fn read_u32(bytes: &[u8], offset: usize) -> Result<u32, String> {
    let slice = bytes
        .get(offset..offset.saturating_add(4))
        .ok_or_else(|| format!("u32 read out of bounds at offset 0x{offset:X}"))?;
    Ok(u32::from_le_bytes([slice[0], slice[1], slice[2], slice[3]]))
}

fn read_c_string(bytes: &[u8], offset: usize) -> Result<String, String> {
    let tail = bytes
        .get(offset..)
        .ok_or_else(|| format!("C-string offset 0x{offset:X} out of bounds"))?;
    let nul_pos = tail
        .iter()
        .position(|&b| b == 0)
        .ok_or_else(|| format!("unterminated C-string at offset 0x{offset:X}"))?;
    Ok(String::from_utf8_lossy(&tail[..nul_pos]).into_owned())
}

#[cfg(test)]
#[allow(clippy::expect_used, clippy::unwrap_used, clippy::panic)]
mod tests {
    use super::*;

    /// Build a minimal valid synthetic PE32+ DLL image with an `.edata` export directory.
    fn build_synthetic_pe32_plus(dll_name: &str, export_names: &[&str]) -> Vec<u8> {
        let pe_off: usize = 0x80;
        let opt_size: usize = 240;
        let sec_raw_off: usize = 0x200;
        let sec_va: u32 = 0x1000;

        // Build export section payload (reserve 40 bytes for IMAGE_EXPORT_DIRECTORY).
        let mut edata = vec![0u8; 40];

        let names_table_rel = edata.len() as u32;
        edata.resize(edata.len() + export_names.len() * 4, 0);

        let dll_name_rel = edata.len() as u32;
        edata.extend_from_slice(dll_name.as_bytes());
        edata.push(0);

        let mut name_rvas = Vec::with_capacity(export_names.len());
        for name in export_names {
            let rel = edata.len() as u32;
            name_rvas.push(sec_va + rel);
            edata.extend_from_slice(name.as_bytes());
            edata.push(0);
        }

        for (i, rva) in name_rvas.iter().enumerate() {
            let pos = names_table_rel as usize + i * 4;
            edata[pos..pos + 4].copy_from_slice(&rva.to_le_bytes());
        }

        // Fill IMAGE_EXPORT_DIRECTORY fields.
        edata[12..16].copy_from_slice(&(sec_va + dll_name_rel).to_le_bytes());
        edata[16..20].copy_from_slice(&1u32.to_le_bytes()); // ordinal base
        edata[20..24].copy_from_slice(&(export_names.len() as u32).to_le_bytes());
        edata[24..28].copy_from_slice(&(export_names.len() as u32).to_le_bytes());
        edata[32..36].copy_from_slice(&(sec_va + names_table_rel).to_le_bytes());

        let mut img = vec![0u8; sec_raw_off + edata.len()];
        img[0..2].copy_from_slice(b"MZ");
        img[0x3C..0x40].copy_from_slice(&(pe_off as u32).to_le_bytes());
        img[pe_off..pe_off + 4].copy_from_slice(b"PE\0\0");

        let coff = pe_off + 4;
        img[coff..coff + 2].copy_from_slice(&IMAGE_FILE_MACHINE_AMD64.to_le_bytes());
        img[coff + 2..coff + 4].copy_from_slice(&1u16.to_le_bytes()); // 1 section
        img[coff + 16..coff + 18].copy_from_slice(&(opt_size as u16).to_le_bytes());
        img[coff + 18..coff + 20].copy_from_slice(&IMAGE_FILE_DLL.to_le_bytes());

        let opt = coff + 20;
        img[opt..opt + 2].copy_from_slice(&PE32_PLUS_MAGIC.to_le_bytes());
        img[opt + 108..opt + 112].copy_from_slice(&16u32.to_le_bytes()); // NumberOfRvaAndSizes
        img[opt + 112..opt + 116].copy_from_slice(&sec_va.to_le_bytes()); // Export RVA
        img[opt + 116..opt + 120].copy_from_slice(&(edata.len() as u32).to_le_bytes());

        let sec = opt + opt_size;
        img[sec..sec + 6].copy_from_slice(b".edata");
        img[sec + 8..sec + 12].copy_from_slice(&(edata.len() as u32).to_le_bytes());
        img[sec + 12..sec + 16].copy_from_slice(&sec_va.to_le_bytes());
        img[sec + 16..sec + 20].copy_from_slice(&(edata.len() as u32).to_le_bytes());
        img[sec + 20..sec + 24].copy_from_slice(&(sec_raw_off as u32).to_le_bytes());

        img[sec_raw_off..sec_raw_off + edata.len()].copy_from_slice(&edata);
        img
    }

    #[test]
    fn parses_valid_synthetic_pe32_plus_exports() {
        let img = build_synthetic_pe32_plus(
            "demo.xll",
            &[
                "xlAutoOpen",
                "xlAutoClose",
                "xlAutoRemove",
                "xlAutoFree12",
                "xlAddInManagerInfo12",
                "xll_add",
            ],
        );
        let report = parse_pe_exports_bytes(&img).expect("parse PE32+");
        assert_eq!(report.machine, IMAGE_FILE_MACHINE_AMD64);
        assert!(report.is_dll);
        assert!(report.is_pe32_plus);
        assert_eq!(report.dll_name, "demo.xll");
        assert_eq!(
            report.exports,
            vec![
                "xlAddInManagerInfo12",
                "xlAutoClose",
                "xlAutoFree12",
                "xlAutoOpen",
                "xlAutoRemove",
                "xll_add",
            ]
        );
    }

    #[test]
    fn rejects_corrupted_header() {
        let err = parse_pe_exports_bytes(b"NOT_A_PE_FILE").expect_err("must fail");
        assert!(err.contains("MZ"));
    }
}
