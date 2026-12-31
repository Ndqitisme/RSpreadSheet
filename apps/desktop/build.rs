//! Build script for `rspreadsheet-desktop`:
//! 1. Embeds `assets/rspreadsheet.ico` and `assets/app.manifest` (`PerMonitorV2` DPI + `longPathAware`)
//!    into `rspreadsheet.exe` on Windows (`windows-gnu` via `windres`, or `windows-msvc` via `rc.exe`).
//! 2. Stages Microsoft's static WebView2 loader for `windows-gnu` builds, which would otherwise need
//!    `WebView2Loader.dll` next to the executable (`src/webview2_static_gnu.rs`).
//! 3. Compresses `ui/` and the built `@rspreadsheet/*` modules into release builds
//!    (`src/embedded_ui.rs`), so the executable is the whole application.

use std::env;
use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

fn main() {
    println!("cargo:rerun-if-changed=assets/rspreadsheet.ico");
    println!("cargo:rerun-if-changed=assets/app.manifest");
    println!("cargo:rerun-if-changed=build.rs");

    let manifest_dir = PathBuf::from(env::var("CARGO_MANIFEST_DIR").unwrap_or_default());
    let out_dir = PathBuf::from(env::var("OUT_DIR").unwrap_or_default());
    embed_ui(&manifest_dir, &out_dir);

    let target_os = env::var("CARGO_CFG_TARGET_OS").unwrap_or_default();
    if target_os != "windows" {
        return;
    }

    let target_env = env::var("CARGO_CFG_TARGET_ENV").unwrap_or_default();

    embed_windows_resources(&manifest_dir, &out_dir, &target_env);
    if target_env == "gnu" {
        stage_static_webview2_loader(&out_dir);
    }
}

/// Packages under `packages/` whose built modules the user interface imports.
const UI_PACKAGES: [&str; 6] = ["theme", "plugin-sdk", "collab", "core", "wasm", "wasm-xls"];

/// Writes `embedded_ui.rs`: every UI file in release builds, nothing in debug builds.
fn embed_ui(manifest_dir: &Path, out_dir: &Path) {
    let mut files: Vec<(String, PathBuf)> = Vec::new();
    if env::var("PROFILE").as_deref() == Ok("release") {
        let ui_dir = manifest_dir.join("ui");
        let packages_dir = manifest_dir.join("../../packages");
        println!("cargo:rerun-if-changed={}", ui_dir.display());
        collect_ui_files(&ui_dir, "", &mut files);
        for package in UI_PACKAGES {
            let dist = packages_dir.join(package).join("dist");
            println!("cargo:rerun-if-changed={}", dist.display());
            let before = files.len();
            collect_ui_files(&dist, &format!("assets/{package}/"), &mut files);
            if files.len() == before {
                println!(
                    "cargo:warning=packages/{package}/dist is not built, so this executable has no user interface of its own. Run `pnpm -r run build` first."
                );
                files.clear();
                break;
            }
        }
        files.sort();
    }

    let mut table = String::from("static ENTRIES: &[Entry] = &[\n");
    for (index, (name, path)) in files.iter().enumerate() {
        let bytes = fs::read(path).unwrap_or_else(|e| panic!("cannot read {}: {e}", path.display()));
        let packed = out_dir.join(format!("ui_{index}.deflate"));
        fs::write(&packed, miniz_oxide::deflate::compress_to_vec(&bytes, 9))
            .unwrap_or_else(|e| panic!("cannot write {}: {e}", packed.display()));
        table.push_str(&format!(
            "    ({name:?}, include_bytes!(concat!(env!(\"OUT_DIR\"), \"/ui_{index}.deflate\")), {}),\n",
            bytes.len()
        ));
    }
    table.push_str("];\n");
    fs::write(out_dir.join("embedded_ui.rs"), table).expect("cannot write embedded_ui.rs");
}

/// Adds the files below `dir`, without type declarations and source maps.
fn collect_ui_files(dir: &Path, prefix: &str, files: &mut Vec<(String, PathBuf)>) {
    let Ok(entries) = fs::read_dir(dir) else {
        return;
    };
    for entry in entries.flatten() {
        let path = entry.path();
        let name = format!("{prefix}{}", entry.file_name().to_string_lossy());
        if path.is_dir() {
            collect_ui_files(&path, &format!("{name}/"), files);
        } else if !name.ends_with(".d.ts") && !name.ends_with(".map") {
            files.push((name, path));
        }
    }
}

fn escape_rc_path(path: &Path) -> String {
    path.to_string_lossy().replace('\\', "/")
}

fn make_equal_len_neutral_prefix(label: &str, target_len: usize) -> Option<Vec<u8>> {
    // Requires ASCII prefix >= 8 bytes so replacements never false-match short fragments
    if target_len < 8 || label.len() + 2 > target_len {
        return None;
    }
    let mut out = Vec::with_capacity(target_len);
    out.extend_from_slice(label.as_bytes());
    while out.len() + 1 < target_len {
        out.push(b'_');
    }
    out.push(b'/');
    debug_assert_eq!(out.len(), target_len);
    Some(out)
}

fn hex_encode_bytes(bytes: &[u8]) -> String {
    const HEX: &[u8; 16] = b"0123456789abcdef";
    let mut s = String::with_capacity(bytes.len() * 2);
    for &b in bytes {
        s.push(HEX[(b >> 4) as usize] as char);
        s.push(HEX[(b & 0x0F) as usize] as char);
    }
    s
}

/// Compiles a zero-dependency PE `.rdata` path sanitizer in `OUT_DIR` for `--release` builds so
/// out-of-workspace `core::panic::Location` paths (`%USERPROFILE%\.cargo\registry\...`, repo root)
/// are scrubbed in-place with exact byte-length preservation (`0` dev machine username/paths in `release/rspreadsheet.exe`).
fn build_release_pe_rdata_sanitizer(manifest_dir: &Path, out_dir: &Path) -> Option<(PathBuf, PathBuf)> {
    if env::var("PROFILE").ok().as_deref() != Some("release") {
        return None;
    }

    let mut raw_prefixes: Vec<(&str, String)> = Vec::new();
    if let Some(repo_root) = manifest_dir.parent().and_then(Path::parent) {
        let s = repo_root.to_string_lossy();
        if s.is_ascii() {
            raw_prefixes.push(("/workspace/", format!("{}\\", s.trim_end_matches(['\\', '/']))));
            raw_prefixes.push(("/workspace/", format!("{}/", s.trim_end_matches(['\\', '/']).replace('\\', "/"))));
        }
    }
    if let Some(ch) = resolve_cargo_home() {
        let s = ch.to_string_lossy();
        if s.is_ascii() {
            let clean = s.trim_end_matches(['\\', '/']);
            raw_prefixes.push(("/cargo-reg/", format!("{clean}\\registry\\src\\")));
            raw_prefixes.push(("/cargo-reg/", format!("{}/registry/src/", clean.replace('\\', "/"))));
            raw_prefixes.push(("/cargo/", format!("{clean}\\")));
            raw_prefixes.push(("/cargo/", format!("{}/", clean.replace('\\', "/"))));
        }
    }
    for var in ["USERPROFILE", "HOME"] {
        if let Ok(val) = env::var(var) {
            if !val.is_empty() && val.is_ascii() {
                let clean = val.trim_end_matches(['\\', '/']);
                raw_prefixes.push(("/user/", format!("{clean}\\")));
                raw_prefixes.push(("/user/", format!("{}/", clean.replace('\\', "/"))));
            }
        }
    }

    // Sort longest prefixes first so specific roots match before broader user-home prefixes
    raw_prefixes.sort_by_key(|a| std::cmp::Reverse(a.1.len()));
    raw_prefixes.dedup_by(|a, b| a.1.eq_ignore_ascii_case(&b.1));

    let mut rules_txt = String::new();
    for (label, prefix) in raw_prefixes {
        let p_bytes = prefix.as_bytes();
        if let Some(repl) = make_equal_len_neutral_prefix(label, p_bytes.len()) {
            rules_txt.push_str(&hex_encode_bytes(p_bytes));
            rules_txt.push('\t');
            rules_txt.push_str(&hex_encode_bytes(&repl));
            rules_txt.push('\n');
        }
    }
    if rules_txt.is_empty() {
        return None;
    }

    let rules_file = out_dir.join("pe_rdata_rules.txt");
    fs::write(&rules_file, rules_txt).ok()?;

    let tool_src = out_dir.join("pe_rdata_sanitize.rs");
    let tool_exe = out_dir.join("pe_rdata_sanitize.exe");
    let src_code = r#"
use std::env;
use std::fs;
use std::path::PathBuf;

fn hex_decode(s: &str) -> Option<Vec<u8>> {
    let b = s.as_bytes();
    if b.len() % 2 != 0 { return None; }
    let mut out = Vec::with_capacity(b.len() / 2);
    for chunk in b.chunks_exact(2) {
        let hi = (chunk[0] as char).to_digit(16)? as u8;
        let lo = (chunk[1] as char).to_digit(16)? as u8;
        out.push((hi << 4) | lo);
    }
    Some(out)
}

fn main() {
    let args: Vec<String> = env::args().skip(1).collect();
    if args.is_empty() { return; }
    let rules_path = PathBuf::from(&args[0]);
    let mut target_exe: Option<PathBuf> = None;
    let mut i = 1usize;
    while i < args.len() {
        if args[i] == "-o" {
            if i + 1 < args.len() {
                target_exe = Some(PathBuf::from(&args[i + 1]));
                break;
            }
        } else if let Some(rest) = args[i].strip_prefix("-o") {
            if !rest.is_empty() {
                target_exe = Some(PathBuf::from(rest));
                break;
            }
        }
        i += 1;
    }
    let Some(exe_path) = target_exe else { return; };
    let Ok(rules_raw) = fs::read_to_string(&rules_path) else { return; };
    let mut rules: Vec<(Vec<u8>, Vec<u8>)> = Vec::new();
    for line in rules_raw.lines() {
        let Some((from_hex, to_hex)) = line.split_once('\t') else { continue; };
        if let (Some(f), Some(t)) = (hex_decode(from_hex), hex_decode(to_hex)) {
            if f.len() >= 8 && f.len() == t.len() {
                rules.push((f, t));
            }
        }
    }
    if rules.is_empty() { return; }

    let Ok(mut bytes) = fs::read(&exe_path) else { return; };
    if bytes.len() < 0x100 || &bytes[0..2] != b"MZ" { return; }
    let pe_off = u32::from_le_bytes([bytes[0x3C], bytes[0x3D], bytes[0x3E], bytes[0x3F]]) as usize;
    if pe_off + 24 > bytes.len() || &bytes[pe_off..pe_off + 4] != b"PE\0\0" { return; }
    let num_sec = u16::from_le_bytes([bytes[pe_off + 6], bytes[pe_off + 7]]) as usize;
    let opt_size = u16::from_le_bytes([bytes[pe_off + 20], bytes[pe_off + 21]]) as usize;
    let sec_base = pe_off + 24 + opt_size;
    if sec_base + num_sec * 40 > bytes.len() { return; }

    let mut changed = false;
    for s_idx in 0..num_sec {
        let sh = sec_base + s_idx * 40;
        if &bytes[sh..sh + 8] != b".rdata\0\0" {
            continue;
        }
        let raw_size = u32::from_le_bytes([bytes[sh + 16], bytes[sh + 17], bytes[sh + 18], bytes[sh + 19]]) as usize;
        let raw_ptr = u32::from_le_bytes([bytes[sh + 20], bytes[sh + 21], bytes[sh + 22], bytes[sh + 23]]) as usize;
        let Some(end_ptr) = raw_ptr.checked_add(raw_size) else { continue; };
        if raw_size == 0 || end_ptr > bytes.len() { continue; }

        let rdata = &mut bytes[raw_ptr..end_ptr];
        for (from_pat, to_pat) in &rules {
            let pat_len = from_pat.len();
            if rdata.len() < pat_len { continue; }
            let mut pos = 0usize;
            while pos + pat_len <= rdata.len() {
                if rdata[pos..pos + pat_len].eq_ignore_ascii_case(from_pat) {
                    rdata[pos..pos + pat_len].copy_from_slice(to_pat);
                    changed = true;
                    pos += pat_len;
                } else {
                    pos += 1;
                }
            }
        }
    }

    if changed {
        // Clear OptionalHeader.CheckSum if non-zero (standard user-mode PE behavior)
        let csum_off = pe_off + 24 + 64;
        if opt_size >= 68 && csum_off + 4 <= bytes.len() {
            bytes[csum_off..csum_off + 4].copy_from_slice(&0u32.to_le_bytes());
        }
        let _ = fs::write(&exe_path, &bytes);
    }
}
"#;

    fs::write(&tool_src, src_code).ok()?;
    let rustc = env::var("RUSTC").unwrap_or_else(|_| "rustc".to_string());
    let status = Command::new(rustc)
        .arg("--edition=2021")
        .arg("-O")
        .arg(&tool_src)
        .arg("-o")
        .arg(&tool_exe)
        .status()
        .ok()?;
    if status.success() && tool_exe.is_file() {
        Some((tool_exe, rules_file))
    } else {
        None
    }
}

/// WinLibs MinGW-w64 GCC 16+ unconditionally appends `default-manifest.o` (compiled with non-neutral
/// language `0x0409`) in `*endfile:`, which collides with our custom `1 RT_MANIFEST` (`app.manifest`).
/// Generating a filtered GCC `.specs` file in `OUT_DIR` suppresses `default-manifest.o` cleanly so
/// `app.manifest` + `rspreadsheet.ico` + `VERSIONINFO` link with zero `.rsrc` warnings, and attaches
/// `.rdata` build-machine path redaction in `--release` builds.
fn emit_gnu_no_default_manifest_spec(manifest_dir: &Path, out_dir: &Path) {
    let needle = "%{!shared:%:if-exists(default-manifest.o%s)}";
    let sanitizer = build_release_pe_rdata_sanitizer(manifest_dir, out_dir);

    for cc in ["x86_64-w64-mingw32-gcc", "gcc"] {
        let Ok(output) = Command::new(cc).arg("-dumpspecs").output() else {
            continue;
        };
        if !output.status.success() {
            continue;
        }
        let Ok(specs_str) = String::from_utf8(output.stdout) else {
            continue;
        };
        let mut filtered = specs_str.replace(needle, "");
        if let Some((ref tool_exe, ref rules_file)) = sanitizer {
            let tool_fwd = escape_rc_path(tool_exe);
            let rules_fwd = escape_rc_path(rules_file);
            if !tool_fwd.contains(' ') && !rules_fwd.contains(' ') {
                if let Some(idx) = filtered.find("*post_link:") {
                    let after_hdr = &filtered[idx + "*post_link:".len()..];
                    let line_end = after_hdr.find('\n').map(|p| p + 1).unwrap_or(0);
                    let rest = &after_hdr[line_end..];
                    let next_line_end = rest.find('\n').unwrap_or(rest.len());
                    let mut rebuilt = String::with_capacity(filtered.len() + 256);
                    rebuilt.push_str(&filtered[..idx]);
                    rebuilt.push_str("*post_link:\n");
                    rebuilt.push_str(&format!("{tool_fwd} {rules_fwd} %{{o*}}"));
                    rebuilt.push_str(&rest[next_line_end..]);
                    filtered = rebuilt;
                }
            }
        }

        let spec_file = out_dir.join("no_default_manifest.specs");
        if fs::write(&spec_file, filtered).is_ok() {
            println!(
                "cargo:rustc-link-arg-bin=rspreadsheet=-specs={}",
                spec_file.display()
            );
        }
        return;
    }
}

fn embed_windows_resources(manifest_dir: &Path, out_dir: &Path, target_env: &str) {
    let ico_path = manifest_dir.join("assets").join("rspreadsheet.ico");
    let manifest_path = manifest_dir.join("assets").join("app.manifest");
    if !ico_path.is_file() || !manifest_path.is_file() {
        println!(
            "cargo:warning=Skipping Win32 resource embedding: missing {:?} or {:?}",
            ico_path, manifest_path
        );
        return;
    }

    let version = env!("CARGO_PKG_VERSION");
    let comma_version = version.replace('.', ",");
    let rc_file = out_dir.join("rspreadsheet_res.rc");
    let rc_content = format!(
        "#define RT_MANIFEST 24\n\
         1 ICON \"{}\"\n\
         1 RT_MANIFEST \"{}\"\n\
         1 VERSIONINFO\n\
         FILEVERSION {comma_version},0\n\
         PRODUCTVERSION {comma_version},0\n\
         BEGIN\n\
           BLOCK \"StringFileInfo\"\n\
           BEGIN\n\
             BLOCK \"040904B0\"\n\
             BEGIN\n\
               VALUE \"CompanyName\", \"RSpreadsheet\\0\"\n\
               VALUE \"FileDescription\", \"RSpreadsheet Standalone Desktop Spreadsheet\\0\"\n\
               VALUE \"FileVersion\", \"{version}\\0\"\n\
               VALUE \"InternalName\", \"rspreadsheet\\0\"\n\
               VALUE \"LegalCopyright\", \"MIT OR Apache-2.0\\0\"\n\
               VALUE \"OriginalFilename\", \"rspreadsheet.exe\\0\"\n\
               VALUE \"ProductName\", \"RSpreadsheet\\0\"\n\
               VALUE \"ProductVersion\", \"{version}\\0\"\n\
             END\n\
           END\n\
           BLOCK \"VarFileInfo\"\n\
           BEGIN\n\
             VALUE \"Translation\", 0x0409, 1200\n\
           END\n\
         END\n",
        escape_rc_path(&ico_path),
        escape_rc_path(&manifest_path),
    );

    if fs::write(&rc_file, rc_content).is_err() {
        return;
    }

    if target_env == "gnu" {
        let obj_file = out_dir.join("rspreadsheet_res.o");
        let candidates = ["x86_64-w64-mingw32-windres", "windres"];
        for tool in candidates {
            let status = Command::new(tool)
                .arg("--input")
                .arg(&rc_file)
                .arg("--output")
                .arg(&obj_file)
                .arg("--output-format=coff")
                .status();
            if let Ok(st) = status {
                if st.success() && obj_file.is_file() {
                    emit_gnu_no_default_manifest_spec(manifest_dir, out_dir);
                    println!("cargo:rustc-link-arg-bin=rspreadsheet={}", obj_file.display());
                    return;
                }
            }
        }
    } else if target_env == "msvc" {
        let res_file = out_dir.join("rspreadsheet_res.res");
        let status = Command::new("rc.exe")
            .arg("/nologo")
            .arg("/fo")
            .arg(&res_file)
            .arg(&rc_file)
            .status();
        if let Ok(st) = status {
            if st.success() && res_file.is_file() {
                println!("cargo:rustc-link-arg-bin=rspreadsheet={}", res_file.display());
            }
        }
    }
}

/// Copies `WebView2LoaderStatic.lib` out of the `webview2-com-sys` sources under a name `ld` finds.
fn stage_static_webview2_loader(out_dir: &Path) {
    println!("cargo:rustc-link-search=native={}", out_dir.display());
    let library = resolve_cargo_home()
        .and_then(|home| find_static_webview2_loader(&home.join("registry").join("src")))
        .expect("WebView2LoaderStatic.lib of webview2-com-sys not found in the Cargo registry");
    fs::copy(&library, out_dir.join("libwebview2_loader_static.a"))
        .unwrap_or_else(|e| panic!("cannot copy {}: {e}", library.display()));
}

fn find_static_webview2_loader(registry_src: &Path) -> Option<PathBuf> {
    fs::read_dir(registry_src)
        .ok()?
        .flatten()
        .filter_map(|index| fs::read_dir(index.path()).ok())
        .flat_map(|crates| crates.flatten())
        .filter(|krate| krate.file_name().to_string_lossy().starts_with("webview2-com-sys-"))
        .map(|krate| krate.path().join("x64").join("WebView2LoaderStatic.lib"))
        .find(|library| library.is_file())
}

fn resolve_cargo_home() -> Option<PathBuf> {
    if let Ok(ch) = env::var("CARGO_HOME") {
        if !ch.is_empty() {
            return Some(PathBuf::from(ch));
        }
    }
    env::var("USERPROFILE")
        .or_else(|_| env::var("HOME"))
        .ok()
        .map(|home| PathBuf::from(home).join(".cargo"))
}
