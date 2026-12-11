use std::env;
use std::fs;
use std::path::PathBuf;
use std::process::Command;

fn main() {
    println!("cargo:rerun-if-changed=assets/icon.ico");

    if env::var("CARGO_CFG_TARGET_OS").as_deref() != Ok("windows") {
        return;
    }

    let target_env = env::var("CARGO_CFG_TARGET_ENV").unwrap_or_default();
    if target_env == "gnu" {
        let out_dir = PathBuf::from(env::var("OUT_DIR").expect("OUT_DIR not set"));
        let manifest_dir = PathBuf::from(env::var("CARGO_MANIFEST_DIR").expect("CARGO_MANIFEST_DIR"));
        let ico_path = manifest_dir.join("assets").join("icon.ico");
        let ico_escaped = ico_path.to_string_lossy().replace('\\', "/");

        let rc_path = out_dir.join("app_icon.rc");
        let obj_path = out_dir.join("app_icon.o");
        let rc_content = format!("1 ICON \"{}\"\n", ico_escaped);
        fs::write(&rc_path, rc_content).expect("Failed to write app_icon.rc");

        let status = Command::new("windres")
            .args([
                "-i",
                rc_path.to_str().unwrap(),
                "-O",
                "coff",
                "-o",
                obj_path.to_str().unwrap(),
            ])
            .status();

        match status {
            Ok(s) if s.success() => {
                // Pass object file directly so lld does not drop unreferenced .rsrc from a static .a archive
                println!("cargo:rustc-link-arg={}", obj_path.display());
            }
            Ok(s) => println!("cargo:warning=windres exited with status {}", s),
            Err(e) => println!("cargo:warning=failed to run windres: {}", e),
        }
    } else {
        let mut res = winres::WindowsResource::new();
        res.set_icon("assets/icon.ico");
        if let Err(e) = res.compile() {
            println!("cargo:warning=winres failed to embed icon: {}", e);
        }
    }
}
