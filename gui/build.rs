use std::{
    env, fs,
    path::{Path, PathBuf},
};

fn main() {
    let manifest_dir =
        PathBuf::from(env::var_os("CARGO_MANIFEST_DIR").expect("Cargo provides the manifest path"));
    let template_dir = manifest_dir.join("templates");
    println!("cargo:rerun-if-changed={}", template_dir.display());

    let mut templates = Vec::new();
    match fs::read_dir(&template_dir) {
        Ok(entries) => {
            for entry in entries {
                let entry = entry.expect("could not read template directory entry");
                let file_type = entry.file_type().expect("could not inspect template entry");
                let path = entry.path();
                if file_type.is_file() && is_word_template(&path) {
                    println!("cargo:rerun-if-changed={}", path.display());
                    templates.push((entry.file_name().to_string_lossy().into_owned(), path));
                }
            }
        }
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => {}
        Err(error) => panic!("Could not scan '{}': {error}", template_dir.display()),
    }
    templates.sort_by(|left, right| left.0.cmp(&right.0));

    let mut generated =
        String::from("pub static EMBEDDED_TEMPLATES: &[(&str, &[u8])] = &[\n");
    for (name, path) in templates {
        generated.push_str(&format!(
            "    ({name:?}, include_bytes!({:?}) as &[u8]),\n",
            path.canonicalize()
                .expect("could not resolve template path")
                .to_string_lossy()
        ));
    }
    generated.push_str("];\n");

    let output_dir = PathBuf::from(env::var_os("OUT_DIR").expect("Cargo provides the output path"));
    fs::write(output_dir.join("embedded_templates.rs"), generated)
        .expect("could not write embedded template list");
}

fn is_word_template(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("docx"))
}
