use std::{
    fs,
    io::Cursor,
    path::{Path, PathBuf},
    process::Command,
};

use docx_rs::{AlignmentType, Docx, Paragraph, Run, Shading, Table, TableCell, TableRow};
use serde::{Deserialize, Serialize};

include!(concat!(env!("OUT_DIR"), "/embedded_templates.rs"));

const DEFAULT_CELLS: &[&[&str]] = &[&["{{ rec['Nom de colonne'] }}"]];
const APP_ID: &str = "Excel to Word labels";

#[derive(Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
pub struct PersistentSettings {
    pub templates: Vec<PathBuf>,
    pub selected_template: Option<PathBuf>,
}

impl PersistentSettings {
    pub fn retain_word_templates(&mut self) {
        self.templates.retain(|path| is_word_template(path));
        if self
            .selected_template
            .as_ref()
            .is_some_and(|selected| !self.templates.contains(selected))
        {
            self.selected_template = None;
        }
    }

    pub fn add_template(&mut self, path: PathBuf) {
        let stored_path = self
            .templates
            .iter()
            .find(|existing| same_path(existing, &path))
            .cloned()
            .unwrap_or_else(|| {
                self.templates.push(path.clone());
                path
            });
        self.selected_template = Some(stored_path);
    }

    pub fn merge_templates(&mut self, paths: impl IntoIterator<Item = PathBuf>) {
        for path in paths {
            if !self
                .templates
                .iter()
                .any(|existing| same_path(existing, &path))
            {
                self.templates.push(path);
            }
        }
        self.clear_invalid_selection();
    }

    pub fn clear_invalid_selection(&mut self) {
        if self
            .selected_template
            .as_ref()
            .is_some_and(|selected| !self.templates.contains(selected))
        {
            self.selected_template = None;
        }
    }

    pub fn forget_selected_template(&mut self) {
        let Some(selected) = self.selected_template.take() else {
            return;
        };
        self.templates.retain(|path| !same_path(path, &selected));
    }
}

pub fn discover_templates() -> Result<Vec<PathBuf>, String> {
    let mut templates = extract_embedded_templates()?;
    let mut directories = vec![PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("templates")];
    match std::env::current_exe() {
        Ok(executable) => {
            if let Some(parent) = executable.parent() {
                directories.push(parent.join("templates"));
            }
        }
        Err(error) => log::warn!("Could not locate executable for template discovery: {error}"),
    }
    match std::env::current_dir() {
        Ok(directory) => directories.push(directory.join("templates")),
        Err(error) => log::warn!("Could not locate working directory for template discovery: {error}"),
    }

    let mut scanned_directories: Vec<PathBuf> = Vec::new();
    for directory in directories {
        if scanned_directories
            .iter()
            .any(|existing| same_path(existing, &directory))
        {
            continue;
        }
        scanned_directories.push(directory.clone());

        for path in word_templates_in(&directory)? {
            if !templates.iter().any(|existing| same_path(existing, &path)) {
                templates.push(path);
            }
        }
    }
    templates.sort();
    Ok(templates)
}

fn extract_embedded_templates() -> Result<Vec<PathBuf>, String> {
    if EMBEDDED_TEMPLATES.is_empty() {
        return Ok(Vec::new());
    }
    let app_data_dir = eframe::storage_dir(APP_ID)
        .ok_or_else(|| "Could not determine the application data directory.".to_owned())?;
    extract_templates_to(&app_data_dir.join("templates"), EMBEDDED_TEMPLATES)
}

fn extract_templates_to(
    directory: &Path,
    embedded_templates: &[(&str, &[u8])],
) -> Result<Vec<PathBuf>, String> {
    if embedded_templates.is_empty() {
        return Ok(Vec::new());
    }
    fs::create_dir_all(directory).map_err(|error| {
        format!(
            "Could not create template directory '{}': {error}",
            directory.display()
        )
    })?;

    let mut paths = Vec::with_capacity(embedded_templates.len());
    for (name, contents) in embedded_templates {
        let filename = Path::new(*name)
            .file_name()
            .filter(|filename| *filename == std::ffi::OsStr::new(*name))
            .ok_or_else(|| format!("Invalid embedded template filename '{name}'."))?;
        let path = directory.join(filename);
        match fs::metadata(&path) {
            Ok(metadata) if metadata.is_file() => {}
            Ok(_) => {
                return Err(format!(
                    "Template destination '{}' is not a file.",
                    path.display()
                ));
            }
            Err(error) if error.kind() == std::io::ErrorKind::NotFound => {
                fs::write(&path, *contents).map_err(|error| {
                    format!("Could not extract template '{}': {error}", path.display())
                })?;
            }
            Err(error) => {
                return Err(format!(
                    "Could not inspect template destination '{}': {error}",
                    path.display()
                ));
            }
        }
        paths.push(path);
    }
    Ok(paths)
}

fn word_templates_in(directory: &Path) -> Result<Vec<PathBuf>, String> {
    let entries = match fs::read_dir(directory) {
        Ok(entries) => entries,
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(Vec::new()),
        Err(error) => {
            return Err(format!(
                "Could not scan template directory '{}': {error}",
                directory.display()
            ));
        }
    };
    let mut templates = Vec::new();
    for entry in entries {
        let entry = entry.map_err(|error| {
            format!(
                "Could not read an entry in '{}': {error}",
                directory.display()
            )
        })?;
        let file_type = entry.file_type().map_err(|error| {
            format!("Could not inspect '{}': {error}", entry.path().display())
        })?;
        let path = entry.path();
        if file_type.is_file() && is_word_template(&path) {
            templates.push(path);
        }
    }
    templates.sort();
    Ok(templates)
}

pub fn create_default_template() -> Result<Option<PathBuf>, String> {
    let Some(path) = rfd::FileDialog::new()
        .add_filter("Word document", &["docx"])
        .set_file_name("new_sticker_template.docx")
        .save_file()
    else {
        return Ok(None);
    };
    let path = ensure_word_extension(path);
    let document = build_default_template()?;
    fs::write(&path, document).map_err(|error| format!("Could not save Word template: {error}"))?;
    Ok(Some(path))
}

pub fn open_template_in_default_app(path: &Path) -> Result<(), String> {
    #[cfg(not(any(target_os = "linux", target_os = "macos", target_os = "windows")))]
    {
        let _ = path;
        return Err("Opening Word documents is not supported on this operating system.".to_owned());
    }

    #[cfg(any(target_os = "linux", target_os = "macos", target_os = "windows"))]
    {
        #[cfg(target_os = "linux")]
        let mut command = Command::new("xdg-open");
        #[cfg(target_os = "macos")]
        let mut command = Command::new("open");
        #[cfg(target_os = "windows")]
        let mut command = Command::new("explorer.exe");

        command
            .arg(path)
            .spawn()
            .map(|_| ())
            .map_err(|error| format!("Could not open '{}': {error}", path.display()))
    }
}

pub fn template_display_name(path: &Path) -> String {
    let name = path
        .file_name()
        .unwrap_or_else(|| path.as_os_str())
        .to_string_lossy();
    if path.is_file() {
        name.into_owned()
    } else {
        format!("{name} (missing)")
    }
}

fn build_default_template() -> Result<Vec<u8>, String> {
    let rows = DEFAULT_CELLS
        .iter()
        .map(|row| {
            let cells = row
                .iter()
                .map(|text| {
                    text.lines().fold(TableCell::new(), |cell, line| {
                        cell.add_paragraph(
                            Paragraph::new()
                                .add_run(Run::new().add_text(line).size(20))
                                .align(AlignmentType::Left),
                        )
                    })
                    .shading(Shading::new().fill("FFFFFF"))
                })
                .collect();
            TableRow::new(cells)
        })
        .collect();
    let document = Docx::new()
        .add_paragraph(Paragraph::new().add_run(Run::new().add_text("{% for rec in records %}")))
        .add_table(Table::new(rows))
        .add_paragraph(Paragraph::new().add_run(
            Run::new().add_text("{% if loop.index % 3 == 0 %}PAGEBREAK{% endif %}"),
        ))
        .add_paragraph(Paragraph::new().add_run(Run::new().add_text("{% endfor %}")));

    let mut bytes = Vec::new();
    document
        .build()
        .pack(Cursor::new(&mut bytes))
        .map_err(|error| format!("Could not create Word template: {error}"))?;
    Ok(bytes)
}

fn ensure_word_extension(path: PathBuf) -> PathBuf {
    if path
        .extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("docx"))
    {
        path
    } else {
        path.with_extension("docx")
    }
}

fn is_word_template(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("docx"))
}

fn same_path(left: &Path, right: &Path) -> bool {
    left == right
        || left
            .canonicalize()
            .ok()
            .zip(right.canonicalize().ok())
            .is_some_and(|(left, right)| left == right)
}

#[cfg(test)]
mod tests {
    use std::{io::Read, path::PathBuf};

    use serde_json::json;
    use zip::ZipArchive;

    use super::*;

    #[test]
    fn template_library_settings_serialize_and_restore() {
        let settings = PersistentSettings {
            templates: vec![PathBuf::from("stickers.docx")],
            selected_template: Some(PathBuf::from("stickers.docx")),
        };

        let encoded = serde_json::to_string(&settings).expect("settings serialize");
        let restored: PersistentSettings =
            serde_json::from_str(&encoded).expect("settings deserialize");

        assert_eq!(restored, settings);
    }

    #[test]
    fn removes_legacy_jinja_paths_from_persisted_templates() {
        let word_template = PathBuf::from("stickers.docx");
        let mut settings = PersistentSettings {
            templates: vec![PathBuf::from("old-template.j2"), word_template.clone()],
            selected_template: Some(PathBuf::from("old-template.j2")),
        };

        settings.retain_word_templates();

        assert_eq!(settings.templates, vec![word_template.clone()]);
        assert_eq!(settings.selected_template, None);
    }

    #[test]
    fn merging_discovered_templates_keeps_the_current_selection() {
        let selected = PathBuf::from("chosen.docx");
        let discovered = PathBuf::from("bundled.docx");
        let mut settings = PersistentSettings {
            templates: vec![selected.clone()],
            selected_template: Some(selected.clone()),
        };

        settings.merge_templates([selected.clone(), discovered.clone()]);

        assert_eq!(settings.templates, vec![selected.clone(), discovered]);
        assert_eq!(settings.selected_template, Some(selected));
    }

    #[test]
    fn merging_discovered_templates_does_not_select_one_automatically() {
        let discovered = PathBuf::from("bundled.docx");
        let mut settings = PersistentSettings::default();

        settings.merge_templates([discovered.clone()]);

        assert_eq!(settings.templates, vec![discovered]);
        assert_eq!(settings.selected_template, None);
    }

    #[test]
    fn forgetting_selected_template_does_not_select_another_template() {
        let selected = PathBuf::from("chosen.docx");
        let other = PathBuf::from("other.docx");
        let mut settings = PersistentSettings {
            templates: vec![selected.clone(), other.clone()],
            selected_template: Some(selected),
        };

        settings.forget_selected_template();

        assert_eq!(settings.templates, vec![other]);
        assert_eq!(settings.selected_template, None);
    }

    #[test]
    fn scans_only_word_documents_from_template_directory() {
        let unique_id = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .expect("clock is after Unix epoch")
            .as_nanos();
        let directory = std::env::temp_dir().join(format!(
            "excel-to-template-{}-{unique_id}",
            std::process::id()
        ));
        fs::create_dir(&directory).expect("temporary template directory is created");
        fs::write(directory.join("one.docx"), b"").expect("Word file is created");
        fs::write(directory.join("ignore.txt"), b"").expect("non-Word file is created");
        fs::create_dir(directory.join("folder.docx")).expect("directory with Word extension exists");

        let templates = word_templates_in(&directory).expect("templates are discovered");
        fs::remove_dir_all(&directory).expect("temporary directory is removed");

        assert_eq!(templates, vec![directory.join("one.docx")]);
    }

    #[test]
    fn extracts_embedded_templates_once_into_app_data() {
        let unique_id = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .expect("clock is after Unix epoch")
            .as_nanos();
        let directory = std::env::temp_dir().join(format!(
            "excel-to-template-embedded-{}-{unique_id}",
            std::process::id()
        ));
        let templates = extract_templates_to(&directory, &[("starter.docx", b"packaged")])
            .expect("embedded template is extracted");
        let template_path = directory.join("starter.docx");
        assert_eq!(templates, vec![template_path.clone()]);
        assert_eq!(
            fs::read(&template_path).expect("extracted template is readable"),
            b"packaged"
        );

        fs::write(&template_path, b"user edited").expect("template can be edited");
        extract_templates_to(&directory, &[("starter.docx", b"updated package")])
            .expect("existing template remains available");
        assert_eq!(
            fs::read(&template_path).expect("edited template remains readable"),
            b"user edited"
        );
        fs::remove_dir_all(&directory).expect("temporary directory is removed");
    }

    #[test]
    fn default_word_template_contains_a_renderable_table() {
        let bytes = build_default_template().expect("default Word template is created");
        let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("template is a ZIP package");
        let mut document = String::new();
        archive
            .by_name("word/document.xml")
            .expect("document part exists")
            .read_to_string(&mut document)
            .expect("document XML is UTF-8");

        assert!(document.contains("<w:tbl>"));
        assert!(document.contains("{% for rec in records %}"));
        assert!(document.contains("Nom de colonne"));
        assert!(document.contains("{% endfor %}"));
        assert_xml_is_well_formed(&document);

        let records = vec![json!({"Nom de colonne": "Nom réel"})];
        let rendered = crate::converter::render_xml(&document, &records)
            .expect("default template renders");
        assert!(rendered.contains("Nom réel"));
        assert_xml_is_well_formed(&rendered);
    }

    fn assert_xml_is_well_formed(xml: &str) {
        let mut reader = quick_xml::Reader::from_str(xml);
        loop {
            match reader.read_event() {
                Ok(quick_xml::events::Event::Eof) => break,
                Ok(_) => {}
                Err(error) => panic!("invalid Word XML: {error}"),
            }
        }
    }
}
