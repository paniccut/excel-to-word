use std::{
    fs::{self, File},
    io::{Cursor, Read, Write},
    path::Path,
};

use calamine::{open_workbook_auto, Data, DataType, Reader};
use minijinja::{
    value::{Serde, Value as TemplateValue},
    AutoEscape, Environment,
};
use serde_json::{json, Map, Value};
use zip::{
    write::SimpleFileOptions, CompressionMethod, ZipArchive, ZipWriter,
};

type Result<T> = std::result::Result<T, String>;

pub fn convert(excel_path: &Path, template_path: &Path, output_path: &Path) -> Result<usize> {
    if same_file(excel_path, output_path) || same_file(template_path, output_path) {
        return Err("The output file cannot overwrite the workbook or template.".to_owned());
    }

    let records = load_records_from_excel(excel_path)?;
    let template_file = File::open(template_path)
        .map_err(|error| format!("Could not open Word template: {error}"))?;
    let mut template = ZipArchive::new(template_file)
        .map_err(|error| format!("The template is not a valid .docx file: {error}"))?;
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut found_document = false;

    for index in 0..template.len() {
        let mut entry = template
            .by_index(index)
            .map_err(|error| format!("Could not read template entry: {error}"))?;
        let name = entry
            .name()
            .map_err(|error| format!("Could not read a template entry name: {error}"))?
            .into_owned();
        let is_directory = entry.is_dir();
        let mut contents = Vec::new();
        entry
            .read_to_end(&mut contents)
            .map_err(|error| format!("Could not read '{name}' from template: {error}"))?;
        drop(entry);

        if name == "word/document.xml" {
            found_document = true;
        }
        if is_template_xml(&name) {
            let xml = String::from_utf8(contents)
                .map_err(|error| format!("'{name}' is not valid UTF-8 XML: {error}"))?;
            contents = render_xml(&xml, &records)?.into_bytes();
        }

        if is_directory {
            output
                .add_directory(name, options)
                .map_err(|error| format!("Could not write template directory: {error}"))?;
        } else {
            output
                .start_file(name, options)
                .map_err(|error| format!("Could not write template file: {error}"))?;
            output
                .write_all(&contents)
                .map_err(|error| format!("Could not write rendered document: {error}"))?;
        }
    }

    if !found_document {
        return Err("The Word template does not contain word/document.xml.".to_owned());
    }

    let rendered_docx = output
        .finish()
        .map_err(|error| format!("Could not finish the Word document: {error}"))?
        .into_inner();
    fs::write(output_path, rendered_docx)
        .map_err(|error| format!("Could not save output document: {error}"))?;

    Ok(records.len())
}

fn load_records_from_excel(path: &Path) -> Result<Vec<Value>> {
    let mut workbook = open_workbook_auto(path)
        .map_err(|error| format!("Could not open Excel workbook: {error}"))?;
    let sheet_name = workbook
        .sheet_names()
        .first()
        .cloned()
        .ok_or_else(|| "The workbook does not contain any worksheets.".to_owned())?;
    let sheet = workbook
        .worksheet_range(&sheet_name)
        .map_err(|error| format!("Could not read worksheet '{sheet_name}': {error}"))?;

    let mut rows = sheet.rows();
    let Some(header_row) = rows.next() else {
        return Ok(Vec::new());
    };
    let headers: Vec<String> = header_row.iter().map(ToString::to_string).collect();
    let mut records = Vec::new();

    for row in rows {
        if row.iter().all(|cell| cell.is_empty()) {
            continue;
        }

        let mut record = Map::new();
        for (index, header) in headers.iter().enumerate() {
            let value = row
                .get(index)
                .map(|cell| cell_to_json(header, cell))
                .unwrap_or(Value::Null);
            record.insert(header.clone(), value);
        }
        records.push(Value::Object(record));
    }

    Ok(records)
}

fn cell_to_json(header: &str, cell: &Data) -> Value {
    match cell {
        Data::Empty => Value::Null,
        Data::Int(value) => json!(value),
        Data::Float(value) => float_to_json(*value),
        Data::Bool(value) => json!(value),
        Data::DateTime(value) if value.is_datetime() => {
            let (year, month, day, _, _, _, _) = value.to_ymd_hms_milli();
            json!(format_date_roman(year, month, day))
        }
        Data::DateTime(value) => float_to_json(value.as_f64()),
        Data::DateTimeIso(value) => json!(format_iso_date(value)),
        Data::DurationIso(value) => json!(value),
        Data::String(value) => json!(format_text_cell(header, value)),
        Data::Error(value) => json!(value.to_string()),
    }
}

fn float_to_json(value: f64) -> Value {
    if value.fract() == 0.0 && value >= i64::MIN as f64 && value < -(i64::MIN as f64) {
        json!(value as i64)
    } else {
        json!(value)
    }
}

fn format_text_cell(header: &str, value: &str) -> String {
    match header {
        "Pays" if !value.trim().is_empty() => {
            value.trim().chars().take(3).collect::<String>().to_uppercase()
        }
        "Nom collecteur" => format_collector_name(value),
        _ => value.to_owned(),
    }
}

fn format_date_roman(year: u16, month: u8, day: u8) -> String {
    let roman_month = match month {
        1 => "i",
        2 => "ii",
        3 => "iii",
        4 => "iv",
        5 => "v",
        6 => "vi",
        7 => "vii",
        8 => "viii",
        9 => "ix",
        10 => "x",
        11 => "xi",
        12 => "xii",
        _ => return format!("{day}.{month}.{year}"),
    };
    format!("{day}.{roman_month}.{year}")
}

fn format_iso_date(value: &str) -> String {
    let Some(date) = value.split(['T', ' ']).next() else {
        return value.to_owned();
    };
    let mut parts = date.split('-');
    let (Some(year), Some(month), Some(day)) = (parts.next(), parts.next(), parts.next()) else {
        return value.to_owned();
    };
    let (Ok(year), Ok(month), Ok(day)) = (year.parse(), month.parse(), day.parse()) else {
        return value.to_owned();
    };
    format_date_roman(year, month, day)
}

fn format_collector_name(name: &str) -> String {
    let mut parts = name.split_whitespace();
    let Some(first_name) = parts.next() else {
        return String::new();
    };
    let last_name = parts.collect::<Vec<_>>().join(" ");
    if last_name.is_empty() {
        return name.trim().to_owned();
    }
    let initial = first_name.chars().next().unwrap_or_default().to_uppercase();
    format!("{initial}. {last_name}")
}

fn is_template_xml(name: &str) -> bool {
    name == "word/document.xml"
        || ((name.starts_with("word/header")
            || name.starts_with("word/footer")
            || name == "word/footnotes.xml"
            || name == "word/endnotes.xml")
            && name.ends_with(".xml"))
}

pub(crate) fn render_xml(xml: &str, records: &[Value]) -> Result<String> {
    let prepared_xml = decode_word_text_quotes(xml);
    let mut environment = Environment::new();
    environment.set_auto_escape_callback(|name| {
        if name.ends_with(".xml") {
            AutoEscape::Html
        } else {
            AutoEscape::None
        }
    });
    environment
        .add_template("document.xml", &prepared_xml)
        .map_err(|error| {
            format!(
                "Template syntax error: {error}. Word may have split a Jinja tag across text \
                 runs; keep each complete {{...}} or {{%...%}} tag in one run. Please also \
                 make sure the CSV column headers match the variable names used in the template."
            )
        })?;

    let mut context = Map::new();
    context.insert("records".to_owned(), json!(records));
    let template = environment
        .get_template("document.xml")
        .map_err(|error| format!("Could not load template: {error}"))?;
    let rendered = template
        .render(TemplateValue::from(Serde(Value::Object(context))))
        .map_err(|error| {
            let mut message = format!("Could not render template: {error}");
            if error.kind() == minijinja::ErrorKind::UndefinedError {
                message.push_str(
                    ". This often means a Word placeholder refers to an Excel column that \
                     could not be found. The app uses the first row of the first worksheet \
                     as column headers; make sure each `rec['...']` key matches its header \
                     exactly, including spaces, accents, and punctuation.",
                );
            }
            message
        })?;

    Ok(rendered.replace(
        "PAGEBREAK",
        "</w:t><w:br w:type=\"page\"/><w:t xml:space=\"preserve\">",
    ))
}

fn decode_word_text_quotes(xml: &str) -> String {
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;

    while let Some(relative_start) = xml[cursor..].find("<w:t") {
        let tag_start = cursor + relative_start;
        let text_start = tag_start + "<w:t".len();
        let Some(next_byte) = xml.as_bytes().get(text_start) else {
            break;
        };
        if !matches!(next_byte, b'>' | b' ' | b'\t' | b'\r' | b'\n') {
            output.push_str(&xml[cursor..tag_start + 1]);
            cursor = tag_start + 1;
            continue;
        }

        let Some(open_end) = xml[text_start..].find('>') else {
            break;
        };
        let content_start = text_start + open_end + 1;
        let Some(content_end_offset) = xml[content_start..].find("</w:t>") else {
            break;
        };
        let content_end = content_start + content_end_offset;

        output.push_str(&xml[cursor..content_start]);
        output.push_str(
            &xml[content_start..content_end]
                .replace("&apos;", "'")
                .replace("&quot;", "\""),
        );
        output.push_str("</w:t>");
        cursor = content_end + "</w:t>".len();
    }

    output.push_str(&xml[cursor..]);
    output
}

fn same_file(left: &Path, right: &Path) -> bool {
    left == right
        || left
            .canonicalize()
            .ok()
            .zip(right.canonicalize().ok())
            .is_some_and(|(left, right)| left == right)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn formats_dates_using_lowercase_roman_months() {
        assert_eq!(format_date_roman(2024, 4, 22), "22.iv.2024");
    }

    #[test]
    fn renders_whole_number_excel_floats_without_decimal_suffix() {
        let records = vec![json!({
            "integer": cell_to_json("Number", &Data::Float(12.0)),
            "decimal": cell_to_json("Number", &Data::Float(12.5)),
        })];
        let template = concat!(
            "{% for rec in records %}",
            "{{ rec['integer'] }}|{{ rec['decimal'] }}",
            "{% endfor %}"
        );

        let rendered = render_xml(template, &records).expect("rendering succeeds");

        assert!(rendered.contains("12|12.5"));
    }

    #[test]
    fn explains_when_a_template_references_a_missing_excel_column() {
        let records = vec![json!({"Available column": "value"})];

        let error = render_xml("{{ rec['Missing column'] }}", &records)
            .expect_err("missing column should fail rendering");

        assert!(error.contains("Could not render template: undefined value"));
        assert!(error.contains("first row of the first worksheet"));
        assert!(error.contains("spaces, accents, and punctuation"));
    }

    #[test]
    fn formats_country_and_collector_strings() {
        assert_eq!(format_text_cell("Pays", "  France  "), "FRA");
        assert_eq!(
            format_text_cell("Nom collecteur", "  Jean  Dupont Martin "),
            "J. Dupont Martin"
        );
        assert_eq!(format_text_cell("Nom collecteur", "Camille"), "Camille");
    }

    #[test]
    fn renders_record_loops_escapes_values_and_inserts_page_breaks() {
        let records = vec![
            json!({"Nom collecteur": "A < B"}),
            json!({"Nom collecteur": "C"}),
        ];
        let xml = concat!(
            "<w:document><w:p><w:r><w:t>",
            "{% for record in records %}{{ record[\"Nom collecteur\"] }} ",
            "{% endfor %}PAGEBREAK",
            "</w:t></w:r></w:p></w:document>"
        );

        let rendered = render_xml(xml, &records).expect("rendering succeeds");

        assert!(rendered.contains("A &lt; B C "));
        assert!(rendered.contains("</w:t><w:br w:type=\"page\"/><w:t"));
        assert!(!rendered.contains("PAGEBREAK"));
    }

    #[test]
    fn supports_single_quoted_keys_and_loop_index_conditions() {
        let records = vec![
            json!({
                "Genre/espèce/autorité": "A",
                "No spécimen": 1,
                "Description de l'habitat/milieu écologique ": "habitat",
            }),
            json!({
                "Genre/espèce/autorité": "B",
                "No spécimen": null,
                "Description de l'habitat/milieu écologique ": "habitat",
            }),
            json!({
                "Genre/espèce/autorité": "C",
                "No spécimen": 3,
                "Description de l'habitat/milieu écologique ": "habitat",
            }),
        ];
        let template = concat!(
            "{% for rec in records %}\n",
            "{{ rec['Genre/espèce/autorité'] }}\n",
            "{% if rec['No spécimen'] is not none %}{{ rec['No spécimen'] }}{% endif %}\n",
            "{{ rec[\"Description de l'habitat/milieu écologique \"] }}\n",
            "{% if loop.index % 3 == 0 %}PAGEBREAK{% endif %}",
            "{% endfor %}"
        );

        let rendered = render_xml(template, &records).expect("rendering succeeds");

        assert!(rendered.contains("A"));
        assert!(rendered.contains("B"));
        assert!(rendered.contains("C"));
        assert!(rendered.contains("<w:br w:type=\"page\"/>"));
    }

    #[test]
    fn decodes_xml_quote_entities_inside_word_text_before_rendering() {
        let records = vec![json!({"Genre": "Example", "Description": "habitat"})];
        let xml = concat!(
            "<w:document><w:p><w:r><w:t>",
            "{% for rec in records %}",
            "{{ rec[&apos;Genre&apos;] }} ",
            "{{ rec[&quot;Description&quot;] }}",
            "{% endfor %}",
            "</w:t></w:r></w:p></w:document>"
        );

        let rendered = render_xml(xml, &records).expect("XML-escaped Jinja renders");

        assert!(rendered.contains("Example habitat"));
    }

    #[test]
    fn quote_decoder_preserves_other_word_tags_with_a_wt_prefix() {
        let xml = "<w:tcMar><w:t>&apos;text&apos;</w:t></w:tcMar><w:tbl/>";

        assert_eq!(
            decode_word_text_quotes(xml),
            "<w:tcMar><w:t>'text'</w:t></w:tcMar><w:tbl/>"
        );
    }

}