#![windows_subsystem = "windows"]

use std::{
    path::PathBuf,
    sync::mpsc::{self, Receiver, TryRecvError},
    thread,
    time::Duration,
};

use eframe::egui;

mod converter;
mod template_library;

const SETTINGS_KEY: &str = "excel-to-word-template-library";
const TEMPLATE_CONTROL_HEIGHT: f32 = 28.0;

fn main() -> eframe::Result {
    env_logger::init();

    let options = eframe::NativeOptions {
        persist_window: false,
        viewport: egui::ViewportBuilder::default().with_inner_size([620.0, 360.0]),
        ..Default::default()
    };

    eframe::run_native(
        "Excel to Word labels",
        options,
        Box::new(|cc| Ok(Box::new(ExcelToWordApp::new(cc)))),
    )
}

struct ExcelToWordApp {
    excel_path: Option<PathBuf>,
    output_path: Option<PathBuf>,
    settings: template_library::PersistentSettings,
    status: String,
    status_is_error: bool,
    result_receiver: Option<Receiver<Result<usize, String>>>,
}

impl ExcelToWordApp {
    fn new(cc: &eframe::CreationContext<'_>) -> Self {
        let mut settings: template_library::PersistentSettings = cc
            .storage
            .and_then(|storage| eframe::get_value(storage, SETTINGS_KEY))
            .unwrap_or_default();

        settings.retain_word_templates();
        let mut status = "".to_owned();
        let mut status_is_error = false;
        match template_library::discover_templates() {
            Ok(templates) => settings.merge_templates(templates),
            Err(error) => {
                status = format!("Could not discover templates: {error}");
                status_is_error = true;
            }
        }
        if settings.templates.is_empty() {
            let default_template = PathBuf::from("insect_sticker_template.docx");
            if default_template.is_file() {
                settings.merge_templates([default_template]);
            }
        }
        settings.selected_template = None;

        Self {
            excel_path: None,
            output_path: None,
            settings,
            status,
            status_is_error,
            result_receiver: None,
        }
    }

    fn start_conversion(&mut self) {
        let Some(template_path) = self.settings.selected_template.clone() else {
            self.set_error("Choose or add a template before converting.");
            return;
        };
        let Some(excel_path) = self.excel_path.clone() else {
            self.set_error("Choose an Excel workbook before converting.");
            return;
        };
        let Some(output_path) = self.output_path.clone() else {
            self.set_error("Choose an output location before converting.");
            return;
        };
        if !template_path.is_file() {
            self.set_error("The selected Word template is missing.");
            return;
        }
        if !excel_path.is_file() {
            self.set_error("The selected Excel workbook is missing.");
            return;
        }
        let (sender, receiver) = mpsc::channel();

        thread::spawn(move || {
            let result = converter::convert(&excel_path, &template_path, &output_path);
            if sender.send(result).is_err() {
                log::debug!("Conversion result receiver was dropped.");
            }
        });

        self.result_receiver = Some(receiver);
        self.status = "Converting with the Word template...".to_owned();
        self.status_is_error = false;
    }

    fn update_conversion_status(&mut self) {
        let result = match self.result_receiver.as_ref().map(Receiver::try_recv) {
            Some(Ok(result)) => Some(result),
            Some(Err(TryRecvError::Disconnected)) => {
                Some(Err("The conversion task stopped unexpectedly.".to_owned()))
            }
            Some(Err(TryRecvError::Empty)) | None => None,
        };

        if let Some(result) = result {
            self.result_receiver = None;
            match result {
                Ok(count) => {
                    self.status = format!("Done. Rendered {count} record(s).");
                    self.status_is_error = false;
                }
                Err(error) => self.set_error(error),
            }
        }
    }

    fn set_error(&mut self, message: impl Into<String>) {
        self.status = message.into();
        self.status_is_error = true;
    }

    fn add_template(&mut self, path: PathBuf) {
        self.settings.add_template(path);
        self.status = "Template added to the saved library.".to_owned();
        self.status_is_error = false;
    }

    fn create_template(&mut self) {
        match template_library::create_default_template() {
            Ok(Some(path)) => {
                self.settings.add_template(path.clone());
                match template_library::open_template_in_default_app(&path) {
                    Ok(()) => {
                        self.status = "Default Word template created and opened.".to_owned();
                        self.status_is_error = false;
                    }
                    Err(error) => self.set_error(format!(
                        "Template created at '{}', but could not open it: {error}",
                        path.display()
                    )),
                }
            }
            Ok(None) => {}
            Err(error) => self.set_error(error),
        }
    }

    fn save_persistent_settings(&mut self, storage: &mut dyn eframe::Storage) {
        eframe::set_value(storage, SETTINGS_KEY, &self.settings);
    }
}

impl eframe::App for ExcelToWordApp {
    fn ui(&mut self, ui: &mut egui::Ui, _frame: &mut eframe::Frame) {
        if self.result_receiver.is_some() {
            ui.ctx().request_repaint_after(Duration::from_millis(100));
        }
        self.update_conversion_status();

        let mut choose_excel = false;
        let mut choose_template = false;
        let mut choose_output = false;
        let mut create_template = false;
        let mut forget_template = false;

        egui::CentralPanel::default().show(ui, |ui| {
            ui.heading("Excel to Word labels");
            ui.add_space(8.0);

            let busy = self.result_receiver.is_some();
            let mut selected_template = self.settings.selected_template.clone();
            let selected_label = selected_template
                .as_ref()
                .map(|path| template_library::template_display_name(path))
                .unwrap_or_else(|| "No template selected".to_owned());

            ui.horizontal(|ui| {
                ui.label("Template");
                ui.add_enabled_ui(!busy, |ui| {
                    ui.spacing_mut().interact_size.y = TEMPLATE_CONTROL_HEIGHT;
                    egui::ComboBox::from_id_salt("template-library")
                        .selected_text(selected_label)
                        .show_ui(ui, |ui| {
                            for path in &self.settings.templates {
                                let response = ui.selectable_value(
                                    &mut selected_template,
                                    Some(path.clone()),
                                    template_library::template_display_name(path),
                                );
                                response.on_hover_text(path.display().to_string());
                            }
                        });
                });
                choose_template = icon_button(
                    ui,
                    !busy,
                    TemplateActionIcon::Folder,
                    "Add existing template",
                );
                create_template = icon_button(
                    ui,
                    !busy,
                    TemplateActionIcon::Plus,
                    "Create and open Word template",
                );
                forget_template = icon_button(
                    ui,
                    !busy && self.settings.selected_template.is_some(),
                    TemplateActionIcon::Minus,
                    "Forget selected template",
                );
            });
            if selected_template != self.settings.selected_template {
                self.settings.selected_template = selected_template;
            }

            if let Some(path) = &self.settings.selected_template {
                ui.small(format!("File: {}", path.display()));
                if !path.is_file() {
                    ui.colored_label(ui.visuals().error_fg_color, "This template file is missing.");
                }
            } else {
                ui.small("Add an existing .docx file or create a Word template.");
            }

            ui.add_space(8.0);
            let template_is_valid = self
                .settings
                .selected_template
                .as_ref()
                .is_some_and(|path| path.is_file());
            let excel_is_valid = self
                .excel_path
                .as_ref()
                .is_some_and(|path| path.is_file());
            let output_is_selected = self.output_path.is_some();
            let can_convert = !busy && template_is_valid && excel_is_valid && output_is_selected;

            ui.horizontal(|ui| {
                ui.label("Excel");
                let mut excel_display = self
                    .excel_path
                    .as_ref()
                    .map(|path| path.display().to_string())
                    .unwrap_or_default();
                ui.add(
                    egui::TextEdit::singleline(&mut excel_display)
                        .hint_text("Select an Excel workbook")
                        .desired_width(470.0)
                        .interactive(false),
                );
                choose_excel = ui
                    .add_enabled(!busy, egui::Button::new("Browse..."))
                    .clicked();
            });

            ui.horizontal(|ui| {
                ui.label("Output ");
                let mut output_display = self
                    .output_path
                    .as_ref()
                    .map(|path| path.display().to_string())
                    .unwrap_or_default();
                ui.add(
                    egui::TextEdit::singleline(&mut output_display)
                        .hint_text("Choose where to save the Word document")
                        .desired_width(470.0)
                        .interactive(false),
                );
                choose_output = ui
                    .add_enabled(!busy, egui::Button::new("Save as..."))
                    .clicked();
            });

            ui.add_space(10.0);
            if ui
                .add_enabled(can_convert, egui::Button::new(egui::RichText::new("Convert").size(20.)).fill(if can_convert { egui::Color32::DARK_GREEN } else { egui::Color32::DARK_RED }))
                .clicked()
            {
                self.start_conversion();
            }
            if !can_convert {
                ui.small("Select a valid template, Excel workbook, and output location to enable Convert.");
            }
            
            let color = if self.status_is_error {
                ui.visuals().error_fg_color
            } else {
                ui.visuals().text_color()
            };
            ui.colored_label(color, &self.status);

            ui.add_space(8.0);
            ui.collapsing("Template syntax", |ui| {
                ui.label("New templates open in your default Word app. Edit their layout there:");
                ui.monospace("{% for rec in records %}");
                ui.monospace("{{ rec[\"Nom collecteur\"] }}");
                ui.monospace("{% endfor %}");
                ui.label("PAGEBREAK creates a page break. Keep each complete Jinja tag together.");
                ui.with_layout(egui::Layout::left_to_right(egui::Align::Min), |ui| {
                        ui.label("Visit");
                        ui.hyperlink_to("Jinja Documentation", "https://jinja.palletsprojects.com/en/stable/templates/#");
                        ui.label("to learn more");
                });
            });
        });

        if choose_excel {
            if let Some(path) = rfd::FileDialog::new()
                .add_filter("Excel workbook", &["xlsx", "xlsm"])
                .pick_file()
            {
                self.excel_path = Some(path);
            }
        }

        #[derive(Clone, Copy)]
        enum TemplateActionIcon {
            Folder,
            Plus,
            Minus,
        }

        fn icon_button(
            ui: &mut egui::Ui,
            enabled: bool,
            icon: TemplateActionIcon,
            tooltip: &str,
        ) -> bool {
            ui.add_enabled_ui(enabled, |ui| {
                let (rect, response) =
                    ui.allocate_exact_size(
                        egui::vec2(30.0, TEMPLATE_CONTROL_HEIGHT),
                        egui::Sense::click(),
                    );
                let visuals = ui.visuals();
                let widget = if !enabled {
                    &visuals.widgets.noninteractive
                } else if response.is_pointer_button_down_on() {
                    &visuals.widgets.active
                } else if response.hovered() {
                    &visuals.widgets.hovered
                } else {
                    &visuals.widgets.inactive
                };
                ui.painter().rect_filled(
                    rect,
                    egui::CornerRadius::same(4),
                    widget.bg_fill,
                );
                draw_template_action_icon(ui, rect, icon, widget.fg_stroke);
                response
            })
            .inner
            .on_hover_text(tooltip)
            .clicked()
        }

        fn draw_template_action_icon(
            ui: &egui::Ui,
            rect: egui::Rect,
            icon: TemplateActionIcon,
            stroke: egui::Stroke,
        ) {
            let size = 18.0;
            let scale = size / 24.0;
            let origin = rect.center() - egui::vec2(size / 2.0, size / 2.0);
            let point = |x: f32, y: f32| {
                egui::pos2(origin.x + x * scale, origin.y + y * scale)
            };
            let painter = ui.painter();

            match icon {
                TemplateActionIcon::Folder => {
                    painter.add(egui::Shape::line(
                        vec![
                            point(3.0, 8.0),
                            point(3.0, 6.0),
                            point(5.0, 4.0),
                            point(9.0, 4.0),
                            point(11.0, 7.0),
                            point(19.0, 7.0),
                            point(21.0, 9.0),
                            point(21.0, 18.0),
                            point(19.0, 20.0),
                            point(5.0, 20.0),
                            point(3.0, 18.0),
                            point(3.0, 8.0),
                        ],
                        stroke,
                    ));
                }
                TemplateActionIcon::Plus => {
                    painter.line_segment([point(12.0, 5.0), point(12.0, 19.0)], stroke);
                    painter.line_segment([point(5.0, 12.0), point(19.0, 12.0)], stroke);
                }
                TemplateActionIcon::Minus => {
                    painter.line_segment([point(5.0, 12.0), point(19.0, 12.0)], stroke);
                }
            }
        }
        if choose_template {
            if let Some(path) = rfd::FileDialog::new()
                .add_filter("Word template", &["docx"])
                .pick_file()
            {
                self.add_template(path);
            }
        }
        if choose_output {
            if let Some(path) = rfd::FileDialog::new()
                .add_filter("Word document", &["docx"])
                .set_file_name("labels.docx")
                .save_file()
            {
                self.output_path = Some(path);
            }
        }
        if create_template {
            self.create_template();
        }
        if forget_template {
            self.settings.forget_selected_template();
            self.status = "Template removed from the library; its file was not deleted.".to_owned();
            self.status_is_error = false;
        }
    }

    fn save(&mut self, storage: &mut dyn eframe::Storage) {
        self.save_persistent_settings(storage);
    }
}

