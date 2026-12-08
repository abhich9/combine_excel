#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod combiner;
mod config;
mod gui;
mod splitter;

#[cfg(test)]
mod combiner_tests;
#[cfg(test)]
mod splitter_tests;

use eframe::egui;
use gui::ExcelCombineApp;

fn main() -> eframe::Result<()> {
    let native_options = eframe::NativeOptions {
        viewport: egui::ViewportBuilder::default()
            .with_inner_size([780.0, 740.0])
            .with_min_inner_size([580.0, 520.0])
            .with_title("Excel & CSV Combiner & Splitter v1.1.0")
            .with_drag_and_drop(true),
        ..Default::default()
    };

    eframe::run_native(
        "Excel & CSV Combiner & Splitter",
        native_options,
        Box::new(|cc| {
            gui::apply_custom_theme(&cc.egui_ctx);
            Ok(Box::new(ExcelCombineApp::default()))
        }),
    )
}
