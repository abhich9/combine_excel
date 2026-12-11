#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod combiner;
mod common;
mod config;
mod gui;
mod splitter;

#[cfg(test)]
mod combiner_tests;
#[cfg(test)]
mod splitter_tests;

use eframe::egui;
use gui::ExcelCombineApp;
use std::sync::Arc;

fn load_app_icon() -> Option<Arc<egui::IconData>> {
    let bytes = include_bytes!("../assets/icon.png");
    let img = image::load_from_memory(bytes).ok()?.into_rgba8();
    let (width, height) = img.dimensions();
    Some(Arc::new(egui::IconData {
        rgba: img.into_raw(),
        width,
        height,
    }))
}

fn main() -> eframe::Result<()> {
    let mut viewport = egui::ViewportBuilder::default()
        .with_inner_size([780.0, 740.0])
        .with_min_inner_size([580.0, 520.0])
        .with_title("Excel & CSV Combiner & Splitter v1.1.0")
        .with_drag_and_drop(true);

    if let Some(icon) = load_app_icon() {
        viewport = viewport.with_icon(icon);
    }

    let native_options = eframe::NativeOptions {
        viewport,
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
