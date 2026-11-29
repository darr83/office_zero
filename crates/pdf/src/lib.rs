//! PDF export.
//!
//! The interface lays the pages out (the same layout the user sees), then
//! describes every page as a list of positioned items: words, rectangles,
//! lines, pictures and links. This crate draws that list into a PDF with
//! krilla, embedding the fonts that were used, so the PDF matches the screen.
//!
//! Coordinates in the list are CSS pixels from the top-left of the page
//! (96 per inch). Text is placed at its baseline.

mod fonts;

use std::collections::HashMap;

use krilla::color::rgb;
use krilla::geom::{PathBuilder, Point, Rect, Size};
use krilla::image::Image;
use krilla::page::PageSettings;
use krilla::paint::{Fill, LineCap, Stroke, StrokeDash};
use krilla::text::TextDirection;
use krilla::Document;
use serde::Deserialize;

pub use fonts::FontLibrary;

/// Points per CSS pixel.
const PT_PER_PX: f32 = 0.75;

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DisplayList {
    #[serde(default)]
    pub title: Option<String>,
    pub fonts: Vec<FontSpec>,
    pub pages: Vec<PageItems>,
}

/// A font as the interface asked for it: CSS family list, weight and style.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FontSpec {
    pub families: Vec<String>,
    #[serde(default = "normal_weight")]
    pub weight: u16,
    #[serde(default)]
    pub italic: bool,
}

fn normal_weight() -> u16 {
    400
}

#[derive(Debug, Clone, Deserialize)]
pub struct PageItems {
    pub width: f32,
    pub height: f32,
    pub items: Vec<Item>,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(tag = "k", rename_all = "camelCase")]
pub enum Item {
    /// Text drawn from `(x, y)` where `y` is the baseline. `s` is the font size
    /// in pixels and `f` an index into the font list.
    Text {
        x: f32,
        y: f32,
        s: f32,
        f: usize,
        c: String,
        t: String,
    },
    Rect {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        c: String,
    },
    Line {
        x1: f32,
        y1: f32,
        x2: f32,
        y2: f32,
        w: f32,
        c: String,
        #[serde(default)]
        dash: bool,
    },
    Image {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        src: String,
    },
    Link {
        x: f32,
        y: f32,
        w: f32,
        h: f32,
        url: String,
    },
}

#[derive(Debug, thiserror::Error)]
pub enum PdfError {
    #[error("a page has an impossible size")]
    PageSize,
    #[error("the PDF could not be written: {0}")]
    Write(String),
}

/// Draws the display list. `image` returns the bytes of a picture by key.
pub fn render(
    list: &DisplayList,
    fonts: &FontLibrary,
    image: &dyn Fn(&str) -> Option<Vec<u8>>,
) -> Result<Vec<u8>, PdfError> {
    let mut document = Document::new();
    if let Some(title) = list.title.as_ref().filter(|t| !t.is_empty()) {
        document.set_metadata(
            krilla::metadata::Metadata::new()
                .title(title.clone())
                .creator("Office Zero".into()),
        );
    }
    let mut images: HashMap<String, Option<Image>> = HashMap::new();
    let mut resolved: HashMap<usize, Option<fonts::Resolved>> = HashMap::new();

    for page_items in &list.pages {
        let settings =
            PageSettings::from_wh(page_items.width * PT_PER_PX, page_items.height * PT_PER_PX)
                .ok_or(PdfError::PageSize)?;
        let mut page = document.start_page_with(settings);
        let mut links = Vec::new();
        {
            let mut surface = page.surface();
            for item in &page_items.items {
                match item {
                    Item::Rect { x, y, w, h, c } => {
                        let Some(rect) = Rect::from_xywh(
                            x * PT_PER_PX,
                            y * PT_PER_PX,
                            w * PT_PER_PX,
                            h * PT_PER_PX,
                        ) else {
                            continue;
                        };
                        let mut path = PathBuilder::new();
                        path.push_rect(rect);
                        if let Some(path) = path.finish() {
                            surface.set_stroke(None);
                            surface.set_fill(Some(fill(c)));
                            surface.draw_path(&path);
                        }
                    }
                    Item::Line {
                        x1,
                        y1,
                        x2,
                        y2,
                        w,
                        c,
                        dash,
                    } => {
                        let mut path = PathBuilder::new();
                        path.move_to(x1 * PT_PER_PX, y1 * PT_PER_PX);
                        path.line_to(x2 * PT_PER_PX, y2 * PT_PER_PX);
                        if let Some(path) = path.finish() {
                            surface.set_fill(None);
                            surface.set_stroke(Some(Stroke {
                                paint: colour(c).into(),
                                width: (w * PT_PER_PX).max(0.1),
                                line_cap: LineCap::Butt,
                                dash: dash.then(|| StrokeDash {
                                    array: vec![w * 3.0 * PT_PER_PX, w * 2.0 * PT_PER_PX],
                                    offset: 0.0,
                                }),
                                ..Stroke::default()
                            }));
                            surface.draw_path(&path);
                            surface.set_stroke(None);
                        }
                    }
                    Item::Image { x, y, w, h, src } => {
                        let picture = images
                            .entry(src.clone())
                            .or_insert_with(|| image(src).and_then(decode_image))
                            .clone();
                        let (Some(size), Some(origin)) = (
                            Size::from_wh((w * PT_PER_PX).max(0.1), (h * PT_PER_PX).max(0.1)),
                            Some(krilla::geom::Transform::from_translate(
                                x * PT_PER_PX,
                                y * PT_PER_PX,
                            )),
                        ) else {
                            continue;
                        };
                        match picture {
                            Some(picture) => {
                                surface.push_transform(&origin);
                                surface.draw_image(picture, size);
                                surface.pop();
                            }
                            None => {
                                // A format the PDF cannot hold: mark where the picture was.
                                if let Some(rect) = Rect::from_xywh(
                                    x * PT_PER_PX,
                                    y * PT_PER_PX,
                                    size.width(),
                                    size.height(),
                                ) {
                                    let mut path = PathBuilder::new();
                                    path.push_rect(rect);
                                    if let Some(path) = path.finish() {
                                        surface.set_fill(Some(fill("#eeeeee")));
                                        surface.set_stroke(Some(Stroke {
                                            paint: colour("#999999").into(),
                                            width: 0.75,
                                            ..Stroke::default()
                                        }));
                                        surface.draw_path(&path);
                                        surface.set_stroke(None);
                                    }
                                }
                            }
                        }
                    }
                    Item::Text { x, y, s, f, c, t } => {
                        let Some(spec) = list.fonts.get(*f) else {
                            continue;
                        };
                        let primary = resolved
                            .entry(*f)
                            .or_insert_with(|| fonts.resolve(spec))
                            .clone();
                        surface.set_stroke(None);
                        surface.set_fill(Some(fill(c)));
                        let size = s * PT_PER_PX;
                        let mut pen = x * PT_PER_PX;
                        for (font, segment) in fonts.segments(primary.as_ref(), spec, t) {
                            let Some(font) = font else {
                                pen += size * 0.5 * segment.chars().count() as f32;
                                continue;
                            };
                            surface.draw_text(
                                Point::from_xy(pen, y * PT_PER_PX),
                                font.font.clone(),
                                size,
                                &segment,
                                false,
                                TextDirection::Auto,
                            );
                            pen += font.advance(&segment, size);
                        }
                    }
                    Item::Link { x, y, w, h, url } => {
                        if let Some(rect) = Rect::from_xywh(
                            x * PT_PER_PX,
                            y * PT_PER_PX,
                            w * PT_PER_PX,
                            h * PT_PER_PX,
                        ) {
                            links.push((rect, url.clone()));
                        }
                    }
                }
            }
            surface.finish();
        }
        for (rect, url) in links {
            if !is_safe_link(&url) {
                continue;
            }
            page.add_annotation(
                krilla::annotation::LinkAnnotation::new(
                    rect,
                    krilla::annotation::Target::Action(krilla::action::LinkAction::new(url).into()),
                )
                .into(),
            );
        }
        page.finish();
    }
    document
        .finish()
        .map_err(|e| PdfError::Write(format!("{e:?}")))
}

/// Only web and mail links go into a PDF.
fn is_safe_link(url: &str) -> bool {
    let lower = url.to_ascii_lowercase();
    lower.starts_with("http://") || lower.starts_with("https://") || lower.starts_with("mailto:")
}

fn decode_image(bytes: Vec<u8>) -> Option<Image> {
    let data: krilla::Data = bytes.clone().into();
    match bytes.as_slice() {
        [0x89, b'P', b'N', b'G', ..] => Image::from_png(data, true).ok(),
        [0xFF, 0xD8, ..] => Image::from_jpeg(data, true).ok(),
        [b'G', b'I', b'F', ..] => Image::from_gif(data, true).ok(),
        [b'R', b'I', b'F', b'F', _, _, _, _, b'W', b'E', b'B', b'P', ..] => {
            Image::from_webp(data, true).ok()
        }
        _ => None,
    }
}

/// Parses `#rgb` or `#rrggbb`. Anything else is black.
fn colour(text: &str) -> rgb::Color {
    let hex = text.trim().trim_start_matches('#');
    let value = |s: &str| u8::from_str_radix(s, 16).ok();
    let parsed = match hex.len() {
        6 => (|| Some((value(&hex[0..2])?, value(&hex[2..4])?, value(&hex[4..6])?)))(),
        3 => (|| {
            let d = |i: usize| value(&hex[i..=i]).map(|v| v * 17);
            Some((d(0)?, d(1)?, d(2)?))
        })(),
        _ => None,
    };
    let (r, g, b) = parsed.unwrap_or((0, 0, 0));
    rgb::Color::new(r, g, b)
}

fn fill(text: &str) -> Fill {
    Fill {
        paint: colour(text).into(),
        ..Fill::default()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn colours_parse() {
        assert_eq!(
            format!("{:?}", colour("#ff0080")),
            format!("{:?}", rgb::Color::new(255, 0, 128))
        );
        assert_eq!(
            format!("{:?}", colour("#0f0")),
            format!("{:?}", rgb::Color::new(0, 255, 0))
        );
        assert_eq!(
            format!("{:?}", colour("nonsense")),
            format!("{:?}", rgb::Color::new(0, 0, 0))
        );
    }

    #[test]
    fn only_web_and_mail_links_are_kept() {
        assert!(is_safe_link("https://example.org"));
        assert!(is_safe_link("mailto:a@example.org"));
        assert!(!is_safe_link("file:///C:/Windows/system32"));
        assert!(!is_safe_link("javascript:alert(1)"));
    }
}
