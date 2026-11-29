//! Finding the font files that match what the interface drew with.

use std::collections::HashMap;
use std::sync::{Arc, Mutex};

use fontdb::{Database, Family, Query, Style, Weight, ID};
use krilla::text::Font;
use skrifa::instance::LocationRef;
use skrifa::{FontRef, MetadataProvider};

use crate::FontSpec;

/// A font face ready to draw with.
#[derive(Clone)]
pub struct Resolved {
    pub id: ID,
    pub font: Font,
    data: Arc<Vec<u8>>,
    index: u32,
}

impl Resolved {
    fn has_char(&self, ch: char) -> bool {
        covers(&self.data, self.index, ch)
    }

    /// Width of the text at `size`, from glyph advances.
    pub fn advance(&self, text: &str, size: f32) -> f32 {
        let Ok(font) = FontRef::from_index(&self.data, self.index) else {
            return 0.0;
        };
        let charmap = font.charmap();
        let metrics = font.glyph_metrics(skrifa::instance::Size::new(size), LocationRef::default());
        text.chars()
            .filter_map(|ch| charmap.map(ch))
            .filter_map(|glyph| metrics.advance_width(glyph))
            .sum()
    }
}

/// The fonts available for export: the ones bundled with Office Zero and,
/// optionally, the ones installed on the computer.
pub struct FontLibrary {
    db: Database,
    faces: Mutex<HashMap<ID, Option<Resolved>>>,
    fallback: Mutex<HashMap<char, Option<ID>>>,
}

impl FontLibrary {
    /// A library of the given font files, plus system fonts if `system` is true.
    pub fn new(bundled: Vec<Vec<u8>>, system: bool) -> Self {
        let mut db = Database::new();
        for data in bundled {
            db.load_font_data(data);
        }
        if system {
            db.load_system_fonts();
        }
        db.set_serif_family("Liberation Serif");
        db.set_sans_serif_family("Liberation Sans");
        db.set_monospace_family("Liberation Mono");
        FontLibrary {
            db,
            faces: Mutex::new(HashMap::new()),
            fallback: Mutex::new(HashMap::new()),
        }
    }

    fn face(&self, id: ID) -> Option<Resolved> {
        let mut faces = self.faces.lock().ok()?;
        faces
            .entry(id)
            .or_insert_with(|| {
                let (data, index) = self
                    .db
                    .with_face_data(id, |data, index| (data.to_vec(), index))?;
                let data = Arc::new(data);
                let font = Font::new(data.as_ref().clone().into(), index)?;
                Some(Resolved {
                    id,
                    font,
                    data,
                    index,
                })
            })
            .clone()
    }

    /// The face the interface's family list, weight and style lead to.
    pub fn resolve(&self, spec: &FontSpec) -> Option<Resolved> {
        let families: Vec<Family<'_>> = spec
            .families
            .iter()
            .map(|name| match name.to_ascii_lowercase().as_str() {
                "serif" => Family::Serif,
                "sans-serif" => Family::SansSerif,
                "monospace" => Family::Monospace,
                _ => Family::Name(name),
            })
            .chain([Family::SansSerif])
            .collect();
        let query = Query {
            families: &families,
            weight: Weight(spec.weight),
            style: if spec.italic {
                Style::Italic
            } else {
                Style::Normal
            },
            ..Query::default()
        };
        self.db.query(&query).and_then(|id| self.face(id))
    }

    fn fallback_for(&self, ch: char, spec: &FontSpec) -> Option<Resolved> {
        let cached = self
            .fallback
            .lock()
            .ok()
            .and_then(|cache| cache.get(&ch).copied());
        let id = match cached {
            Some(id) => id,
            None => {
                let wanted = if spec.italic {
                    Style::Italic
                } else {
                    Style::Normal
                };
                let mut found = None;
                for info in self.db.faces() {
                    let covers = self
                        .db
                        .with_face_data(info.id, |data, index| covers(data, index, ch))
                        .unwrap_or(false);
                    if covers {
                        let better = info.style == wanted;
                        if found.is_none() || better {
                            found = Some(info.id);
                        }
                        if better {
                            break;
                        }
                    }
                }
                if let Ok(mut cache) = self.fallback.lock() {
                    cache.insert(ch, found);
                }
                found
            }
        };
        id.and_then(|id| self.face(id))
    }

    /// Splits text into pieces that one face can draw, using fallback faces
    /// for characters the main one lacks.
    pub fn segments(
        &self,
        primary: Option<&Resolved>,
        spec: &FontSpec,
        text: &str,
    ) -> Vec<(Option<Resolved>, String)> {
        let mut out: Vec<(Option<Resolved>, String)> = Vec::new();
        for ch in text.chars() {
            let face = match primary {
                Some(face) if face.has_char(ch) || ch.is_whitespace() => Some(face.clone()),
                _ => self.fallback_for(ch, spec).or_else(|| primary.cloned()),
            };
            let same = match (out.last(), &face) {
                (Some((Some(a), _)), Some(b)) => a.id == b.id,
                (Some((None, _)), None) => true,
                _ => false,
            };
            if same {
                if let Some(last) = out.last_mut() {
                    last.1.push(ch);
                }
            } else {
                out.push((face, ch.to_string()));
            }
        }
        out
    }
}

/// Whether the face at `index` in `data` has a glyph for `ch`.
fn covers(data: &[u8], index: u32, ch: char) -> bool {
    FontRef::from_index(data, index)
        .map(|font| font.charmap().map(ch).is_some())
        .unwrap_or(false)
}
