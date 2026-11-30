use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

use ooxml_drawingml::{
    ColorValue, ShapeFill, ShapeOutline, Theme, preset_geometry_default_adjustments,
    preset_geometry_to_path, resolve_color_value_to_hex, resolve_color_value_to_hex_with_theme,
};
use pptx_parse::{
    GraphicFrameData, PptxPackage, ShapeBase, ShapeNode, ShapeTransform, Slide, TextBody,
    master_for_layout,
};
use serde::de::DeserializeOwned;
use yrs::{
    Any, Array, ArrayPrelim, ArrayRef, Doc, Map, MapPrelim, MapRef, Out, ReadTxn, TextRef,
    Transact, TransactionMut, WriteTxn,
};

use crate::comments::{
    baseline_comments, flavor_key, seed_comments, snapshot_comments, snapshot_flavor,
};
use crate::paragraph::{ParagraphCascade, SlideParents, find_placeholder};
use crate::story::{
    baseline_story, seed_plain_story, seed_story, snapshot_story, validate_story,
    validate_text_style,
};
use crate::{
    DeckSession, DeckSnapshot, EditCtx, EditError, EditResult, META, PendingMedia, PictureDraft,
    PresetShapeDraft, SHAPES, SLIDE_ORDER, SLIDES, STORIES, ShapeAdjustReceipt, ShapeDraft,
    ShapeFillReceipt, ShapeKind, ShapeReceipt, ShapeRect, ShapeSnapshot, ShapeStroke,
    ShapeStrokeReceipt, ShapeZOrderReceipt, SlideReceipt, SlideScope, SlideSnapshot,
    TransformReceipt,
};

/// The only deck schema this engine reads. Parsed package data (layouts,
/// masters, themes, relationships, media) is never stored in the document; it is
/// derived from the fingerprinted source package.
const SCHEMA_VERSION: f64 = 7.0;
const MAX_GEOMETRY: i64 = 1_000_000_000_000_000;
const MAX_SHAPE_DEPTH: usize = 128;
const EMU_PER_POINT: f64 = 12_700.0;
const MAX_ADJUSTMENTS: usize = 32;
const MAX_ADJUSTMENT_INDEX: usize = 32;
/// Stays well under the 16 MiB collaboration frame cap.
const MAX_PENDING_PICTURE_BYTES: usize = 8 * 1024 * 1024;

pub(crate) fn seed_doc(doc: &Doc, package: &PptxPackage, fingerprint: &str) -> EditResult<()> {
    let mut txn = doc.transact_mut_with("pptx:bootstrap");
    let meta = txn.get_or_insert_map(META);
    meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION);
    meta.insert(&mut txn, "fingerprint", fingerprint);
    meta.insert(&mut txn, "widthEmu", package.presentation.width_emu as f64);
    meta.insert(
        &mut txn,
        "heightEmu",
        package.presentation.height_emu as f64,
    );
    meta.insert(
        &mut txn,
        "commentFlavor",
        flavor_key(package.comment_flavor.unwrap_or_default()),
    );
    let order = txn.get_or_insert_array(SLIDE_ORDER);
    let slides = txn.get_or_insert_map(SLIDES);
    let shapes = txn.get_or_insert_map(SHAPES);
    let stories = txn.get_or_insert_map(STORIES);
    let mut slide_id_by_part: HashMap<String, String> = HashMap::new();

    for (slide_index, slide) in package.slides.iter().enumerate() {
        let theme = pptx_parse::slide_theme(package, Some(&slide.part_path), None);
        let slide_id = seeded_slide_id(slide_index, package.presentation.slides[slide_index].id);
        order.push_back(&mut txn, slide_id.as_str());
        let slide_map = slides.insert(&mut txn, slide_id.as_str(), MapPrelim::default());
        slide_map.insert(&mut txn, "id", slide_id.as_str());
        slide_map.insert(&mut txn, "sourcePartPath", slide.part_path.as_str());
        if let Some(layout) = &slide.layout_part_path {
            slide_map.insert(&mut txn, "layoutPartPath", layout.as_str());
        }
        if let Some(name) = &slide.name {
            slide_map.insert(&mut txn, "name", name.as_str());
        }
        if !slide.notes.is_empty() {
            slide_map.insert(&mut txn, "notes", slide.notes.as_str());
        }
        let shape_order = slide_map.insert(&mut txn, "shapes", ArrayPrelim::default());
        for (shape_index, shape) in slide.shapes.iter().enumerate() {
            let shape_id = seed_shape(
                &shapes,
                &stories,
                &mut txn,
                &slide_id,
                &shape_index.to_string(),
                shape,
                Some(&theme),
            )?;
            shape_order.push_back(&mut txn, shape_id.as_str());
        }
        slide_id_by_part.insert(slide.part_path.clone(), slide_id);
    }
    seed_comments(&mut txn, package, &|part| {
        slide_id_by_part.get(part).cloned()
    })?;
    Ok(())
}

fn seed_shape(
    shapes: &MapRef,
    stories: &MapRef,
    txn: &mut TransactionMut<'_>,
    slide_id: &str,
    path: &str,
    shape: &ShapeNode,
    theme: Option<&Theme>,
) -> EditResult<String> {
    let shape_id = seeded_shape_id(slide_id, path);
    let shape_map = shapes.insert(txn, shape_id.as_str(), MapPrelim::default());
    let base = shape_base(shape);
    shape_map.insert(txn, "id", shape_id.as_str());
    shape_map.insert(txn, "sourceId", base.id as f64);
    shape_map.insert(txn, "name", base.name.as_str());
    shape_map.insert(txn, "x", base.transform.x as f64);
    shape_map.insert(txn, "y", base.transform.y as f64);
    shape_map.insert(txn, "width", base.transform.width as f64);
    shape_map.insert(txn, "height", base.transform.height as f64);
    shape_map.insert(txn, "rotationDeg", base.transform.rotation_deg);
    shape_map.insert(txn, "flipH", base.transform.flip_h);
    shape_map.insert(txn, "flipV", base.transform.flip_v);
    if base.hidden {
        shape_map.insert(txn, "hidden", true);
    }
    insert_json(
        &shape_map,
        txn,
        "placeholderJson",
        base.placeholder.as_ref(),
    )?;

    let mut text_story_ids = Vec::new();
    let mut child_ids = Vec::new();
    match shape {
        ShapeNode::Shape(shape) => {
            shape_map.insert(txn, "kind", "shape");
            shape_map.insert(txn, "geometry", shape.geometry.as_str());
            if !shape.has_preset_geometry {
                shape_map.insert(txn, "hasPresetGeometry", false);
            }
            let mut adjust_values = preset_geometry_default_adjustments(&shape.geometry)
                .into_iter()
                .collect::<BTreeMap<_, _>>();
            adjust_values.extend(shape.adjust_values.clone());
            insert_json(&shape_map, txn, "adjustValuesJson", Some(&adjust_values))?;
            insert_json(&shape_map, txn, "fillJson", shape.fill.as_ref())?;
            insert_json(&shape_map, txn, "outlineJson", shape.outline.as_ref())?;
            if let Some(body) = &shape.text {
                let story_id = format!("story:{shape_id}:0");
                seed_story(stories, txn, &story_id, body, theme)?;
                text_story_ids.push(story_id);
            }
        }
        ShapeNode::Picture(picture) => {
            shape_map.insert(txn, "kind", "picture");
            shape_map.insert(txn, "geometry", "rect");
            insert_json(&shape_map, txn, "fillJson", picture.fill.as_ref())?;
            insert_json(&shape_map, txn, "outlineJson", picture.outline.as_ref())?;
            if !picture.effects.is_empty() {
                insert_json(&shape_map, txn, "blipEffectsJson", Some(&picture.effects))?;
            }
            if let Some(media) = &picture.media_part_path {
                shape_map.insert(txn, "mediaPartPath", media.as_str());
            }
            shape_map.insert(txn, LINK, link_value(picture.link.as_deref()));
        }
        ShapeNode::GraphicFrame(frame) => {
            shape_map.insert(txn, "kind", "graphicFrame");
            shape_map.insert(txn, "geometry", "rect");
            insert_json(&shape_map, txn, "graphicJson", Some(&frame.data))?;
            if let pptx_parse::GraphicFrameData::Table(table) = &frame.data {
                for (row_index, row) in table.rows.iter().enumerate() {
                    for (cell_index, cell) in row.cells.iter().enumerate() {
                        let story_id = format!("story:{shape_id}:table:{row_index}:{cell_index}");
                        seed_story(stories, txn, &story_id, &cell.text, theme)?;
                        text_story_ids.push(story_id);
                    }
                }
            }
        }
        ShapeNode::Group(group) => {
            shape_map.insert(txn, "kind", "group");
            shape_map.insert(txn, "geometry", "group");
            for (child_index, child) in group.children.iter().enumerate() {
                child_ids.push(seed_shape(
                    shapes,
                    stories,
                    txn,
                    slide_id,
                    &seeded_child_path(path, child_index),
                    child,
                    theme,
                )?);
            }
        }
    }
    shape_map.insert(txn, "textStories", string_array(&text_story_ids));
    shape_map.insert(txn, "children", string_array(&child_ids));
    Ok(shape_id)
}

/// The file text body a seeded story was read from: a shape's body or a table
/// cell's. Stories of shapes added in the session have none.
pub(crate) fn source_text_body<'a>(
    package: &'a PptxPackage,
    story_id: &str,
) -> Option<&'a TextBody> {
    source_story(package, story_id).map(|(_, _, body)| body)
}

/// Whether a seeded story is the text of an equation's fallback.
pub(crate) fn is_equation_story(package: &PptxPackage, story_id: &str) -> bool {
    matches!(
        source_story(package, story_id),
        Some((_, ShapeNode::Shape(shape), _)) if shape.equation
    )
}

/// The slide, node and text body of a seeded story.
fn source_story<'a>(
    package: &'a PptxPackage,
    story_id: &str,
) -> Option<(&'a Slide, &'a ShapeNode, &'a TextBody)> {
    let rest = story_id.strip_prefix("story:slide:")?;
    let (slide_index, rest) = rest.split_once(':')?;
    let slide = package.slides.get(slide_index.parse::<usize>().ok()?)?;
    let (_, rest) = rest.split_once(":shape:")?;
    let (path, suffix) = rest.split_once(':')?;
    let mut nodes = slide.shapes.as_slice();
    let mut node = None;
    for index in path.split('.') {
        let found = nodes.get(index.parse::<usize>().ok()?)?;
        nodes = match found {
            ShapeNode::Group(group) => &group.children,
            _ => &[],
        };
        node = Some(found);
    }
    let node = node?;
    let body = match (node, suffix.split(':').collect::<Vec<_>>().as_slice()) {
        (ShapeNode::Shape(shape), ["0"]) => shape.text.as_ref(),
        (ShapeNode::GraphicFrame(frame), ["table", row, cell]) => match &frame.data {
            GraphicFrameData::Table(table) => Some(
                &table
                    .rows
                    .get(row.parse::<usize>().ok()?)?
                    .cells
                    .get(cell.parse::<usize>().ok()?)?
                    .text,
            ),
            _ => None,
        },
        _ => None,
    }?;
    Some((slide, node, body))
}

/// The `marL` and `indent` a seeded story's paragraph at `index` inherits, as
/// `pptx-render` folds them.
pub(crate) fn inherited_indents(
    package: &PptxPackage,
    story_id: &str,
    index: usize,
    level: u32,
) -> [Option<i64>; 2] {
    let Some((slide, node, body)) = source_story(package, story_id) else {
        return [None; 2];
    };
    // A table cell has only its own list styles.
    let mut cascade = ParagraphCascade {
        primary: Some(body),
        ..ParagraphCascade::default()
    };
    if let ShapeNode::Shape(shape) = node {
        let parents = SlideParents::resolve(package, Some(&slide.part_path), None);
        let placeholder = shape.base.placeholder.as_ref();
        let placeholder_body = |shapes| match find_placeholder(shapes, placeholder?)? {
            ShapeNode::Shape(shape) => shape.text.as_ref(),
            _ => None,
        };
        cascade = ParagraphCascade {
            layout: parents
                .layout
                .and_then(|layout| placeholder_body(&layout.shapes)),
            master: parents
                .master
                .and_then(|master| placeholder_body(&master.shapes)),
            master_slide: parents.master,
            default_style: &package.presentation.default_text_style,
            default_paragraph: package.presentation.default_text_paragraph.as_deref(),
            placeholder,
            ..cascade
        };
    }
    let properties = cascade.properties(index, None, level, None);
    [properties.margin_left, properties.indent]
}

fn seeded_slide_id(slide_index: usize, reference_id: u32) -> String {
    format!("slide:{slide_index}:{reference_id}")
}

fn seeded_shape_id(slide_id: &str, path: &str) -> String {
    format!("{slide_id}:shape:{path}")
}

fn seeded_child_path(path: &str, child_index: usize) -> String {
    format!("{path}.{child_index}")
}

pub(crate) fn shape_base(shape: &ShapeNode) -> &ShapeBase {
    match shape {
        ShapeNode::Shape(shape) => &shape.base,
        ShapeNode::Picture(shape) => &shape.base,
        ShapeNode::GraphicFrame(shape) => &shape.base,
        ShapeNode::Group(shape) => &shape.base,
    }
}

fn insert_json<T: serde::Serialize>(
    map: &MapRef,
    txn: &mut TransactionMut<'_>,
    key: &str,
    value: Option<&T>,
) -> EditResult<()> {
    if let Some(value) = value {
        let json =
            serde_json::to_string(value).map_err(|error| EditError::Json(error.to_string()))?;
        map.insert(txn, key, json);
    }
    Ok(())
}

impl DeckSession {
    pub fn snapshot(&self) -> EditResult<DeckSnapshot> {
        snapshot_doc(&self.doc, &self.package)
    }

    /// Slide ids in deck order, matching `snapshot().slides` without walking shapes.
    pub fn slide_ids(&self) -> EditResult<Vec<String>> {
        let txn = self.doc.transact();
        let slides = required_map(&txn, SLIDES)?;
        let ids = live_slide_order(&txn)?;
        for slide_id in &ids {
            if slides
                .get(&txn, slide_id)
                .and_then(|value| value.cast::<MapRef>().ok())
                .is_none()
            {
                return Err(EditError::InvalidState(format!("missing slide {slide_id}")));
            }
        }
        Ok(ids)
    }

    /// Snapshot one slide without materializing the rest of the deck.
    pub fn slide_scope(&self, slide_index: usize) -> EditResult<SlideScope> {
        slide_scope(&self.doc, &self.package, slide_index)
    }

    pub fn insert_slide(
        &self,
        context: &EditCtx,
        index: u32,
        layout_part_path: Option<&str>,
    ) -> EditResult<SlideReceipt> {
        if let Some(path) = layout_part_path
            && !self
                .package
                .layouts
                .iter()
                .any(|layout| layout.part_path == path)
        {
            return Err(EditError::InvalidState(format!(
                "unknown slide layout {path:?}"
            )));
        }
        let slide_id = self.next_id("slide");
        let mut txn = self.transact_for(context);
        let order = required_order(&txn)?;
        let length = live_slide_entries(&order, &txn)?.len() as u32;
        if index > length {
            return Err(EditError::OutOfBounds { index, length });
        }
        let position = slide_insert_position(&order, &txn, index)?;
        let slides = required_map(&txn, SLIDES)?;
        let slide = slides.insert(&mut txn, slide_id.as_str(), MapPrelim::default());
        slide.insert(&mut txn, "id", slide_id.as_str());
        slide.insert(&mut txn, "name", format!("Slide {}", length + 1));
        if let Some(layout_part_path) = layout_part_path {
            slide.insert(&mut txn, "layoutPartPath", layout_part_path);
        }
        slide.insert(&mut txn, "shapes", ArrayPrelim::default());
        order.insert(&mut txn, position, slide_id.as_str());
        Ok(SlideReceipt {
            slide_id,
            from_index: None,
            to_index: Some(index),
        })
    }

    /// Gives a slide its layout's text placeholders, as PowerPoint's New
    /// Slide does: each title, subtitle, body or content placeholder of the
    /// layout (not date, footer, slide number, header, picture, chart, table
    /// or media ones) becomes an empty text shape tied to it by a copy of its
    /// `p:ph`, at the layout's position, else the master's. A placeholder
    /// with no size in either is refused. Returns the new shapes' ids.
    pub fn add_layout_placeholders(
        &self,
        context: &EditCtx,
        slide_id: &str,
    ) -> EditResult<Vec<String>> {
        let layout_path = {
            let txn = self.doc.transact();
            map_string(&slide_ref(&txn, slide_id)?, &txn, "layoutPartPath")
        };
        let Some(layout) = layout_path.as_deref().and_then(|path| {
            self.package
                .layouts
                .iter()
                .find(|layout| layout.part_path == path)
        }) else {
            return Ok(Vec::new());
        };
        let master = master_for_layout(&self.package, Some(layout));
        let mut drafts = Vec::new();
        for node in &layout.shapes {
            let ShapeNode::Shape(shape) = node else {
                continue;
            };
            let Some(placeholder) = &shape.base.placeholder else {
                continue;
            };
            if !matches!(
                placeholder.placeholder_type.as_deref(),
                None | Some("title" | "ctrTitle" | "subTitle" | "body" | "obj")
            ) {
                continue;
            }
            let from_master = master
                .and_then(|master| find_placeholder(&master.shapes, placeholder))
                .map(|node| &shape_base(node).transform);
            let transform = [Some(&shape.base.transform), from_master]
                .into_iter()
                .flatten()
                .find(|transform| transform.width > 0 && transform.height > 0)
                .ok_or_else(|| {
                    EditError::InvalidGeometry(format!(
                        "the layout's placeholder {:?} has no size",
                        shape.base.name
                    ))
                })?;
            drafts.push((&shape.base.name, placeholder, transform));
        }
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let shapes = required_map(&txn, SHAPES)?;
        let stories = required_map(&txn, STORIES)?;
        let mut ids = Vec::with_capacity(drafts.len());
        for (name, placeholder, transform) in drafts {
            let shape_id = self.next_id("shape");
            let story_id = format!("story:{shape_id}:0");
            seed_plain_story(
                &stories,
                &mut txn,
                &story_id,
                &self.next_id("para"),
                "",
                &crate::TextStyle::default(),
            );
            let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
            shape.insert(&mut txn, "id", shape_id.as_str());
            shape.insert(&mut txn, "sourceId", 0_f64);
            shape.insert(&mut txn, "kind", "shape");
            shape.insert(&mut txn, "name", name.as_str());
            shape.insert(&mut txn, "x", transform.x as f64);
            shape.insert(&mut txn, "y", transform.y as f64);
            shape.insert(&mut txn, "width", transform.width as f64);
            shape.insert(&mut txn, "height", transform.height as f64);
            shape.insert(&mut txn, "rotationDeg", 0_f64);
            shape.insert(&mut txn, "flipH", false);
            shape.insert(&mut txn, "flipV", false);
            shape.insert(&mut txn, "geometry", "rect");
            insert_json(&shape, &mut txn, "placeholderJson", Some(placeholder))?;
            shape.insert(
                &mut txn,
                "textStories",
                string_array(std::slice::from_ref(&story_id)),
            );
            shape.insert(&mut txn, "children", string_array(&[]));
            order.push_back(&mut txn, shape_id.as_str());
            ids.push(shape_id);
        }
        Ok(ids)
    }

    pub fn set_slide_notes(&self, context: &EditCtx, slide_id: &str, text: &str) -> EditResult<()> {
        crate::model::validate_xml_text(text)?;
        self.automatic_undo_barrier();
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        slide.insert(&mut txn, "notes", text);
        drop(txn);
        self.automatic_undo_barrier();
        Ok(())
    }

    pub fn delete_slide(&self, context: &EditCtx, slide_id: &str) -> EditResult<SlideReceipt> {
        let mut txn = self.transact_for(context);
        let order = required_order(&txn)?;
        let index = live_slide_entries(&order, &txn)?
            .iter()
            .position(|(_, id)| id == slide_id)
            .ok_or_else(|| EditError::SlideNotFound(slide_id.to_owned()))?
            as u32;
        let slides = required_map(&txn, SLIDES)?;
        let slide = slide_ref(&txn, slide_id)?;
        let shape_order = slide_shape_order(&slide, &txn)?;
        let shape_ids = live_shape_order(&shape_order, &txn)?;
        remove_shape_entries(&mut txn, &shape_ids)?;
        let comments = required_map(&txn, crate::COMMENTS)?;
        let comment_ids: Vec<String> = comments
            .iter(&txn)
            .filter_map(|(id, value)| {
                let entry = value.cast::<MapRef>().ok()?;
                (map_string(&entry, &txn, "slideId").as_deref() == Some(slide_id))
                    .then(|| id.to_owned())
            })
            .collect();
        for id in comment_ids {
            comments.remove(&mut txn, &id);
        }
        remove_slide_entries(&mut txn, &order, slide_id);
        slides.remove(&mut txn, slide_id);
        Ok(SlideReceipt {
            slide_id: slide_id.to_owned(),
            from_index: Some(index),
            to_index: None,
        })
    }

    pub fn move_slide(
        &self,
        context: &EditCtx,
        slide_id: &str,
        to_index: u32,
    ) -> EditResult<SlideReceipt> {
        let mut txn = self.transact_for(context);
        let order = required_order(&txn)?;
        let live = live_slide_entries(&order, &txn)?;
        let length = live.len() as u32;
        if to_index >= length {
            return Err(EditError::OutOfBounds {
                index: to_index,
                length,
            });
        }
        let from_index =
            live.iter()
                .position(|(_, id)| id == slide_id)
                .ok_or_else(|| EditError::SlideNotFound(slide_id.to_owned()))? as u32;
        if from_index != to_index {
            remove_slide_entries(&mut txn, &order, slide_id);
            let position = slide_insert_position(&order, &txn, to_index)?;
            order.insert(&mut txn, position, slide_id);
        }
        Ok(SlideReceipt {
            slide_id: slide_id.to_owned(),
            from_index: Some(from_index),
            to_index: Some(to_index),
        })
    }

    pub fn add_text_box(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &ShapeDraft,
    ) -> EditResult<ShapeReceipt> {
        validate_rect(draft.rect)?;
        crate::model::validate_xml_text(&draft.name)?;
        crate::model::validate_xml_text(&draft.text)?;
        validate_text_style(&draft.style)?;
        let shape_id = self.next_id("shape");
        let story_id = format!("story:{shape_id}:0");
        let paragraph_id = self.next_id("para");
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let index = order.len(&txn);
        let shapes = required_map(&txn, SHAPES)?;
        let stories = required_map(&txn, STORIES)?;
        seed_plain_story(
            &stories,
            &mut txn,
            &story_id,
            &paragraph_id,
            &draft.text,
            &draft.style,
        );
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "shape");
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", draft.rect.x as f64);
        shape.insert(&mut txn, "y", draft.rect.y as f64);
        shape.insert(&mut txn, "width", draft.rect.width as f64);
        shape.insert(&mut txn, "height", draft.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", "rect");
        insert_json(
            &shape,
            &mut txn,
            "fillJson",
            Some(&ShapeFill::named("none")),
        )?;
        shape.insert(
            &mut txn,
            "textStories",
            string_array(std::slice::from_ref(&story_id)),
        );
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    pub fn add_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &PresetShapeDraft,
    ) -> EditResult<ShapeReceipt> {
        validate_rect(draft.rect)?;
        crate::model::validate_xml_text(&draft.name)?;
        let aspect_ratio = draft.rect.width as f64 / draft.rect.height as f64;
        if preset_geometry_to_path(&draft.geometry, &Default::default(), aspect_ratio).is_none()
            && ooxml_drawingml::preset_geometry_layers(
                &draft.geometry,
                &Default::default(),
                aspect_ratio,
            )
            .is_none()
        {
            return Err(EditError::InvalidGeometry(format!(
                "unsupported preset geometry {}",
                draft.geometry
            )));
        }
        let fill = shape_fill(draft.fill.as_deref())?;
        let adjust_values = preset_geometry_default_adjustments(&draft.geometry)
            .into_iter()
            .collect::<BTreeMap<_, _>>();
        let shape_id = self.next_id("shape");
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let index = order.len(&txn);
        let shapes = required_map(&txn, SHAPES)?;
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "shape");
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", draft.rect.x as f64);
        shape.insert(&mut txn, "y", draft.rect.y as f64);
        shape.insert(&mut txn, "width", draft.rect.width as f64);
        shape.insert(&mut txn, "height", draft.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", draft.geometry.as_str());
        insert_json(&shape, &mut txn, "adjustValuesJson", Some(&adjust_values))?;
        insert_json(&shape, &mut txn, "fillJson", Some(&fill))?;
        shape.insert(&mut txn, "textStories", string_array(&[]));
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    /// Resolves a display-list image from the source package or shared edits.
    pub fn media_bytes(&self, asset_id: &str) -> EditResult<Vec<u8>> {
        if let Some(shape_id) = asset_id.strip_prefix("pending-media:") {
            let txn = self.doc.transact();
            let shape = shape_ref(&txn, shape_id)?;
            return pending_media_bytes(&shape, &txn)
                .map(|bytes| bytes.to_vec())
                .ok_or_else(|| EditError::InvalidState("pending media was not found".to_owned()));
        }
        self.package()
            .media
            .iter()
            .find(|media| media.part_path == asset_id)
            .map(|media| media.bytes.clone())
            .ok_or_else(|| EditError::InvalidState("media part was not found".to_owned()))
    }

    /// `save` mints the media part, content-type default and relationship.
    pub fn add_picture(
        &self,
        context: &EditCtx,
        slide_id: &str,
        draft: &PictureDraft,
    ) -> EditResult<ShapeReceipt> {
        validate_rect(draft.rect)?;
        crate::model::validate_xml_text(&draft.name)?;
        if draft.media_bytes.is_empty() {
            return Err(EditError::InvalidState(
                "a picture needs image data".to_owned(),
            ));
        }
        if draft.media_bytes.len() > MAX_PENDING_PICTURE_BYTES {
            return Err(EditError::InvalidState(format!(
                "image is {} bytes, exceeds the {MAX_PENDING_PICTURE_BYTES}-byte limit",
                draft.media_bytes.len()
            )));
        }
        if !pptx_parse::is_supported_image_content_type(&draft.content_type) {
            return Err(EditError::InvalidState(format!(
                "unsupported image type {:?}",
                draft.content_type
            )));
        }
        if let Some(link) = &draft.link {
            crate::model::validate_xml_text(link)?;
            if !pptx_parse::is_picture_link(link) {
                return Err(EditError::InvalidState(format!(
                    "a picture link must be an http(s) address of at most {} bytes",
                    pptx_parse::MAX_PICTURE_LINK_BYTES
                )));
            }
        }
        let shape_id = self.next_id("shape");
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let index = order.len(&txn);
        let shapes = required_map(&txn, SHAPES)?;
        let shape = shapes.insert(&mut txn, shape_id.as_str(), MapPrelim::default());
        shape.insert(&mut txn, "id", shape_id.as_str());
        shape.insert(&mut txn, "sourceId", 0_f64);
        shape.insert(&mut txn, "kind", "picture");
        shape.insert(&mut txn, "name", draft.name.as_str());
        shape.insert(&mut txn, "x", draft.rect.x as f64);
        shape.insert(&mut txn, "y", draft.rect.y as f64);
        shape.insert(&mut txn, "width", draft.rect.width as f64);
        shape.insert(&mut txn, "height", draft.rect.height as f64);
        shape.insert(&mut txn, "rotationDeg", 0_f64);
        shape.insert(&mut txn, "flipH", false);
        shape.insert(&mut txn, "flipV", false);
        shape.insert(&mut txn, "geometry", "rect");
        shape.insert(
            &mut txn,
            "pendingMedia",
            Any::Buffer(Arc::from(draft.media_bytes.as_slice())),
        );
        shape.insert(
            &mut txn,
            "pendingMediaContentType",
            draft.content_type.as_str(),
        );
        shape.insert(&mut txn, LINK, link_value(draft.link.as_deref()));
        shape.insert(&mut txn, "textStories", string_array(&[]));
        shape.insert(&mut txn, "children", string_array(&[]));
        order.push_back(&mut txn, shape_id.as_str());
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id,
            index,
        })
    }

    pub fn set_shape_fill(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        color: Option<&str>,
    ) -> EditResult<ShapeFillReceipt> {
        let fill = shape_fill(color)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        require_shape_kind(&shape, &txn)?;
        let before = optional_json::<ShapeFill, _>(&shape, &txn, "fillJson")?
            .as_ref()
            .and_then(fill_color);
        insert_json(&shape, &mut txn, "fillJson", Some(&fill))?;
        Ok(ShapeFillReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: fill_color(&fill),
        })
    }

    pub fn set_shape_stroke(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        stroke: &ShapeStroke,
    ) -> EditResult<ShapeStrokeReceipt> {
        let color = stroke.color.as_deref().map(color_value).transpose()?;
        if let Some(width) = stroke.width_pt
            && (!width.is_finite() || !(0.0..=1_000.0).contains(&width))
        {
            return Err(EditError::InvalidGeometry(format!(
                "stroke width {width}pt is outside the safe range"
            )));
        }
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        require_shape_kind(&shape, &txn)?;
        let existing = optional_json::<ShapeOutline, _>(&shape, &txn, "outlineJson")?;
        let before = existing.as_ref().and_then(outline_stroke);
        let outline = if stroke.color.is_none() && stroke.width_pt.is_none() {
            ShapeOutline::default()
        } else {
            let mut outline = existing.unwrap_or_default();
            if let Some(color) = color {
                if outline.width.is_none() {
                    outline.width = Some(EMU_PER_POINT);
                }
                outline.color = Some(color);
                outline.gradient = None;
            } else if outline.color.is_none() && outline.gradient.is_none() {
                outline.color = Some(color_value("#000000")?);
            }
            if let Some(width) = stroke.width_pt {
                outline.width = Some(width * EMU_PER_POINT);
            }
            outline
        };
        insert_json(&shape, &mut txn, "outlineJson", Some(&outline))?;
        Ok(ShapeStrokeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: outline_stroke(&outline),
        })
    }

    pub fn set_shape_adjust(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        adjustments: &BTreeMap<String, f64>,
    ) -> EditResult<ShapeAdjustReceipt> {
        validate_adjustments(adjustments)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        require_shape_kind(&shape, &txn)?;
        let geometry = required_string(&shape, &txn, "geometry")?;
        if geometry == "custom" {
            return Err(EditError::InvalidGeometry(
                "custom geometry does not support shape adjustments".to_owned(),
            ));
        }
        if !map_bool(&shape, &txn, "hasPresetGeometry").unwrap_or(true) {
            return Err(EditError::InvalidGeometry(
                "shape without preset geometry does not support shape adjustments".to_owned(),
            ));
        }
        let before = optional_json(&shape, &txn, "adjustValuesJson")?.unwrap_or_else(BTreeMap::new);
        let mut after = BTreeMap::new();
        for (name, value) in adjustments {
            let maximum = if geometry == "roundRect" && name == "adj" {
                0.5
            } else {
                1.0
            };
            after.insert(name.clone(), value.clamp(0.0, maximum));
        }
        insert_json(&shape, &mut txn, "adjustValuesJson", Some(&after))?;
        Ok(ShapeAdjustReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after,
        })
    }

    pub fn remove_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeReceipt> {
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let ids = live_shape_order(&order, &txn)?;
        let index =
            ids.iter()
                .position(|id| id == shape_id)
                .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))? as u32;
        remove_shape_entries(&mut txn, &[shape_id.to_owned()])?;
        for (index, id) in string_array_ref(&order, &txn).iter().enumerate().rev() {
            if id == shape_id {
                order.remove(&mut txn, index as u32);
            }
        }
        Ok(ShapeReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            index,
        })
    }

    pub fn move_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        x: i64,
        y: i64,
    ) -> EditResult<TransformReceipt> {
        validate_coordinate(x)?;
        validate_coordinate(y)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        let before = shape_rect(&shape, &txn, shape_id, &self.package)?;
        shape.insert(&mut txn, "x", x as f64);
        shape.insert(&mut txn, "y", y as f64);
        Ok(TransformReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: ShapeRect { x, y, ..before },
        })
    }

    /// Moves a shape to the top of its slide's paint order (drawn last).
    pub fn bring_to_front(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |length, _from| length - 1)
    }

    /// Moves a shape to the bottom of its slide's paint order (drawn first).
    pub fn send_to_back(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |_length, _from| 0)
    }

    /// Swaps a shape one step later in its slide's paint order.
    pub fn bring_forward(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |length, from| {
            (from + 1).min(length - 1)
        })
    }

    /// Swaps a shape one step earlier in its slide's paint order.
    pub fn send_backward(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
    ) -> EditResult<ShapeZOrderReceipt> {
        self.reorder_shape(context, slide_id, shape_id, |_length, from| {
            from.saturating_sub(1)
        })
    }

    fn reorder_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        to_index: impl FnOnce(u32, u32) -> u32,
    ) -> EditResult<ShapeZOrderReceipt> {
        let mut txn = self.transact_for(context);
        let slide = slide_ref(&txn, slide_id)?;
        let order = slide_shape_order(&slide, &txn)?;
        let ids = live_shape_order(&order, &txn)?;
        let length = ids.len() as u32;
        let from_index =
            ids.iter()
                .position(|id| id == shape_id)
                .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))? as u32;
        let target = to_index(length, from_index).min(length - 1);
        let mut seen = HashSet::new();
        let live: HashSet<&str> = ids.iter().map(String::as_str).collect();
        let stale: Vec<u32> = string_array_ref(&order, &txn)
            .iter()
            .enumerate()
            .filter_map(|(index, id)| {
                (!live.contains(id.as_str()) || !seen.insert(id.clone())).then_some(index as u32)
            })
            .collect();
        for index in stale.into_iter().rev() {
            order.remove(&mut txn, index);
        }
        if target != from_index {
            order.remove(&mut txn, from_index);
            order.insert(&mut txn, target, shape_id);
        }
        Ok(ShapeZOrderReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            from_index,
            to_index: target,
        })
    }

    pub fn resize_shape(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        width: i64,
        height: i64,
    ) -> EditResult<TransformReceipt> {
        let rect = ShapeRect {
            width,
            height,
            ..ShapeRect::default()
        };
        validate_rect(rect)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        let before = shape_rect(&shape, &txn, shape_id, &self.package)?;
        shape.insert(&mut txn, "width", width as f64);
        shape.insert(&mut txn, "height", height as f64);
        Ok(TransformReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: ShapeRect {
                width,
                height,
                ..before
            },
        })
    }

    pub fn set_shape_rect(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        rect: ShapeRect,
    ) -> EditResult<TransformReceipt> {
        validate_rect(rect)?;
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        let before = shape_rect(&shape, &txn, shape_id, &self.package)?;
        shape.insert(&mut txn, "x", rect.x as f64);
        shape.insert(&mut txn, "y", rect.y as f64);
        shape.insert(&mut txn, "width", rect.width as f64);
        shape.insert(&mut txn, "height", rect.height as f64);
        Ok(TransformReceipt {
            slide_id: slide_id.to_owned(),
            shape_id: shape_id.to_owned(),
            before,
            after: rect,
        })
    }

    /// Sets where a shape's text sits in it (`a:bodyPr@anchor`: `t`, `ctr`
    /// or `b`); `None` restores the file's or the placeholder's.
    pub fn set_text_anchor(
        &self,
        context: &EditCtx,
        slide_id: &str,
        shape_id: &str,
        anchor: Option<&str>,
    ) -> EditResult<()> {
        if let Some(anchor) = anchor {
            validate_text_anchor(anchor)?;
        }
        let mut txn = self.transact_for(context);
        require_shape_membership(&txn, slide_id, shape_id)?;
        let shape = shape_ref(&txn, shape_id)?;
        if required_string(&shape, &txn, "kind")? != "shape"
            || map_string_array(&shape, &txn, "textStories")?.is_empty()
        {
            return Err(EditError::InvalidText(format!(
                "shape {shape_id} has no text body"
            )));
        }
        match anchor {
            Some(anchor) => {
                shape.insert(&mut txn, TEXT_ANCHOR, anchor);
            }
            None => {
                shape.remove(&mut txn, TEXT_ANCHOR);
            }
        }
        Ok(())
    }
}

const TEXT_ANCHOR: &str = "textAnchor";
/// A picture's click link; null when it has none.
const LINK: &str = "link";

fn link_value(link: Option<&str>) -> Any {
    link.map_or(Any::Null, Any::from)
}

/// A picture's link, refused unless it is an http(s) address and a source
/// picture's is the file's own.
fn shape_link<T: ReadTxn>(
    shape: &MapRef,
    txn: &T,
    shape_id: &str,
    kind: ShapeKind,
    package: &PptxPackage,
) -> EditResult<Option<String>> {
    let link = match shape.get(txn, LINK) {
        None | Some(Out::Any(Any::Null)) => None,
        Some(Out::Any(Any::String(link))) => Some(link.to_string()),
        Some(_) => {
            return Err(EditError::InvalidState(format!(
                "invalid link on {shape_id}"
            )));
        }
    };
    if let Some(link) = &link {
        if kind != ShapeKind::Picture || !pptx_parse::is_picture_link(link) {
            return Err(EditError::InvalidState(format!(
                "invalid link on {shape_id}"
            )));
        }
        crate::model::validate_xml_text(link)
            .map_err(|error| EditError::InvalidState(error.to_string()))?;
    }
    if let Some(ShapeNode::Picture(source)) = source_node(package, shape_id)
        && source.link != link
    {
        return Err(EditError::InvalidState(format!(
            "the link of source picture {shape_id} changed"
        )));
    }
    Ok(link)
}

fn validate_text_anchor(anchor: &str) -> EditResult<()> {
    if matches!(anchor, "t" | "ctr" | "b") {
        Ok(())
    } else {
        Err(EditError::InvalidText(format!(
            "unrecognized text anchor {anchor:?}"
        )))
    }
}

/// Schema and fingerprint checks that need no package.
pub(crate) fn validate_meta(doc: &Doc) -> EditResult<()> {
    let txn = doc.transact();
    if let Some((root, _)) = txn
        .root_refs()
        .find(|(root, _)| !crate::DOCUMENT_ROOTS.contains(root))
    {
        return Err(EditError::InvalidState(format!(
            "unknown document root {root}"
        )));
    }
    let meta = required_map(&txn, META)?;
    if map_number(&meta, &txn, "schemaVersion") != Some(SCHEMA_VERSION) {
        return Err(EditError::InvalidState(
            "unsupported deck schema version".to_owned(),
        ));
    }
    if map_string(&meta, &txn, "fingerprint").is_none() {
        return Err(EditError::InvalidState("missing fingerprint".to_owned()));
    }
    Ok(())
}

/// Validates the doc against the package derived from its source and returns
/// the snapshot it computed internally.
pub(crate) fn validated_snapshot(doc: &Doc, package: &PptxPackage) -> EditResult<DeckSnapshot> {
    validate_meta(doc)?;
    let snapshot = snapshot_doc(doc, package)?;
    if snapshot.width_emu <= 0 || snapshot.height_emu <= 0 {
        return Err(EditError::InvalidState(
            "slide dimensions must be positive".to_owned(),
        ));
    }
    let txn = doc.transact();
    let stories = required_map(&txn, STORIES)?;
    for (story_id, value) in stories.iter(&txn) {
        let story = value
            .cast::<TextRef>()
            .map_err(|_| EditError::InvalidState(format!("story {story_id} is not text")))?;
        validate_story(&story, &txn, story_id)?;
    }
    Ok(snapshot)
}

/// Remote peers may change only the comment flavour in `pptx:meta`; seeding
/// and rebases write every other key.
pub(crate) fn validate_remote_meta(current: &Doc, staged: &Doc) -> EditResult<()> {
    let meta = |doc: &Doc| -> EditResult<Any> {
        use yrs::types::ToJson;
        let txn = doc.transact();
        let mut meta = required_map(&txn, META)?.to_json(&txn);
        if let Any::Map(entries) = &mut meta {
            Arc::make_mut(entries).remove("commentFlavor");
        }
        Ok(meta)
    };
    if meta(current)? != meta(staged)? {
        return Err(EditError::InvalidUpdate(
            "remote updates may not change deck metadata".to_owned(),
        ));
    }
    Ok(())
}

pub(crate) fn fingerprint_from_doc(doc: &Doc) -> EditResult<String> {
    let txn = doc.transact();
    let meta = required_map(&txn, META)?;
    map_string(&meta, &txn, "fingerprint")
        .ok_or_else(|| EditError::InvalidState("missing fingerprint".to_owned()))
}

/// The order entries readers show, with their array positions: the first
/// entry of each id that has a slide record. Writers never delete another
/// slide's entries (a stale or repeated one may be the entry a concurrent
/// Undo restores, or the only one a peer keeps), so they map a shown index
/// to an array position through this view instead.
fn live_slide_entries<T: ReadTxn>(order: &ArrayRef, txn: &T) -> EditResult<Vec<(u32, String)>> {
    let slides = required_map(txn, SLIDES)?;
    let mut seen = HashSet::new();
    Ok(order
        .iter(txn)
        .enumerate()
        .filter_map(|(position, value)| Some((position as u32, out_string(&value)?)))
        .filter(|(_, id)| slides.contains_key(txn, id) && seen.insert(id.clone()))
        .collect())
}

/// Removes every order entry of one slide, stale and repeated ones included.
fn remove_slide_entries(txn: &mut TransactionMut<'_>, order: &ArrayRef, slide_id: &str) {
    let positions: Vec<u32> = order
        .iter(txn)
        .enumerate()
        .filter(|(_, value)| out_string(value).as_deref() == Some(slide_id))
        .map(|(position, _)| position as u32)
        .collect();
    for position in positions.into_iter().rev() {
        order.remove(txn, position);
    }
}

/// The array position at which an entry shows at `index` of the live order.
fn slide_insert_position<T: ReadTxn>(order: &ArrayRef, txn: &T, index: u32) -> EditResult<u32> {
    let live = live_slide_entries(order, txn)?;
    Ok(live
        .get(index as usize)
        .map_or_else(|| order.len(txn), |(position, _)| *position))
}

/// Slide ids in deck order, first occurrence of each. An id whose slide
/// record a concurrent delete removed is skipped, as `live_shape_order` skips
/// removed shapes: the delete wins over a peer's move.
pub(crate) fn live_slide_order<T: ReadTxn>(txn: &T) -> EditResult<Vec<String>> {
    Ok(live_slide_entries(&required_order(txn)?, txn)?
        .into_iter()
        .map(|(_, id)| id)
        .collect())
}

pub(crate) fn live_shape_order<T: ReadTxn>(order: &ArrayRef, txn: &T) -> EditResult<Vec<String>> {
    let shapes = required_map(txn, SHAPES)?;
    let mut seen = HashSet::new();
    Ok(string_array_ref(order, txn)
        .into_iter()
        .filter(|id| shapes.contains_key(txn, id) && seen.insert(id.clone()))
        .collect())
}

fn snapshot_slide<T: ReadTxn>(
    slides: &MapRef,
    shapes: &MapRef,
    stories: &MapRef,
    package: &PptxPackage,
    txn: &T,
    slide_id: &str,
) -> EditResult<SlideSnapshot> {
    let slide = slides
        .get(txn, slide_id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .ok_or_else(|| EditError::InvalidState(format!("missing slide {slide_id}")))?;
    let source_part_path = map_string(&slide, txn, "sourcePartPath");
    let layout_part_path = map_string(&slide, txn, "layoutPartPath");
    let theme = pptx_parse::slide_theme(
        package,
        source_part_path.as_deref(),
        layout_part_path.as_deref(),
    );
    let shape_order = slide_shape_order(&slide, txn)?;
    let mut shape_snapshots = Vec::new();
    for shape_id in live_shape_order(&shape_order, txn)? {
        shape_snapshots.push(snapshot_shape(
            shapes,
            stories,
            txn,
            &shape_id,
            &mut HashSet::new(),
            package,
            Some(&theme),
        )?);
    }
    let notes = slide_notes(&slide, txn, package);
    Ok(SlideSnapshot {
        id: slide_id.to_owned(),
        source_part_path,
        layout_part_path,
        name: map_string(&slide, txn, "name"),
        notes,
        shapes: shape_snapshots,
    })
}

pub(crate) fn slide_scope(
    doc: &Doc,
    package: &PptxPackage,
    slide_index: usize,
) -> EditResult<SlideScope> {
    let txn = doc.transact();
    let meta = required_map(&txn, META)?;
    let slides = required_map(&txn, SLIDES)?;
    let shapes = required_map(&txn, SHAPES)?;
    let stories = required_map(&txn, STORIES)?;
    let order = live_slide_order(&txn)?;
    let slide_id = order.get(slide_index).ok_or(EditError::OutOfBounds {
        index: slide_index.min(u32::MAX as usize) as u32,
        length: order.len() as u32,
    })?;
    Ok(SlideScope {
        index: slide_index,
        slide: snapshot_slide(&slides, &shapes, &stories, package, &txn, slide_id)?,
        width_emu: required_i64(&meta, &txn, "widthEmu")?,
        height_emu: required_i64(&meta, &txn, "heightEmu")?,
    })
}

pub(crate) fn snapshot_doc(doc: &Doc, package: &PptxPackage) -> EditResult<DeckSnapshot> {
    let txn = doc.transact();
    let meta = required_map(&txn, META)?;
    let slides = required_map(&txn, SLIDES)?;
    let shapes = required_map(&txn, SHAPES)?;
    let stories = required_map(&txn, STORIES)?;
    let mut slide_snapshots = Vec::new();
    for slide_id in live_slide_order(&txn)? {
        slide_snapshots.push(snapshot_slide(
            &slides, &shapes, &stories, package, &txn, &slide_id,
        )?);
    }
    Ok(DeckSnapshot {
        width_emu: required_i64(&meta, &txn, "widthEmu")?,
        height_emu: required_i64(&meta, &txn, "heightEmu")?,
        slides: slide_snapshots,
        comment_flavor: snapshot_flavor(&txn)?,
        comments: snapshot_comments(&txn)?,
    })
}

pub(crate) fn slide_notes<T: ReadTxn>(slide: &MapRef, txn: &T, package: &PptxPackage) -> String {
    if let Some(notes) = map_string(slide, txn, "notes") {
        return notes;
    }
    let source_part_path = map_string(slide, txn, "sourcePartPath");
    package
        .slides
        .iter()
        .find(|source| Some(&source.part_path) == source_part_path.as_ref())
        .map(|source| source.notes.clone())
        .unwrap_or_default()
}

pub(crate) fn snapshot_shape<T: ReadTxn>(
    shapes: &MapRef,
    stories: &MapRef,
    txn: &T,
    shape_id: &str,
    visiting: &mut HashSet<String>,
    package: &PptxPackage,
    theme: Option<&Theme>,
) -> EditResult<ShapeSnapshot> {
    if visiting.len() >= MAX_SHAPE_DEPTH {
        return Err(EditError::InvalidState(format!(
            "shape nesting exceeds {MAX_SHAPE_DEPTH} levels"
        )));
    }
    if !visiting.insert(shape_id.to_owned()) {
        return Err(EditError::InvalidState(format!(
            "shape cycle at {shape_id}"
        )));
    }
    let shape = shapes
        .get(txn, shape_id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .ok_or_else(|| EditError::InvalidState(format!("missing shape {shape_id}")))?;
    let mut text_snapshots = Vec::new();
    for story_id in map_string_array(&shape, txn, "textStories")? {
        let story = stories
            .get(txn, &story_id)
            .and_then(|value| value.cast::<TextRef>().ok())
            .ok_or_else(|| EditError::InvalidState(format!("missing story {story_id}")))?;
        text_snapshots.push(snapshot_story(&story, txn, &story_id)?);
    }
    let mut children = Vec::new();
    for child_id in map_string_array(&shape, txn, "children")? {
        children.push(snapshot_shape(
            shapes, stories, txn, &child_id, visiting, package, theme,
        )?);
    }
    visiting.remove(shape_id);
    let rect = shape_rect(&shape, txn, shape_id, package)?;
    let kind = parse_shape_kind(&required_string(&shape, txn, "kind")?)?;
    let fill: Option<ShapeFill> = optional_json(&shape, txn, "fillJson")?;
    let outline: Option<ShapeOutline> = optional_json(&shape, txn, "outlineJson")?;
    let resolved_fill_color = fill
        .as_ref()
        .filter(|fill| fill.fill_type != "none")
        .and_then(|fill| resolve_color_value_to_hex_with_theme(fill.color.as_ref(), theme));
    let resolved_outline_color = outline
        .as_ref()
        .and_then(|outline| resolve_color_value_to_hex_with_theme(outline.color.as_ref(), theme));
    Ok(ShapeSnapshot {
        id: shape_id.to_owned(),
        source_id: required_u32(&shape, txn, "sourceId")?,
        kind,
        name: required_string(&shape, txn, "name")?,
        x: rect.x,
        y: rect.y,
        width: rect.width,
        height: rect.height,
        rotation_deg: map_number(&shape, txn, "rotationDeg").unwrap_or_default(),
        flip_h: map_bool(&shape, txn, "flipH").unwrap_or_default(),
        flip_v: map_bool(&shape, txn, "flipV").unwrap_or_default(),
        hidden: map_bool(&shape, txn, "hidden").unwrap_or_default(),
        // Read from the file, so seeds stay as they are; an inserted picture
        // has no source node and is always locked (upstream #1510).
        aspect_ratio_locked: kind == ShapeKind::Picture
            && source_node(package, shape_id).is_none_or(picture_aspect_locked),
        geometry: required_string(&shape, txn, "geometry")?,
        adjust_values: optional_json(&shape, txn, "adjustValuesJson")?.unwrap_or_default(),
        placeholder: optional_json(&shape, txn, "placeholderJson")?,
        fill,
        resolved_fill_color,
        outline,
        resolved_outline_color,
        media_part_path: map_string(&shape, txn, "mediaPartPath"),
        pending_media: match (
            pending_media_bytes(&shape, txn),
            map_string(&shape, txn, "pendingMediaContentType"),
        ) {
            (Some(bytes), Some(content_type)) => Some(PendingMedia {
                content_type,
                bytes,
            }),
            _ => None,
        },
        blip_effects: optional_json(&shape, txn, "blipEffectsJson")?.unwrap_or_default(),
        link: shape_link(&shape, txn, shape_id, kind, package)?,
        text_anchor: match map_string(&shape, txn, TEXT_ANCHOR) {
            Some(anchor) => {
                validate_text_anchor(&anchor)
                    .map_err(|error| EditError::InvalidState(error.to_string()))?;
                Some(anchor)
            }
            None => None,
        },
        graphic: optional_json(&shape, txn, "graphicJson")?,
        text_stories: text_snapshots,
        children,
    })
}

/// The seed state `snapshot_doc` reads back for `package`, computed without
/// materializing a scratch document. `save` diffs the live doc against this.
pub fn baseline_snapshot(package: &PptxPackage) -> EditResult<DeckSnapshot> {
    let mut slide_id_by_part = HashMap::new();
    let mut slides = Vec::with_capacity(package.slides.len());
    for (slide_index, slide) in package.slides.iter().enumerate() {
        let slide_id = seeded_slide_id(
            slide_index,
            package
                .presentation
                .slides
                .get(slide_index)
                .ok_or_else(|| {
                    EditError::InvalidState(format!(
                        "missing slide reference for slide {slide_index}"
                    ))
                })?
                .id,
        );
        slide_id_by_part.insert(slide.part_path.clone(), slide_id.clone());
        slides.push(baseline_slide(package, slide, slide_id)?);
    }
    Ok(DeckSnapshot {
        width_emu: baseline_integer("widthEmu", package.presentation.width_emu)?,
        height_emu: baseline_integer("heightEmu", package.presentation.height_emu)?,
        slides,
        comment_flavor: package.comment_flavor.unwrap_or_default(),
        comments: baseline_comments(package, &|part| slide_id_by_part.get(part).cloned()),
    })
}

fn baseline_slide(
    package: &PptxPackage,
    slide: &Slide,
    slide_id: String,
) -> EditResult<SlideSnapshot> {
    let theme = pptx_parse::slide_theme(
        package,
        Some(&slide.part_path),
        slide.layout_part_path.as_deref(),
    );
    let mut shapes = Vec::with_capacity(slide.shapes.len());
    for (shape_index, shape) in slide.shapes.iter().enumerate() {
        shapes.push(baseline_shape(
            &slide_id,
            &shape_index.to_string(),
            shape,
            Some(&theme),
        )?);
    }
    Ok(SlideSnapshot {
        id: slide_id,
        source_part_path: Some(slide.part_path.clone()),
        layout_part_path: slide.layout_part_path.clone(),
        name: slide.name.clone(),
        notes: slide.notes.clone(),
        shapes,
    })
}

fn baseline_shape(
    slide_id: &str,
    path: &str,
    shape: &ShapeNode,
    theme: Option<&Theme>,
) -> EditResult<ShapeSnapshot> {
    let shape_id = seeded_shape_id(slide_id, path);
    let base = shape_base(shape);
    let transform = &base.transform;
    let kind;
    let geometry;
    let mut text_stories = Vec::new();
    let mut children = Vec::new();
    let mut adjust_values = BTreeMap::new();
    let mut fill = None;
    let mut outline = None;
    let mut media_part_path = None;
    let mut blip_effects = Vec::new();
    let mut link = None;
    let mut graphic = None;
    match shape {
        ShapeNode::Shape(shape) => {
            kind = ShapeKind::Shape;
            geometry = shape.geometry.clone();
            let mut values = preset_geometry_default_adjustments(&shape.geometry)
                .into_iter()
                .collect::<BTreeMap<_, _>>();
            values.extend(shape.adjust_values.clone());
            adjust_values = baseline_json(&values)?;
            if let Some(body) = &shape.text {
                text_stories.push(baseline_story(&format!("story:{shape_id}:0"), body, theme)?);
            }
            fill = baseline_json_option(&shape.fill)?;
            outline = baseline_json_option(&shape.outline)?;
        }
        ShapeNode::Picture(picture) => {
            kind = ShapeKind::Picture;
            geometry = "rect".to_owned();
            fill = baseline_json_option(&picture.fill)?;
            outline = baseline_json_option(&picture.outline)?;
            if !picture.effects.is_empty() {
                blip_effects = baseline_json(&picture.effects)?;
            }
            media_part_path = picture.media_part_path.clone();
            link = picture.link.clone();
        }
        ShapeNode::GraphicFrame(frame) => {
            kind = ShapeKind::GraphicFrame;
            geometry = "rect".to_owned();
            graphic = Some(baseline_json(&frame.data)?);
            if let GraphicFrameData::Table(table) = &frame.data {
                for (row_index, row) in table.rows.iter().enumerate() {
                    for (cell_index, cell) in row.cells.iter().enumerate() {
                        text_stories.push(baseline_story(
                            &format!("story:{shape_id}:table:{row_index}:{cell_index}"),
                            &cell.text,
                            theme,
                        )?);
                    }
                }
            }
        }
        ShapeNode::Group(group) => {
            kind = ShapeKind::Group;
            geometry = "group".to_owned();
            for (child_index, child) in group.children.iter().enumerate() {
                children.push(baseline_shape(
                    slide_id,
                    &seeded_child_path(path, child_index),
                    child,
                    theme,
                )?);
            }
        }
    }
    let resolved_fill_color = fill
        .as_ref()
        .filter(|fill| fill.fill_type != "none")
        .and_then(|fill| resolve_color_value_to_hex_with_theme(fill.color.as_ref(), theme));
    let resolved_outline_color = outline
        .as_ref()
        .and_then(|outline| resolve_color_value_to_hex_with_theme(outline.color.as_ref(), theme));
    Ok(ShapeSnapshot {
        id: shape_id,
        source_id: base.id,
        kind,
        name: base.name.clone(),
        x: baseline_integer("x", transform.x)?,
        y: baseline_integer("y", transform.y)?,
        width: baseline_integer("width", transform.width)?,
        height: baseline_integer("height", transform.height)?,
        rotation_deg: if transform.rotation_deg.is_finite() {
            transform.rotation_deg
        } else {
            0.0
        },
        flip_h: transform.flip_h,
        flip_v: transform.flip_v,
        hidden: base.hidden,
        aspect_ratio_locked: picture_aspect_locked(shape),
        geometry,
        adjust_values,
        placeholder: baseline_json_option(&base.placeholder)?,
        fill,
        resolved_fill_color,
        outline,
        resolved_outline_color,
        media_part_path,
        pending_media: None,
        blip_effects,
        link,
        text_anchor: None,
        graphic,
        text_stories,
        children,
    })
}

/// `required_i64` semantics for a value seeded as `f64`.
fn baseline_integer(key: &str, value: i64) -> EditResult<i64> {
    let number = value as f64;
    if !number.is_finite() || number.fract() != 0.0 || number.abs() > MAX_GEOMETRY as f64 {
        return Err(EditError::InvalidState(format!("invalid integer {key}")));
    }
    Ok(number as i64)
}

/// `insert_json` + `optional_json` without the document: seeded fields arrive
/// in the baseline snapshot JSON-normalized.
fn baseline_json<T: serde::Serialize + DeserializeOwned>(value: &T) -> EditResult<T> {
    let json = serde_json::to_string(value).map_err(|error| EditError::Json(error.to_string()))?;
    serde_json::from_str(&json).map_err(|error| EditError::InvalidState(error.to_string()))
}

fn baseline_json_option<T: serde::Serialize + DeserializeOwned>(
    value: &Option<T>,
) -> EditResult<Option<T>> {
    value.as_ref().map(baseline_json).transpose()
}

fn parse_shape_kind(value: &str) -> EditResult<ShapeKind> {
    match value {
        "shape" => Ok(ShapeKind::Shape),
        "picture" => Ok(ShapeKind::Picture),
        "graphicFrame" => Ok(ShapeKind::GraphicFrame),
        "group" => Ok(ShapeKind::Group),
        _ => Err(EditError::InvalidState(format!(
            "unknown shape kind {value}"
        ))),
    }
}

pub(crate) fn required_order<T: ReadTxn>(txn: &T) -> EditResult<ArrayRef> {
    txn.get_array(SLIDE_ORDER)
        .ok_or_else(|| EditError::InvalidState("missing slide order".to_owned()))
}

pub(crate) fn required_map<T: ReadTxn>(txn: &T, name: &str) -> EditResult<MapRef> {
    txn.get_map(name)
        .ok_or_else(|| EditError::InvalidState(format!("missing {name}")))
}

pub(crate) fn slide_ref<T: ReadTxn>(txn: &T, slide_id: &str) -> EditResult<MapRef> {
    required_map(txn, SLIDES)?
        .get(txn, slide_id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .ok_or_else(|| EditError::SlideNotFound(slide_id.to_owned()))
}

pub(crate) fn shape_ref<T: ReadTxn>(txn: &T, shape_id: &str) -> EditResult<MapRef> {
    required_map(txn, SHAPES)?
        .get(txn, shape_id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))
}

fn require_shape_kind<T: ReadTxn>(shape: &MapRef, txn: &T) -> EditResult<()> {
    if required_string(shape, txn, "kind")? == "shape" {
        Ok(())
    } else {
        Err(EditError::InvalidGeometry(
            "only preset shapes support shape styling".to_owned(),
        ))
    }
}

pub(crate) fn slide_shape_order<T: ReadTxn>(slide: &MapRef, txn: &T) -> EditResult<ArrayRef> {
    slide
        .get(txn, "shapes")
        .and_then(|value| value.cast::<ArrayRef>().ok())
        .ok_or_else(|| EditError::InvalidState("slide has no shape order".to_owned()))
}

fn require_shape_membership<T: ReadTxn>(txn: &T, slide_id: &str, shape_id: &str) -> EditResult<()> {
    let slide = slide_ref(txn, slide_id)?;
    let order = slide_shape_order(&slide, txn)?;
    if array_index(&order, txn, shape_id).is_some() {
        Ok(())
    } else {
        Err(EditError::ShapeNotFound(shape_id.to_owned()))
    }
}

fn remove_shape_entries(txn: &mut TransactionMut<'_>, root_shape_ids: &[String]) -> EditResult<()> {
    let shapes = required_map(txn, SHAPES)?;
    let stories = required_map(txn, STORIES)?;
    let mut entries = ShapeEntries::default();
    for shape_id in root_shape_ids {
        collect_shape_entries(&shapes, txn, shape_id, &mut HashSet::new(), &mut entries)?;
    }
    for story_id in entries.story_ids {
        stories.remove(txn, &story_id);
    }
    for shape_id in entries.shape_ids {
        shapes.remove(txn, &shape_id);
    }
    Ok(())
}

#[derive(Default)]
struct ShapeEntries {
    shape_ids: Vec<String>,
    seen_shape_ids: HashSet<String>,
    story_ids: Vec<String>,
    seen_story_ids: HashSet<String>,
}

fn collect_shape_entries<T: ReadTxn>(
    shapes: &MapRef,
    txn: &T,
    shape_id: &str,
    visiting: &mut HashSet<String>,
    entries: &mut ShapeEntries,
) -> EditResult<()> {
    if visiting.len() >= MAX_SHAPE_DEPTH {
        return Err(EditError::InvalidState(format!(
            "shape nesting exceeds {MAX_SHAPE_DEPTH} levels"
        )));
    }
    if !visiting.insert(shape_id.to_owned()) {
        return Err(EditError::InvalidState(format!(
            "shape cycle at {shape_id}"
        )));
    }
    if entries.seen_shape_ids.contains(shape_id) {
        visiting.remove(shape_id);
        return Ok(());
    }
    let shape = shapes
        .get(txn, shape_id)
        .and_then(|value| value.cast::<MapRef>().ok())
        .ok_or_else(|| EditError::ShapeNotFound(shape_id.to_owned()))?;
    for story_id in map_string_array(&shape, txn, "textStories")? {
        if entries.seen_story_ids.insert(story_id.clone()) {
            entries.story_ids.push(story_id);
        }
    }
    for child_id in map_string_array(&shape, txn, "children")? {
        collect_shape_entries(shapes, txn, &child_id, visiting, entries)?;
    }
    visiting.remove(shape_id);
    entries.seen_shape_ids.insert(shape_id.to_owned());
    entries.shape_ids.push(shape_id.to_owned());
    Ok(())
}

fn array_index<T: ReadTxn>(array: &ArrayRef, txn: &T, value: &str) -> Option<u32> {
    array
        .iter(txn)
        .enumerate()
        .find(|(_, item)| out_string(item).as_deref() == Some(value))
        .map(|(index, _)| index as u32)
}

pub(crate) fn string_array_ref<T: ReadTxn>(array: &ArrayRef, txn: &T) -> Vec<String> {
    array
        .iter(txn)
        .filter_map(|value| out_string(&value))
        .collect()
}

pub(crate) fn map_string_array<T: ReadTxn>(
    map: &MapRef,
    txn: &T,
    key: &str,
) -> EditResult<Vec<String>> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Array(values))) => Ok(values
            .iter()
            .filter_map(|value| match value {
                Any::String(value) => Some(value.to_string()),
                _ => None,
            })
            .collect()),
        None => Ok(Vec::new()),
        _ => Err(EditError::InvalidState(format!("{key} is not an array"))),
    }
}

fn string_array(values: &[String]) -> Any {
    Any::Array(Arc::from(
        values
            .iter()
            .map(|value| Any::from(value.as_str()))
            .collect::<Vec<_>>(),
    ))
}

/// A shape's position and size. A key left without a value (two peers moved
/// the shape and one undid) reads the uploaded file's value, so the shape
/// stays where it started; a shape added in the session has none to read.
fn shape_rect<T: ReadTxn>(
    shape: &MapRef,
    txn: &T,
    shape_id: &str,
    package: &PptxPackage,
) -> EditResult<ShapeRect> {
    let read = |key: &str, source: fn(&ShapeTransform) -> i64| match map_number(shape, txn, key) {
        None => match source_node(package, shape_id) {
            Some(node) => baseline_integer(key, source(&shape_base(node).transform)),
            None => required_i64(shape, txn, key),
        },
        Some(_) => required_i64(shape, txn, key),
    };
    Ok(ShapeRect {
        x: read("x", |rect| rect.x)?,
        y: read("y", |rect| rect.y)?,
        width: read("width", |rect| rect.width)?,
        height: read("height", |rect| rect.height)?,
    })
}

/// The uploaded file's node of a seeded shape, found by the id `seed_doc`
/// gave it; `None` for a shape an edit added.
fn source_node<'a>(package: &'a PptxPackage, shape_id: &str) -> Option<&'a ShapeNode> {
    let (slide_id, path) = shape_id.split_once(":shape:")?;
    let index: usize = slide_id
        .strip_prefix("slide:")?
        .split(':')
        .next()?
        .parse()
        .ok()?;
    let slide = package.slides.get(index)?;
    if seeded_slide_id(index, package.presentation.slides.get(index)?.id) != slide_id {
        return None;
    }
    let mut steps = path.split('.').map(str::parse::<usize>);
    let mut node = slide.shapes.get(steps.next()?.ok()?)?;
    for step in steps {
        node = match node {
            ShapeNode::Group(group) => group.children.get(step.ok()?)?,
            _ => return None,
        };
    }
    Some(node)
}

fn picture_aspect_locked(node: &ShapeNode) -> bool {
    matches!(node, ShapeNode::Picture(picture) if picture.aspect_ratio_locked)
}

fn required_u32<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> EditResult<u32> {
    let value = required_i64(map, txn, key)?;
    u32::try_from(value).map_err(|_| {
        EditError::InvalidState(format!("{key} value {value} is outside the u32 range"))
    })
}

fn validate_rect(rect: ShapeRect) -> EditResult<()> {
    validate_coordinate(rect.x)?;
    validate_coordinate(rect.y)?;
    if rect.width <= 0 || rect.height <= 0 {
        return Err(EditError::InvalidGeometry(
            "shape width and height must be positive".to_owned(),
        ));
    }
    validate_coordinate(rect.width)?;
    validate_coordinate(rect.height)
}

fn validate_coordinate(value: i64) -> EditResult<()> {
    if value.unsigned_abs() > MAX_GEOMETRY as u64 {
        return Err(EditError::InvalidGeometry(format!(
            "coordinate {value} exceeds the safe range"
        )));
    }
    Ok(())
}

fn validate_adjustments(adjustments: &BTreeMap<String, f64>) -> EditResult<()> {
    if adjustments.len() > MAX_ADJUSTMENTS {
        return Err(EditError::InvalidAdjustment(format!(
            "at most {MAX_ADJUSTMENTS} values are allowed"
        )));
    }
    for (name, value) in adjustments {
        if !valid_adjustment_name(name) {
            return Err(EditError::InvalidAdjustment(format!(
                "unrecognized guide name {name:?}"
            )));
        }
        if !value.is_finite() {
            return Err(EditError::InvalidAdjustment(format!(
                "guide {name:?} must be finite"
            )));
        }
    }
    Ok(())
}

fn valid_adjustment_name(name: &str) -> bool {
    if name == "adj" {
        return true;
    }
    let Some(index) = name.strip_prefix("adj") else {
        return false;
    };
    index
        .parse::<usize>()
        .ok()
        .filter(|value| value.to_string() == index)
        .is_some_and(|value| (1..=MAX_ADJUSTMENT_INDEX).contains(&value))
}

fn shape_fill(color: Option<&str>) -> EditResult<ShapeFill> {
    Ok(match color {
        Some(color) => ShapeFill {
            fill_type: "solid".to_owned(),
            color: Some(color_value(color)?),
            gradient: None,
        },
        None => ShapeFill::named("none"),
    })
}

fn fill_color(fill: &ShapeFill) -> Option<String> {
    (fill.fill_type != "none")
        .then(|| resolve_color_value_to_hex(fill.color.as_ref()))
        .flatten()
}

fn outline_stroke(outline: &ShapeOutline) -> Option<ShapeStroke> {
    Some(ShapeStroke {
        color: Some(resolve_color_value_to_hex(outline.color.as_ref())?),
        width_pt: outline.width.map(|width| width / EMU_PER_POINT),
    })
}

fn color_value(color: &str) -> EditResult<ColorValue> {
    let rgb = color.strip_prefix('#').unwrap_or(color);
    if rgb.len() != 6 || !rgb.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return Err(EditError::InvalidGeometry(format!(
            "color {color:?} must be a six-digit hex value"
        )));
    }
    Ok(ColorValue {
        rgb: Some(rgb.to_ascii_uppercase()),
        ..ColorValue::default()
    })
}

fn required_string<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> EditResult<String> {
    map_string(map, txn, key)
        .ok_or_else(|| EditError::InvalidState(format!("missing string {key}")))
}

pub(crate) fn map_string<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<String> {
    map.get(txn, key).and_then(|value| out_string(&value))
}

fn out_string(value: &Out) -> Option<String> {
    match value {
        Out::Any(Any::String(value)) => Some(value.to_string()),
        _ => None,
    }
}

fn required_i64<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> EditResult<i64> {
    let number = map_number(map, txn, key)
        .ok_or_else(|| EditError::InvalidState(format!("missing number {key}")))?;
    if !number.is_finite() || number.fract() != 0.0 || number.abs() > MAX_GEOMETRY as f64 {
        return Err(EditError::InvalidState(format!("invalid integer {key}")));
    }
    Ok(number as i64)
}

/// An inserted picture's bytes, stored binary on its shape.
fn pending_media_bytes<T: ReadTxn>(shape: &MapRef, txn: &T) -> Option<Arc<[u8]>> {
    match shape.get(txn, "pendingMedia") {
        Some(Out::Any(Any::Buffer(bytes))) => Some(bytes),
        _ => None,
    }
}

pub(crate) fn map_number<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<f64> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Number(value))) if value.is_finite() => Some(value),
        Some(Out::Any(Any::BigInt(value))) => Some(value as f64),
        _ => None,
    }
}

pub(crate) fn map_bool<T: ReadTxn>(map: &MapRef, txn: &T, key: &str) -> Option<bool> {
    match map.get(txn, key) {
        Some(Out::Any(Any::Bool(value))) => Some(value),
        _ => None,
    }
}

fn optional_json<T: DeserializeOwned, R: ReadTxn>(
    map: &MapRef,
    txn: &R,
    key: &str,
) -> EditResult<Option<T>> {
    map_string(map, txn, key)
        .map(|json| {
            serde_json::from_str(&json).map_err(|error| EditError::InvalidState(error.to_string()))
        })
        .transpose()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::TextStyle;

    const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
    const HIDDEN_FIXTURE: &[u8] = include_bytes!("../tests/fixtures/hidden-shapes.pptx");

    #[test]
    fn another_schema_version_is_rejected() {
        let session = DeckSession::open(FIXTURE, 100).unwrap();
        {
            let mut txn = session.doc.transact_mut();
            let meta = required_map(&txn, META).unwrap();
            meta.insert(&mut txn, "schemaVersion", SCHEMA_VERSION + 1.0);
        }
        assert!(matches!(
            validated_snapshot(&session.doc, session.package()),
            Err(EditError::InvalidState(message))
                if message == "unsupported deck schema version"
        ));
        assert!(matches!(
            DeckSession::open_from_update_with_source(
                &session.encode_state_as_update_v1(),
                FIXTURE,
                101
            ),
            Err(EditError::InvalidState(message))
                if message == "unsupported deck schema version"
        ));
    }

    #[test]
    fn remote_updates_change_only_the_comment_flavour_in_metadata() {
        let local = DeckSession::open(FIXTURE, 105).unwrap();
        let peer = DeckSession::open(FIXTURE, 106).unwrap();
        peer.set_comment_flavor(&EditCtx::local("test"), pptx_parse::CommentFlavor::Legacy)
            .unwrap();
        local
            .apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        assert_eq!(
            local.comment_flavor().unwrap(),
            pptx_parse::CommentFlavor::Legacy
        );
        {
            let mut txn = peer.doc.transact_mut();
            let meta = required_map(&txn, META).unwrap();
            meta.insert(&mut txn, "widthEmu", 1_f64);
        }
        let before = local.encode_state_as_update_v1();
        assert!(matches!(
            local.apply_update_v1(&peer.encode_state_as_update_v1()),
            Err(EditError::InvalidUpdate(message)) if message.contains("deck metadata")
        ));
        assert_eq!(local.encode_state_as_update_v1(), before);
    }

    #[test]
    fn remote_updates_may_not_add_roots_beyond_the_deck_and_contributors() {
        let local = DeckSession::open(FIXTURE, 107).unwrap();
        let peer = DeckSession::open(FIXTURE, 108).unwrap();
        {
            let mut txn = peer.doc.transact_mut();
            txn.get_or_insert_map("__capy_pending_contributors")
                .insert(&mut txn, "108", "marker");
        }
        local
            .apply_update_v1(&peer.encode_state_as_update_v1())
            .unwrap();
        {
            let mut txn = peer.doc.transact_mut();
            txn.get_or_insert_map("stray")
                .insert(&mut txn, "key", "value");
        }
        let before = local.encode_state_as_update_v1();
        assert!(matches!(
            local.apply_update_v1(&peer.encode_state_as_update_v1()),
            Err(EditError::InvalidState(message)) if message.contains("unknown document root stray")
        ));
        assert_eq!(local.encode_state_as_update_v1(), before);
        assert!(
            DeckSession::open_from_update_with_source(
                &peer.encode_state_as_update_v1(),
                FIXTURE,
                109
            )
            .is_err()
        );
    }

    #[test]
    fn seeded_state_carries_no_package_data() {
        let session = DeckSession::open(FIXTURE, 102).unwrap();
        let txn = session.doc.transact();
        let meta = required_map(&txn, META).unwrap();
        assert!(meta.get(&txn, "packageJson").is_none());
        assert!(meta.get(&txn, "media").is_none());
    }

    /// `baseline_snapshot` must reproduce exactly what a freshly seeded
    /// scratch document snapshots to, including run merging under yrs'
    /// format-gap cleanup.
    #[test]
    fn baseline_matches_seeded_doc_snapshot() {
        let mut files: Vec<Vec<u8>> = vec![
            FIXTURE.to_vec(),
            HIDDEN_FIXTURE.to_vec(),
            include_bytes!("../tests/fixtures/blip-shadow.pptx").to_vec(),
            include_bytes!("../tests/fixtures/chart-text-overflow.pptx").to_vec(),
            include_bytes!("../tests/fixtures/deck-schema-v2-connectors.pptx").to_vec(),
            include_bytes!("../tests/fixtures/deck-schema-v2-nested-connectors.pptx").to_vec(),
            include_bytes!("../tests/fixtures/metafile-tracking.pptx").to_vec(),
            include_bytes!("../tests/fixtures/modern-comments.pptx").to_vec(),
            include_bytes!("../tests/fixtures/run-spacing-shadow.pptx").to_vec(),
        ];
        if let Ok(dir) = std::env::var("PPTX_DIR") {
            let mut extra: Vec<_> = std::fs::read_dir(dir)
                .unwrap()
                .filter_map(|e| e.ok().map(|e| e.path()))
                .filter(|p| p.extension().is_some_and(|e| e == "pptx"))
                .collect();
            extra.sort();
            files.extend(extra.iter().map(|path| std::fs::read(path).unwrap()));
        }
        for (index, bytes) in files.iter().enumerate() {
            let package = pptx_parse::parse_pptx(bytes).unwrap();
            let doc = crate::doc_with_client_id(crate::BOOTSTRAP_CLIENT_ID);
            seed_doc(&doc, &package, "").unwrap();
            let seeded = snapshot_doc(&doc, &package).unwrap();
            let direct = baseline_snapshot(&package).unwrap();
            assert_eq!(seeded, direct, "baseline snapshot differs for file {index}");
        }
    }

    #[test]
    fn seeding_stores_hidden_only_for_hidden_shapes() {
        assert!(hidden_keys(&DeckSession::open(FIXTURE, 103).unwrap()).is_empty());

        let session = DeckSession::open(HIDDEN_FIXTURE, 104).unwrap();
        assert_eq!(
            hidden_keys(&session),
            [
                "slide:0:256:shape:0",
                "slide:0:256:shape:8",
                "slide:0:256:shape:8.13",
                "slide:1:257:shape:16",
                "slide:1:257:shape:4",
            ]
        );
        let snapshot = session.snapshot().unwrap();
        let group = &snapshot.slides[0].shapes[8];
        assert!(snapshot.slides[0].shapes[0].hidden);
        assert!(group.hidden);
        assert_eq!(group.children.len(), 14);
        assert!(group.children[..13].iter().all(|child| !child.hidden));
        assert!(group.children[13].hidden);
    }

    #[test]
    fn hidden_flags_serialise_sparsely_and_round_trip() {
        let snapshot = DeckSession::open(HIDDEN_FIXTURE, 106)
            .unwrap()
            .snapshot()
            .unwrap();
        let json = serde_json::to_string(&snapshot).unwrap();
        assert_eq!(json.matches("\"hidden\":true").count(), 5);
        assert!(!json.contains("\"hidden\":false"));
        assert_eq!(
            serde_json::from_str::<DeckSnapshot>(&json).unwrap(),
            snapshot
        );
    }

    fn hidden_keys(session: &DeckSession) -> Vec<String> {
        let txn = session.doc.transact();
        let shapes = required_map(&txn, SHAPES).unwrap();
        let mut ids: Vec<String> = shapes
            .iter(&txn)
            .filter_map(|(id, value)| value.cast::<MapRef>().ok().map(|shape| (id, shape)))
            .filter(|(_, shape)| shape.get(&txn, "hidden").is_some())
            .map(|(id, _)| id.to_owned())
            .collect();
        ids.sort();
        ids
    }

    #[test]
    fn delete_operations_remove_owned_map_entries() {
        let session = DeckSession::open(FIXTURE, 101).unwrap();
        let context = EditCtx::local("test");
        let baseline = map_lengths(&session);

        for cycle in 0..3 {
            let index = session.snapshot().unwrap().slides.len() as u32;
            let slide = session.insert_slide(&context, index, None).unwrap();
            let first = session
                .add_text_box(&context, &slide.slide_id, &draft(cycle, 0))
                .unwrap();
            session
                .add_text_box(&context, &slide.slide_id, &draft(cycle, 1))
                .unwrap();
            assert_eq!(map_lengths(&session), add_lengths(baseline, (1, 2, 2)));

            session
                .remove_shape(&context, &slide.slide_id, &first.shape_id)
                .unwrap();
            assert_eq!(map_lengths(&session), add_lengths(baseline, (1, 1, 1)));

            session.delete_slide(&context, &slide.slide_id).unwrap();
            assert_eq!(map_lengths(&session), baseline);
        }
    }

    #[test]
    fn deleting_seeded_slide_cascades_descendant_entries() {
        let session = DeckSession::open(FIXTURE, 202).unwrap();
        let slide = session.snapshot().unwrap().slides[0].clone();
        let before = map_lengths(&session);
        let owned = slide.shapes.iter().fold((0, 0), |total, shape| {
            let next = shape_entry_lengths(shape);
            (total.0 + next.0, total.1 + next.1)
        });

        session
            .delete_slide(&EditCtx::local("test"), &slide.id)
            .unwrap();

        assert!(owned.0 > slide.shapes.len() as u32);
        assert_eq!(
            map_lengths(&session),
            (before.0 - 1, before.1 - owned.0, before.2 - owned.1)
        );
    }

    fn draft(cycle: u32, index: u32) -> ShapeDraft {
        ShapeDraft {
            name: format!("Shape {cycle}:{index}"),
            rect: ShapeRect {
                x: 100_000,
                y: 100_000,
                width: 1_000_000,
                height: 500_000,
            },
            text: "Text".to_owned(),
            style: TextStyle::default(),
        }
    }

    fn map_lengths(session: &DeckSession) -> (u32, u32, u32) {
        let txn = session.doc.transact();
        (
            required_map(&txn, SLIDES).unwrap().len(&txn),
            required_map(&txn, SHAPES).unwrap().len(&txn),
            required_map(&txn, STORIES).unwrap().len(&txn),
        )
    }

    fn shape_entry_lengths(shape: &ShapeSnapshot) -> (u32, u32) {
        shape.children.iter().fold(
            (1, shape.text_stories.len() as u32),
            |(shape_count, story_count), child| {
                let child_counts = shape_entry_lengths(child);
                (shape_count + child_counts.0, story_count + child_counts.1)
            },
        )
    }

    fn add_lengths(left: (u32, u32, u32), right: (u32, u32, u32)) -> (u32, u32, u32) {
        (left.0 + right.0, left.1 + right.1, left.2 + right.2)
    }
}
