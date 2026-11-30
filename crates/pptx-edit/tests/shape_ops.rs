use std::collections::BTreeMap;
use std::sync::Arc;
use std::sync::atomic::{AtomicUsize, Ordering};

use ooxml_drawingml::{ColorValue, ShapeFill, ShapeOutline};
use pptx_edit::{
    DeckSession, EditCtx, EditError, PresetShapeDraft, ShapeRect, ShapeSnapshot, ShapeStroke,
};
use pptx_parse::ShapeNode;

const FIXTURE: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

#[test]
fn shape_operations_round_trip_through_history_and_updates() {
    let session = DeckSession::open(FIXTURE, 701).unwrap();
    let context = EditCtx::local("test");
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    let before_add = session.snapshot().unwrap();
    let receipt = session
        .add_shape(
            &context,
            &slide_id,
            &PresetShapeDraft {
                name: "Rounded rectangle".to_owned(),
                geometry: "roundRect".to_owned(),
                rect: ShapeRect {
                    x: 900_000,
                    y: 1_100_000,
                    width: 3_200_000,
                    height: 1_400_000,
                },
                fill: Some("#D9EAF7".to_owned()),
            },
        )
        .unwrap();
    assert_history_round_trip(&session, before_add);

    let before_fill = session.snapshot().unwrap();
    let fill = session
        .set_shape_fill(&context, &slide_id, &receipt.shape_id, Some("#3367D6"))
        .unwrap();
    assert_eq!(fill.after.as_deref(), Some("#3367D6"));
    assert_history_round_trip(&session, before_fill);

    let before_stroke = session.snapshot().unwrap();
    let stroke = session
        .set_shape_stroke(
            &context,
            &slide_id,
            &receipt.shape_id,
            &ShapeStroke {
                color: Some("#EA4335".to_owned()),
                width_pt: Some(3.0),
            },
        )
        .unwrap();
    assert_eq!(stroke.after.unwrap().width_pt, Some(3.0));
    assert_history_round_trip(&session, before_stroke);

    let before_adjust = session.snapshot().unwrap();
    let adjust = session
        .set_shape_adjust(
            &context,
            &slide_id,
            &receipt.shape_id,
            &BTreeMap::from([("adj".to_owned(), 0.8)]),
        )
        .unwrap();
    assert_eq!(adjust.after.get("adj"), Some(&0.5));
    assert_history_round_trip(&session, before_adjust);

    let before_no_fill = session.snapshot().unwrap();
    session
        .set_shape_fill(&context, &slide_id, &receipt.shape_id, None)
        .unwrap();
    assert_history_round_trip(&session, before_no_fill);

    let before_no_line = session.snapshot().unwrap();
    session
        .set_shape_stroke(
            &context,
            &slide_id,
            &receipt.shape_id,
            &ShapeStroke::default(),
        )
        .unwrap();
    assert_history_round_trip(&session, before_no_line);

    let update = session.encode_state_as_update_v1();
    let replica = DeckSession::open_from_update_with_source(&update, FIXTURE, 702).unwrap();
    assert_eq!(replica.snapshot().unwrap(), session.snapshot().unwrap());
}

#[test]
fn set_shape_rect_is_one_update_and_one_undo_step() {
    let session = DeckSession::open(FIXTURE, 707).unwrap();
    let context = EditCtx::local("test");
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0];
    let before = ShapeRect {
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
    };
    let after = ShapeRect {
        x: before.x + 120_000,
        y: before.y + 80_000,
        width: before.width + 300_000,
        height: before.height + 200_000,
    };
    let updates = Arc::new(AtomicUsize::new(0));
    let observed = Arc::clone(&updates);
    let _subscription = session
        .observe_update_v1(move |_| {
            observed.fetch_add(1, Ordering::Relaxed);
        })
        .unwrap();

    session.add_undo_barrier();
    let receipt = session
        .set_shape_rect(&context, &slide.id, &shape.id, after)
        .unwrap();
    assert_eq!((receipt.before, receipt.after), (before, after));
    assert_eq!(updates.load(Ordering::Relaxed), 1);
    let resized = &session.snapshot().unwrap().slides[0].shapes[0];
    assert_eq!(
        (resized.x, resized.y, resized.width, resized.height),
        (after.x, after.y, after.width, after.height)
    );

    session.add_undo_barrier();
    assert!(session.undo());
    let restored = &session.snapshot().unwrap().slides[0].shapes[0];
    assert_eq!(
        (restored.x, restored.y, restored.width, restored.height),
        (before.x, before.y, before.width, before.height)
    );
    assert!(!session.can_undo());
}

#[test]
fn add_shape_rejects_unknown_geometry_and_invalid_colors() {
    let session = DeckSession::open(FIXTURE, 703).unwrap();
    let context = EditCtx::local("test");
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    let draft = PresetShapeDraft {
        name: "Unknown".to_owned(),
        geometry: "not-a-preset".to_owned(),
        rect: ShapeRect {
            x: 0,
            y: 0,
            width: 1_000_000,
            height: 1_000_000,
        },
        fill: None,
    };
    assert!(session.add_shape(&context, &slide_id, &draft).is_err());

    let mut invalid_color = draft;
    invalid_color.geometry = "rect".to_owned();
    invalid_color.fill = Some("#xyz".to_owned());
    assert!(
        session
            .add_shape(&context, &slide_id, &invalid_color)
            .is_err()
    );
}

#[test]
fn adjustable_presets_expose_engine_defaults() {
    let session = DeckSession::open(FIXTURE, 704).unwrap();
    let context = EditCtx::local("test");
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    let receipt = session
        .add_shape(
            &context,
            &slide_id,
            &PresetShapeDraft {
                name: "Parallelogram".to_owned(),
                geometry: "parallelogram".to_owned(),
                rect: ShapeRect {
                    x: 0,
                    y: 0,
                    width: 1_000_000,
                    height: 1_000_000,
                },
                fill: None,
            },
        )
        .unwrap();
    let snapshot = session.snapshot().unwrap();
    let shape = snapshot.slides[0]
        .shapes
        .iter()
        .find(|shape| shape.id == receipt.shape_id)
        .unwrap();

    assert_eq!(shape.adjust_values.get("adj"), Some(&0.25));
}

#[test]
fn set_shape_adjust_rejects_unknown_names_and_oversized_maps() {
    let session = DeckSession::open(FIXTURE, 705).unwrap();
    let context = EditCtx::local("test");
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    let receipt = session
        .add_shape(
            &context,
            &slide_id,
            &PresetShapeDraft {
                name: "Parallelogram".to_owned(),
                geometry: "parallelogram".to_owned(),
                rect: ShapeRect {
                    x: 0,
                    y: 0,
                    width: 1_000_000,
                    height: 1_000_000,
                },
                fill: None,
            },
        )
        .unwrap();
    let before = session.snapshot().unwrap();

    let invalid_name = session
        .set_shape_adjust(
            &context,
            &slide_id,
            &receipt.shape_id,
            &BTreeMap::from([("width".to_owned(), 0.5)]),
        )
        .unwrap_err();
    assert!(matches!(invalid_name, EditError::InvalidAdjustment(_)));

    let out_of_range_name = session
        .set_shape_adjust(
            &context,
            &slide_id,
            &receipt.shape_id,
            &BTreeMap::from([("adj33".to_owned(), 0.5)]),
        )
        .unwrap_err();
    assert!(matches!(out_of_range_name, EditError::InvalidAdjustment(_)));

    let mut oversized = BTreeMap::from([("adj".to_owned(), 0.5)]);
    for index in 1..=32 {
        oversized.insert(format!("adj{index}"), 0.5);
    }
    let too_many = session
        .set_shape_adjust(&context, &slide_id, &receipt.shape_id, &oversized)
        .unwrap_err();
    assert!(matches!(too_many, EditError::InvalidAdjustment(_)));

    let non_finite = session
        .set_shape_adjust(
            &context,
            &slide_id,
            &receipt.shape_id,
            &BTreeMap::from([("adj".to_owned(), f64::NAN)]),
        )
        .unwrap_err();
    assert!(matches!(non_finite, EditError::InvalidAdjustment(_)));
    assert_eq!(session.snapshot().unwrap(), before);
}

#[test]
fn snapshot_resolves_shape_colors_with_the_presentation_theme() {
    let mut package = pptx_parse::parse_pptx(FIXTURE).unwrap();
    package.themes[0].theme.color_scheme.accent1 = "123456".to_owned();
    package.themes[0].theme.color_scheme.accent2 = "ABCDEF".to_owned();
    let shape = package
        .slides
        .iter_mut()
        .flat_map(|slide| &mut slide.shapes)
        .find_map(|node| match node {
            ShapeNode::Shape(shape) => Some(shape),
            _ => None,
        })
        .unwrap();
    let source_id = shape.base.id;
    shape.fill = Some(ShapeFill {
        fill_type: "solid".to_owned(),
        color: Some(ColorValue {
            theme_color: Some("accent1".to_owned()),
            ..ColorValue::default()
        }),
        gradient: None,
    });
    shape.outline = Some(ShapeOutline {
        color: Some(ColorValue {
            theme_color: Some("accent2".to_owned()),
            ..ColorValue::default()
        }),
        ..ShapeOutline::default()
    });

    let session = DeckSession::from_package(package, 706).unwrap();
    let snapshot = session.snapshot().unwrap();
    let shape = snapshot
        .slides
        .iter()
        .flat_map(|slide| &slide.shapes)
        .find_map(|shape| find_shape(shape, source_id))
        .unwrap();

    assert_eq!(
        shape
            .fill
            .as_ref()
            .and_then(|fill| fill.color.as_ref())
            .and_then(|color| color.theme_color.as_deref()),
        Some("accent1")
    );
    assert_eq!(shape.resolved_fill_color.as_deref(), Some("#123456"));
    assert_eq!(shape.resolved_outline_color.as_deref(), Some("#ABCDEF"));
}

fn find_shape(shape: &ShapeSnapshot, source_id: u32) -> Option<&ShapeSnapshot> {
    if shape.source_id == source_id {
        return Some(shape);
    }
    shape
        .children
        .iter()
        .find_map(|child| find_shape(child, source_id))
}

fn assert_history_round_trip(session: &DeckSession, before: pptx_edit::DeckSnapshot) {
    let after = session.snapshot().unwrap();
    assert_ne!(after, before);
    session.add_undo_barrier();
    assert!(session.undo());
    assert_eq!(session.snapshot().unwrap(), before);
    assert!(session.redo());
    assert_eq!(session.snapshot().unwrap(), after);
    session.add_undo_barrier();
}

/// A chart-only deck has no text stories at all, so the schema roots have to
/// survive the hydrate round trip while they are still empty.
#[test]
fn a_deck_without_any_text_opens_and_accepts_edits() {
    const CHART_DECK: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/chart-deck.pptx");

    let session = DeckSession::open(CHART_DECK, 702).unwrap();
    let snapshot = session.snapshot().unwrap();
    assert_eq!(snapshot.slides.len(), 2);
    assert!(
        snapshot.slides[0]
            .shapes
            .iter()
            .all(|shape| shape.text_stories.is_empty())
    );

    let slide_id = snapshot.slides[0].id.clone();
    let receipt = session
        .add_shape(
            &EditCtx::local("test"),
            &slide_id,
            &PresetShapeDraft {
                name: "Note".to_owned(),
                geometry: "rect".to_owned(),
                rect: ShapeRect {
                    x: 100_000,
                    y: 100_000,
                    width: 900_000,
                    height: 400_000,
                },
                fill: None,
            },
        )
        .unwrap();
    assert!(
        session.snapshot().unwrap().slides[0]
            .shapes
            .iter()
            .any(|shape| shape.id == receipt.shape_id)
    );
}

#[test]
fn comments_coexist_with_chart_and_hyperlink_relationships() {
    const CHART_DECK: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/chart-deck.pptx");

    let session = DeckSession::open(CHART_DECK, 703).unwrap();
    let context = EditCtx::local("test");
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    session
        .add_comment(
            &context,
            &slide_id,
            "Ada Lovelace",
            "AL",
            "Is this series right?",
            "2026-09-01T10:00:00.000",
            914_400,
            457_200,
        )
        .unwrap();

    let saved = session.save().unwrap();
    let parts: BTreeMap<String, Vec<u8>> = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .collect();
    let rels = String::from_utf8(parts["ppt/slides/_rels/slide1.xml.rels"].clone()).unwrap();
    assert!(
        rels.contains("../charts/chart1.xml"),
        "chart rel was dropped"
    );
    assert!(
        rels.contains("https://example.invalid"),
        "external hyperlink rel was dropped"
    );
    assert!(rels.contains("../comments/comment1.xml"));
    assert!(
        rels.contains("Id=\"rId4\""),
        "the comment must take a fresh id rather than reuse one: {rels}"
    );
    assert_eq!(
        parts["ppt/charts/chart1.xml"],
        chart_deck_part("ppt/charts/chart1.xml")
    );

    let reopened = DeckSession::open(&saved, 704).unwrap();
    assert_eq!(reopened.snapshot().unwrap().comments.len(), 1);
    assert_eq!(reopened.package().charts.len(), 2);

    let first = reopened.snapshot().unwrap().slides[0].id.clone();
    reopened.delete_slide(&context, &first).unwrap();
    let pruned: BTreeMap<String, Vec<u8>> = ooxml_opc::unzip_parts(&reopened.save().unwrap())
        .unwrap()
        .into_iter()
        .collect();
    assert!(!pruned.contains_key("ppt/comments/comment1.xml"));
    assert!(!pruned.contains_key("ppt/charts/chart1.xml"));
    assert!(pruned.contains_key("ppt/charts/chart2.xml"));
    let content_types = String::from_utf8(pruned["[Content_Types].xml"].clone()).unwrap();
    assert!(!content_types.contains("comments/comment1.xml"));
    assert!(!content_types.contains("charts/chart1.xml"));
}

fn chart_deck_part(path: &str) -> Vec<u8> {
    const CHART_DECK: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/chart-deck.pptx");
    ooxml_opc::unzip_parts(CHART_DECK)
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == path)
        .map(|(_, bytes)| bytes)
        .expect("part is in the fixture")
}

#[test]
fn layered_presets_can_be_inserted() {
    let session = DeckSession::open(FIXTURE, 644).unwrap();
    let slide_id = session.snapshot().unwrap().slides[0].id.clone();
    for geometry in ["arc", "cube", "leftBrace", "rightBrace", "ribbon2"] {
        let receipt = session
            .add_shape(
                &EditCtx::local("test"),
                &slide_id,
                &PresetShapeDraft {
                    name: geometry.to_owned(),
                    geometry: geometry.to_owned(),
                    rect: ShapeRect {
                        x: 0,
                        y: 0,
                        width: 952_500,
                        height: 952_500,
                    },
                    fill: Some("#DCE9F7".to_owned()),
                },
            )
            .unwrap();
        assert_eq!(
            session.snapshot().unwrap().slides[0]
                .shapes
                .iter()
                .find(|shape| shape.id == receipt.shape_id)
                .unwrap()
                .geometry,
            geometry
        );
    }
}

/// A seeded shape whose position or size has no value in the live document
/// (two peers moved it and one undid) reads the uploaded file's value, so
/// the deck opens with the shape where it started, a peer takes the update
/// and editing goes on from there; a group's child is found by its path.
#[test]
fn a_missing_position_or_size_reads_the_source_file() {
    use yrs::{Map, MapRef, ReadTxn, Transact};
    let session = DeckSession::open(FIXTURE, 701).unwrap();
    let peer = DeckSession::open(FIXTURE, 702).unwrap();
    let source = session.snapshot().unwrap();
    let (slide, shape) = source
        .slides
        .iter()
        .find_map(|slide| {
            let group = slide
                .shapes
                .iter()
                .find(|shape| !shape.children.is_empty())?;
            Some((slide, group))
        })
        .unwrap();
    let child = &shape.children[0];
    {
        let mut txn = session.yrs_doc().transact_mut();
        let shapes = txn.get_map("pptx:shapes").unwrap();
        let entry = |id: &str| shapes.get(&txn, id).unwrap().cast::<MapRef>().unwrap();
        let (group_map, child_map) = (entry(&shape.id), entry(&child.id));
        group_map.remove(&mut txn, "x");
        group_map.remove(&mut txn, "height");
        child_map.remove(&mut txn, "y");
    }
    assert_eq!(session.snapshot().unwrap(), source);
    let update = session
        .encode_diff_v1(&peer.encode_state_vector_v1())
        .unwrap();
    peer.apply_update_v1(&update).unwrap();
    assert_eq!(peer.snapshot().unwrap(), source);

    let receipt = session
        .move_shape(&EditCtx::local("test"), &slide.id, &shape.id, 5, 7)
        .unwrap();
    let rect = |shape: &ShapeSnapshot| ShapeRect {
        x: shape.x,
        y: shape.y,
        width: shape.width,
        height: shape.height,
    };
    assert_eq!(receipt.before, rect(shape));
    let moved = session.snapshot().unwrap();
    let moved = moved
        .slides
        .iter()
        .flat_map(|s| &s.shapes)
        .find(|s| s.id == shape.id)
        .unwrap();
    assert_eq!(
        rect(moved),
        ShapeRect {
            x: 5,
            y: 7,
            ..rect(shape)
        }
    );
    assert_eq!(moved.children[0].y, child.y);
}

/// Upstream #1510: a picture's `noChangeAspect` lock reaches the snapshot
/// from the file, without a seeded key, and every inserted picture is locked.
#[test]
fn picture_aspect_locks_come_from_the_file_and_inserted_pictures_are_locked() {
    fn pictures(session: &DeckSession) -> Vec<ShapeSnapshot> {
        fn walk(shapes: &[ShapeSnapshot], out: &mut Vec<ShapeSnapshot>) {
            for shape in shapes {
                if shape.kind == pptx_edit::ShapeKind::Picture {
                    out.push(shape.clone());
                }
                walk(&shape.children, out);
            }
        }
        let mut out = Vec::new();
        for slide in session.snapshot().unwrap().slides {
            walk(&slide.shapes, &mut out);
        }
        out
    }
    let locked = DeckSession::open(FIXTURE, 711).unwrap();
    let seeded = pictures(&locked);
    assert_eq!(seeded.len(), 1);
    assert!(seeded[0].aspect_ratio_locked);
    assert_eq!(
        locked.snapshot().unwrap(),
        pptx_edit::baseline_snapshot(locked.package()).unwrap()
    );

    let unlocked = DeckSession::open(include_bytes!("fixtures/blip-shadow.pptx"), 712).unwrap();
    assert!(!pictures(&unlocked).is_empty());
    assert!(
        pictures(&unlocked)
            .iter()
            .all(|shape| !shape.aspect_ratio_locked)
    );

    let slide_id = unlocked.snapshot().unwrap().slides[0].id.clone();
    let added = unlocked
        .add_picture(
            &EditCtx::local("test"),
            &slide_id,
            &pptx_edit::PictureDraft {
                name: "Inserted".to_owned(),
                rect: ShapeRect {
                    x: 10,
                    y: 20,
                    width: 3_000,
                    height: 4_000,
                },
                content_type: "image/png".to_owned(),
                media_bytes: vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A],
                link: None,
            },
        )
        .unwrap();
    let inserted = pictures(&unlocked)
        .into_iter()
        .find(|shape| shape.id == added.shape_id)
        .unwrap();
    assert!(inserted.aspect_ratio_locked);
}
