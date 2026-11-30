//! A picture inserted with a click link keeps it across a publication: the
//! rebase lands a linked picture inserted after the capture on the export,
//! where the captured one is a seeded source picture.

use office_service::{Checkpoint, Determinism, Format, export, rebase, seed, sha256_hex};
use pptx_edit::{DeckSession, EditCtx, PictureDraft, ShapeKind, ShapeRect, ShapeSnapshot};

const DEMO: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");

fn checkpoint<'a>(base_sha256: &'a str, state: &'a [u8]) -> Checkpoint<'a> {
    Checkpoint {
        format: Format::Pptx,
        schema_version: 1,
        base_sha256,
        state,
    }
}

fn publish(base: &[u8], state: &[u8]) -> Vec<u8> {
    export(
        base,
        checkpoint(&sha256_hex(base), state),
        Determinism {
            seed: &"0".repeat(64),
            now: "2026-11-30T00:00:00.000Z",
        },
    )
    .unwrap()
}

fn insert(deck: &DeckSession, slide: usize, name: &str, link: &str) {
    let slide_id = deck.snapshot().unwrap().slides[slide].id.clone();
    deck.add_picture(
        &EditCtx::local("test"),
        &slide_id,
        &PictureDraft {
            name: name.to_owned(),
            rect: ShapeRect {
                x: 100,
                y: 200,
                width: 3_000,
                height: 4_000,
            },
            content_type: "image/png".to_owned(),
            media_bytes: vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A],
            link: Some(link.to_owned()),
        },
    )
    .unwrap();
}

fn links(deck: &DeckSession) -> Vec<(String, String)> {
    fn walk(shapes: &[ShapeSnapshot], out: &mut Vec<(String, String)>) {
        for shape in shapes {
            if let (ShapeKind::Picture, Some(link)) = (shape.kind, &shape.link) {
                out.push((shape.name.clone(), link.clone()));
            }
            walk(&shape.children, out);
        }
    }
    let mut out = Vec::new();
    for slide in deck.snapshot().unwrap().slides {
        walk(&slide.shapes, &mut out);
    }
    out
}

#[test]
fn linked_pictures_survive_a_publication_rebase() {
    let deck =
        DeckSession::open_from_update_with_source(&seed(Format::Pptx, DEMO).unwrap(), DEMO, 9_401)
            .unwrap();
    insert(&deck, 0, "Captured film", "https://capy.example/film/a");
    let captured = deck.encode_state_as_update_v1();
    let published = publish(DEMO, &captured);
    insert(&deck, 1, "Later film", "https://capy.example/film/b");
    let latest = deck.encode_state_as_update_v1();

    let sha = sha256_hex(DEMO);
    let rebased = rebase(
        DEMO,
        checkpoint(&sha, &captured),
        checkpoint(&sha, &latest),
        &published,
    )
    .unwrap();
    let next =
        DeckSession::open_from_update_with_source(&rebased.state, &published, 9_402).unwrap();
    let expected = vec![
        (
            "Captured film".to_owned(),
            "https://capy.example/film/a".to_owned(),
        ),
        (
            "Later film".to_owned(),
            "https://capy.example/film/b".to_owned(),
        ),
    ];
    assert_eq!(links(&next), expected);
    let saved = publish(&published, &rebased.state);
    assert_eq!(links(&DeckSession::open(&saved, 9_403).unwrap()), expected);
}
