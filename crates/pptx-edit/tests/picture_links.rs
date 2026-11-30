use pptx_edit::{
    DeckSession, EditCtx, PictureDraft, ShapeKind, ShapeRect, ShapeSnapshot, TextStyle,
};
use pptx_parse::{ShapeNode, TargetMode, parse_pptx};
use yrs::{Any, Map, MapRef, Out, ReadTxn, Transact};

const DEMO: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const FILM_A: &str = "https://capy.example/film/a";
const FILM_B: &str = "https://capy.example/film/b";
const FILM_C: &str = "https://capy.example/film/c";
const PNG: [u8; 8] = [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];

/// The demo deck with slide 1's picture linked to `FILM_A` and a picture
/// linked to `FILM_B` inside its editor preview group.
fn linked_deck() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(DEMO).unwrap();
    let edit = |parts: &mut Vec<(String, Vec<u8>)>, path: &str, from: &str, to: &str| {
        let (_, bytes) = parts.iter_mut().find(|(name, _)| name == path).unwrap();
        let xml = String::from_utf8(bytes.clone()).unwrap();
        assert_eq!(xml.matches(from).count(), 1, "{from}");
        *bytes = xml.replace(from, to).into_bytes();
    };
    edit(
        &mut parts,
        "ppt/slides/slide1.xml",
        r#"<p:cNvPr id="90" name="Media fixture" descr="Transparent parser fixture"/>"#,
        r#"<p:cNvPr id="90" name="Media fixture" descr="Transparent parser fixture"><a:hlinkClick r:id="rId90"/></p:cNvPr>"#,
    );
    edit(
        &mut parts,
        "ppt/slides/slide1.xml",
        r#"<a:chOff x="0" y="0"/><a:chExt cx="4320000" cy="5480000"/></a:xfrm></p:grpSpPr>"#,
        r#"<a:chOff x="0" y="0"/><a:chExt cx="4320000" cy="5480000"/></a:xfrm></p:grpSpPr><p:pic><p:nvPicPr><p:cNvPr id="91" name="Grouped film"><a:hlinkClick r:id="rId91"/></p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="10" y="10"/><a:ext cx="500" cy="500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
    );
    edit(
        &mut parts,
        "ppt/slides/_rels/slide1.xml.rels",
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{FILM_A}" TargetMode="External"/><Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{FILM_B}" TargetMode="External"/></Relationships>"#
        ),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn pictures(shapes: &[ShapeSnapshot], out: &mut Vec<(String, Option<String>)>) {
    for shape in shapes {
        if shape.kind == ShapeKind::Picture {
            out.push((shape.name.clone(), shape.link.clone()));
        }
        pictures(&shape.children, out);
    }
}

fn session_links(session: &DeckSession) -> Vec<(String, Option<String>)> {
    let mut out = Vec::new();
    for slide in session.snapshot().unwrap().slides {
        pictures(&slide.shapes, &mut out);
    }
    out
}

fn file_links(bytes: &[u8]) -> Vec<(String, Option<String>)> {
    fn walk(shapes: &[ShapeNode], out: &mut Vec<(String, Option<String>)>) {
        for shape in shapes {
            match shape {
                ShapeNode::Picture(picture) => {
                    out.push((picture.base.name.clone(), picture.link.clone()))
                }
                ShapeNode::Group(group) => walk(&group.children, out),
                _ => {}
            }
        }
    }
    let mut out = Vec::new();
    for slide in parse_pptx(bytes).unwrap().slides {
        walk(&slide.shapes, &mut out);
    }
    out
}

fn linked() -> Vec<(String, Option<String>)> {
    vec![
        ("Grouped film".to_owned(), Some(FILM_B.to_owned())),
        ("Media fixture".to_owned(), Some(FILM_A.to_owned())),
    ]
}

fn find(session: &DeckSession, name: &str) -> (String, ShapeSnapshot) {
    fn walk(shapes: &[ShapeSnapshot], name: &str) -> Option<ShapeSnapshot> {
        shapes.iter().find_map(|shape| {
            (shape.name == name)
                .then(|| shape.clone())
                .or_else(|| walk(&shape.children, name))
        })
    }
    session
        .snapshot()
        .unwrap()
        .slides
        .into_iter()
        .find_map(|slide| walk(&slide.shapes, name).map(|shape| (slide.id, shape)))
        .unwrap()
}

fn draft(link: Option<&str>) -> PictureDraft {
    PictureDraft {
        name: "Inserted film".to_owned(),
        rect: ShapeRect {
            x: 100,
            y: 200,
            width: 3_000,
            height: 4_000,
        },
        content_type: "image/png".to_owned(),
        media_bytes: PNG.to_vec(),
        link: link.map(str::to_owned),
    }
}

#[test]
fn seeded_pictures_carry_their_file_links_in_the_shape_map() {
    let bytes = linked_deck();
    assert_eq!(file_links(&bytes), linked());
    let session = DeckSession::open(&bytes, 9_301).unwrap();
    assert_eq!(session_links(&session), linked());
    assert_eq!(
        session.snapshot().unwrap(),
        pptx_edit::baseline_snapshot(session.package()).unwrap()
    );

    let plain = DeckSession::open(DEMO, 9_302).unwrap();
    let txn = plain.yrs_doc().transact();
    let shapes: MapRef = txn.get_map("pptx:shapes").unwrap();
    let mut seen = 0;
    for (_, value) in shapes.iter(&txn) {
        let Out::YMap(shape) = value else { continue };
        if matches!(shape.get(&txn, "kind"), Some(Out::Any(Any::String(kind))) if &*kind == "picture")
        {
            assert!(matches!(shape.get(&txn, "link"), Some(Out::Any(Any::Null))));
            seen += 1;
        }
    }
    assert_eq!(seen, 1);
}

#[test]
fn edited_decks_save_with_their_picture_links() {
    let context = EditCtx::local("test");
    type Edit = fn(&DeckSession, &EditCtx);
    let edits: [(&str, Edit); 10] = [
        ("move", |session, context| {
            let (slide, shape) = find(session, "Media fixture");
            session
                .move_shape(context, &slide, &shape.id, 100, 200)
                .unwrap();
        }),
        ("resize", |session, context| {
            let (slide, shape) = find(session, "Media fixture");
            session
                .resize_shape(context, &slide, &shape.id, 9_000, 9_000)
                .unwrap();
        }),
        ("set_shape_rect", |session, context| {
            let (slide, shape) = find(session, "Media fixture");
            let rect = ShapeRect {
                x: 1,
                y: 2,
                width: 3_000,
                height: 4_000,
            };
            session
                .set_shape_rect(context, &slide, &shape.id, rect)
                .unwrap();
        }),
        ("z-order", |session, context| {
            let (slide, shape) = find(session, "Media fixture");
            session.send_to_back(context, &slide, &shape.id).unwrap();
            session.bring_forward(context, &slide, &shape.id).unwrap();
        }),
        ("remove and undo", |session, context| {
            let (slide, shape) = find(session, "Media fixture");
            session.add_undo_barrier();
            session.remove_shape(context, &slide, &shape.id).unwrap();
            assert!(session.undo());
        }),
        ("text on the slide", |session, context| {
            let snapshot = session.snapshot().unwrap();
            let story = snapshot.slides[0]
                .shapes
                .iter()
                .find_map(|shape| shape.text_stories.first())
                .unwrap()
                .id
                .clone();
            session
                .insert_text(context, &story, 0, "Film ", &TextStyle::default())
                .unwrap();
        }),
        ("group move", |session, context| {
            let (slide, group) = find(session, "BetterOffice editor preview");
            session
                .move_shape(context, &slide, &group.id, 10, 20)
                .unwrap();
        }),
        ("slide move", |session, context| {
            let (slide, _) = find(session, "Media fixture");
            session.move_slide(context, &slide, 2).unwrap();
        }),
        ("slide delete", |session, context| {
            let other = session.snapshot().unwrap().slides[1].id.clone();
            session.delete_slide(context, &other).unwrap();
        }),
        ("insert elsewhere", |session, context| {
            let other = session.snapshot().unwrap().slides[1].id.clone();
            session.add_picture(context, &other, &draft(None)).unwrap();
        }),
    ];
    let bytes = linked_deck();
    for (name, edit) in edits {
        let session = DeckSession::open(&bytes, 9_310).unwrap();
        edit(&session, &context);
        let saved = session.save().unwrap();
        let mut links = file_links(&saved);
        links.retain(|(_, link)| link.is_some());
        links.sort();
        assert_eq!(links, linked(), "{name}");
        let reopened = DeckSession::open(&saved, 9_311).unwrap();
        let mut links = session_links(&reopened);
        links.retain(|(_, link)| link.is_some());
        links.sort();
        assert_eq!(links, linked(), "{name}");
    }
}

#[test]
fn an_inserted_picture_writes_its_link_and_reopens_with_it() {
    let context = EditCtx::local("test");
    let session = DeckSession::open(DEMO, 9_320).unwrap();
    let slide = session.snapshot().unwrap().slides[1].id.clone();
    let receipt = session
        .add_picture(&context, &slide, &draft(Some(FILM_C)))
        .unwrap();
    let (_, inserted) = find(&session, "Inserted film");
    assert_eq!(inserted.id, receipt.shape_id);
    assert_eq!(inserted.link.as_deref(), Some(FILM_C));

    let saved = session.save().unwrap();
    let inserted = ("Inserted film".to_owned(), Some(FILM_C.to_owned()));
    assert!(file_links(&saved).contains(&inserted));
    let package = parse_pptx(&saved).unwrap();
    let hyperlinks: Vec<_> = package.relationships[&package.slides[1].part_path]
        .iter()
        .filter(|rel| rel.has_type("/hyperlink"))
        .collect();
    assert_eq!(hyperlinks.len(), 1);
    assert_eq!(hyperlinks[0].target, FILM_C);
    assert_eq!(hyperlinks[0].target_mode, TargetMode::External);
    let slide_xml = String::from_utf8(
        ooxml_opc::unzip_parts(&saved)
            .unwrap()
            .into_iter()
            .find(|(path, _)| path == &package.slides[1].part_path)
            .unwrap()
            .1,
    )
    .unwrap();
    assert!(slide_xml.contains(&format!(
        r#"name="Inserted film"><a:hlinkClick r:id="{}"/></p:cNvPr>"#,
        hyperlinks[0].id
    )));

    assert_eq!(session.save().unwrap(), saved);
    let reopened = DeckSession::open(&saved, 9_321).unwrap();
    assert!(session_links(&reopened).contains(&inserted));
    let resaved = reopened.save().unwrap();
    assert_eq!(file_links(&resaved), file_links(&saved));
}

#[test]
fn only_http_links_of_bounded_length_can_be_inserted() {
    let context = EditCtx::local("test");
    let session = DeckSession::open(DEMO, 9_330).unwrap();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    let long = format!("https://capy.example/{}", "a".repeat(2_048));
    for link in [
        "ftp://capy.example/film",
        "javascript:alert(1)",
        "capy.example",
        long.as_str(),
    ] {
        assert!(
            session
                .add_picture(&context, &slide, &draft(Some(link)))
                .is_err(),
            "{link}"
        );
    }
    assert!(
        session
            .add_picture(&context, &slide, &draft(Some("HTTPS://capy.example/film")))
            .is_ok()
    );
}

/// A peer's update that sets `link` on shape `shape_id` to `link`.
fn remote_link(session: &DeckSession, shape_id: &str, link: Any) -> Vec<u8> {
    let peer = DeckSession::open_from_update_with_source(
        &session.encode_state_as_update_v1(),
        &linked_deck(),
        9_399,
    )
    .unwrap();
    let before = peer.encode_state_vector_v1();
    {
        let mut txn = peer.yrs_doc().transact_mut();
        let shapes = txn.get_map("pptx:shapes").unwrap();
        let shape = shapes
            .get(&txn, shape_id)
            .unwrap()
            .cast::<MapRef>()
            .unwrap();
        shape.insert(&mut txn, "link", link);
    }
    peer.encode_diff_v1(&before).unwrap()
}

#[test]
fn a_remote_link_must_be_an_http_address_on_a_picture() {
    let session = DeckSession::open(&linked_deck(), 9_340).unwrap();
    let slide = session.snapshot().unwrap().slides[0].id.clone();
    let inserted = session
        .add_picture(&EditCtx::local("test"), &slide, &draft(Some(FILM_C)))
        .unwrap()
        .shape_id;
    let text_shape = session.snapshot().unwrap().slides[0]
        .shapes
        .iter()
        .find(|shape| shape.kind == ShapeKind::Shape)
        .unwrap()
        .id
        .clone();
    let before = session.snapshot().unwrap();
    for (shape, link) in [
        (&inserted, Any::from("javascript:alert(1)")),
        (&inserted, Any::from("https://capy.example/\u{1}")),
        (
            &inserted,
            Any::from(format!("https://capy.example/{}", "a".repeat(2_048))),
        ),
        (&inserted, Any::Number(1.0)),
        (&text_shape, Any::from(FILM_A)),
    ] {
        let update = remote_link(&session, shape, link.clone());
        assert!(
            session.apply_update_v1(&update).is_err(),
            "{shape} {link:?}"
        );
        assert_eq!(session.snapshot().unwrap(), before);
    }
    let update = remote_link(&session, &inserted, Any::from(FILM_B));
    session.apply_update_v1(&update).unwrap();
    assert_eq!(
        find(&session, "Inserted film").1.link.as_deref(),
        Some(FILM_B)
    );
}

#[test]
fn a_source_picture_link_cannot_change_remotely() {
    let session = DeckSession::open(&linked_deck(), 9_350).unwrap();
    let (_, picture) = find(&session, "Media fixture");
    let before = session.snapshot().unwrap();
    for link in [Any::from(FILM_B), Any::Null] {
        let update = remote_link(&session, &picture.id, link);
        assert!(session.apply_update_v1(&update).is_err());
        assert_eq!(session.snapshot().unwrap(), before);
    }
    let mut saved = file_links(&session.save().unwrap());
    saved.sort();
    assert_eq!(saved, linked());
}
