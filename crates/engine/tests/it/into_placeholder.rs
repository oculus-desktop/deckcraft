//! A table or chart made in an empty content placeholder takes its place, as one undo step.

use deckcraft_engine::Session;
use deckcraft_model::{PhType, ShapeKind};
use serde_json::json;

#[test]
fn a_table_or_chart_takes_the_placeholders_place_in_one_step() {
    for command in ["insert.table", "insert.chart"] {
        let mut s = Session::with_new();
        s.execute("slide.new", &json!({})).expect("a title and content slide");
        let slide = |s: &Session| s.doc().expect("doc").current_slide().expect("slide").clone();
        let before = slide(&s);
        let body = before.shapes.iter().find(|x| x.ph.as_ref().is_some_and(|p| p.kind == PhType::Obj)).expect("content placeholder").id;

        let made = s.execute(command, &json!({"placeholder": body.0})).expect(command);
        let after = slide(&s);
        assert_eq!(after.shapes.len(), before.shapes.len(), "{command}: nothing is left behind");
        assert_eq!(made["id"], json!(body.0));
        let new = after.shapes.iter().find(|x| x.id == body).expect("in its place");
        assert!(matches!(new.kind, ShapeKind::Table(_) | ShapeKind::Chart(_)), "{command}");
        assert!(new.ph.is_some(), "{command}: keeps the placeholder link");
        assert!(new.xfrm.is_some_and(|x| x.w > 100.0), "{command}: fills the placeholder's frame");

        s.execute("edit.undo", &json!({})).expect("undo");
        assert_eq!(slide(&s).shapes, before.shapes, "{command}: one undo brings the placeholder back");

        // The link survives a save.
        s.execute("edit.redo", &json!({})).expect("redo");
        let bytes = deckcraft_pptx::export(&s.doc().expect("doc").doc).expect("export");
        let q = deckcraft_pptx::import(&bytes).expect("import");
        let saved =
            q.slides.get(1).expect("slide").shapes.iter().find(|x| matches!(x.kind, ShapeKind::Table(_) | ShapeKind::Chart(_))).expect("saved");
        assert!(saved.ph.is_some(), "{command}: placeholder link after a save");

        // Not a placeholder: refused, and nothing changes.
        let n = slide(&s).shapes.len();
        assert!(s.execute(command, &json!({"placeholder": 9999})).is_err());
        assert_eq!(slide(&s).shapes.len(), n);
    }
}

#[test]
fn text_typed_in_a_new_shape_is_centred_and_in_a_text_box_is_not() {
    use deckcraft_model::text::Align;
    let mut s = Session::with_new();
    let typed = |s: &mut Session, command: &str, params: serde_json::Value| {
        let id = s.execute(command, &params).expect(command)["id"].clone();
        s.execute("text.edit", &json!({"id": id})).expect("edit");
        s.execute("text.insert", &json!({"text": "Hello"})).expect("type");
        s.execute("text.exit", &json!({})).expect("done");
    };
    let aligns = |p: &deckcraft_model::Presentation| -> Vec<Option<Align>> {
        p.slides[0]
            .shapes
            .iter()
            .filter(|x| x.ph.is_none())
            .filter_map(|x| x.text.as_ref())
            .map(|t| t.paragraphs.first().and_then(|p| p.props.align).or_else(|| t.list_style.level(0).and_then(|l| l.para.align)))
            .collect()
    };
    typed(&mut s, "shape.insert", json!({"preset": "rect"}));
    typed(&mut s, "insert.textBox", json!({}));
    let doc = s.doc().expect("doc").doc.clone();
    assert_eq!(aligns(&doc).first(), Some(&Some(Align::Center)));
    assert_ne!(aligns(&doc).get(1), Some(&Some(Align::Center)), "a text box stays left");
    // It survives a save.
    let q = deckcraft_pptx::import(&deckcraft_pptx::export(&doc).expect("export")).expect("import");
    assert_eq!(aligns(&q).first(), Some(&Some(Align::Center)));
}
