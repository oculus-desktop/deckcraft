//! Settings PowerPoint writes that must come back on save: a link drawn in the text's own colour, and the
//! transition and header/footer switches of masters and layouts.

use std::io::{Cursor, Read, Write};

use deckcraft_engine::Session;
use serde_json::json;
use zip::write::SimpleFileOptions;

const HLINK_CLR: &str = r#"<a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst>"#;

fn linked_deck() -> Vec<u8> {
    let mut s = Session::with_new();
    let made = s.execute("insert.textBox", &json!({"text": "a link", "rect": [100, 100, 300, 60]})).expect("text box");
    s.execute("text.edit", &json!({"id": made["id"]})).expect("edit");
    s.execute("text.selectAll", &json!({})).expect("select");
    s.execute("insert.hyperlink", &json!({"url": "https://example.org/"})).expect("link");
    deckcraft_pptx::export(&s.doc().expect("doc").doc).expect("export")
}

/// The package with `edit` applied to every part's text.
fn patch(bytes: Vec<u8>, edit: impl Fn(&str, String) -> String) -> Vec<u8> {
    let mut src = zip::ZipArchive::new(Cursor::new(bytes)).expect("zip");
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..src.len() {
        let mut f = src.by_index(i).expect("entry");
        let name = f.name().to_string();
        let mut data = Vec::new();
        f.read_to_end(&mut data).expect("read");
        if name.ends_with(".xml") {
            data = edit(&name, String::from_utf8(data).expect("utf8")).into_bytes();
        }
        out.start_file(&name, SimpleFileOptions::default()).expect("start");
        out.write_all(&data).expect("write");
    }
    out.finish().expect("finish").into_inner()
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).expect("zip");
    let mut s = String::new();
    zip.by_name(name).expect("part").read_to_string(&mut s).expect("read");
    s
}

#[test]
fn link_colour_and_master_settings_survive_save() {
    let changed = patch(linked_deck(), |name, xml| match name {
        "ppt/slides/slide1.xml" => {
            let at = xml.find("<a:hlinkClick").expect("a link");
            let end = at + xml[at..].find("/>").expect("an empty tag");
            format!("{}>{HLINK_CLR}</a:hlinkClick>{}", &xml[..end], &xml[end + 2..])
        }
        "ppt/slideLayouts/slideLayout1.xml" => {
            xml.replace("</p:clrMapOvr>", r#"</p:clrMapOvr><p:transition spd="slow"><p:fade/></p:transition><p:hf hdr="0" ftr="0"/>"#)
        }
        "ppt/slideMasters/slideMaster1.xml" => {
            xml.replace("<p:txStyles>", r#"<p:transition spd="med"><p:push dir="u"/></p:transition><p:hf hdr="0" dt="0"/><p:txStyles>"#)
        }
        _ => xml,
    });
    let p = deckcraft_pptx::import(&changed).expect("import");
    let saved = deckcraft_pptx::export(&p).expect("export");

    assert!(part(&saved, "ppt/slides/slide1.xml").contains(r#"val="tx""#), "the link keeps the text colour");
    let layout = part(&saved, "ppt/slideLayouts/slideLayout1.xml");
    assert!(layout.contains("<p:fade"), "layout transition: {layout}");
    assert!(layout.contains(r#"<p:hf"#) && layout.contains(r#"ftr="0""#), "layout header/footer switches");
    let master = part(&saved, "ppt/slideMasters/slideMaster1.xml");
    assert!(master.contains("<p:push"), "master transition");
    assert!(master.contains(r#"<p:hf"#) && master.contains(r#"dt="0""#), "master header/footer switches");
}
