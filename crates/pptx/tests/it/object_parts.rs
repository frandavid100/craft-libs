//! The parts and links behind objects the model does not hold.

use super::common;

use common::{bytes_of, deck, export, import, part, rewrite};

const DGM: &str = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const OFF: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn rel(id: &str, kind: &str, target: &str, external: bool) -> String {
    let mode = if external { r#" TargetMode="External""# } else { "" };
    format!(r#"<Relationship Id="{id}" Type="{OFF}/{kind}" Target="{target}"{mode}/>"#)
}

/// A one-slide deck with `frame` on the slide, `rels` added to it and the `extra` parts.
fn with_frame(frame: &str, rels: &str, extra: &[(&str, &str)]) -> Vec<u8> {
    let base = export(&deck());
    rewrite(
        &base,
        |name, data| {
            let s = String::from_utf8_lossy(data);
            Some(match name {
                "ppt/slides/slide1.xml" => s.replace("</p:spTree>", &format!("{frame}</p:spTree>")).into_bytes(),
                "ppt/slides/_rels/slide1.xml.rels" => s.replace("</Relationships>", &format!("{rels}</Relationships>")).into_bytes(),
                "[Content_Types].xml" => s
                    .replacen(
                        "<Override",
                        r#"<Default Extension="png" ContentType="image/png"/><Default Extension="xlsx" ContentType="application/x-xlsx"/><Override"#,
                        1,
                    )
                    .into_bytes(),
                _ => data.to_vec(),
            })
        },
        extra,
    )
}

fn frame(uri: &str, inner: &str) -> String {
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/></p:xfrm><a:graphic><a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic></p:graphicFrame>"#
    )
}

fn rels_of(pptx: &[u8], name: &str) -> craft_opc::Rels {
    craft_opc::Package::open(pptx, &craft_pptx::LIMITS).unwrap().rels(name)
}

/// A diagram with no saved drawing is drawn from its data, whose pictures are parts of its own.
#[test]
fn a_diagram_without_a_drawing_keeps_its_pictures_and_links() {
    let ids = frame(DGM, &format!(r#"<dgm:relIds xmlns:dgm="{DGM}" r:dm="rId90" r:lo="rId91" r:qs="rId92" r:cs="rId93"/>"#));
    let rels = [
        ("rId90", "diagramData", "data1"),
        ("rId91", "diagramLayout", "layout1"),
        ("rId92", "diagramQuickStyle", "quickStyle1"),
        ("rId93", "diagramColors", "colors1"),
    ]
    .map(|(id, k, t)| rel(id, k, &format!("../diagrams/{t}.xml"), false))
    .concat();
    let data = format!(
        r#"<dgm:dataModel xmlns:dgm="{DGM}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{OFF}"><dgm:ptLst><dgm:pt modelId="1"><dgm:spPr><a:blipFill><a:blip r:embed="rId1"/></a:blipFill></dgm:spPr></dgm:pt></dgm:ptLst></dgm:dataModel>"#
    );
    let data_rels = format!(
        r#"<Relationships xmlns="{PKG}">{}{}</Relationships>"#,
        rel("rId1", "image", "../media/pic.png", false),
        rel("rId2", "hyperlink", "https://example.org/a?b=1&amp;c=2", true)
    );
    let pptx = with_frame(
        &ids,
        &rels,
        &[
            ("ppt/diagrams/data1.xml", &data),
            ("ppt/diagrams/_rels/data1.xml.rels", &data_rels),
            ("ppt/diagrams/layout1.xml", "<layout/>"),
            ("ppt/diagrams/quickStyle1.xml", "<style/>"),
            ("ppt/diagrams/colors1.xml", "<colors/>"),
            ("ppt/media/pic.png", "the picture"),
        ],
    );
    // Twice: what is written must read back the same way.
    let mut out = pptx;
    for _ in 0..2 {
        out = export(&import(&out));
        assert!(part(&out, "ppt/slides/slide1.xml").contains("relIds"));
        let slide = rels_of(&out, "ppt/slides/slide1.xml");
        let data = slide.list.iter().find(|r| r.kind() == "diagramData").expect("the diagram's data").target.clone();
        let own = rels_of(&out, &data);
        let pic = own.by_id("rId1").expect("the picture's relationship");
        assert_eq!(bytes_of(&out, &pic.target), b"the picture");
        let link = own.by_id("rId2").unwrap();
        assert!(link.external);
        assert_eq!(link.target_raw, "https://example.org/a?b=1&c=2");
    }
}

#[test]
fn a_linked_object_stays_linked() {
    let ole = frame(
        "http://schemas.openxmlformats.org/presentationml/2006/ole",
        r#"<p:oleObj name="Sheet" r:id="rId90" imgW="1" imgH="1" progId="Excel.Sheet.12"><p:link updateAutomatic="1"/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId91"/></p:blipFill><p:spPr/></p:pic></p:oleObj>"#,
    );
    let rels = rel("rId90", "oleObject", "file:///C:/data/book.xlsx", true) + &rel("rId91", "image", "../media/pic.png", false);
    let out = export(&import(&with_frame(&ole, &rels, &[("ppt/media/pic.png", "the picture")])));
    assert!(part(&out, "ppt/slides/slide1.xml").contains("p:link"));
    let slide = rels_of(&out, "ppt/slides/slide1.xml");
    let link = slide.list.iter().find(|r| r.kind() == "oleObject").expect("the link");
    assert!(link.external);
    assert_eq!(link.target_raw, "file:///C:/data/book.xlsx");
}
