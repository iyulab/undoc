//! The text of a diagram is in a part of its own: it comes out where the diagram stands, and what
//! a document shows without its content being read is counted.

use std::io::{Cursor, Write};

use undoc::model::OmissionUnit;
use undoc::render::{to_markdown, RenderOptions};
use undoc::{parse_bytes, Document};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006";

const MODEL: &str = r#"<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>
<dgm:pt modelId="0" type="doc"/>
<dgm:pt modelId="2"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Build</a:t></a:r></a:p></dgm:t></dgm:pt>
<dgm:pt modelId="1"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Plan</a:t></a:r></a:p></dgm:t></dgm:pt>
<dgm:pt modelId="3"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Cost &amp; time</a:t></a:r></a:p></dgm:t></dgm:pt>
</dgm:ptLst><dgm:cxnLst>
<dgm:cxn modelId="10" srcId="0" destId="1" srcOrd="0"/><dgm:cxn modelId="11" srcId="0" destId="2" srcOrd="1"/>
<dgm:cxn modelId="12" srcId="1" destId="3" srcOrd="0"/></dgm:cxnLst></dgm:dataModel>"#;
const LIST: &str = "- Plan\n  - Cost & time\n- Build";

fn package(main: &str, kind: &str, parts: &[(&str, String)]) -> Document {
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    let types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/{main}" ContentType="application/vnd.openxmlformats-officedocument.{kind}.main+xml"/></Types>"#
    );
    let root = relationships(&[("officeDocument", main)]);
    let all = [("[Content_Types].xml", types), ("_rels/.rels", root)];
    for (name, content) in all.iter().chain(parts) {
        zip.start_file(*name, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    parse_bytes(&zip.finish().unwrap().into_inner()).unwrap()
}

fn relationships(targets: &[(&str, &str)]) -> String {
    let each: String = targets
        .iter()
        .enumerate()
        .map(|(i, (kind, target))| {
            let id = i + 1;
            format!(r#"<Relationship Id="rId{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
        })
        .collect();
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{each}</Relationships>"#
    )
}

/// A graphic of a kind, holding `inside`.
fn graphic(kind: &str, inside: &str) -> String {
    format!(
        r#"<a:graphic xmlns:a="{DRAWING}/main"><a:graphicData uri="{DRAWING}/{kind}">{inside}</a:graphicData></a:graphic>"#
    )
}

fn diagram() -> String {
    let ids = format!(
        r#"<dgm:relIds xmlns:dgm="{DRAWING}/diagram" xmlns:r="{REL}" r:dm="rId1" r:lo="rId2"/>"#
    );
    graphic("diagram", &ids)
}

fn frame(properties: &str, graphic: &str) -> String {
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="D" {properties}/></p:nvGraphicFramePr>{graphic}</p:graphicFrame>"#
    )
}

fn shape(text: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="3" name="S"/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

fn slide(tree: &str, model: &str) -> Document {
    let p = "http://schemas.openxmlformats.org/presentationml/2006/main";
    package(
        "ppt/presentation.xml",
        "presentationml.presentation",
        &[
            (
                "ppt/presentation.xml",
                format!(
                    r#"<p:presentation xmlns:p="{p}" xmlns:r="{REL}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>"#
                ),
            ),
            (
                "ppt/_rels/presentation.xml.rels",
                relationships(&[("slide", "slides/slide1.xml")]),
            ),
            (
                "ppt/slides/slide1.xml",
                format!(
                    r#"<p:sld xmlns:a="{DRAWING}/main" xmlns:p="{p}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><p:cSld><p:spTree>{tree}</p:spTree></p:cSld></p:sld>"#
                ),
            ),
            (
                "ppt/slides/_rels/slide1.xml.rels",
                relationships(&[("diagramData", "../diagrams/data1.xml")]),
            ),
            ("ppt/diagrams/data1.xml", model.to_string()),
        ],
    )
}

fn document(body: &str) -> Document {
    let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    package(
        "word/document.xml",
        "wordprocessingml.document",
        &[
            (
                "word/document.xml",
                format!(r#"<w:document xmlns:w="{w}"><w:body>{body}</w:body></w:document>"#),
            ),
            (
                "word/_rels/document.xml.rels",
                relationships(&[("diagramData", "diagrams/data1.xml")]),
            ),
            ("word/diagrams/data1.xml", MODEL.to_string()),
        ],
    )
}

fn inline(properties: &str, graphic: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DRAWING}/wordprocessingDrawing"><wp:docPr id="1" name="D" {properties}/>{graphic}</wp:inline></w:drawing></w:r></w:p>"#
    )
}

fn md(doc: &Document) -> String {
    let text = to_markdown(doc, &RenderOptions::default()).unwrap();
    text.trim_end().to_string()
}

/// How many objects the document says were not read.
fn unread(doc: &Document) -> usize {
    let omissions = doc.omissions();
    let of_objects = omissions.iter().filter(|o| o.unit == OmissionUnit::Objects);
    of_objects.map(|o| o.count).sum()
}

#[test]
fn the_text_of_a_diagram_stands_where_the_slide_draws_it() {
    let tree = [shape("before"), frame("", &diagram()), shape("after")].concat();
    let doc = slide(&tree, MODEL);
    assert_eq!(md(&doc), format!("## Slide 1\n\nbefore\n\n{LIST}\n\nafter"));
    assert_eq!(unread(&doc), 0);
}

#[test]
fn the_text_of_a_diagram_follows_the_paragraph_it_is_anchored_in() {
    let para = |text: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
    let doc = document(&[para("before"), inline("", &diagram()), para("after")].concat());
    let text = md(&doc);
    let at = |what: &str| text.find(what).unwrap_or_else(|| panic!("{what}: {text}"));
    assert!(at("before") < at(LIST) && at(LIST) < at("after"), "{text}");
    assert_eq!(unread(&doc), 0);
}

#[test]
fn the_text_of_a_diagram_on_a_sheet_follows_its_cells() {
    let s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let xdr = format!(r#"xmlns:xdr="{DRAWING}/spreadsheetDrawing""#);
    let frame = |graphic: &str| {
        format!(
            r#"<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="D"/></xdr:nvGraphicFramePr>{graphic}</xdr:graphicFrame>"#
        )
    };
    let doc = package(
        "xl/workbook.xml",
        "spreadsheetml.sheet",
        &[
            (
                "xl/workbook.xml",
                format!(
                    r#"<workbook xmlns="{s}" xmlns:r="{REL}"><sheets><sheet name="One" sheetId="1" r:id="rId1"/></sheets></workbook>"#
                ),
            ),
            (
                "xl/_rels/workbook.xml.rels",
                relationships(&[("worksheet", "worksheets/sheet1.xml")]),
            ),
            (
                "xl/worksheets/sheet1.xml",
                format!(
                    r#"<worksheet xmlns="{s}"><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#
                ),
            ),
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                relationships(&[("drawing", "../drawings/drawing1.xml")]),
            ),
            (
                "xl/drawings/drawing1.xml",
                format!(
                    "<xdr:wsDr {xdr}>{}{}</xdr:wsDr>",
                    frame(&diagram()),
                    frame(&graphic("chart", ""))
                ),
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels",
                relationships(&[("diagramData", "../diagrams/data1.xml")]),
            ),
            ("xl/diagrams/data1.xml", MODEL.to_string()),
        ],
    );
    let text = md(&doc);
    assert!(text.ends_with(LIST), "{text}");
    // The chart beside it is not read.
    assert_eq!(unread(&doc), 1);
}

#[test]
fn a_hidden_diagram_is_marked_hidden() {
    let hidden = r#"hidden="1""#;
    for doc in [
        slide(&frame(hidden, &diagram()), MODEL),
        document(&inline(hidden, &diagram())),
    ] {
        assert!(!md(&doc).contains("Plan"));
        let all = RenderOptions::default().with_include_hidden(true);
        assert!(to_markdown(&doc, &all).unwrap().contains(LIST));
        assert_eq!(unread(&doc), 0);
    }
}

#[test]
fn a_damaged_diagram_is_counted_and_the_rest_is_read() {
    let tree = shape("kept") + &frame("", &diagram());
    let doc = slide(&tree, "<dgm:dataModel><dgm:ptLst></dgm:dataModel>");
    assert_eq!(md(&doc), "## Slide 1\n\nkept");
    let omissions = doc.omissions();
    assert_eq!(omissions.len(), 1);
    assert_eq!(omissions[0].count, 1);
    assert!(omissions[0].lost);
    assert_eq!(omissions[0].option, None);
}

#[test]
fn an_object_is_counted_unless_there_is_a_picture_of_it() {
    let picture =
        r#"<p:oleObj><p:pic><p:blipFill><a:blip r:embed="rId9"/></p:blipFill></p:pic></p:oleObj>"#;
    let objects = [
        frame("", &graphic("ole", "<p:oleObj/>")),
        frame("", &graphic("ole", picture)),
        frame(r#"hidden="1""#, &graphic("ole", "<p:oleObj/>")),
        frame("", &graphic("chartex", "")),
        frame("", &graphic("table", "<a:tbl/>")),
    ]
    .concat();
    // What stands in for an object an application does not know is not another object.
    let tree = format!(
        "{objects}<mc:AlternateContent><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>",
        frame("", &graphic("ole", "<p:oleObj/>"))
    );
    assert_eq!(unread(&slide(&tree, MODEL)), 2);
}
