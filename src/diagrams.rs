//! The text of diagrams (SmartArt).
//!
//! A diagram is drawn from a data model (`dgm:dataModel`; ECMA-376 Part 1, 21.4): points
//! (`dgm:pt`) that hold text, and connections (`dgm:cxn`) that say which point stands under
//! which, and in what order. The document names the part in a `dgm:relIds`, and holds none of
//! the text itself. The points are given here as a list, each under the one it belongs to,
//! which is how the text pane of the application shows them.

use std::collections::{HashMap, HashSet};

use quick_xml::events::{BytesStart, Event};

use crate::error::{Error, Result};
use crate::model::{ListInfo, ListType, Paragraph, TextRun};

/// The diagrams a drawing shows: where `xml` names each, and the relationship of its data.
///
/// The copy for applications that do not know a diagram (`mc:Fallback`) is not another one.
#[cfg(any(feature = "xlsx", feature = "pptx"))]
pub(crate) fn diagram_refs(xml: &str) -> Vec<(u64, String)> {
    let mut found: Vec<(u64, String)> = Vec::new();
    let mut fallback = 0u32;
    let mut reader = crate::decode::reader_for(xml);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if e.name().local_name().as_ref() == "Fallback" => fallback += 1,
            Ok(Event::End(e)) if e.name().local_name().as_ref() == "Fallback" => {
                fallback = fallback.saturating_sub(1);
            }
            Ok(Event::Start(e) | Event::Empty(e)) if fallback == 0 => {
                if let Some(id) = data_relationship(&e) {
                    found.push((reader.buffer_position(), id));
                }
            }
            Ok(Event::Eof) | Err(_) => return found,
            _ => {}
        }
        buf.clear();
    }
}

/// The items of the diagram whose data model is `part`, or nothing when there is no such part or
/// it is damaged: the rest of the document does not depend on it.
pub(crate) fn read_diagram(
    container: &crate::container::OoxmlContainer,
    part: Option<&str>,
) -> Option<Vec<Paragraph>> {
    let xml = container.read_xml_optional(part?).ok()??;
    parse_diagram_xml(&xml).ok()
}

/// The relationship of the data model, when `e` is a `dgm:relIds`.
pub(crate) fn data_relationship(e: &BytesStart<'_>) -> Option<String> {
    if e.name().local_name().as_ref() != "relIds" {
        return None;
    }
    attr(e, "dm")
}

/// A point of the data model.
struct Point {
    kind: String,
    runs: Vec<TextRun>,
}

impl Point {
    /// Whether the text is the author's: points of the presentation repeat none of it, and a
    /// placeholder's prompt is not shown.
    fn has_text(&self) -> bool {
        self.runs.iter().any(|run| !run.text.trim().is_empty())
    }
}

/// A connection: a point under another, with the points that stand for the line to it and for
/// the one to its next sibling.
struct Connection {
    child: String,
    order: u32,
    parent_line: Option<String>,
    sibling_line: Option<String>,
}

/// What is left to write while the tree is walked.
enum Step {
    /// A point and all that stands under it.
    Tree(String, u8),
    /// The text on a connecting line.
    Line(String, u8),
}

/// Read a data model part into the items of a list.
fn parse_diagram_xml(xml: &str) -> Result<Vec<Paragraph>> {
    let (order, mut points, mut children) = read_model(xml)?;

    let mut items = Vec::new();
    let mut steps: Vec<Step> = order
        .iter()
        .rev()
        .filter(|id| points[*id].kind == "doc")
        .map(|id| Step::Tree(id.clone(), 0))
        .collect();
    let mut seen: HashSet<String> = HashSet::new();
    while let Some(step) = steps.pop() {
        let (id, level, is_tree) = match step {
            Step::Tree(id, level) => (id, level, true),
            Step::Line(id, level) => (id, level, false),
        };
        if !seen.insert(id.clone()) {
            continue;
        }
        let written = points
            .get_mut(&id)
            .is_some_and(|point| write_item(point, level, &mut items));
        if !is_tree {
            continue;
        }
        let below = level.saturating_add(u8::from(written));
        let mut under = children.remove(&id).unwrap_or_default();
        under.sort_by_key(|connection| connection.order);
        for connection in under.into_iter().rev() {
            steps.extend(connection.sibling_line.map(|id| Step::Line(id, below)));
            steps.push(Step::Tree(connection.child, below));
            steps.extend(connection.parent_line.map(|id| Step::Line(id, below)));
        }
    }
    // A point that no connection leads to is still text of the diagram.
    for id in order {
        if !seen.contains(&id) {
            if let Some(point) = points.get_mut(&id) {
                write_item(point, 0, &mut items);
            }
        }
    }
    Ok(items)
}

/// Write a point's text as an item of the list, and say whether it had any.
fn write_item(point: &mut Point, level: u8, items: &mut Vec<Paragraph>) -> bool {
    if point.kind == "pres" || !point.has_text() {
        return false;
    }
    let mut runs = std::mem::take(&mut point.runs);
    while runs.last().is_some_and(|run| run.text.is_empty()) {
        runs.pop();
    }
    if let Some(last) = runs.last_mut() {
        last.line_break = false;
    }
    items.push(Paragraph {
        runs,
        list_info: Some(ListInfo {
            list_type: ListType::Bullet,
            level,
            ..ListInfo::default()
        }),
        ..Paragraph::default()
    });
    true
}

type Model = (
    Vec<String>,
    HashMap<String, Point>,
    HashMap<String, Vec<Connection>>,
);

/// The ids of the points in the order of the part, the points, and the connections by the point
/// they start from.
fn read_model(xml: &str) -> Result<Model> {
    let mut order = Vec::new();
    let mut points: HashMap<String, Point> = HashMap::new();
    let mut children: HashMap<String, Vec<Connection>> = HashMap::new();

    let mut reader = crate::decode::reader_for(xml);
    let mut buf = Vec::new();
    let mut open: Option<(String, Point)> = None;
    let mut is_prompt = false;
    let mut in_run = false;
    let mut in_text = false;
    loop {
        let event = reader
            .read_event_into(&mut buf)
            .map_err(|e| Error::xml_parse_with_context(e.to_string(), "diagram data"))?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let empty = matches!(event, Event::Empty(_));
                match e.name().local_name().as_ref() {
                    "pt" if open.is_none() => {
                        let kind = attr(e, "type").unwrap_or_else(|| "node".to_string());
                        let id = attr(e, "modelId").unwrap_or_default();
                        let runs = Vec::new();
                        is_prompt = false;
                        if empty {
                            order.push(id.clone());
                            points.insert(id, Point { kind, runs });
                        } else {
                            open = Some((id, Point { kind, runs }));
                        }
                    }
                    "prSet" => {
                        is_prompt = attr(e, "phldr").is_some_and(|v| matches!(&*v, "1" | "true"));
                    }
                    "r" | "fld" if !empty => in_run = true,
                    "t" if in_run && !empty => {
                        in_text = true;
                        if let Some((_, point)) = &mut open {
                            point.runs.push(TextRun::default());
                        }
                    }
                    "br" => break_line(&mut open),
                    // Only the connections between the points themselves say what stands under
                    // what; the others lead to how they are drawn.
                    "cxn" if attr(e, "type").is_none_or(|kind| kind == "parOf") => {
                        if let (Some(parent), Some(child)) = (attr(e, "srcId"), attr(e, "destId")) {
                            children.entry(parent).or_default().push(Connection {
                                child,
                                order: attr(e, "srcOrd")
                                    .and_then(|v| v.parse().ok())
                                    .unwrap_or(u32::MAX),
                                parent_line: attr(e, "parTransId"),
                                sibling_line: attr(e, "sibTransId"),
                            });
                        }
                    }
                    _ => {}
                }
            }
            Event::Text(ref e) if in_text => {
                push_text(&mut open, &crate::decode::decode_text_lossy(e));
            }
            Event::GeneralRef(ref e) if in_text => {
                push_text(&mut open, &crate::decode::resolve_general_ref(e));
            }
            Event::End(ref e) => match e.name().local_name().as_ref() {
                "t" => in_text = false,
                "r" | "fld" => in_run = false,
                // The paragraphs of one point are lines of one item.
                "p" => break_line(&mut open),
                "pt" => {
                    if let Some((id, mut point)) = open.take() {
                        if is_prompt {
                            point.runs.clear();
                        }
                        order.push(id.clone());
                        points.insert(id, point);
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok((order, points, children))
}

fn push_text(open: &mut Option<(String, Point)>, text: &str) {
    if let Some(run) = open.as_mut().and_then(|(_, point)| point.runs.last_mut()) {
        run.text.push_str(text);
    }
}

/// End the line being read. Before the first text there is none.
fn break_line(open: &mut Option<(String, Point)>) {
    if let Some(run) = open.as_mut().and_then(|(_, point)| point.runs.last_mut()) {
        run.line_break = true;
    }
}

/// An attribute's value by local name, with entities resolved.
fn attr(e: &BytesStart<'_>, local: &str) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.local_name().as_ref() == local)
        .map(|a| crate::decode::attr_value(&a))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn point(id: &str, kind: &str, text: &str) -> String {
        format!(
            r#"<dgm:pt modelId="{id}"{kind}><dgm:prSet phldr="0"/><dgm:spPr/><dgm:t><a:bodyPr/><a:p>{text}</a:p></dgm:t></dgm:pt>"#
        )
    }

    fn run(text: &str) -> String {
        format!("<a:r><a:rPr/><a:t>{text}</a:t></a:r>")
    }

    fn model(points: &str, connections: &str) -> String {
        format!(
            "<dgm:dataModel><dgm:ptLst>{points}</dgm:ptLst><dgm:cxnLst>{connections}</dgm:cxnLst></dgm:dataModel>"
        )
    }

    fn items(xml: &str) -> Vec<(u8, String)> {
        parse_diagram_xml(xml)
            .unwrap()
            .iter()
            .map(|para| (para.list_info.as_ref().unwrap().level, para.plain_text()))
            .collect()
    }

    #[test]
    fn points_follow_their_connections_and_not_the_order_they_are_listed_in() {
        let points = [
            point("c", "", &run("Ship")),
            point("b1", "", &run("Draw &amp; cut")),
            point("d", r#" type="doc""#, ""),
            point("b", "", &run("Make")),
            point("a", r#" type="asst""#, &run("Plan")),
            point("p", r#" type="pres""#, &run("Plan")),
        ]
        .concat();
        let connections = r#"<dgm:cxn modelId="1" srcId="d" destId="c" srcOrd="2"/>
            <dgm:cxn modelId="2" srcId="d" destId="b" srcOrd="1"/>
            <dgm:cxn modelId="3" type="parOf" srcId="b" destId="b1" srcOrd="0"/>
            <dgm:cxn modelId="4" srcId="d" destId="a" srcOrd="0"/>
            <dgm:cxn modelId="5" type="presOf" srcId="a" destId="p" srcOrd="0"/>"#;
        let expected = [(0, "Plan"), (0, "Make"), (1, "Draw & cut"), (0, "Ship")];
        assert_eq!(
            items(&model(&points, connections)),
            expected.map(|(level, text)| (level, text.to_string()))
        );
    }

    #[test]
    fn the_text_on_a_line_stands_between_the_points_it_joins() {
        let points = [
            point("d", r#" type="doc""#, ""),
            point("a", "", &run("Order")),
            point("b", "", &run("Invoice")),
            point("s", r#" type="sibTrans""#, &run("approved")),
            point("t", r#" type="sibTrans""#, ""),
        ]
        .concat();
        let connections = r#"<dgm:cxn modelId="1" srcId="d" destId="a" srcOrd="0" sibTransId="s"/>
            <dgm:cxn modelId="2" srcId="d" destId="b" srcOrd="1" sibTransId="t"/>"#;
        let texts: Vec<_> = items(&model(&points, connections))
            .into_iter()
            .map(|(_, text)| text)
            .collect();
        assert_eq!(texts, ["Order", "approved", "Invoice"]);
    }

    #[test]
    fn a_point_of_several_lines_is_one_item() {
        let text = format!(
            "{}</a:p><a:p>{}<a:br/>{}",
            run("One"),
            run("Two"),
            run("Three")
        );
        let points = point("d", r#" type="doc""#, "") + &point("a", "", &text);
        let items = parse_diagram_xml(&model(
            &points,
            r#"<dgm:cxn srcId="d" destId="a" srcOrd="0"/>"#,
        ))
        .unwrap();
        assert_eq!(items.len(), 1);
        let lines: Vec<_> = items[0]
            .runs
            .iter()
            .map(|run| (run.text.as_str(), run.line_break))
            .collect();
        assert_eq!(lines, [("One", true), ("Two", true), ("Three", false)]);
    }

    #[test]
    fn a_point_no_connection_leads_to_is_kept_and_a_loop_ends() {
        let points = [
            point("d", r#" type="doc""#, ""),
            point("a", "", &run("In a loop")),
            point("z", "", &run("On its own")),
        ]
        .concat();
        let connections = r#"<dgm:cxn srcId="d" destId="a" srcOrd="0"/>
            <dgm:cxn srcId="a" destId="a" srcOrd="0"/><dgm:cxn srcId="a" destId="d" srcOrd="1"/>"#;
        let texts: Vec<_> = items(&model(&points, connections))
            .into_iter()
            .map(|(_, text)| text)
            .collect();
        assert_eq!(texts, ["In a loop", "On its own"]);
    }

    #[test]
    fn the_prompt_of_an_empty_point_is_not_text() {
        let prompt = point("a", "", &run("[Text]")).replace(r#"phldr="0""#, r#"phldr="1""#);
        assert!(items(&model(&prompt, "")).is_empty());
    }
}
