//! Threaded comments ([MS-XLSX] 2.6.205, `CT_ThreadedComment`).
//!
//! A workbook keeps each thread twice: as itself, and as an ordinary comment for versions that do
//! not know threads, whose text is a notice about that and then the thread. Where the thread is
//! there, it is what the cell's comment says.

use std::collections::HashMap;

use quick_xml::events::{BytesStart, Event};

use crate::container::OoxmlContainer;
use crate::decode::{attr_value, decode_text_lossy, reader_for, resolve_general_ref};
use crate::error::Result;

fn attribute(e: &BytesStart<'_>, name: &str) -> Option<String> {
    let mut attributes = e.attributes().flatten();
    let found = attributes.find(|a| a.key.as_ref() == name)?;
    Some(attr_value(&found))
}

/// The names of the people a workbook's threads refer to, by id.
pub(super) fn read_persons(container: &OoxmlContainer) -> Result<HashMap<String, String>> {
    let workbook = "xl/workbook.xml";
    let relationships = container.read_optional_relationships_for_part(workbook)?;
    let mut persons = HashMap::new();
    for rel in relationships.by_id.values() {
        if rel.external || !rel.rel_type.ends_with("/person") {
            continue;
        }
        let part = OoxmlContainer::resolve_path(workbook, &rel.target);
        if let Some(xml) = container.read_xml_optional(&part)? {
            read_person_names(&xml, &mut persons)?;
        }
    }
    Ok(persons)
}

fn read_person_names(xml: &str, persons: &mut HashMap<String, String>) -> Result<()> {
    let mut reader = reader_for(xml);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) | Event::Empty(e) if e.name().local_name().as_ref() == "person" => {
                if let (Some(id), Some(name)) = (attribute(&e, "id"), attribute(&e, "displayName"))
                {
                    let name = name.trim();
                    if !name.is_empty() {
                        persons.insert(id, name.to_string());
                    }
                }
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
        buf.clear();
    }
}

/// The threads of one part, by the cell they are on: a line for the comment and one for each
/// reply, after who wrote it.
pub(super) fn read_threads(
    xml: &str,
    persons: &HashMap<String, String>,
) -> Result<HashMap<String, String>> {
    let mut threads: HashMap<String, String> = HashMap::new();
    let mut reader = reader_for(xml);
    let mut buf = Vec::new();
    let mut cell = String::new();
    let mut author: Option<&String> = None;
    let mut text = String::new();
    let mut in_text = false;
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => match e.name().local_name().as_ref() {
                "threadedComment" => {
                    cell = attribute(&e, "ref").unwrap_or_default().to_uppercase();
                    author = attribute(&e, "personId").and_then(|id| persons.get(&id));
                    text.clear();
                }
                "text" => in_text = true,
                _ => {}
            },
            Event::Text(e) if in_text => text.push_str(&decode_text_lossy(&e)),
            Event::GeneralRef(e) if in_text => text.push_str(&resolve_general_ref(&e)),
            Event::End(e) => match e.name().local_name().as_ref() {
                "text" => in_text = false,
                "threadedComment" if !cell.is_empty() && !text.trim().is_empty() => {
                    let thread = threads.entry(std::mem::take(&mut cell)).or_default();
                    if !thread.is_empty() {
                        thread.push('\n');
                    }
                    if let Some(author) = author {
                        thread.push_str(author);
                        thread.push_str(": ");
                    }
                    thread.push_str(text.trim());
                }
                _ => {}
            },
            Event::Eof => return Ok(threads),
            _ => {}
        }
        buf.clear();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_thread_is_its_comment_and_its_replies_with_who_wrote_each() {
        let mut persons = HashMap::new();
        read_person_names(
            r#"<personList xmlns="t"><person displayName="Kim &amp; Co" id="{A}" userId="u"/><person displayName=" " id="{B}"/></personList>"#,
            &mut persons,
        )
        .unwrap();
        let xml = r#"<ThreadedComments xmlns="t"><threadedComment ref="c2" personId="{A}" id="{1}"><text xml:space="preserve">Is this &lt;final&gt;?
</text></threadedComment><threadedComment ref="C2" personId="{B}" id="{2}" parentId="{1}"><text>Yes</text><mentions/></threadedComment><threadedComment ref="D9" personId="{A}" id="{3}"><text> </text></threadedComment></ThreadedComments>"#;
        let threads = read_threads(xml, &persons).unwrap();
        assert_eq!(threads.len(), 1);
        assert_eq!(threads["C2"], "Kim & Co: Is this <final>?\nYes");
    }
}
