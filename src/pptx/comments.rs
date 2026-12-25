//! The comments people left on slides.
//!
//! A presentation has them in one of two forms: `p:cm` with its text in `p:text` (ECMA-376
//! Part 1, 19.4), where a reply is a comment after the one it answers, and the threaded form of
//! later versions, whose text is paragraphs and whose replies are inside the comment
//! ([MS-PPTX], `CT_Comment` of `2018/8/main`). Elements are told by their local names, which the
//! two forms share.

use std::collections::HashMap;

use quick_xml::events::{BytesStart, Event};

use crate::container::OoxmlContainer;
use crate::decode::{attr_value, decode_text_lossy, reader_for, resolve_general_ref};
use crate::error::Result;
use crate::model::SlideComment;

fn attribute(e: &BytesStart<'_>, name: &str) -> Option<String> {
    let mut attributes = e.attributes().flatten();
    let found = attributes.find(|a| a.key.as_ref() == name)?;
    Some(attr_value(&found))
}

/// The names of a presentation's comment authors, by the id its comments give them.
pub(super) fn read_authors(container: &OoxmlContainer) -> Result<HashMap<String, String>> {
    let presentation = "ppt/presentation.xml";
    let relationships = container.read_optional_relationships_for_part(presentation)?;
    let mut authors = HashMap::new();
    for rel in relationships.by_id.values() {
        let names_authors =
            rel.rel_type.ends_with("/commentAuthors") || rel.rel_type.ends_with("/authors");
        if rel.external || !names_authors {
            continue;
        }
        let part = OoxmlContainer::resolve_path(presentation, &rel.target);
        if let Some(xml) = container.read_xml_optional(&part)? {
            read_author_names(&xml, &mut authors)?;
        }
    }
    Ok(authors)
}

fn read_author_names(xml: &str, authors: &mut HashMap<String, String>) -> Result<()> {
    let mut reader = reader_for(xml);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) | Event::Empty(e)
                if matches!(e.name().local_name().as_ref(), "cmAuthor" | "author") =>
            {
                if let (Some(id), Some(name)) = (attribute(&e, "id"), attribute(&e, "name")) {
                    let name = name.trim();
                    if !name.is_empty() {
                        authors.insert(id, name.to_string());
                    }
                }
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
        buf.clear();
    }
}

/// The comments of one comment part, each followed by its replies. One without text is none.
pub(super) fn read_comments(
    xml: &str,
    authors: &HashMap<String, String>,
) -> Result<Vec<SlideComment>> {
    let mut comments: Vec<SlideComment> = Vec::new();
    // The comments the reader is inside of: a reply is written inside the one it answers,
    // before that one's own text.
    let mut open: Vec<usize> = Vec::new();
    let mut in_text = false;
    let mut reader = reader_for(xml);
    let mut buf = Vec::new();
    loop {
        let event = reader.read_event_into(&mut buf)?;
        let text = match &event {
            Event::Start(e) => match e.name().local_name().as_ref() {
                "cm" | "reply" => {
                    open.push(comments.len());
                    comments.push(SlideComment {
                        author: attribute(e, "authorId").and_then(|id| authors.get(&id).cloned()),
                        text: String::new(),
                    });
                    None
                }
                "text" | "t" => {
                    in_text = true;
                    None
                }
                _ => None,
            },
            Event::Empty(e) if e.name().local_name().as_ref() == "br" => Some("\n".to_string()),
            Event::End(e) => match e.name().local_name().as_ref() {
                "cm" | "reply" => {
                    open.pop();
                    None
                }
                "text" | "t" => {
                    in_text = false;
                    None
                }
                "p" => Some("\n".to_string()),
                _ => None,
            },
            Event::Text(e) if in_text => Some(decode_text_lossy(e)),
            Event::GeneralRef(e) if in_text => Some(resolve_general_ref(e)),
            Event::Eof => break,
            _ => None,
        };
        if let (Some(text), Some(&at)) = (text, open.last()) {
            comments[at].text.push_str(&text);
        }
        buf.clear();
    }
    for comment in &mut comments {
        comment.text = comment.text.trim().to_string();
    }
    comments.retain(|comment| !comment.text.is_empty());
    Ok(comments)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn authors() -> HashMap<String, String> {
        let mut authors = HashMap::new();
        read_author_names(
            r#"<p:cmAuthorLst xmlns:p="p"><p:cmAuthor id="1" name="Alice &amp; Co"/><p:cmAuthor id="2" name="Bob"><p:extLst/></p:cmAuthor></p:cmAuthorLst>"#,
            &mut authors,
        )
        .unwrap();
        read_author_names(
            r#"<p188:authorLst xmlns:p188="q"><p188:author id="{A}" name="Carol" initials="C"/></p188:authorLst>"#,
            &mut authors,
        )
        .unwrap();
        authors
    }

    fn lines(xml: &str) -> Vec<String> {
        let comments = read_comments(xml, &authors()).unwrap();
        comments.iter().map(SlideComment::line).collect()
    }

    #[test]
    fn a_comment_has_its_text_and_who_wrote_it() {
        let xml = r#"<p:cmLst xmlns:p="p"><p:cm authorId="1" idx="1"><p:pos x="1" y="2"/><p:text>Is this &lt;final&gt;?
</p:text></p:cm><p:cm authorId="2" idx="1"><p:text>Yes</p:text></p:cm><p:cm authorId="9" idx="1"><p:text>Unknown</p:text></p:cm><p:cm authorId="1" idx="2"><p:text/></p:cm></p:cmLst>"#;
        assert_eq!(
            lines(xml),
            ["Alice & Co: Is this <final>?", "Bob: Yes", "Unknown"]
        );
    }

    /// The threaded form: replies come before the comment's own text in the file, after it here.
    #[test]
    fn a_threaded_comment_is_followed_by_its_replies() {
        let xml = r#"<p188:cmLst xmlns:p188="q" xmlns:a="a"><p188:cm id="{1}" authorId="{A}"><p188:pos x="1" y="2"/><p188:replyLst><p188:reply id="{2}" authorId="2"><p188:txBody><a:bodyPr/><a:p><a:r><a:t>Answer</a:t></a:r></a:p></p188:txBody></p188:reply></p188:replyLst><p188:txBody><a:bodyPr/><a:p><a:r><a:t>Two </a:t></a:r><a:r><a:t>runs</a:t></a:r></a:p><a:p><a:r><a:t>and a paragraph</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>"#;
        assert_eq!(
            lines(xml),
            ["Carol: Two runs and a paragraph", "Bob: Answer"]
        );
    }
}
