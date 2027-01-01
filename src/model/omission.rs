//! What the output of a document leaves out, in the shape every parser of this family reports it.

use serde::{Deserialize, Serialize};

use super::Document;

/// Something the document holds and its output does not.
///
/// Counts in different units do not add up. An empty list means that nothing is known to be missing.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[non_exhaustive]
pub struct Omission {
    /// Why it is left out.
    pub reason: OmissionReason,
    /// What `count` counts.
    pub unit: OmissionUnit,
    /// How much of it; never 0.
    pub count: usize,
    /// Whether the document shows it and it could not be read, so that the output is incomplete.
    /// `false` for what is left out on purpose.
    pub lost: bool,
    /// The option that decides whether it is left out, when there is one.
    pub option: Option<String>,
}

/// Why something is left out. Serialized as a stable `snake_case` string; treat a value you do not
/// know as a generic "left out".
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
#[non_exhaustive]
pub enum OmissionReason {
    /// The document hides it.
    Hidden,
    /// A tracked change deletes it, or moves it away.
    Deleted,
    /// In a form this crate does not read.
    Unsupported,
}

/// What an [`Omission`] counts. Serialized as a stable `snake_case` string.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
#[non_exhaustive]
pub enum OmissionUnit {
    /// Sheets or slides. What they hold is not counted again.
    Sections,
    /// Characters.
    Characters,
    /// Pictures.
    Images,
    /// Charts, diagrams and objects of other applications:
    /// [`Section::unread_objects`](super::Section::unread_objects).
    Objects,
}

impl Document {
    /// What Markdown, text and tables leave out unless asked for it: see [`Omission`]. JSON has all
    /// of it, marked. Hidden rows and columns are written, so they are not in the list:
    /// [`Document::hidden_content`] counts them.
    pub fn omissions(&self) -> Vec<Omission> {
        use OmissionReason::{Deleted, Hidden, Unsupported};
        let hidden = self.hidden_content();
        // What a hidden slide holds is not counted again.
        let shown = self.sections.iter().filter(|s| s.visibility.is_visible());
        let unread = shown.map(|section| section.unread_objects).sum();
        [
            (Hidden, OmissionUnit::Sections, hidden.sections),
            (Hidden, OmissionUnit::Characters, hidden.characters),
            (Hidden, OmissionUnit::Images, hidden.images),
            (Deleted, OmissionUnit::Characters, self.deleted_characters()),
            (Unsupported, OmissionUnit::Objects, unread),
        ]
        .into_iter()
        .filter(|&(_, _, count)| count > 0)
        .map(|(reason, unit, count)| Omission {
            reason,
            unit,
            count,
            lost: reason == Unsupported,
            option: match reason {
                Hidden => Some("include_hidden".to_string()),
                Deleted => Some("revision_handling".to_string()),
                Unsupported => None,
            },
        })
        .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::super::{Block, Paragraph, RevisionType, Section, TextRun, Visibility};
    use super::*;

    #[test]
    fn what_is_hidden_or_deleted_has_a_line_to_each_unit() {
        let mut shown = Section::new(0);
        let mut run = TextRun::plain("secret");
        run.style.hidden = true;
        let mut para = Paragraph::new();
        para.runs.push(run);
        shown.content.push(Block::Paragraph(para));
        let mut hidden = Section::new(1);
        hidden.visibility = Visibility::Hidden;
        let mut changed = Paragraph::new();
        for (text, revision) in [
            ("old", RevisionType::Deleted),
            ("new", RevisionType::Inserted),
        ] {
            let mut run = TextRun::plain(text);
            run.revision = revision;
            changed.runs.push(run);
        }
        shown.content.push(Block::Paragraph(changed));
        shown.unread_objects = 2;
        hidden.unread_objects = 5;

        let mut doc = Document::new();
        assert_eq!(doc.omissions(), []);
        doc.sections = vec![shown, hidden];
        assert_eq!(
            serde_json::to_value(doc.omissions()).unwrap(),
            serde_json::json!([
                {"reason": "hidden", "unit": "sections", "count": 1, "lost": false, "option": "include_hidden"},
                {"reason": "hidden", "unit": "characters", "count": 6, "lost": false, "option": "include_hidden"},
                {"reason": "deleted", "unit": "characters", "count": 3, "lost": false, "option": "revision_handling"},
                {"reason": "unsupported", "unit": "objects", "count": 2, "lost": true, "option": null},
            ])
        );
    }
}
