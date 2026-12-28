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
}

impl Document {
    /// What Markdown, text and tables leave out unless asked for it: see [`Omission`]. The same
    /// facts as [`Document::hidden_content`]; JSON has all of it, marked.
    pub fn omissions(&self) -> Vec<Omission> {
        let hidden = self.hidden_content();
        [
            (OmissionUnit::Sections, hidden.sections),
            (OmissionUnit::Characters, hidden.characters),
            (OmissionUnit::Images, hidden.images),
        ]
        .into_iter()
        .filter(|&(_, count)| count > 0)
        .map(|(unit, count)| Omission {
            reason: OmissionReason::Hidden,
            unit,
            count,
            lost: false,
            option: Some("include_hidden".to_string()),
        })
        .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::super::{Block, Paragraph, Section, TextRun, Visibility};
    use super::*;

    #[test]
    fn what_is_hidden_has_a_line_to_each_unit() {
        let mut shown = Section::new(0);
        let mut run = TextRun::plain("secret");
        run.style.hidden = true;
        let mut para = Paragraph::new();
        para.runs.push(run);
        shown.content.push(Block::Paragraph(para));
        let mut hidden = Section::new(1);
        hidden.visibility = Visibility::Hidden;

        let mut doc = Document::new();
        assert_eq!(doc.omissions(), []);
        doc.sections = vec![shown, hidden];
        assert_eq!(
            serde_json::to_value(doc.omissions()).unwrap(),
            serde_json::json!([
                {"reason": "hidden", "unit": "sections", "count": 1, "lost": false, "option": "include_hidden"},
                {"reason": "hidden", "unit": "characters", "count": 6, "lost": false, "option": "include_hidden"},
            ])
        );
    }
}
