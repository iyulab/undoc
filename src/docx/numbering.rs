//! DOCX numbering (list) parsing (ECMA-376 Part 1 17.9).

use crate::error::Result;
use crate::model::ListType;
use crate::number_format::format_number;
use crate::symbol_font;
use std::collections::{HashMap, HashSet};

/// Abstract numbering definition.
#[derive(Debug, Clone, Default)]
pub struct AbstractNum {
    /// Abstract numbering ID
    pub id: String,
    /// Levels (0-8)
    pub levels: Vec<NumLevel>,
    /// The numbering style this definition is the numbering of (`w:styleLink`).
    pub style_link: Option<String>,
    /// The numbering style whose definition stands for this one (`w:numStyleLink`).
    pub num_style_link: Option<String>,
}

/// A numbering level definition.
#[derive(Debug, Clone)]
pub struct NumLevel {
    /// Level index (0-8)
    pub level: u8,
    /// Start value
    pub start: u32,
    /// Number format (decimal, bullet, lowerLetter, etc.)
    pub num_fmt: String,
    /// Level text (e.g., "%1.", "%1.%2.")
    pub level_text: String,
    /// Font of the marker (`w:rFonts`), which a symbol bullet is read through
    pub font: Option<String>,
    /// Every number in the level's text is shown as a decimal (`w:isLgl`)
    pub legal: bool,
    /// The level (1-based) whose items start this one over (`w:lvlRestart`); 0 for never.
    /// Any shallower level does where it is not given.
    pub restart: Option<u8>,
    /// The paragraph style whose paragraphs are at this level (`w:pStyle`).
    pub paragraph_style: Option<String>,
}

impl NumLevel {
    fn new(level: u8) -> Self {
        Self {
            level,
            start: 1,
            // The default of `w:numFmt` (17.9.17).
            num_fmt: "decimal".to_string(),
            level_text: String::new(),
            font: None,
            legal: false,
            restart: None,
            paragraph_style: None,
        }
    }

    /// Get the list type for this level: bulleted, numbered in whatever format, or -- a level
    /// of the format `none` -- marked by its text alone, as a bullet marks it.
    pub fn list_type(&self) -> ListType {
        match self.num_fmt.as_str() {
            "bullet" | "none" => ListType::Bullet,
            _ => ListType::Numbered,
        }
    }

    /// Whether an item of `level` starts this level's count over.
    fn restarts_after(&self, level: u8) -> bool {
        match self.restart {
            None => level < self.level,
            Some(restart) => level < self.level && level < restart,
        }
    }
}

/// Concrete numbering instance.
#[derive(Debug, Clone, Default)]
pub struct NumInstance {
    /// Abstract numbering ID
    pub abstract_num_id: String,
    /// The levels this instance redefines (`w:lvlOverride`/`w:lvl`).
    pub levels: Vec<NumLevel>,
    /// The numbers levels start over from at this instance's first item (`w:startOverride`).
    pub start_overrides: Vec<(u8, u32)>,
}

/// One item of a list.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListItem {
    /// Numbered or bulleted
    pub list_type: ListType,
    /// The item's number in its level
    pub number: u32,
    /// The marker as the document shows it, where it is known
    pub marker_text: Option<String>,
}

/// Collection of numbering definitions.
#[derive(Debug, Clone, Default)]
pub struct NumberingMap {
    /// Abstract numbering definitions
    pub abstract_nums: HashMap<String, AbstractNum>,
    /// Numbering instances
    pub instances: HashMap<String, NumInstance>,
    /// The number each level of each abstract definition last gave. Instances of one
    /// definition count on together, unless one starts over (`w:startOverride`).
    counters: HashMap<(String, u8), u32>,
    /// The instances an item has been given to.
    used: HashSet<String>,
}

impl NumberingMap {
    /// Parse numbering from XML content.
    pub fn parse(xml: &str) -> Result<Self> {
        // Handle empty content
        if xml.trim().is_empty() {
            return Ok(Self::default());
        }

        let mut map = NumberingMap::default();
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);

        let mut buf = Vec::new();
        let mut current_abstract: Option<AbstractNum> = None;
        let mut current_num: Option<(String, NumInstance)> = None;
        let mut current_level: Option<NumLevel> = None;
        let mut override_level: u8 = 0;

        loop {
            let event = reader.read_event_into(&mut buf);
            let empty = matches!(event, Ok(quick_xml::events::Event::Empty(_)));
            match event {
                Ok(
                    quick_xml::events::Event::Start(ref e) | quick_xml::events::Event::Empty(ref e),
                ) => {
                    let value = |key: &str| {
                        e.attributes()
                            .flatten()
                            .find(|a| a.key.as_ref() == key)
                            .map(|a| crate::decode::attr_value(&a))
                    };
                    let level_of = || {
                        value("w:ilvl")
                            .and_then(|v| v.parse::<u8>().ok())
                            .unwrap_or(0)
                    };
                    match e.name().as_ref() {
                        "w:abstractNum" if !empty => {
                            current_abstract = Some(AbstractNum {
                                id: value("w:abstractNumId").unwrap_or_default(),
                                ..AbstractNum::default()
                            });
                        }
                        "w:num" if !empty => {
                            current_num = value("w:numId").map(|id| (id, NumInstance::default()));
                        }
                        "w:abstractNumId" => {
                            if let (Some((_, num)), Some(id)) = (&mut current_num, value("w:val")) {
                                num.abstract_num_id = id;
                            }
                        }
                        "w:styleLink" => {
                            if let Some(abstract_num) = &mut current_abstract {
                                abstract_num.style_link = value("w:val");
                            }
                        }
                        "w:numStyleLink" => {
                            if let Some(abstract_num) = &mut current_abstract {
                                abstract_num.num_style_link = value("w:val");
                            }
                        }
                        "w:lvlOverride" => override_level = level_of(),
                        "w:startOverride" => {
                            if let (Some((_, num)), Some(start)) = (
                                &mut current_num,
                                value("w:val").and_then(|v| v.parse().ok()),
                            ) {
                                num.start_overrides.push((override_level, start));
                            }
                        }
                        "w:lvl" if !empty => current_level = Some(NumLevel::new(level_of())),
                        name => {
                            if let Some(level) = &mut current_level {
                                read_level_property(level, name, value);
                            }
                        }
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => match e.name().as_ref() {
                    "w:abstractNum" => {
                        if let Some(abstract_num) = current_abstract.take() {
                            map.abstract_nums
                                .insert(abstract_num.id.clone(), abstract_num);
                        }
                    }
                    "w:num" => {
                        if let Some((id, num)) = current_num.take() {
                            map.instances.insert(id, num);
                        }
                    }
                    "w:lvl" => {
                        let levels = match (&mut current_abstract, &mut current_num) {
                            (Some(abstract_num), _) => Some(&mut abstract_num.levels),
                            (None, Some((_, num))) => Some(&mut num.levels),
                            (None, None) => None,
                        };
                        if let (Some(levels), Some(level)) = (levels, current_level.take()) {
                            levels.push(level);
                        }
                    }
                    _ => {}
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        map.resolve_style_links();
        Ok(map)
    }

    /// Give a definition that only names a numbering style (`w:numStyleLink`, 17.9.21) the
    /// levels of the definition that style stands for (`w:styleLink`, 17.9.27).
    fn resolve_style_links(&mut self) {
        let linked: HashMap<String, Vec<NumLevel>> = self
            .abstract_nums
            .values()
            .filter(|a| !a.levels.is_empty())
            .filter_map(|a| Some((a.style_link.clone()?, a.levels.clone())))
            .collect();
        for abstract_num in self.abstract_nums.values_mut() {
            if !abstract_num.levels.is_empty() {
                continue;
            }
            if let Some(levels) = abstract_num
                .num_style_link
                .as_ref()
                .and_then(|style| linked.get(style))
            {
                abstract_num.levels = levels.clone();
            }
        }
    }

    /// The level of the list `num_id` that `paragraph_style` is tied to (17.9.23).
    pub fn level_of_style(&self, num_id: &str, paragraph_style: &str) -> Option<u8> {
        (0..=8).find(|&level| {
            self.level(num_id, level)
                .is_some_and(|l| l.paragraph_style.as_deref() == Some(paragraph_style))
        })
    }

    /// The definition of `level` in an instance: its own, else its abstract definition's.
    fn level(&self, num_id: &str, level: u8) -> Option<&NumLevel> {
        let instance = self.instances.get(num_id)?;
        let abstract_levels = self
            .abstract_nums
            .get(&instance.abstract_num_id)
            .map_or(&[][..], |a| &a.levels);
        [&instance.levels, abstract_levels]
            .into_iter()
            .find_map(|levels| levels.iter().find(|l| l.level == level))
    }

    /// Count a paragraph of the list `num_id` at `level`, and say how it is marked. `None` when
    /// the list or level is not defined, or marks its items with nothing.
    pub fn next_item(&mut self, num_id: &str, level: u8) -> Option<ListItem> {
        let definition = self.level(num_id, level)?.clone();
        let instance = self.instances.get(num_id)?;
        let list = instance.abstract_num_id.clone();

        // An instance that overrides a level's start begins it there at its first item.
        if !self.used.contains(num_id) {
            self.used.insert(num_id.to_string());
            for &(at, start) in &instance.start_overrides {
                self.counters
                    .insert((list.clone(), at), start.saturating_sub(1));
            }
        }

        let number = self
            .counters
            .get(&(list.clone(), level))
            .map_or(definition.start, |last| last.saturating_add(1));
        self.counters.insert((list.clone(), level), number);
        for deeper in level.saturating_add(1)..=8 {
            let over = self
                .level(num_id, deeper)
                .is_none_or(|l| l.restarts_after(level));
            if over {
                self.counters.remove(&(list.clone(), deeper));
            }
        }

        let marker_text = self.marker_text(num_id, &list, &definition);
        if marker_text.as_deref() == Some("") && definition.num_fmt != "bullet" {
            return None;
        }
        Some(ListItem {
            list_type: definition.list_type(),
            number,
            marker_text: marker_text.filter(|text| !text.is_empty()),
        })
    }

    /// The level's text with each `%n` as the number of the n-th level (17.9.11). `None` when a
    /// number's format or a bullet's font has no known text.
    fn marker_text(&self, num_id: &str, list: &str, level: &NumLevel) -> Option<String> {
        if level.num_fmt == "bullet" {
            return level
                .level_text
                .trim()
                .chars()
                .map(|c| symbol_font::resolve_bullet(level.font.as_deref(), c))
                .collect();
        }
        let mut text = String::new();
        let mut chars = level.level_text.chars().peekable();
        while let Some(c) = chars.next() {
            let placeholder = chars
                .peek()
                .filter(|_| c == '%')
                .and_then(|d| d.to_digit(10))
                .filter(|d| (1..=9).contains(d));
            let Some(shown) = placeholder else {
                text.push(c);
                continue;
            };
            chars.next();
            let shown = shown as u8 - 1;
            let Some(of) = self.level(num_id, shown) else {
                continue;
            };
            // A level with no item yet is shown at the number its first will have.
            let number = self
                .counters
                .get(&(list.to_string(), shown))
                .copied()
                .unwrap_or(of.start);
            let format = if level.legal { "decimal" } else { &of.num_fmt };
            text.push_str(&format_number(format, number)?);
        }
        Some(text.trim().to_string())
    }
}

/// Read a property of a level from the element that states it.
fn read_level_property(level: &mut NumLevel, name: &str, value: impl Fn(&str) -> Option<String>) {
    match name {
        "w:start" => level.start = value("w:val").and_then(|v| v.parse().ok()).unwrap_or(1),
        "w:numFmt" => level.num_fmt = value("w:val").unwrap_or_default(),
        "w:lvlText" => level.level_text = value("w:val").unwrap_or_default(),
        "w:isLgl" => {
            level.legal = !matches!(value("w:val").as_deref(), Some("0" | "false" | "off"));
        }
        "w:pStyle" => level.paragraph_style = value("w:val"),
        "w:lvlRestart" => level.restart = value("w:val").and_then(|v| v.parse().ok()),
        "w:rFonts" => {
            level.font = value("w:ascii")
                .or_else(|| value("w:hAnsi"))
                .or_else(|| value("w:eastAsia"));
        }
        _ => {}
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_parse_numbering() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%1."/>
        </w:lvl>
        <w:lvl w:ilvl="1">
            <w:start w:val="1"/>
            <w:numFmt w:val="bullet"/>
            <w:lvlText w:val="•"/>
        </w:lvl>
    </w:abstractNum>
    <w:num w:numId="1">
        <w:abstractNumId w:val="0"/>
    </w:num>
</w:numbering>"#;

        let mut map = NumberingMap::parse(xml).unwrap();

        assert!(map.abstract_nums.contains_key("0"));
        assert!(map.instances.contains_key("1"));

        let abstract_num = map.abstract_nums.get("0").unwrap();
        assert_eq!(abstract_num.levels.len(), 2);
        assert_eq!(abstract_num.levels[0].num_fmt, "decimal");

        // Test list info
        let item = map.next_item("1", 0).unwrap();
        assert_eq!(item.list_type, ListType::Numbered);
        assert_eq!(item.number, 1);

        // Second call increments
        let num = map.next_item("1", 0).unwrap().number;
        assert_eq!(num, 2);
    }

    #[test]
    fn test_list_numbering_reset_on_parent_change() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:abstractNum w:abstractNumId="0">
        <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%1."/>
        </w:lvl>
        <w:lvl w:ilvl="1">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%1.%2"/>
        </w:lvl>
    </w:abstractNum>
    <w:num w:numId="1">
        <w:abstractNumId w:val="0"/>
    </w:num>
</w:numbering>"#;

        let mut map = NumberingMap::parse(xml).unwrap();

        // 1. Level 0: 1
        let num = map.next_item("1", 0).unwrap().number;
        assert_eq!(num, 1);

        // 1.1 Level 1: 1
        let num = map.next_item("1", 1).unwrap().number;
        assert_eq!(num, 1);

        // 1.2 Level 1: 2
        let num = map.next_item("1", 1).unwrap().number;
        assert_eq!(num, 2);

        // 2. Level 0: 2 (moving back to parent should reset child level)
        let num = map.next_item("1", 0).unwrap().number;
        assert_eq!(num, 2);

        // 2.1 Level 1: should be reset to 1 (not 3)
        let num = map.next_item("1", 1).unwrap().number;
        assert_eq!(num, 1, "Child level should reset when parent changes");
    }

    /// The markers of `items` -- (list, level) -- under the numbering definitions `body`.
    fn markers(body: &str, items: &[(&str, u8)]) -> Vec<Option<String>> {
        let xml = format!(
            r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{body}</w:numbering>"#
        );
        let mut map = NumberingMap::parse(&xml).unwrap();
        items
            .iter()
            .map(|(num, level)| map.next_item(num, *level).and_then(|item| item.marker_text))
            .collect()
    }

    fn level(ilvl: u8, format: &str, text: &str) -> String {
        format!(
            r#"<w:lvl w:ilvl="{ilvl}"><w:start w:val="1"/><w:numFmt w:val="{format}"/><w:lvlText w:val="{text}"/></w:lvl>"#
        )
    }

    fn shown(markers: &[Option<String>]) -> Vec<&str> {
        markers
            .iter()
            .map(|m| m.as_deref().unwrap_or("-"))
            .collect()
    }

    const NUM: &str = r#"<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;

    #[test]
    fn a_marker_is_the_level_text_with_its_numbers_in_their_formats() {
        let body = format!(
            r#"<w:abstractNum w:abstractNumId="0">{}{}{}</w:abstractNum>{NUM}"#,
            level(0, "decimal", "제%1조"),
            level(1, "ganada", "%2)"),
            level(2, "lowerRoman", "%1.%2.%3"),
        );
        let items = [("1", 0), ("1", 1), ("1", 1), ("1", 2), ("1", 0), ("1", 1)];
        assert_eq!(
            shown(&markers(&body, &items)),
            ["제1조", "가)", "나)", "1.나.i", "제2조", "가)"]
        );
    }

    #[test]
    fn a_legal_level_shows_every_number_as_a_decimal() {
        let body = format!(
            r#"<w:abstractNum w:abstractNumId="0">{}<w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/><w:isLgl/><w:lvlText w:val="%1.%2"/></w:lvl></w:abstractNum>{NUM}"#,
            level(0, "upperRoman", "Article %1."),
        );
        assert_eq!(
            shown(&markers(&body, &[("1", 0), ("1", 1)])),
            ["Article I.", "1.1"]
        );
    }

    #[test]
    fn instances_of_one_definition_count_on_unless_one_starts_over() {
        let body = format!(
            r#"<w:abstractNum w:abstractNumId="0">{}</w:abstractNum>{NUM}<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>"#,
            level(0, "decimal", "%1."),
        );
        let items = [("1", 0), ("2", 0), ("3", 0), ("3", 0)];
        assert_eq!(shown(&markers(&body, &items)), ["1.", "2.", "1.", "2."]);
    }

    #[test]
    fn an_instance_redefines_a_level_and_a_level_may_never_restart() {
        let body = format!(
            r#"<w:abstractNum w:abstractNumId="0">{}<w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/><w:lvlRestart w:val="0"/><w:lvlText w:val="%2)"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0">{}</w:lvlOverride></w:num>"#,
            level(0, "decimal", "%1."),
            level(0, "upperLetter", "(%1)"),
        );
        let items = [("1", 0), ("1", 1), ("1", 0), ("1", 1)];
        assert_eq!(shown(&markers(&body, &items)), ["(A)", "1)", "(B)", "2)"]);
    }

    #[test]
    fn a_bullet_is_the_character_its_font_shows() {
        let bullet = |text: &str, font: &str| {
            format!(
                r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="{text}"/><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}"/></w:rPr></w:lvl></w:abstractNum>{NUM}"#
            )
        };
        for (text, font, expected) in [
            ("※", "Batang", "※"),
            ("\u{F0B7}", "Symbol", "•"),
            ("\u{F0FE}", "Wingdings", "☑"),
            ("\u{F0FE}", "Some Dingbats", "-"),
        ] {
            assert_eq!(
                shown(&markers(&bullet(text, font), &[("1", 0)])),
                [expected]
            );
        }
    }

    #[test]
    fn a_number_in_an_unknown_format_is_numbered_without_a_marker() {
        let body = format!(
            r#"<w:abstractNum w:abstractNumId="0">{}{}</w:abstractNum>{NUM}"#,
            level(0, "hebrew1", "%1."),
            level(1, "none", ""),
        );
        let xml = format!("<w:numbering>{body}</w:numbering>");
        let mut map = NumberingMap::parse(&xml).unwrap();
        assert_eq!(
            map.next_item("1", 0),
            Some(ListItem {
                list_type: ListType::Numbered,
                number: 1,
                marker_text: None
            })
        );
        assert_eq!(map.next_item("1", 1), None, "a level that shows nothing");
    }
}
