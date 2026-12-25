//! XLSX styles parsing for number formats.

use std::collections::HashMap;

use crate::cell_number::NumberFormat;

/// Styles information parsed from xl/styles.xml.
#[derive(Debug, Default)]
pub struct Styles {
    /// Custom number formats by numFmtId
    num_fmts: HashMap<u32, NumberFormat>,
    /// Cell style formats: style index -> numFmtId
    cell_xfs: Vec<u32>,
}

impl Styles {
    /// Parse styles from xl/styles.xml content.
    pub fn parse(xml: &str) -> Self {
        let mut styles = Self::default();
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);

        let mut buf = Vec::new();
        let mut in_num_fmts = false;
        let mut in_cell_xfs = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "numFmts" => in_num_fmts = true,
                        "cellXfs" => in_cell_xfs = true,
                        "xf" if in_cell_xfs => {
                            // Extract numFmtId from xf element
                            let mut num_fmt_id: u32 = 0;
                            for attr in e.attributes().flatten() {
                                if attr.key.as_ref() == "numFmtId" {
                                    if let Ok(id) = attr.value.parse() {
                                        num_fmt_id = id;
                                    }
                                }
                            }
                            styles.cell_xfs.push(num_fmt_id);
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Empty(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "numFmt" if in_num_fmts => {
                            let mut num_fmt_id: Option<u32> = None;
                            let mut format_code = String::new();
                            for attr in e.attributes().flatten() {
                                match attr.key.as_ref() {
                                    "numFmtId" => {
                                        num_fmt_id = attr.value.parse().ok();
                                    }
                                    "formatCode" => {
                                        format_code = crate::decode::attr_value(&attr);
                                    }
                                    _ => {}
                                }
                            }
                            if let Some(id) = num_fmt_id {
                                styles
                                    .num_fmts
                                    .insert(id, NumberFormat::of_code(&format_code));
                            }
                        }
                        "xf" if in_cell_xfs => {
                            // Empty xf element (self-closing)
                            let mut num_fmt_id: u32 = 0;
                            for attr in e.attributes().flatten() {
                                if attr.key.as_ref() == "numFmtId" {
                                    if let Ok(id) = attr.value.parse() {
                                        num_fmt_id = id;
                                    }
                                }
                            }
                            styles.cell_xfs.push(num_fmt_id);
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => match e.name().local_name().as_ref() {
                    "numFmts" => in_num_fmts = false,
                    "cellXfs" => in_cell_xfs = false,
                    _ => {}
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buf.clear();
        }

        styles
    }

    /// The number format of the cells of a style index.
    pub fn number_format(&self, style_index: usize) -> &NumberFormat {
        let Some(&id) = self.cell_xfs.get(style_index) else {
            return NumberFormat::general();
        };
        match self.num_fmts.get(&id) {
            Some(format) => format,
            None => NumberFormat::of_builtin(id),
        }
    }
}
