//! Styles parser and appender for `xl/styles.xml`.
//!
//! The styles file contains four collections that cellXfs entries reference:
//!   - `<fonts>` (fontId)
//!   - `<fills>` (fillId)
//!   - `<borders>` (borderId)
//!   - `<numFmts>` (numFmtId, optional)
//!
//! Each cell has a `s` attribute (style index) pointing into `<cellXfs>`.
//! A cellXfs `<xf>` combines fontId + fillId + borderId + numFmtId.
//!
//! For patching, WolfXL appends new component entries and a new `<xf>`,
//! then sets the cell's `s` attribute to the new xf index.

use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader as XmlReader;
use wolfxl_edit::edit_xf;

use crate::ooxml_util::attr_value;

// ---------------------------------------------------------------------------
// Data types
// ---------------------------------------------------------------------------

/// A parsed `<xf>` entry from `<cellXfs>`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XfEntry {
    pub num_fmt_id: u32,
    pub font_id: u32,
    pub fill_id: u32,
    pub border_id: u32,
}

/// Font specification for creating a new `<font>` element.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct FontSpec {
    pub bold: bool,
    pub italic: bool,
    /// `ST_UnderlineValues`, such as `single` or `double`.
    pub underline: Option<String>,
    pub strikethrough: bool,
    pub name: Option<String>,
    pub size: Option<String>, // points as written to <sz val>, e.g. "11" or "10.5"
    pub color_rgb: Option<String>, // "FFRRGGBB"
}

/// Fill specification for creating a new `<fill>` element.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct FillSpec {
    pub pattern_type: String,         // "solid", "none", etc.
    pub fg_color_rgb: Option<String>, // "FFRRGGBB"
}

/// Border side.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct BorderSideSpec {
    pub style: Option<String>,     // "thin", "medium", "thick", etc.
    pub color_rgb: Option<String>, // "FFRRGGBB"
}

/// Border specification for creating a new `<border>` element.
///
/// `diagonal` carries the single `<diagonal>` child shared by both
/// directions; `diagonal_up` and `diagonal_down` are the boolean
/// `diagonalUp` / `diagonalDown` attrs on the parent `<border>`,
/// gating which direction(s) Excel renders.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct BorderSpec {
    pub left: BorderSideSpec,
    pub right: BorderSideSpec,
    pub top: BorderSideSpec,
    pub bottom: BorderSideSpec,
    pub diagonal: BorderSideSpec,
    pub diagonal_up: bool,
    pub diagonal_down: bool,
}

/// Alignment specification.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct AlignmentSpec {
    pub horizontal: Option<String>,
    pub vertical: Option<String>,
    pub wrap_text: bool,
    pub indent: u32,
    pub text_rotation: u32,
}

/// Cell protection specification.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct ProtectionSpec {
    pub locked: bool,
    pub hidden: bool,
}

/// A named cell style to add to the stylesheet.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct NamedStyleSpec {
    pub name: String,
    pub builtin_id: Option<u32>,
    pub hidden: bool,
    pub format: FormatSpec,
}

/// A cell format edit. `None` leaves that part of the cell's style alone.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct FormatSpec {
    /// Start from `named_style`, or from the default cell format without one,
    /// instead of the cell's own format.
    pub replace: bool,
    /// Named style the cell refers to. Only read when `replace` is set.
    pub named_style: Option<String>,
    pub font: Option<FontSpec>,
    pub fill: Option<FillSpec>,
    pub border: Option<BorderSpec>,
    pub alignment: Option<AlignmentSpec>,
    pub protection: Option<ProtectionSpec>,
    pub number_format: Option<String>,
}

// ---------------------------------------------------------------------------
// Parsing
// ---------------------------------------------------------------------------

/// Parse `<cellXfs>` entries from styles.xml.
pub fn parse_cellxfs(xml: &str) -> Vec<XfEntry> {
    let mut reader = XmlReader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut buf: Vec<u8> = Vec::new();
    let mut in_cellxfs = false;
    let mut entries: Vec<XfEntry> = Vec::new();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                let tag = e.local_name();
                if tag.as_ref() == "cellXfs" {
                    in_cellxfs = true;
                } else if tag.as_ref() == "xf" && in_cellxfs {
                    entries.push(parse_xf_entry(e));
                }
            }
            Ok(Event::End(ref e)) => {
                if e.local_name().as_ref() == "cellXfs" {
                    in_cellxfs = false;
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    entries
}

fn parse_xf_entry(e: &BytesStart<'_>) -> XfEntry {
    let num_fmt_id = attr_value(e, b"numFmtId")
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    let font_id = attr_value(e, b"fontId")
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    let fill_id = attr_value(e, b"fillId")
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    let border_id = attr_value(e, b"borderId")
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);

    XfEntry {
        num_fmt_id,
        font_id,
        fill_id,
        border_id,
    }
}

// ---------------------------------------------------------------------------
// XML generation helpers
// ---------------------------------------------------------------------------

/// Count existing elements in a section (e.g. `<fonts count="N">`).
/// Returns (section_count, byte_offset_of_closing_tag).
pub fn count_section_elements(xml: &str, section_tag: &str) -> (u32, u64) {
    let mut reader = XmlReader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut buf: Vec<u8> = Vec::new();
    let mut in_section = false;
    let mut count: u32 = 0;
    let section_bytes = section_tag.as_bytes();

    // The child tag is the singular form: "fonts" -> "font", "fills" -> "fill", etc.
    // For cellXfs -> xf
    let child_tag: Vec<u8> = if section_tag == "cellXfs" {
        b"xf".to_vec()
    } else if section_tag.ends_with('s') {
        section_tag[..section_tag.len() - 1].as_bytes().to_vec()
    } else {
        section_tag.as_bytes().to_vec()
    };

    let mut end_offset: u64 = 0;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) => {
                if e.local_name().as_ref().as_bytes() == section_bytes {
                    in_section = true;
                    // Try to read count from attribute first
                    if let Some(c) = attr_value(e, b"count") {
                        if let Ok(n) = c.parse::<u32>() {
                            count = n;
                        }
                    }
                } else if in_section && e.local_name().as_ref().as_bytes() == child_tag.as_slice() {
                    // Count child elements if count attr wasn't present
                }
            }
            Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref().as_bytes() == section_bytes {
                    // Self-closing section, empty
                    if let Some(c) = attr_value(e, b"count") {
                        if let Ok(n) = c.parse::<u32>() {
                            count = n;
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                if e.local_name().as_ref().as_bytes() == section_bytes {
                    in_section = false;
                    end_offset = reader.buffer_position();
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    (count, end_offset)
}

/// Generate `<font>` XML element from a FontSpec.
pub fn font_to_xml(spec: &FontSpec) -> String {
    let mut parts: Vec<String> = Vec::new();
    if spec.bold {
        parts.push("<b/>".to_string());
    }
    if spec.italic {
        parts.push("<i/>".to_string());
    }
    match spec.underline.as_deref() {
        None => {}
        Some("single") => parts.push("<u/>".to_string()),
        Some(kind) => parts.push(format!("<u val=\"{}\"/>", xml_escape(kind))),
    }
    if spec.strikethrough {
        parts.push("<strike/>".to_string());
    }
    if let Some(sz) = &spec.size {
        parts.push(format!("<sz val=\"{sz}\"/>"));
    }
    if let Some(ref rgb) = spec.color_rgb {
        parts.push(format!("<color rgb=\"{rgb}\"/>"));
    }
    if let Some(ref name) = spec.name {
        parts.push(format!("<name val=\"{}\"/>", xml_escape(name)));
    }
    format!("<font>{}</font>", parts.join(""))
}

/// Generate `<fill>` XML element from a FillSpec.
pub fn fill_to_xml(spec: &FillSpec) -> String {
    let mut inner = format!("<patternFill patternType=\"{}\"", spec.pattern_type);
    if let Some(ref rgb) = spec.fg_color_rgb {
        inner.push_str(&format!("><fgColor rgb=\"{rgb}\"/></patternFill>"));
    } else {
        inner.push_str("/>");
    }
    format!("<fill>{inner}</fill>")
}

/// Generate `<border>` XML element from a BorderSpec.
pub fn border_to_xml(spec: &BorderSpec) -> String {
    fn side_xml(tag: &str, side: &BorderSideSpec) -> String {
        match (&side.style, &side.color_rgb) {
            (Some(style), Some(rgb)) => {
                format!("<{tag} style=\"{style}\"><color rgb=\"{rgb}\"/></{tag}>")
            }
            (Some(style), None) => format!("<{tag} style=\"{style}\"/>"),
            _ => format!("<{tag}/>"),
        }
    }

    let left = side_xml("left", &spec.left);
    let right = side_xml("right", &spec.right);
    let top = side_xml("top", &spec.top);
    let bottom = side_xml("bottom", &spec.bottom);
    let diagonal = side_xml("diagonal", &spec.diagonal);

    let mut border_attrs = String::new();
    if spec.diagonal_up {
        border_attrs.push_str(" diagonalUp=\"1\"");
    }
    if spec.diagonal_down {
        border_attrs.push_str(" diagonalDown=\"1\"");
    }

    format!("<border{border_attrs}>{left}{right}{top}{bottom}{diagonal}</border>")
}

/// Generate the `<alignment>` child of an `<xf>`, or nothing for the default.
fn alignment_to_xml(align: &AlignmentSpec) -> String {
    let mut attrs = String::new();
    if let Some(ref h) = align.horizontal {
        attrs.push_str(&format!(" horizontal=\"{h}\""));
    }
    if let Some(ref v) = align.vertical {
        attrs.push_str(&format!(" vertical=\"{v}\""));
    }
    if align.wrap_text {
        attrs.push_str(" wrapText=\"1\"");
    }
    if align.indent > 0 {
        attrs.push_str(&format!(" indent=\"{}\"", align.indent));
    }
    if align.text_rotation > 0 {
        attrs.push_str(&format!(" textRotation=\"{}\"", align.text_rotation));
    }
    if attrs.is_empty() {
        attrs
    } else {
        format!("<alignment{attrs}/>")
    }
}

/// Generate the `<protection>` child of an `<xf>`.
fn protection_to_xml(protection: &ProtectionSpec) -> String {
    format!(
        "<protection locked=\"{}\" hidden=\"{}\"/>",
        u8::from(protection.locked),
        u8::from(protection.hidden)
    )
}

// ---------------------------------------------------------------------------
// Style injection into styles.xml
// ---------------------------------------------------------------------------

/// Position and namespace prefix (with its colon, or empty) of the first start
/// tag whose local name is `name`.
fn find_start_tag<'a>(xml: &'a str, name: &str) -> Option<(usize, &'a str)> {
    xml.match_indices(name).find_map(|(pos, _)| {
        if !matches!(
            xml.as_bytes().get(pos + name.len()),
            Some(b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/')
        ) {
            return None;
        }
        let open = xml[..pos].rfind('<')?;
        let prefix = &xml[open + 1..pos];
        let is_prefix = prefix.is_empty()
            || prefix.strip_suffix(':').is_some_and(|p| {
                !p.is_empty()
                    && p.bytes().all(|b| {
                        b.is_ascii_alphanumeric() || matches!(b, b'-' | b'_' | b'.') || b >= 0x80
                    })
            });
        is_prefix.then_some((open, prefix))
    })
}

/// `element`, one of the unprefixed elements generated here, with `prefix` on
/// every tag. Generated attribute values escape `<`, so each one starts a tag.
fn qualify_tags(element: &str, prefix: &str) -> String {
    if prefix.is_empty() {
        return element.to_string();
    }
    let mut out = String::with_capacity(element.len() + 4 * prefix.len());
    for (i, piece) in element.split('<').enumerate() {
        if i == 0 {
            out.push_str(piece);
        } else if let Some(rest) = piece.strip_prefix('/') {
            out.push_str("</");
            out.push_str(prefix);
            out.push_str(rest);
        } else {
            out.push('<');
            out.push_str(prefix);
            out.push_str(piece);
        }
    }
    out
}

/// Number of formats in `<cellXfs>`.
pub fn cell_xf_count(xml: &str) -> u32 {
    let Some((open_pos, prefix)) = find_start_tag(xml, "cellXfs") else {
        return 0;
    };
    let Some(open_len) = xml[open_pos..].find('>') else {
        return 0;
    };
    let open_end = open_pos + open_len;
    if xml[..open_end].ends_with('/') {
        return 0;
    }
    let body = &xml[open_end + 1..];
    body.find(&format!("</{prefix}cellXfs>"))
        .map_or(0, |end| count_section_children(&body[..end]))
}

/// Insert a new element just before the closing tag of a section.
///
/// E.g. insert `<font>...</font>` before `</fonts>` and bump the `count`.
/// A self-closing section such as `<numFmts count="0"/>` (as openpyxl writes
/// it) is expanded to an open/close pair around the new element. The element
/// takes the section's namespace prefix unless it already has it.
pub fn inject_into_section(xml: &str, section_tag: &str, new_element: &str) -> (String, u32) {
    let prefix = find_start_tag(xml, section_tag).map_or("", |(_, prefix)| prefix);
    if new_element.starts_with(&format!("<{prefix}")) {
        append_to_section(xml, section_tag, new_element)
    } else {
        append_to_section(xml, section_tag, &qualify_tags(new_element, prefix))
    }
}

/// [`inject_into_section`] for an element whose tags are already qualified,
/// such as one copied from the stylesheet, which may use another prefix.
fn append_to_section(xml: &str, section_tag: &str, new_element: &str) -> (String, u32) {
    // Find the opening tag to update count attribute
    let Some((open_pos, prefix)) = find_start_tag(xml, section_tag) else {
        return (xml.to_string(), 0);
    };
    let close_tag = format!("</{prefix}{section_tag}>");
    let Some(open_len) = xml[open_pos..].find('>') else {
        return (xml.to_string(), 0);
    };
    let open_end = open_pos + open_len;
    let open_tag_str = &xml[open_pos..=open_end];
    let self_closing = open_tag_str.ends_with("/>");

    // Find the closing tag position
    let close_pos = if self_closing {
        open_end + 1
    } else {
        let Some(close_offset) = xml[open_end..].find(&close_tag) else {
            // Section doesn't close — shouldn't happen for well-formed styles.xml
            return (xml.to_string(), 0);
        };
        open_end + close_offset
    };

    let actual_count = if self_closing {
        0
    } else {
        count_section_children(&xml[open_end + 1..close_pos])
    };
    // Some producers leave a stale `count` attribute (e.g. cellXfs count="73"
    // while 74 <xf> children exist). Appending after the real children must use
    // the actual child count as the new 0-based index, not the attribute.
    let new_count = actual_count + 1;
    let new_index = actual_count;

    // Build new opening tag with updated count
    let updated_open = update_count_attr(open_tag_str, new_count);

    // Reconstruct XML
    let mut result = String::with_capacity(xml.len() + new_element.len() + 32);
    result.push_str(&xml[..open_pos]);
    if self_closing {
        result.push_str(
            updated_open
                .strip_suffix("/>")
                .unwrap_or(&updated_open)
                .trim_end(),
        );
        result.push('>');
        result.push_str(new_element);
        result.push_str(&close_tag);
    } else {
        result.push_str(&updated_open);
        result.push_str(&xml[open_end + 1..close_pos]);
        result.push_str(new_element);
    }
    result.push_str(&xml[close_pos..]);

    (result, new_index)
}

fn count_section_children(fragment: &str) -> u32 {
    // Count top-level child elements in a styles.xml section body. Nested
    // children (e.g. <alignment/> inside <xf>) are not counted.
    let bytes = fragment.as_bytes();
    let mut count = 0u32;
    let mut depth = 0usize;
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] != b'<' {
            i += 1;
            continue;
        }
        let rest = &fragment[i..];
        if let Some(after) = rest.strip_prefix("<!--") {
            let Some(off) = after.find("-->") else { break };
            i += 4 + off + 3;
            continue;
        }
        if let Some(after) = rest.strip_prefix("<![CDATA[") {
            let Some(off) = after.find("]]>") else { break };
            i += 9 + off + 3;
            continue;
        }
        if rest.starts_with("<?") || rest.starts_with("<!") {
            let Some(off) = rest.find('>') else { break };
            i += off + 1;
            continue;
        }
        let mut j = i + 1;
        let mut quote = 0u8;
        while j < bytes.len() {
            let b = bytes[j];
            if quote != 0 {
                if b == quote {
                    quote = 0;
                }
            } else if b == b'"' || b == b'\'' {
                quote = b;
            } else if b == b'>' {
                break;
            }
            j += 1;
        }
        if j >= bytes.len() {
            break;
        }
        let tag = &fragment[i + 1..j];
        if tag.starts_with('/') {
            depth = depth.saturating_sub(1);
        } else {
            let self_closing = tag.trim_end().ends_with('/');
            if depth == 0 {
                count += 1;
            }
            if !self_closing {
                depth += 1;
            }
        }
        i = j + 1;
    }
    count
}

fn update_count_attr(tag: &str, new_count: u32) -> String {
    let needle = "count=\"";
    if let Some(start) = tag.find(needle) {
        let val_start = start + needle.len();
        if let Some(end_offset) = tag[val_start..].find('"') {
            let end = val_start + end_offset;
            let mut result = String::with_capacity(tag.len() + 8);
            result.push_str(&tag[..val_start]);
            result.push_str(&new_count.to_string());
            result.push_str(&tag[end..]);
            return result;
        }
    }
    tag.to_string()
}

/// Find an existing numFmt ID for a custom format code, or return a new ID.
/// Built-in IDs 0-163 are reserved; custom start at 164.
pub fn find_or_create_num_fmt(xml: &str, format_code: &str) -> (String, u32) {
    // Check if format_code matches a built-in
    let builtin_id = builtin_num_fmt_id(format_code);
    if let Some(id) = builtin_id {
        return (xml.to_string(), id);
    }

    // Search existing custom numFmts
    let mut reader = XmlReader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut buf: Vec<u8> = Vec::new();
    let mut max_id: u32 = 163; // custom IDs start at 164

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.local_name().as_ref() == "numFmt" {
                    let id = attr_value(e, b"numFmtId")
                        .and_then(|s| s.parse::<u32>().ok())
                        .unwrap_or(0);
                    let code = attr_value(e, b"formatCode").unwrap_or_default();
                    if code == format_code {
                        return (xml.to_string(), id);
                    }
                    if id > max_id {
                        max_id = id;
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    // Need to create a new numFmt entry
    let new_id = max_id + 1;
    let new_element = format!(
        "<numFmt numFmtId=\"{new_id}\" formatCode=\"{}\"/>",
        xml_escape(format_code)
    );

    // Try to inject into existing <numFmts> section
    if find_start_tag(xml, "numFmts").is_some() {
        let (updated, _) = inject_into_section(xml, "numFmts", &new_element);
        (updated, new_id)
    } else {
        // No numFmts section — insert one before <fonts>
        if let Some((pos, prefix)) = find_start_tag(xml, "fonts") {
            let section = qualify_tags(
                &format!("<numFmts count=\"1\">{new_element}</numFmts>"),
                prefix,
            );
            let mut result = String::with_capacity(xml.len() + section.len());
            result.push_str(&xml[..pos]);
            result.push_str(&section);
            result.push_str(&xml[pos..]);
            (result, new_id)
        } else {
            (xml.to_string(), new_id)
        }
    }
}

fn builtin_num_fmt_id(code: &str) -> Option<u32> {
    match code {
        "General" => Some(0),
        "0" => Some(1),
        "0.00" => Some(2),
        "#,##0" => Some(3),
        "#,##0.00" => Some(4),
        "\"$\"#,##0_);(\"$\"#,##0)" => Some(5),
        "\"$\"#,##0_);[Red](\"$\"#,##0)" => Some(6),
        "\"$\"#,##0.00_);(\"$\"#,##0.00)" => Some(7),
        "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)" => Some(8),
        "0%" => Some(9),
        "0.00%" => Some(10),
        "0.00E+00" => Some(11),
        "# ?/?" => Some(12),
        "# ??/??" => Some(13),
        "mm-dd-yy" => Some(14),
        "d-mmm-yy" => Some(15),
        "d-mmm" => Some(16),
        "mmm-yy" => Some(17),
        "h:mm AM/PM" => Some(18),
        "h:mm:ss AM/PM" => Some(19),
        "h:mm" => Some(20),
        "h:mm:ss" => Some(21),
        "m/d/yy h:mm" => Some(22),
        "#,##0_);(#,##0)" => Some(37),
        "#,##0_);[Red](#,##0)" => Some(38),
        "#,##0.00_);(#,##0.00)" => Some(39),
        "#,##0.00_);[Red](#,##0.00)" => Some(40),
        r#"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"# => Some(41),
        r#"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)"# => Some(42),
        r#"_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)"# => Some(43),
        r#"_("$"* #,##0.00_)_("$"* \(#,##0.00\)_("$"* "-"??_)_(@_)"# => Some(44),
        "mm:ss" => Some(45),
        "[h]:mm:ss" => Some(46),
        "mmss.0" => Some(47),
        "##0.0E+0" => Some(48),
        "@" => Some(49),
        _ => None,
    }
}

fn xml_escape(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

const DEFAULT_XF: &str = r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>"#;

/// The `<xf>` at `index` in `section` (`cellXfs` or `cellStyleXfs`), as
/// written in the part.
fn section_xf<'a>(xml: &'a str, section: &str, index: u32) -> Result<Option<&'a str>, String> {
    let xml = xml.strip_prefix('\u{FEFF}').unwrap_or(xml);
    let mut reader = XmlReader::from_str(xml);
    let mut in_section = false;
    let mut next = 0;
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) if e.local_name().as_ref() == section => in_section = true,
            Event::End(e) if e.local_name().as_ref() == section => return Ok(None),
            Event::Start(e) if in_section => {
                reader.read_to_end(e.name()).map_err(|e| e.to_string())?;
                if next == index {
                    return Ok(Some(&xml[start..reader.buffer_position() as usize]));
                }
                next += 1;
            }
            Event::Empty(_) if in_section => {
                if next == index {
                    return Ok(Some(&xml[start..reader.buffer_position() as usize]));
                }
                next += 1;
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// Index in `<cellStyleXfs>` of the named style `name`.
fn named_style_xf_id(xml: &str, name: &str) -> Result<Option<u32>, String> {
    let mut reader = XmlReader::from_str(xml);
    loop {
        match reader.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e)
                if e.local_name().as_ref() == "cellStyle"
                    && attr_value(&e, b"name").as_deref() == Some(name) =>
            {
                return Ok(attr_value(&e, b"xfId").and_then(|id| id.parse().ok()));
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// The cell format that shows the named style `name` and refers to it, or
/// `None` when the stylesheet does not have the style.
///
/// The style's `apply*` flags are left out. On a style they say which parts it
/// carries; on a cell they say which parts differ from its style.
fn named_style_cell_xf(xml: &str, name: &str) -> Result<Option<String>, String> {
    let Some(xf_id) = named_style_xf_id(xml, name)? else {
        return Ok(None);
    };
    let Some(style_xf) = section_xf(xml, "cellStyleXfs", xf_id)? else {
        return Ok(None);
    };
    let mut reader = XmlReader::from_str(style_xf);
    let (Event::Start(tag) | Event::Empty(tag)) = reader.read_event().map_err(|e| e.to_string())?
    else {
        return Ok(None);
    };
    let children_start = reader.buffer_position() as usize;
    let children = style_xf
        .rfind("</")
        .and_then(|end| style_xf.get(children_start..end))
        .unwrap_or("");
    let tag_name = tag.name();
    let tag_name = tag_name.as_ref();

    let mut xf = format!("<{tag_name}");
    for id in ["numFmtId", "fontId", "fillId", "borderId"] {
        let value = attr_value(&tag, id.as_bytes())
            .and_then(|v| v.parse::<u32>().ok())
            .unwrap_or(0);
        xf.push_str(&format!(" {id}=\"{value}\""));
    }
    xf.push_str(&format!(" xfId=\"{xf_id}\""));
    for (child, flag) in [
        ("alignment", "applyAlignment"),
        ("protection", "applyProtection"),
    ] {
        if find_start_tag(children, child).is_some() {
            xf.push_str(&format!(" {flag}=\"1\""));
        }
    }
    if children.is_empty() {
        xf.push_str("/>");
    } else {
        xf.push_str(&format!(">{children}</{tag_name}>"));
    }
    Ok(Some(xf))
}

/// Add a named style to styles.xml, unless it already has one by that name.
pub fn add_named_style(xml: &str, style: &NamedStyleSpec) -> Result<String, String> {
    if named_style_xf_id(xml, &style.name)?.is_some() {
        return Ok(xml.to_string());
    }
    let Some((cell_xfs, prefix)) = find_start_tag(xml, "cellXfs") else {
        return Err("styles part has no cellXfs collection".to_string());
    };
    let prefix = prefix.to_string();
    let mut xml = xml.to_string();
    if find_start_tag(&xml, "cellStyleXfs").is_none() {
        let section = format!("<cellStyleXfs count=\"1\">{DEFAULT_XF}</cellStyleXfs>");
        xml.insert_str(cell_xfs, &qualify_tags(&section, &prefix));
    }
    if find_start_tag(&xml, "cellStyles").is_none() {
        let section = r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#;
        let end = section_end(&xml, "cellXfs").ok_or("cellXfs collection is not closed")?;
        xml.insert_str(end, &qualify_tags(section, &prefix));
    }

    let default_xf = qualify_tags(DEFAULT_XF, &prefix);
    let (xml, xf) = add_format_parts(xml, &style.format, &default_xf, &prefix)?;
    let (xml, xf_id) = append_to_section(&xml, "cellStyleXfs", &xf);
    let mut entry = format!(
        "<cellStyle name=\"{}\" xfId=\"{xf_id}\"",
        xml_escape(&style.name)
    );
    if let Some(id) = style.builtin_id {
        entry.push_str(&format!(" builtinId=\"{id}\""));
    }
    if style.hidden {
        entry.push_str(" hidden=\"1\"");
    }
    entry.push_str("/>");
    Ok(inject_into_section(&xml, "cellStyles", &entry).0)
}

/// Offset just past the end of `section`.
fn section_end(xml: &str, section: &str) -> Option<usize> {
    let (open, prefix) = find_start_tag(xml, section)?;
    let open_end = open + xml[open..].find('>')? + 1;
    if xml[..open_end].ends_with("/>") {
        return Some(open_end);
    }
    let close = format!("</{prefix}{section}>");
    Some(open_end + xml[open_end..].find(&close)? + close.len())
}

/// Add a cell format to styles.xml: the format at index `base` with the parts
/// named by `spec` replaced. Returns the updated XML and the new xf index.
///
/// Parts `spec` leaves out keep pointing at the font, fill, border and number
/// format entries `base` uses, so they are never re-serialized. With
/// `spec.replace` they come from `spec.named_style`, or get the default
/// without one. A part set to its empty value is cleared.
pub fn apply_format_spec(xml: &str, spec: &FormatSpec, base: u32) -> Result<(String, u32), String> {
    let prefix = find_start_tag(xml, "cellXfs").map_or("", |(_, prefix)| prefix);
    let base_xf = match &spec.named_style {
        Some(name) if spec.replace => named_style_cell_xf(xml, name)?,
        _ if spec.replace => None,
        _ => section_xf(xml, "cellXfs", base)?.map(str::to_string),
    }
    .unwrap_or_else(|| qualify_tags(DEFAULT_XF, prefix));
    let (updated, xf) = add_format_parts(xml.to_string(), spec, &base_xf, prefix)?;
    Ok(append_to_section(&updated, "cellXfs", &xf))
}

/// Add the parts named by `spec` to their collections. Returns the updated XML
/// and a copy of `base_xf` that refers to them.
fn add_format_parts(
    mut xml: String,
    spec: &FormatSpec,
    base_xf: &str,
    prefix: &str,
) -> Result<(String, String), String> {
    let mut attrs: Vec<(&str, String)> = Vec::new();

    if let Some(ref code) = spec.number_format {
        let (updated, id) = find_or_create_num_fmt(&xml, code);
        xml = updated;
        attrs.push(("numFmtId", id.to_string()));
        attrs.push(("applyNumberFormat", "1".to_string()));
    }
    if let Some(ref font) = spec.font {
        // Font 0 is the workbook's default font.
        let id = if *font == FontSpec::default() {
            0
        } else {
            let (updated, id) = inject_into_section(&xml, "fonts", &font_to_xml(font));
            xml = updated;
            id
        };
        attrs.push(("fontId", id.to_string()));
        attrs.push(("applyFont", "1".to_string()));
    }
    if let Some(ref fill) = spec.fill {
        // Fill 0 is always "no fill".
        let id = if *fill == FillSpec::default() {
            0
        } else {
            let (updated, id) = inject_into_section(&xml, "fills", &fill_to_xml(fill));
            xml = updated;
            id
        };
        attrs.push(("fillId", id.to_string()));
        attrs.push(("applyFill", "1".to_string()));
    }
    if let Some(ref border) = spec.border {
        let (updated, id) = inject_into_section(&xml, "borders", &border_to_xml(border));
        xml = updated;
        attrs.push(("borderId", id.to_string()));
        attrs.push(("applyBorder", "1".to_string()));
    }
    let alignment = spec
        .alignment
        .as_ref()
        .map(|alignment| qualify_tags(&alignment_to_xml(alignment), prefix));
    if alignment.is_some() {
        attrs.push(("applyAlignment", "1".to_string()));
    }
    let protection = spec
        .protection
        .as_ref()
        .map(|protection| qualify_tags(&protection_to_xml(protection), prefix));
    if protection.is_some() {
        attrs.push(("applyProtection", "1".to_string()));
    }

    let attrs: Vec<(&str, &str)> = attrs.iter().map(|(k, v)| (*k, v.as_str())).collect();
    let xf = edit_xf(base_xf, &attrs, alignment.as_deref(), protection.as_deref())
        .map_err(|e| e.to_string())?;
    Ok((xml, xf))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn custom_num_fmt_reuses_entity_encoded_format() {
        let xml = r#"<styleSheet><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;A&amp;&#x42;&quot;0"/></numFmts></styleSheet>"#;
        let (out, id) = find_or_create_num_fmt(xml, "\"A&B\"0");
        assert_eq!(id, 164);
        assert_eq!(out, xml);
    }

    const MINIMAL_STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
</styleSheet>"#;

    #[test]
    fn test_parse_cellxfs() {
        let entries = parse_cellxfs(MINIMAL_STYLES);
        assert_eq!(entries.len(), 1);
        assert_eq!(entries[0].font_id, 0);
        assert_eq!(entries[0].fill_id, 0);
    }

    #[test]
    fn test_inject_font() {
        let spec = FontSpec {
            bold: true,
            size: Some("14".to_string()),
            name: Some("Arial".to_string()),
            ..Default::default()
        };
        let (updated, idx) = inject_into_section(MINIMAL_STYLES, "fonts", &font_to_xml(&spec));
        assert_eq!(idx, 1); // second font
        assert!(updated.contains("count=\"2\""));
        assert!(updated.contains("<b/>"));
        assert!(updated.contains("<sz val=\"14\"/>"));
        assert!(updated.contains("<name val=\"Arial\"/>"));
    }

    #[test]
    fn test_inject_fill() {
        let spec = FillSpec {
            pattern_type: "solid".to_string(),
            fg_color_rgb: Some("FFFF0000".to_string()),
        };
        let (updated, idx) = inject_into_section(MINIMAL_STYLES, "fills", &fill_to_xml(&spec));
        assert_eq!(idx, 2); // third fill (after none + gray125)
        assert!(updated.contains("count=\"3\""));
        assert!(updated.contains("FFFF0000"));
    }

    #[test]
    fn test_apply_format_spec_full() {
        let spec = FormatSpec {
            font: Some(FontSpec {
                bold: true,
                ..Default::default()
            }),
            fill: Some(FillSpec {
                pattern_type: "solid".to_string(),
                fg_color_rgb: Some("FF00FF00".to_string()),
            }),
            ..Default::default()
        };
        let (updated, xf_idx) = apply_format_spec(MINIMAL_STYLES, &spec, 0).unwrap();
        assert_eq!(xf_idx, 1); // second xf entry
                               // Verify all sections got updated
        assert!(updated.contains("fontId=\"1\""));
        assert!(updated.contains("fillId=\"2\""));
    }

    #[test]
    fn test_builtin_num_fmt() {
        let (unchanged, id) = find_or_create_num_fmt(MINIMAL_STYLES, "General");
        assert_eq!(id, 0);
        assert_eq!(unchanged, MINIMAL_STYLES);
    }

    #[test]
    fn test_custom_num_fmt() {
        let (updated, id) = find_or_create_num_fmt(MINIMAL_STYLES, "$#,##0.00");
        assert!(id >= 164);
        assert!(updated.contains("$#,##0.00"));
        assert!(updated.contains("<numFmts count=\"1\">"));
    }

    #[test]
    fn custom_num_fmts_fill_self_closing_section_and_get_distinct_ids() {
        // openpyxl writes an empty collection as `<numFmts count="0" />`.
        let xml =
            r#"<styleSheet><numFmts count="0" /><fonts count="1"><font/></fonts></styleSheet>"#;
        let (once, date_id) = find_or_create_num_fmt(xml, "yyyy-mm-dd");
        assert_eq!(date_id, 164);
        assert!(once.contains(
            r#"<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts><fonts"#
        ));
        let (twice, datetime_id) = find_or_create_num_fmt(&once, "yyyy-mm-dd h:mm:ss");
        assert_eq!(datetime_id, 165);
        assert!(twice.contains(r#"<numFmts count="2">"#));
        assert_eq!(find_or_create_num_fmt(&twice, "yyyy-mm-dd").1, 164);
    }

    #[test]
    fn test_xf_with_alignment() {
        let align = AlignmentSpec {
            horizontal: Some("center".to_string()),
            wrap_text: true,
            ..Default::default()
        };
        let spec = FormatSpec {
            alignment: Some(align),
            ..Default::default()
        };
        let (xf, _) = apply_format_spec(MINIMAL_STYLES, &spec, 0).unwrap();
        assert!(xf.contains("applyAlignment=\"1\""));
        assert!(xf.contains("horizontal=\"center\""));
        assert!(xf.contains("wrapText=\"1\""));
    }

    #[test]
    fn test_xf_with_protection() {
        let prot = ProtectionSpec {
            locked: false,
            hidden: true,
        };
        let spec = FormatSpec {
            protection: Some(prot),
            ..Default::default()
        };
        let (xf, _) = apply_format_spec(MINIMAL_STYLES, &spec, 0).unwrap();
        assert!(xf.contains("applyProtection=\"1\""));
        assert!(xf.contains("<protection locked=\"0\" hidden=\"1\"/>"));
    }

    #[test]
    fn test_apply_format_spec_uses_actual_cellxfs_children_when_count_is_stale() {
        let styles = r#"<styleSheet>
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs>
</styleSheet>"#;
        let spec = FormatSpec {
            number_format: Some("yyyy-mm-dd".to_string()),
            ..Default::default()
        };
        let (updated, xf_idx) = apply_format_spec(styles, &spec, 0).unwrap();
        assert_eq!(xf_idx, 2);
        assert!(updated.contains("<cellXfs count=\"3\">"));
        assert!(updated.contains("<numFmt numFmtId=\"164\" formatCode=\"yyyy-mm-dd\"/>"));
        assert!(updated.contains(
            "numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyNumberFormat=\"1\""
        ));
    }
}
