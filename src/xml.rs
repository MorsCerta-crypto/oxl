use crate::error::{OxlError, Result};
use crate::schema;
use quick_xml::events::{BytesCData, BytesDecl, BytesEnd, BytesPI, BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};
use std::io::Cursor;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct NodeId(pub usize);

#[derive(Debug, Clone)]
pub struct ElementData {
    /// Raw qualified tag name as written in XML (e.g. `worksheet`, `x:c`, `r:id`).
    pub name: String,
    /// Ordered `(name, value)` attributes (including `xmlns` declarations).
    pub attrs: Vec<(String, String)>,
}

impl ElementData {
    pub fn local_name(&self) -> &str { self.name.split_once(':').map(|(_, local)| local).unwrap_or(&self.name) }

    pub fn attr(&self, name: &str) -> Option<&str> { self.attrs.iter().find(|(k, _)| k == name).map(|(_, v)| v.as_str()) }

    /// Match either exact attribute name or local name (after `:`).
    pub fn attr_local(&self, local: &str) -> Option<&str> {
        self.attrs.iter().find(|(k, _)| k == local || k.rsplit_once(':').is_some_and(|(_, l)| l == local)).map(|(_, v)| v.as_str())
    }

    pub fn set_attr(&mut self, name: impl Into<String>, value: impl Into<String>) {
        let name = name.into();
        let value = value.into();
        if let Some((_, existing)) = self.attrs.iter_mut().find(|(k, _)| k == &name) { *existing = value; } else { self.attrs.push((name, value)); }
    }

    pub fn remove_attr(&mut self, name: &str) -> bool {
        if let Some(pos) = self.attrs.iter().position(|(k, _)| k == name) { self.attrs.remove(pos); true } else { false }
    }
}

#[derive(Debug, Clone)]
pub enum NodeKind {
    Document, Element(ElementData), Text(String), CData(String), Comment(String), ProcessingInstruction(String),
    Decl { version: String, encoding: Option<String>, standalone: Option<String> }
}

#[derive(Debug, Clone)]
pub struct Node { pub kind: NodeKind, pub parent: Option<NodeId>, pub children: Vec<NodeId>, pub alive: bool }

/// Arena-based mutable XML tree that preserves untouched bytes, unknown elements,
/// comments, processing instructions, and namespaces verbatim.
#[derive(Debug, Clone)]
pub struct XmlTree { nodes: Vec<Node>, original_bytes: Option<Vec<u8>>, dirty: bool }

impl XmlTree {
    const MAX_DEPTH: usize = 256;
    const MAX_NODES: usize = 1_000_000;

    pub fn parse(bytes: &[u8]) -> Result<Self> {
        let mut tree = Self { nodes: vec![Node { kind: NodeKind::Document, parent: None, children: Vec::new(), alive: true }],
            original_bytes: Some(bytes.to_vec()), dirty: false };

        let mut reader = Reader::from_reader(bytes);
        reader.config_mut().trim_text(false);
        reader.config_mut().check_end_names = true;

        let mut stack: Vec<NodeId> = vec![NodeId(0)];
        let mut buf = Vec::new();

        loop {
            buf.clear();
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(e)) => {
                    if stack.len() > Self::MAX_DEPTH { return Err(OxlError::Xml("XML nesting depth limit exceeded".into())); }
                    let elem = parse_element_data(&e)?;
                    let parent = *stack.last().unwrap();
                    let id = tree.alloc_raw(NodeKind::Element(elem), Some(parent))?;
                    tree.nodes[parent.0].children.push(id);
                    stack.push(id);
                }
                Ok(Event::Empty(e)) => {
                    let elem = parse_element_data(&e)?;
                    let parent = *stack.last().unwrap();
                    let id = tree.alloc_raw(NodeKind::Element(elem), Some(parent))?;
                    tree.nodes[parent.0].children.push(id);
                }
                Ok(Event::End(_)) => {
                    if stack.len() <= 1 { return Err(OxlError::Xml("unexpected closing XML tag".into())); }
                    stack.pop();
                }
                Ok(Event::Text(e)) => {
                    let text = e.unescape().map_err(|err| OxlError::Xml(format!("invalid XML entity: {err}")))?.into_owned();
                    let parent = *stack.last().unwrap();
                    let id = tree.alloc_raw(NodeKind::Text(text), Some(parent))?;
                    tree.nodes[parent.0].children.push(id);
                }
                Ok(Event::CData(e)) => {
                    let text = String::from_utf8(e.into_inner().into_owned()).map_err(|err| OxlError::Xml(format!("invalid UTF-8 in CDATA: {err}")))?;
                    let parent = *stack.last().unwrap();
                    let id = tree.alloc_raw(NodeKind::CData(text), Some(parent))?;
                    tree.nodes[parent.0].children.push(id);
                }
                Ok(Event::Comment(e)) => {
                    let text = String::from_utf8(e.into_inner().into_owned()).map_err(|err| OxlError::Xml(format!("invalid UTF-8 in comment: {err}")))?;
                    let parent = *stack.last().unwrap();
                    let id = tree.alloc_raw(NodeKind::Comment(text), Some(parent))?;
                    tree.nodes[parent.0].children.push(id);
                }
                Ok(Event::PI(e)) => {
                    let text = String::from_utf8(e.into_inner().into_owned()).map_err(|err| OxlError::Xml(format!("invalid UTF-8 in PI: {err}")))?;
                    let parent = *stack.last().unwrap();
                    let id = tree.alloc_raw(NodeKind::ProcessingInstruction(text), Some(parent))?;
                    tree.nodes[parent.0].children.push(id);
                }
                Ok(Event::Decl(e)) => {
                    let version = e.version().map_err(|err| OxlError::Xml(format!("invalid XML decl version: {err}")))?;
                    let version = String::from_utf8(version.into_owned()).map_err(|err| OxlError::Xml(err.to_string()))?;
                    let encoding = e.encoding().transpose().map_err(|err| OxlError::Xml(format!("invalid XML decl encoding: {err}")))?
                        .map(|v| String::from_utf8(v.into_owned())).transpose().map_err(|err| OxlError::Xml(err.to_string()))?;
                    let standalone = e.standalone().transpose().map_err(|err| OxlError::Xml(format!("invalid XML decl standalone: {err}")))?
                        .map(|v| String::from_utf8(v.into_owned())).transpose().map_err(|err| OxlError::Xml(err.to_string()))?;
                    let parent = *stack.last().unwrap();
                    let id = tree.alloc_raw(NodeKind::Decl { version, encoding, standalone }, Some(parent))?;
                    tree.nodes[parent.0].children.push(id);
                }
                Ok(Event::DocType(_)) => { return Err(OxlError::Unsupported("XML DOCTYPE/DTD declarations are refused".into())); }
                Ok(Event::Eof) => break,
                Err(err) => return Err(OxlError::Xml(format!("XML parse error: {err}"))),
            }
        }

        if stack.len() != 1 { return Err(OxlError::Xml("unclosed XML element".into())); }

        Ok(tree)
    }

    fn alloc_raw(&mut self, kind: NodeKind, parent: Option<NodeId>) -> Result<NodeId> {
        if self.nodes.len() >= Self::MAX_NODES { return Err(OxlError::Xml("XML node allocation limit exceeded".into())); }
        let id = NodeId(self.nodes.len());
        self.nodes.push(Node { kind, parent, children: Vec::new(), alive: true });
        Ok(id)
    }

    pub fn is_dirty(&self) -> bool { self.dirty }

    pub fn mark_dirty(&mut self) { self.dirty = true; }

    pub fn document(&self) -> NodeId { NodeId(0) }

    /// Return the root element of the XML document.
    pub fn root(&self) -> Option<NodeId> { self.nodes[0].children.iter().copied().find(|&id| matches!(self.nodes[id.0].kind, NodeKind::Element(_))) }

    pub fn node(&self, id: NodeId) -> &Node { &self.nodes[id.0] }

    pub fn element(&self, id: NodeId) -> Option<&ElementData> {
        match &self.nodes[id.0].kind { NodeKind::Element(e) if self.nodes[id.0].alive => Some(e), _ => None }
    }

    pub fn element_mut(&mut self, id: NodeId) -> Option<&mut ElementData> {
        self.dirty = true;
        let node = &mut self.nodes[id.0];
        if !node.alive { return None; }
        match &mut node.kind { NodeKind::Element(e) => Some(e), _ => None }
    }

    pub fn child_elements(&self, parent: NodeId) -> Vec<NodeId> {
        self.nodes[parent.0].children.iter().copied().filter(|&id| self.nodes[id.0].alive && matches!(self.nodes[id.0].kind, NodeKind::Element(_))).collect()
    }

    pub fn find_child_local(&self, parent: NodeId, local: &str) -> Option<NodeId> {
        self.nodes[parent.0].children.iter().copied().find(|&id| self.element(id).is_some_and(|el| el.local_name() == local))
    }

    pub fn find_children_local(&self, parent: NodeId, local: &str) -> Vec<NodeId> {
        self.nodes[parent.0].children.iter().copied().filter(|&id| self.element(id).is_some_and(|el| el.local_name() == local)).collect()
    }

    /// Concatenate all direct text/CDATA children of an element.
    pub fn text_content(&self, id: NodeId) -> String {
        let mut out = String::new();
        for &cid in &self.nodes[id.0].children {
            if !self.nodes[cid.0].alive { continue; }
            match &self.nodes[cid.0].kind { NodeKind::Text(t) | NodeKind::CData(t) => out.push_str(t), _ => {} }
        }
        out
    }

    /// Recursively collect all descendant text (useful for rich-text `<si>` entries).
    pub fn deep_text_content(&self, id: NodeId) -> String {
        let mut out = String::new();
        self.collect_text(id, &mut out);
        out
    }

    fn collect_text(&self, id: NodeId, out: &mut String) {
        for &cid in &self.nodes[id.0].children {
            if !self.nodes[cid.0].alive { continue; }
            match &self.nodes[cid.0].kind {
                NodeKind::Text(t) | NodeKind::CData(t) => out.push_str(t), NodeKind::Element(_) => self.collect_text(cid, out), _ => {}
            }
        }
    }

    pub fn set_text(&mut self, parent: NodeId, text: impl Into<String>) -> Result<()> {
        self.dirty = true;
        let existing: Vec<NodeId> = self.nodes[parent.0].children.drain(..).collect();
        for cid in existing { self.mark_dead(cid); }
        let text = text.into();
        if !text.is_empty() {
            let tid = self.alloc_raw(NodeKind::Text(text), Some(parent))?;
            self.nodes[parent.0].children.push(tid);
        }
        Ok(())
    }

    pub fn create_element(&mut self, name: impl Into<String>, attrs: Vec<(String, String)>) -> Result<NodeId> {
        self.dirty = true;
        self.alloc_raw(NodeKind::Element(ElementData { name: name.into(), attrs }), None)
    }

    pub fn append_child(&mut self, parent: NodeId, child: NodeId) {
        self.dirty = true;
        self.detach(child);
        self.nodes[child.0].parent = Some(parent);
        self.nodes[parent.0].children.push(child);
    }

    pub fn insert_child_at(&mut self, parent: NodeId, index: usize, child: NodeId) {
        self.dirty = true;
        self.detach(child);
        self.nodes[child.0].parent = Some(parent);
        let idx = index.min(self.nodes[parent.0].children.len());
        self.nodes[parent.0].children.insert(idx, child);
    }

    /// Insert `child` into `parent` respecting the SpreadsheetML schema slot order
    /// for `parent` (if known). Falls back to appending if the slot is unknown.
    pub fn insert_in_schema_order(&mut self, parent: NodeId, child: NodeId) {
        let parent_local = match self.element(parent) { Some(e) => e.local_name().to_string(), None => { self.append_child(parent, child); return; } };
        let child_local = match self.element(child) { Some(e) => e.local_name().to_string(), None => { self.append_child(parent, child); return; } };

        let Some(target_slot) = schema::child_slot(&parent_local, &child_local) else { self.append_child(parent, child); return; };

        // Find the first existing child element whose schema slot is strictly greater.
        let mut insert_idx = self.nodes[parent.0].children.len();
        for (i, &sib) in self.nodes[parent.0].children.iter().enumerate() {
            if let Some(sib_el) = self.element(sib) {
                if let Some(sib_slot) = schema::child_slot(&parent_local, sib_el.local_name()) { if sib_slot > target_slot { insert_idx = i; break; } }
            }
        }
        self.insert_child_at(parent, insert_idx, child);
    }

    /// Parse a standalone XML snippet and attach its root element to `parent`
    /// (in schema order when `index` is `None`, or at explicit child `index`).
    pub fn attach_xml_fragment(&mut self, parent: NodeId, xml_fragment: &str, index: Option<usize>) -> Result<NodeId> {
        let parsed = XmlTree::parse(xml_fragment.as_bytes())?;
        let src_root = parsed.root().ok_or_else(|| OxlError::Xml("XML fragment has no root element".into()))?;
        let new_root = self.copy_subtree_from(&parsed, src_root)?;
        match index { Some(i) => self.insert_child_at(parent, i, new_root), None => self.insert_in_schema_order(parent, new_root) }
        Ok(new_root)
    }

    fn copy_subtree_from(&mut self, src: &XmlTree, src_id: NodeId) -> Result<NodeId> {
        let kind = src.nodes[src_id.0].kind.clone();
        let new_id = self.alloc_raw(kind, None)?;
        for &cid in &src.nodes[src_id.0].children {
            if !src.nodes[cid.0].alive { continue; }
            let copied_child = self.copy_subtree_from(src, cid)?;
            self.nodes[copied_child.0].parent = Some(new_id);
            self.nodes[new_id.0].children.push(copied_child);
        }
        self.dirty = true;
        Ok(new_id)
    }

    pub fn remove_node(&mut self, id: NodeId) {
        self.dirty = true;
        self.detach(id);
        self.mark_dead(id);
    }

    fn detach(&mut self, id: NodeId) { if let Some(old_parent) = self.nodes[id.0].parent.take() { self.nodes[old_parent.0].children.retain(|&c| c != id); } }

    fn mark_dead(&mut self, id: NodeId) {
        self.nodes[id.0].alive = false;
        let kids = self.nodes[id.0].children.clone();
        for c in kids { self.mark_dead(c); }
    }

    /// Serialize the tree back to UTF-8 XML bytes.
    /// If untouched since parsing, returns the original bytes verbatim.
    pub fn to_bytes(&self) -> Result<Vec<u8>> {
        if !self.dirty { if let Some(ref orig) = self.original_bytes { return Ok(orig.clone()); } }

        let mut writer = Writer::new(Cursor::new(Vec::new()));
        let has_decl = self.nodes[0].children.iter().any(|&c| matches!(self.nodes[c.0].kind, NodeKind::Decl { .. }));
        if !has_decl {
            writer.write_event(Event::Decl(BytesDecl::new("1.0", Some("UTF-8"), Some("yes")))).map_err(|e| OxlError::Xml(e.to_string()))?;
        }

        for &child in &self.nodes[0].children { self.write_node(child, &mut writer)?; }
        Ok(writer.into_inner().into_inner())
    }

    pub fn to_xml_string(&self) -> Result<String> { let bytes = self.to_bytes()?; String::from_utf8(bytes).map_err(|e| OxlError::Xml(e.to_string())) }

    fn write_node(&self, id: NodeId, writer: &mut Writer<Cursor<Vec<u8>>>) -> Result<()> {
        let node = &self.nodes[id.0];
        if !node.alive { return Ok(()); }
        match &node.kind {
            NodeKind::Document => {}
            NodeKind::Decl { version, encoding, standalone } => {
                writer.write_event(Event::Decl(BytesDecl::new(version.as_str(), encoding.as_deref(), standalone.as_deref())))
                    .map_err(|e| OxlError::Xml(e.to_string()))?;
            }
            NodeKind::Element(el) => {
                let mut start = BytesStart::new(el.name.as_str());
                for (k, v) in &el.attrs { start.push_attribute((k.as_str(), v.as_str())); }
                let has_live_children = node.children.iter().any(|&c| self.nodes[c.0].alive);
                if !has_live_children { writer.write_event(Event::Empty(start)).map_err(|e| OxlError::Xml(e.to_string()))?; } else {
                    writer.write_event(Event::Start(start)).map_err(|e| OxlError::Xml(e.to_string()))?;
                    for &cid in &node.children { self.write_node(cid, writer)?; }
                    writer.write_event(Event::End(BytesEnd::new(el.name.as_str()))).map_err(|e| OxlError::Xml(e.to_string()))?;
                }
            }
            NodeKind::Text(t) => { writer.write_event(Event::Text(BytesText::new(t))).map_err(|e| OxlError::Xml(e.to_string()))?; }
            NodeKind::CData(t) => { writer.write_event(Event::CData(BytesCData::new(t))).map_err(|e| OxlError::Xml(e.to_string()))?; }
            NodeKind::Comment(t) => { writer.write_event(Event::Comment(BytesText::new(t))).map_err(|e| OxlError::Xml(e.to_string()))?; }
            NodeKind::ProcessingInstruction(t) => { writer.write_event(Event::PI(BytesPI::new(t))).map_err(|e| OxlError::Xml(e.to_string()))?; }
        }
        Ok(())
    }
}

fn parse_element_data(e: &BytesStart<'_>) -> Result<ElementData> {
    let name = String::from_utf8(e.name().as_ref().to_vec()).map_err(|err| OxlError::Xml(format!("invalid UTF-8 element name: {err}")))?;
    let mut attrs = Vec::new();
    for attr in e.attributes().with_checks(true) {
        let attr = attr.map_err(|err| OxlError::Xml(format!("invalid XML attribute: {err}")))?;
        let key = String::from_utf8(attr.key.as_ref().to_vec()).map_err(|err| OxlError::Xml(format!("invalid UTF-8 attribute name: {err}")))?;
        let val = attr.unescape_value().map_err(|err| OxlError::Xml(format!("invalid XML attribute value: {err}")))?.into_owned();
        attrs.push((key, val));
    }
    Ok(ElementData { name, attrs })
}
