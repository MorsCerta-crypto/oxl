use crate::error::{OxlError, Result};
use crate::schema;
use crate::xml::XmlTree;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::fs;
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug, Clone)]
pub struct Relationship { pub id: String, pub rel_type: String, pub target: String, pub target_mode: Option<String> }

/// Owns the original `.xlsx` ZIP/OPC package and lazily loaded XML trees.
///
/// Preservation contract (modeled after `oxml`):
/// - Saving an untouched package returns the original bytes verbatim.
/// - Saving an edited package raw-copies every untouched ZIP entry without re-compression.
pub struct Package {
    original_bytes: Option<Vec<u8>>, original_entries: Vec<String>, loaded_xml: HashMap<String, XmlTree>, raw_overrides: HashMap<String, Vec<u8>>,
    dirty_parts: BTreeSet<String>, removed_parts: BTreeSet<String>
}

impl Package {
    const MAX_ENTRIES: usize = 10_000;
    const MAX_ARCHIVE_BYTES: usize = 512 * 1024 * 1024;

    pub fn open(path: impl AsRef<Path>) -> Result<Self> { let bytes = fs::read(path)?; Self::from_bytes(bytes) }

    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> {
        if bytes.len() > Self::MAX_ARCHIVE_BYTES { return Err(OxlError::Unsupported("archive exceeds 512 MiB limit".into())); }
        let mut archive = ZipArchive::new(Cursor::new(&bytes))?;
        if archive.len() > Self::MAX_ENTRIES { return Err(OxlError::Unsupported("archive exceeds 10,000 entry limit".into())); }

        let mut entries = Vec::with_capacity(archive.len());
        let mut seen = HashSet::new();

        for i in 0..archive.len() {
            let file = archive.by_index_raw(i)?;
            let name = file.name().to_string();
            validate_part_name(&name)?;
            if name.ends_with('/') { continue; }
            let lower = name.to_ascii_lowercase();
            if lower == "encryptedpackage" || lower == "encryptioninfo" { return Err(OxlError::Unsupported("encrypted workbooks are not supported".into())); }
            if lower.starts_with("_xmlsignatures/") { return Err(OxlError::Unsupported("digitally signed workbooks cannot be edited".into())); }
            if lower.ends_with("vbaproject.bin") { return Err(OxlError::Unsupported("macro-enabled (.xlsm) workbooks are refused in v0.1".into())); }
            if !seen.insert(lower) { return Err(OxlError::Package(format!("duplicate case-colliding ZIP entry: {name}"))); }
            entries.push(name);
        }

        Ok(Self { original_bytes: Some(bytes), original_entries: entries, loaded_xml: HashMap::new(), raw_overrides: HashMap::new(),
            dirty_parts: BTreeSet::new(), removed_parts: BTreeSet::new() })
    }

    /// Create an empty package populated purely from added parts (used by `Workbook::new()`).
    pub fn empty() -> Self {
        Self { original_bytes: None, original_entries: Vec::new(), loaded_xml: HashMap::new(), raw_overrides: HashMap::new(), dirty_parts: BTreeSet::new(),
            removed_parts: BTreeSet::new() }
    }

    pub fn part_names(&self) -> Vec<String> {
        let mut out: BTreeSet<String> = self.original_entries.iter().filter(|p| !self.removed_parts.contains(*p)).cloned().collect();
        for p in self.loaded_xml.keys() { if !self.removed_parts.contains(p) { out.insert(p.clone()); } }
        for p in self.raw_overrides.keys() { if !self.removed_parts.contains(p) { out.insert(p.clone()); } }
        out.into_iter().collect()
    }

    pub fn has_part(&self, part: &str) -> bool {
        let part = normalize_part_path(part);
        if self.removed_parts.contains(&part) { return false; }
        self.loaded_xml.contains_key(&part) || self.raw_overrides.contains_key(&part) || self.original_entries.iter().any(|e| e == &part)
    }

    pub fn dirty_parts(&self) -> &BTreeSet<String> { &self.dirty_parts }

    pub fn removed_parts(&self) -> &BTreeSet<String> { &self.removed_parts }

    pub fn read_raw(&self, part: &str) -> Result<Vec<u8>> {
        let part = normalize_part_path(part);
        if self.removed_parts.contains(&part) { return Err(OxlError::NotFound(format!("package part '{part}'"))); }
        if let Some(tree) = self.loaded_xml.get(&part) { return tree.to_bytes(); }
        if let Some(raw) = self.raw_overrides.get(&part) { return Ok(raw.clone()); }
        let orig = self.original_bytes.as_ref().ok_or_else(|| OxlError::NotFound(format!("package part '{part}'")))?;
        let mut archive = ZipArchive::new(Cursor::new(orig))?;
        let mut file = archive.by_name(&part).map_err(|_| OxlError::NotFound(format!("package part '{part}'")))?;
        let mut buf = Vec::new();
        file.read_to_end(&mut buf)?;
        Ok(buf)
    }

    pub fn xml(&mut self, part: &str) -> Result<&XmlTree> {
        let part = normalize_part_path(part);
        if self.removed_parts.contains(&part) { return Err(OxlError::NotFound(format!("package part '{part}'"))); }
        if !self.loaded_xml.contains_key(&part) {
            let raw = self.read_raw(&part)?;
            let tree = XmlTree::parse(&raw)?;
            self.loaded_xml.insert(part.clone(), tree);
        }
        Ok(self.loaded_xml.get(&part).unwrap())
    }

    pub fn xml_mut(&mut self, part: &str) -> Result<&mut XmlTree> {
        let part = normalize_part_path(part);
        if self.removed_parts.contains(&part) { return Err(OxlError::NotFound(format!("package part '{part}'"))); }
        if !self.loaded_xml.contains_key(&part) {
            let raw = self.read_raw(&part)?;
            let tree = XmlTree::parse(&raw)?;
            self.loaded_xml.insert(part.clone(), tree);
        }
        self.dirty_parts.insert(part.clone());
        let tree = self.loaded_xml.get_mut(&part).unwrap();
        tree.mark_dirty();
        Ok(tree)
    }

    pub fn set_xml_part(&mut self, part: &str, tree: XmlTree) {
        let part = normalize_part_path(part);
        self.removed_parts.remove(&part);
        self.raw_overrides.remove(&part);
        self.dirty_parts.insert(part.clone());
        self.loaded_xml.insert(part, tree);
    }

    pub fn set_raw_part(&mut self, part: &str, bytes: Vec<u8>) {
        let part = normalize_part_path(part);
        self.removed_parts.remove(&part);
        self.loaded_xml.remove(&part);
        self.dirty_parts.insert(part.clone());
        self.raw_overrides.insert(part, bytes);
    }

    pub fn remove_part(&mut self, part: &str) {
        let part = normalize_part_path(part);
        self.loaded_xml.remove(&part);
        self.raw_overrides.remove(&part);
        self.dirty_parts.remove(&part);
        if self.original_entries.iter().any(|e| e == &part) { self.removed_parts.insert(part); }
    }

    /// Parse OPC relationships for a source part (use `""` for package root `_rels/.rels`).
    pub fn relationships(&mut self, source_part: &str) -> Result<Vec<Relationship>> {
        let rels_part = rels_path_for(source_part);
        if !self.has_part(&rels_part) { return Ok(Vec::new()); }
        let tree = self.xml(&rels_part)?;
        let Some(root) = tree.root() else { return Ok(Vec::new()); };
        let mut out = Vec::new();
        for cid in tree.find_children_local(root, "Relationship") {
            if let Some(el) = tree.element(cid) {
                let Some(id) = el.attr("Id") else { continue };
                let Some(rel_type) = el.attr("Type") else { continue };
                let Some(target) = el.attr("Target") else { continue };
                let target_mode = el.attr("TargetMode").map(str::to_string);
                out.push(Relationship { id: id.to_string(), rel_type: rel_type.to_string(), target: target.to_string(), target_mode });
            }
        }
        Ok(out)
    }

    /// Ensure an `<Override PartName="/..." ContentType="..."/>` exists in `[Content_Types].xml`.
    pub fn ensure_content_type_override(&mut self, part: &str, content_type: &str) -> Result<()> {
        let part_name = format!("/{}", normalize_part_path(part));
        let tree = self.xml_mut("[Content_Types].xml")?;
        let root = tree.root().ok_or_else(|| OxlError::Package("[Content_Types].xml missing root".into()))?;
        for cid in tree.find_children_local(root, "Override") {
            if tree.element(cid).and_then(|e| e.attr("PartName")).is_some_and(|p| p.eq_ignore_ascii_case(&part_name)) { return Ok(()); }
        }
        let ov = tree.create_element("Override", vec![("PartName".into(), part_name), ("ContentType".into(), content_type.into())])?;
        tree.append_child(root, ov);
        Ok(())
    }

    /// Remove an `<Override>` entry from `[Content_Types].xml` if present.
    pub fn remove_content_type_override(&mut self, part: &str) -> Result<()> {
        if !self.has_part("[Content_Types].xml") { return Ok(()); }
        let part_name = format!("/{}", normalize_part_path(part));
        let has_match = {
            let tree = self.xml("[Content_Types].xml")?;
            tree.root().is_some_and(|root| {
                tree.find_children_local(root, "Override").into_iter()
                    .any(|cid| tree.element(cid).and_then(|e| e.attr("PartName")).is_some_and(|p| p.eq_ignore_ascii_case(&part_name)))
            })
        };
        if !has_match { return Ok(()); }
        let tree = self.xml_mut("[Content_Types].xml")?;
        if let Some(root) = tree.root() {
            let matches: Vec<_> = tree.find_children_local(root, "Override").into_iter()
                .filter(|&cid| tree.element(cid).and_then(|e| e.attr("PartName")).is_some_and(|p| p.eq_ignore_ascii_case(&part_name))).collect();
            for cid in matches { tree.remove_node(cid); }
        }
        Ok(())
    }

    /// Ensure a relationship exists from `source_part` to `target` with `rel_type`, returning its `Id`.
    pub fn ensure_relationship(&mut self, source_part: &str, rel_type: &str, target: &str) -> Result<String> {
        let rels_part = rels_path_for(source_part);
        if !self.has_part(&rels_part) {
            let xml = format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{}"/>"#, schema::NS_PKG_REL);
            self.set_xml_part(&rels_part, XmlTree::parse(xml.as_bytes())?);
        }

        let existing = self.relationships(source_part)?;
        if let Some(r) = existing.iter().find(|r| r.rel_type == rel_type && r.target == target) { return Ok(r.id.clone()); }

        let next_num = existing.iter().filter_map(|r| r.id.strip_prefix("rId").and_then(|n| n.parse::<u32>().ok())).max().unwrap_or(0) + 1;
        let new_id = format!("rId{next_num}");

        let tree = self.xml_mut(&rels_part)?;
        let root = tree.root().ok_or_else(|| OxlError::Package(format!("{rels_part} missing root")))?;
        let rel =
            tree.create_element("Relationship", vec![("Id".into(), new_id.clone()), ("Type".into(), rel_type.into()), ("Target".into(), target.into())])?;
        tree.append_child(root, rel);
        Ok(new_id)
    }

    /// Remove all relationships matching `rel_type` from `source_part`.
    pub fn remove_relationships_of_type(&mut self, source_part: &str, rel_type: &str) -> Result<bool> {
        let rels_part = rels_path_for(source_part);
        if !self.has_part(&rels_part) { return Ok(false); }
        let has_match = self.relationships(source_part)?.iter().any(|r| r.rel_type == rel_type);
        if !has_match { return Ok(false); }
        let tree = self.xml_mut(&rels_part)?;
        if let Some(root) = tree.root() {
            let matches: Vec<_> = tree.find_children_local(root, "Relationship").into_iter()
                .filter(|&cid| tree.element(cid).and_then(|e| e.attr("Type")).is_some_and(|t| t == rel_type)).collect();
            for cid in matches { tree.remove_node(cid); }
        }
        Ok(true)
    }

    /// Remove a single relationship by `Id` from `source_part`.
    pub fn remove_relationship_by_id(&mut self, source_part: &str, rel_id: &str) -> Result<bool> {
        let rels_part = rels_path_for(source_part);
        if !self.has_part(&rels_part) { return Ok(false); }
        let has_match = self.relationships(source_part)?.iter().any(|r| r.id == rel_id);
        if !has_match { return Ok(false); }
        let tree = self.xml_mut(&rels_part)?;
        if let Some(root) = tree.root() {
            let matches: Vec<_> = tree.find_children_local(root, "Relationship").into_iter()
                .filter(|&cid| tree.element(cid).and_then(|e| e.attr("Id")).is_some_and(|id| id == rel_id)).collect();
            for cid in matches { tree.remove_node(cid); }
        }
        Ok(true)
    }

    /// Serialize the package to `.xlsx` bytes.
    ///
    /// - If untouched since opening, returns the exact original bytes.
    /// - If modified, raw-copies untouched ZIP entries verbatim and rewrites only dirty/new parts.
    pub fn to_bytes(&self) -> Result<Vec<u8>> {
        let any_xml_dirty = self.loaded_xml.values().any(XmlTree::is_dirty);
        if self.dirty_parts.is_empty() && self.removed_parts.is_empty() && self.raw_overrides.is_empty() && !any_xml_dirty {
            if let Some(ref orig) = self.original_bytes { return Ok(orig.clone()); }
        }

        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        let mut written = HashSet::new();

        if let Some(ref orig) = self.original_bytes {
            let mut archive = ZipArchive::new(Cursor::new(orig))?;
            for i in 0..archive.len() {
                let entry_name = { let f = archive.by_index_raw(i)?; f.name().to_string() };
                if entry_name.ends_with('/') { continue; }
                if self.removed_parts.contains(&entry_name) { continue; }
                let is_dirty = self.dirty_parts.contains(&entry_name) || self.raw_overrides.contains_key(&entry_name)
                    || self.loaded_xml.get(&entry_name).is_some_and(XmlTree::is_dirty);

                if is_dirty {
                    let payload = if let Some(tree) = self.loaded_xml.get(&entry_name) {
                        tree.to_bytes()?
                    } else if let Some(raw) = self.raw_overrides.get(&entry_name) { raw.clone() }
                    else { unreachable!() };
                    writer.start_file(&entry_name, options)?;
                    writer.write_all(&payload)?;
                } else {
                    // Untouched entry: copy raw compressed payload byte-for-byte!
                    let raw_entry = archive.by_index_raw(i)?;
                    writer.raw_copy_file(raw_entry)?;
                }
                written.insert(entry_name);
            }
        }

        // Write newly added parts in deterministic order.
        let mut new_parts: BTreeSet<&String> = BTreeSet::new();
        for p in self.loaded_xml.keys() { if !written.contains(p) && !self.removed_parts.contains(p) { new_parts.insert(p); } }
        for p in self.raw_overrides.keys() { if !written.contains(p) && !self.removed_parts.contains(p) { new_parts.insert(p); } }

        for part in new_parts {
            let payload = if let Some(tree) = self.loaded_xml.get(part) { tree.to_bytes()? } else { self.raw_overrides[part].clone() };
            writer.start_file(part, options)?;
            writer.write_all(&payload)?;
        }

        let cursor = writer.finish()?;
        Ok(cursor.into_inner())
    }

    /// Atomically write the package to `dest` via a sibling temporary file + rename.
    pub fn save(&self, dest: impl AsRef<Path>) -> Result<()> {
        let dest = dest.as_ref();
        let bytes = self.to_bytes()?;
        let parent = dest.parent().unwrap_or_else(|| Path::new("."));
        let file_name = dest.file_name().and_then(|s| s.to_str()).unwrap_or("workbook.xlsx");
        let tmp = parent.join(format!(".{file_name}.oxl-tmp-{}", std::process::id()));
        {
            let mut f = fs::File::create(&tmp)?;
            f.write_all(&bytes)?;
            f.sync_all()?;
        }
        fs::rename(&tmp, dest)?;
        Ok(())
    }
}

pub fn normalize_part_path(part: &str) -> String { part.trim_start_matches('/').to_string() }

pub fn rels_path_for(source_part: &str) -> String {
    let source = normalize_part_path(source_part);
    if source.is_empty() { return "_rels/.rels".into(); }
    match source.rsplit_once('/') { Some((dir, file)) => format!("{dir}/_rels/{file}.rels"), None => format!("_rels/{source}.rels") }
}

/// Resolve an OPC relationship target relative to `source_part`.
pub fn resolve_target(source_part: &str, target: &str) -> String {
    if let Some(stripped) = target.strip_prefix('/') { return normalize_posix(stripped); }
    let source = normalize_part_path(source_part);
    let base_dir = source.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
    let combined = if base_dir.is_empty() { target.to_string() } else { format!("{base_dir}/{target}") };
    normalize_posix(&combined)
}

fn normalize_posix(path: &str) -> String {
    let mut stack: Vec<&str> = Vec::new();
    for seg in path.split('/') { match seg { "" | "." => {} ".." => { stack.pop(); } other => stack.push(other) } }
    stack.join("/")
}

fn validate_part_name(name: &str) -> Result<()> {
    if name.starts_with('/') || name.contains('\\') || name.split('/').any(|s| s == "..") {
        return Err(OxlError::Package(format!("unsafe ZIP part path: '{name}'")));
    }
    Ok(())
}
