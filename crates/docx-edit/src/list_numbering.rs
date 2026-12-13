//! Lists that edit batches create: numbering instance ids, the paragraph properties a list item
//! carries, and the `numbering.xml` definitions a save adds for instances the package lacks.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;

use serde::{Deserialize, Serialize};
use yrs::{Any, Map, Out, ReadTxn, Transact, TransactionMut};

use crate::EditingDoc;
use crate::bridge::map_number;

/// The kind of a list a batch creates.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum ListKind {
    Bullet,
    Number,
}

const BULLETS: [&str; 3] = ["\u{2022}", "\u{25E6}", "\u{25AA}"];

const NUMBERING_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const NUMBERING_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";

/// The root map of the numbering instances batches created, by id, to their kind.
pub(crate) const BATCH_LISTS: &str = "batchLists";

/// Instance ids a replica allocates start this far apart by client, so concurrent peers rarely
/// pick the same one.
const CLIENT_SPREAD: u64 = 1_000;

/// The pilcrow properties of a list item at `level` of numbering instance `num_id`.
pub(crate) fn list_properties(kind: ListKind, level: u8, num_id: u32) -> Vec<(String, Any)> {
    let num_pr = Any::Map(std::sync::Arc::new(std::collections::HashMap::from([
        ("numId".to_owned(), Any::Number(f64::from(num_id))),
        ("ilvl".to_owned(), Any::Number(f64::from(level))),
    ])));
    let (format, marker) = match kind {
        ListKind::Bullet => ("bullet", BULLETS[level as usize % 3].to_owned()),
        ListKind::Number => ("decimal", format!("%{}.", level + 1)),
    };
    vec![
        ("numPr".to_owned(), num_pr),
        (
            "listIsBullet".to_owned(),
            Any::Bool(kind == ListKind::Bullet),
        ),
        ("listNumFmt".to_owned(), Any::from(format)),
        ("listMarker".to_owned(), Any::from(marker)),
        (
            "indentLeft".to_owned(),
            Any::Number(f64::from(level_indent(u32::from(level)))),
        ),
        (
            "indentFirstLine".to_owned(),
            Any::Number(-f64::from(HANGING)),
        ),
        ("hangingIndent".to_owned(), Any::Bool(true)),
    ]
}

const HANGING: u32 = 360;

fn level_indent(level: u32) -> u32 {
    720 * (level + 1)
}

/// A save's replacement parts for adding numbering definitions.
#[derive(Clone, Debug, Default, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NumberingPatch {
    pub numbering: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub content_types: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub relationships: Option<String>,
}

fn batch_lists<T: ReadTxn>(txn: &T) -> BTreeMap<u32, ListKind> {
    let Some(map) = txn.get_map(BATCH_LISTS) else {
        return BTreeMap::new();
    };
    map.iter(txn)
        .filter_map(|(key, value)| {
            let kind = match value {
                Out::Any(Any::String(kind)) if &*kind == "bullet" => ListKind::Bullet,
                Out::Any(Any::String(kind)) if &*kind == "number" => ListKind::Number,
                _ => return None,
            };
            Some((key.parse().ok()?, kind))
        })
        .collect()
}

/// Every numbering instance a paragraph of any live story references.
fn referenced_num_ids<T: ReadTxn>(txn: &T) -> BTreeSet<u32> {
    let mut found = BTreeSet::new();
    let Some(stories) = txn.get_map(crate::STORIES) else {
        return found;
    };
    for (_, story) in crate::live_stories(&stories, txn) {
        let Out::YText(story) = story else { continue };
        for (_, pilcrow) in crate::pilcrows(&story, txn) {
            let Some(Out::Any(Any::Map(num_pr))) = pilcrow.get(txn, "numPr") else {
                continue;
            };
            if let Some(num_id) = map_number(&num_pr, "numId").filter(|id| *id >= 1.0) {
                found.insert(num_id as u32);
            }
        }
    }
    found
}

/// The batch-created instances a paragraph references that `defined` lacks.
fn missing_lists<T: ReadTxn>(txn: &T, defined: &BTreeSet<u32>) -> Vec<(u32, ListKind)> {
    let referenced = referenced_num_ids(txn);
    batch_lists(txn)
        .into_iter()
        .filter(|(num_id, _)| referenced.contains(num_id) && !defined.contains(num_id))
        .collect()
}

impl EditingDoc {
    fn source_num_ids(&self) -> BTreeSet<u32> {
        self.source_metadata()
            .map(|source| {
                source
                    .numbering()
                    .definitions
                    .nums
                    .iter()
                    .map(|num| num.num_id as u32)
                    .collect()
            })
            .unwrap_or_default()
    }

    /// The first numbering instance id above every instance the source package defines.
    pub(crate) fn source_num_floor(&self) -> u32 {
        self.source_num_ids().last().map_or(1, |num_id| num_id + 1)
    }

    /// Records one new numbering instance per entry of `kinds`, with consecutive ids from
    /// `floor` up and above every instance a paragraph references or a batch created, and
    /// returns the first id.
    pub(crate) fn allocate_lists(
        &self,
        txn: &mut TransactionMut<'_>,
        kinds: &[ListKind],
        floor: u32,
    ) -> u32 {
        let floor = referenced_num_ids(txn)
            .into_iter()
            .chain(batch_lists(txn).into_keys())
            .max()
            .map_or(floor, |num_id| floor.max(num_id + 1));
        let first = floor + (self.client_id() % CLIENT_SPREAD) as u32;
        let map = txn
            .get_map(BATCH_LISTS)
            .expect("batch lists root is declared");
        for (offset, kind) in kinds.iter().enumerate() {
            let kind = match kind {
                ListKind::Bullet => "bullet",
                ListKind::Number => "number",
            };
            map.insert(txn, (first + offset as u32).to_string(), kind);
        }
        first
    }

    /// Whether a paragraph references a batch-created numbering instance the source package
    /// does not define.
    pub fn lists_need_numbering(&self) -> bool {
        !missing_lists(&self.yrs_doc().transact(), &self.source_num_ids()).is_empty()
    }

    /// The parts that define every batch-created numbering instance a paragraph references while `numbering`
    /// (the package's numbering part, if any) lacks it, or `None` when nothing is missing.
    /// `content_types` and `relationships` are the package's content types and the main
    /// document part's relationships, updated only when the numbering part, at package path
    /// `part` beside the main document part, is new.
    pub fn patch_numbering_parts(
        &self,
        part: &str,
        numbering: Option<&str>,
        content_types: &str,
        relationships: Option<&str>,
    ) -> Result<Option<NumberingPatch>, String> {
        let limits = docx_parse::ParseLimits::default();
        let defined = docx_parse::parse_numbering(
            numbering.map(str::as_bytes),
            "word/numbering.xml",
            &mut docx_parse::ParseBudget::new(&limits),
        )
        .map_err(|error| error.to_string())?
        .definitions;
        let nums: BTreeSet<u32> = defined.nums.iter().map(|num| num.num_id as u32).collect();
        let missing = missing_lists(&self.yrs_doc().transact(), &nums);
        if missing.is_empty() {
            return Ok(None);
        }
        let first_abstract = defined
            .abstract_nums
            .iter()
            .map(|abstract_num| abstract_num.abstract_num_id as u32 + 1)
            .max()
            .unwrap_or(0);
        let Some(source) = numbering else {
            return Ok(Some(new_numbering_part(
                part,
                &missing,
                first_abstract,
                content_types,
                relationships,
            )));
        };
        let prefix = root_prefix(source).ok_or("the numbering part has no w:numbering root")?;
        let (abstracts, instances) = definitions(&missing, first_abstract, &prefix);
        let close = format!("</{prefix}numbering>");
        let first_num = find_element(source, &format!("{prefix}num"));
        let cleanup = source.find(&format!("<{prefix}numIdMacAtCleanup"));
        let end = source
            .rfind(&close)
            .ok_or("the numbering part has no closing tag")?;
        let instances_at = cleanup.unwrap_or(end);
        let abstracts_at = first_num.unwrap_or(instances_at).min(instances_at);
        let mut patched = String::with_capacity(source.len() + abstracts.len() + instances.len());
        patched.push_str(&source[..abstracts_at]);
        patched.push_str(&abstracts);
        patched.push_str(&source[abstracts_at..instances_at]);
        patched.push_str(&instances);
        patched.push_str(&source[instances_at..]);
        Ok(Some(NumberingPatch {
            numbering: patched,
            ..NumberingPatch::default()
        }))
    }
}

fn new_numbering_part(
    part: &str,
    missing: &[(u32, ListKind)],
    first_abstract: u32,
    content_types: &str,
    relationships: Option<&str>,
) -> NumberingPatch {
    let (abstracts, instances) = definitions(missing, first_abstract, "w:");
    let numbering = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{abstracts}{instances}</w:numbering>"
    );
    let part = part.trim_start_matches('/');
    let target = part.rsplit('/').next().unwrap_or(part);
    let content_types = (!content_types.contains(&format!("PartName=\"/{part}\"")))
        .then(|| {
            content_types.rfind("</Types>").map(|at| {
                format!(
                    "{}<Override PartName=\"/{part}\" ContentType=\"{NUMBERING_CONTENT_TYPE}\"/>{}",
                    &content_types[..at],
                    &content_types[at..]
                )
            })
        })
        .flatten();
    let relationships = relationships.unwrap_or(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>",
    );
    let relationships = (!relationships.contains(NUMBERING_RELATIONSHIP))
        .then(|| {
            let mut next = 1;
            while relationships.contains(&format!("Id=\"rId{next}\"")) {
                next += 1;
            }
            relationships.rfind("</Relationships>").map(|at| {
                format!(
                    "{}<Relationship Id=\"rId{next}\" Type=\"{NUMBERING_RELATIONSHIP}\" Target=\"{target}\"/>{}",
                    &relationships[..at],
                    &relationships[at..]
                )
            })
        })
        .flatten();
    NumberingPatch {
        numbering,
        content_types,
        relationships,
    }
}

/// One abstract definition and one instance per missing numbering instance.
fn definitions(missing: &[(u32, ListKind)], first_abstract: u32, prefix: &str) -> (String, String) {
    let p = prefix;
    let mut abstracts = String::new();
    let mut instances = String::new();
    for (offset, (num_id, kind)) in missing.iter().enumerate() {
        let abstract_id = first_abstract + offset as u32;
        let _ = write!(
            abstracts,
            "<{p}abstractNum {p}abstractNumId=\"{abstract_id}\"><{p}multiLevelType {p}val=\"hybridMultilevel\"/>"
        );
        for level in 0..9u32 {
            let (format, text) = match kind {
                ListKind::Bullet => ("bullet", BULLETS[level as usize % 3].to_owned()),
                ListKind::Number => ("decimal", format!("%{}.", level + 1)),
            };
            let left = level_indent(level);
            let _ = write!(
                abstracts,
                "<{p}lvl {p}ilvl=\"{level}\"><{p}start {p}val=\"1\"/><{p}numFmt {p}val=\"{format}\"/><{p}lvlText {p}val=\"{text}\"/><{p}lvlJc {p}val=\"left\"/><{p}pPr><{p}ind {p}left=\"{left}\" {p}hanging=\"{HANGING}\"/></{p}pPr></{p}lvl>"
            );
        }
        let _ = write!(abstracts, "</{p}abstractNum>");
        let _ = write!(
            instances,
            "<{p}num {p}numId=\"{num_id}\"><{p}abstractNumId {p}val=\"{abstract_id}\"/></{p}num>"
        );
    }
    (abstracts, instances)
}

/// The namespace prefix of the root `numbering` element, with its colon.
fn root_prefix(xml: &str) -> Option<String> {
    let mut rest = xml;
    while let Some(at) = rest.find('<') {
        rest = &rest[at + 1..];
        if rest.starts_with('?') || rest.starts_with('!') {
            continue;
        }
        let name: String = rest
            .chars()
            .take_while(|ch| !ch.is_whitespace() && *ch != '>' && *ch != '/')
            .collect();
        return match name.split_once(':') {
            Some((prefix, "numbering")) => Some(format!("{prefix}:")),
            None if name == "numbering" => Some(String::new()),
            _ => None,
        };
    }
    None
}

/// The byte offset of the first start tag named exactly `name`.
fn find_element(xml: &str, name: &str) -> Option<usize> {
    let open = format!("<{name}");
    let mut from = 0;
    while let Some(at) = xml[from..].find(&open) {
        let at = from + at;
        let next = xml[at + open.len()..].chars().next();
        if matches!(next, Some(ch) if ch.is_whitespace() || ch == '>' || ch == '/') {
            return Some(at);
        }
        from = at + open.len();
    }
    None
}
