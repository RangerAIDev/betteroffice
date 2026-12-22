#[allow(dead_code)]
#[path = "support/page_fixture.rs"]
mod fixture;

use docx_edit::{
    BatchListKind as ListKind, CellLoc, EditApplication, EditCtx, EditFailureCode, EditHistory,
    EditOperation, EditRefusal, EditRequest, EditSource, EditStep, EditTextView, EditingDoc,
    ListInput, ParagraphInput, ParagraphTarget, RawOp, ReadParagraphsRequest, SegmentContent,
    TableAction, TableCellInput, TableRange, TargetEdge, TextRun, UndoSession, seed_from_docx,
};

const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
const CONTENT_TYPES: &str = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#;
const DOCUMENT_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#;
const NUMBERING: &str = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="4"><w:abstractNumId w:val="3"/></w:num></w:numbering>"#;

fn package(body: &str, numbering: Option<&str>) -> Vec<u8> {
    let root_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
    let styles = format!(
        r#"<w:styles {NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/></w:rPr></w:style></w:styles>"#
    );
    let document = format!(r#"<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>"#);
    let (content_types, rels) = match numbering {
        Some(_) => (
            CONTENT_TYPES.replace("</Types>", r#"<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>"#),
            DOCUMENT_RELS.replace("</Relationships>", r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>"#),
        ),
        None => (CONTENT_TYPES.to_owned(), DOCUMENT_RELS.to_owned()),
    };
    let mut parts = vec![
        ("[Content_Types].xml".to_owned(), content_types.into_bytes()),
        ("_rels/.rels".to_owned(), root_rels.as_bytes().to_vec()),
        ("word/_rels/document.xml.rels".to_owned(), rels.into_bytes()),
        ("word/document.xml".to_owned(), document.into_bytes()),
        ("word/styles.xml".to_owned(), styles.into_bytes()),
    ];
    if let Some(numbering) = numbering {
        parts.push((
            "word/numbering.xml".to_owned(),
            numbering.as_bytes().to_vec(),
        ));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn p(id: &str, text: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
}

fn table(text: &str) -> String {
    format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
    )
}

fn open(body: &str) -> EditingDoc {
    let doc = EditingDoc::new(9001);
    seed_from_docx(&doc, &package(body, None)).unwrap();
    doc
}

fn body(id: &str) -> ParagraphTarget {
    ParagraphTarget {
        story: "body".to_owned(),
        para_id: id.to_owned(),
    }
}

fn request(doc: &EditingDoc, steps: Vec<EditOperation>) -> EditRequest {
    EditRequest {
        expect_version: doc.version(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps: steps.into_iter().map(EditStep::new).collect(),
    }
}

fn apply(doc: &EditingDoc, steps: Vec<EditOperation>) -> EditApplication {
    doc.apply_edits(&request(doc, steps), &UndoSession::new())
        .unwrap()
        .unwrap_or_else(|refusal| panic!("batch refused: {refusal:?}"))
}

fn refuse(doc: &EditingDoc, steps: Vec<EditOperation>) -> EditRefusal {
    match doc
        .apply_edits(&request(doc, steps), &UndoSession::new())
        .unwrap()
    {
        Ok(applied) => panic!("batch applied: {applied:?}"),
        Err(refusal) => refusal,
    }
}

fn read(doc: &EditingDoc, story: &str) -> Vec<docx_edit::ParagraphText> {
    doc.read_paragraphs(&ReadParagraphsRequest {
        story: Some(story.to_owned()),
        para_ids: None,
        view: EditTextView::Accepted,
    })
    .unwrap()
    .paragraphs
}

fn texts(doc: &EditingDoc, story: &str) -> Vec<String> {
    read(doc, story).into_iter().map(|p| p.text).collect()
}

fn tables(doc: &EditingDoc) -> usize {
    doc.story_segments("body")
        .unwrap()
        .into_iter()
        .filter(|segment| {
            matches!(&segment.content, SegmentContent::OtherEmbed { kind, .. } if kind == "table")
        })
        .count()
}

fn cell(text: &str) -> TableCellInput {
    TableCellInput {
        text: text.to_owned(),
        runs: None,
    }
}

fn insert_table(id: &str, at: TargetEdge, rows: Vec<Vec<TableCellInput>>) -> EditOperation {
    EditOperation::InsertTable {
        target: body(id),
        at,
        rows,
        header: true,
    }
}

fn item(text: &str, kind: Option<ListKind>, level: u8) -> ParagraphInput {
    ParagraphInput {
        text: text.to_owned(),
        runs: None,
        style_id: None,
        list: kind.map(|kind| ListInput { kind, level }),
    }
}

#[test]
fn insert_table_fills_cells_and_reports_them() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Intro"),
        p("00000002", "After")
    ));
    let applied = apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![
                vec![cell("Name"), cell("Qty")],
                vec![
                    TableCellInput {
                        text: String::new(),
                        runs: Some(vec![TextRun {
                            text: "Pump".to_owned(),
                            marks: Some(
                                serde_json::json!({"italic": true})
                                    .as_object()
                                    .unwrap()
                                    .clone(),
                            ),
                        }]),
                    },
                    cell("2"),
                ],
                vec![cell("Short row")],
            ],
        )],
    );
    assert_eq!(tables(&doc), 1);
    assert_eq!(texts(&doc, "body"), ["Intro", "After"]);
    let receipt = &applied.receipts[0];
    assert!(receipt.changed);
    assert!(receipt.new_paragraphs.is_empty());
    let cells = &receipt.table.as_ref().unwrap().cells;
    assert_eq!(cells.len(), 3);
    assert!(cells.iter().all(|row| row.len() == 2));
    let read_cell = |row: usize, column: usize| {
        let target = &cells[row][column];
        let paragraphs = read(&doc, &target.story);
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].para_id, target.para_id);
        paragraphs[0].text.clone()
    };
    assert_eq!(read_cell(0, 0), "Name");
    assert_eq!(read_cell(1, 0), "Pump");
    assert_eq!(read_cell(1, 1), "2");
    assert_eq!(read_cell(2, 1), "");
    for story in [&cells[0][0].story, &cells[1][1].story] {
        assert!(applied.changed_stories.contains(story));
    }
    let bold = |story: &str| {
        doc.story_segments(story)
            .unwrap()
            .into_iter()
            .find(|segment| matches!(segment.content, SegmentContent::Text(_)))
            .unwrap()
            .attributes
            .get("bold")
            .cloned()
    };
    assert_eq!(bold(&cells[0][1].story), Some(yrs::Any::Bool(true)));
    assert_ne!(bold(&cells[1][1].story), Some(yrs::Any::Bool(true)));
}

#[test]
fn insert_table_at_the_story_end_adds_a_paragraph_after_it() {
    let doc = open(&p("00000001", "Only"));
    let applied = apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![vec![cell("A")]],
        )],
    );
    assert_eq!(tables(&doc), 1);
    let paragraphs = read(&doc, "body");
    assert_eq!(texts(&doc, "body"), ["Only", ""]);
    assert_eq!(
        applied.receipts[0].new_paragraphs,
        [body(&paragraphs[1].para_id)]
    );
}

#[test]
fn insert_table_refuses_empty_rows_and_overlapping_inserts() {
    let doc = open(&p("00000001", "Only"));
    let refused = refuse(
        &doc,
        vec![insert_table("00000001", TargetEdge::End, vec![vec![]])],
    );
    assert_eq!(refused.failure.code, EditFailureCode::InvalidStep);
    let refused = refuse(
        &doc,
        vec![
            insert_table("00000001", TargetEdge::End, vec![vec![cell("A")]]),
            insert_table("00000001", TargetEdge::End, vec![vec![cell("B")]]),
        ],
    );
    assert_eq!(refused.failure.code, EditFailureCode::OverlappingSteps);
    assert_eq!(tables(&doc), 0);
}

#[test]
fn insert_table_never_touches_an_existing_table() {
    let doc = open(&format!(
        "{}{}{}",
        p("00000001", "Intro"),
        table("Old"),
        p("00000002", "After")
    ));
    let applied = apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![vec![cell("New")]],
        )],
    );
    assert_eq!(tables(&doc), 2);
    assert_eq!(texts(&doc, "body"), ["Intro", "", "After"]);
    assert_eq!(applied.receipts[0].new_paragraphs.len(), 1);
    let applied = apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("Last")]],
        )],
    );
    assert_eq!(tables(&doc), 3);
    assert_eq!(texts(&doc, "body"), ["Intro", "", "", "After"]);
    assert_eq!(applied.receipts[0].new_paragraphs.len(), 1);
    let kinds: Vec<bool> = doc
        .story_segments("body")
        .unwrap()
        .into_iter()
        .filter_map(|segment| match &segment.content {
            SegmentContent::OtherEmbed { kind, .. } if kind == "table" => Some(true),
            SegmentContent::Text(_) => None,
            _ => Some(false),
        })
        .collect();
    assert!(
        kinds.windows(2).all(|pair| !(pair[0] && pair[1])),
        "{kinds:?}"
    );
}

#[test]
fn content_serializes_as_exactly_one_of_text_and_runs() {
    let runs = Some(vec![TextRun {
        text: "Pump".to_owned(),
        marks: None,
    }]);
    let rich = TableCellInput {
        text: String::new(),
        runs: runs.clone(),
    };
    assert_eq!(
        serde_json::to_value(&rich).unwrap(),
        serde_json::json!({"runs": [{"text": "Pump"}]})
    );
    assert_eq!(
        serde_json::to_value(cell("")).unwrap(),
        serde_json::json!({"text": ""})
    );
    let paragraph = ParagraphInput {
        runs: runs.clone(),
        ..item("", Some(ListKind::Bullet), 1)
    };
    let steps = [
        insert_table("00000001", TargetEdge::End, vec![vec![rich, cell("")]]),
        EditOperation::InsertParagraphs {
            target: body("00000001"),
            at: TargetEdge::End,
            paragraphs: vec![paragraph, item("Plain", None, 0)],
        },
        EditOperation::InsertText {
            target: docx_edit::TextTarget::Paragraph(body("00000001")),
            at: TargetEdge::End,
            text: String::new(),
            runs,
        },
    ];
    for step in steps {
        let json = serde_json::to_value(&step).unwrap();
        assert_eq!(serde_json::from_value::<EditOperation>(json).unwrap(), step);
    }
}

#[test]
fn list_items_share_an_instance_per_run_of_one_kind() {
    let doc = EditingDoc::new(9002);
    seed_from_docx(&doc, &package(&p("00000001", "Lists"), Some(NUMBERING))).unwrap();
    apply(
        &doc,
        vec![EditOperation::InsertParagraphs {
            target: body("00000001"),
            at: TargetEdge::End,
            paragraphs: vec![
                item("one", Some(ListKind::Number), 0),
                item("one.a", Some(ListKind::Number), 1),
                item("two", Some(ListKind::Number), 0),
                item("dot", Some(ListKind::Bullet), 0),
                item("plain", None, 0),
                item("again", Some(ListKind::Number), 0),
            ],
        }],
    );
    let lists: Vec<_> = read(&doc, "body")
        .into_iter()
        .skip(1)
        .map(|paragraph| paragraph.list)
        .collect();
    let list = |index: usize| lists[index].as_ref().unwrap();
    assert_eq!(list(0).num_id, "7");
    assert_eq!(list(1).num_id, "7");
    assert_eq!(list(1).level, 1);
    assert_eq!(list(2).num_id, "7");
    assert_eq!(list(3).num_id, "8");
    assert_eq!(list(3).format, "bullet");
    assert!(lists[4].is_none());
    assert_eq!(list(5).num_id, "9");
    assert_eq!(list(0).marker.as_deref(), Some("1."));
    assert_eq!(list(2).marker.as_deref(), Some("2."));
    assert_eq!(list(3).marker.as_deref(), Some("\u{2022}"));
    assert_eq!(list(5).marker.as_deref(), Some("1."));

    let content_types = CONTENT_TYPES.replace(
        "</Types>",
        r#"<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>"#,
    );
    let rels = DOCUMENT_RELS.replace(
        "</Relationships>",
        r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>"#,
    );
    let patch = doc
        .patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            Some(NUMBERING),
            &content_types,
            Some(&rels),
        )
        .unwrap()
        .unwrap();
    assert!(patch.content_types.is_none() && patch.relationships.is_none());
    let xml = &patch.numbering;
    for num in [4, 7, 8, 9] {
        assert!(xml.contains(&format!("<w:num w:numId=\"{num}\">")), "{xml}");
    }
    assert!(xml.find("w:abstractNumId=\"6\"").unwrap() < xml.find("<w:num ").unwrap());
    assert!(xml.contains(r#"<w:numFmt w:val="bullet"/>"#));
    let reparsed = docx_parse::parse_numbering(
        Some(xml.as_bytes()),
        "word/numbering.xml",
        &mut docx_parse::ParseBudget::new(&docx_parse::ParseLimits::default()),
    )
    .unwrap();
    assert_eq!(reparsed.definitions.nums.len(), 4);
    assert!(
        reparsed
            .get_level(8.0, 0.0)
            .is_some_and(|level| level.num_fmt == "bullet")
    );
    assert!(
        doc.patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            Some(xml),
            CONTENT_TYPES,
            Some(DOCUMENT_RELS)
        )
        .unwrap()
        .is_none()
    );
}

#[test]
fn a_document_without_numbering_gets_a_numbering_part() {
    let doc = open(&p("00000001", "Lists"));
    apply(
        &doc,
        vec![EditOperation::InsertParagraphs {
            target: body("00000001"),
            at: TargetEdge::End,
            paragraphs: vec![item("a", Some(ListKind::Bullet), 0)],
        }],
    );
    assert_eq!(read(&doc, "body")[1].list.as_ref().unwrap().num_id, "2");
    assert!(doc.lists_need_numbering());
    let patch = doc
        .patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            None,
            CONTENT_TYPES,
            Some(DOCUMENT_RELS),
        )
        .unwrap()
        .unwrap();
    assert!(
        patch
            .numbering
            .contains(r#"<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>"#)
    );
    assert!(
        patch
            .content_types
            .unwrap()
            .contains(r#"PartName="/word/numbering.xml""#)
    );
    let rels = patch.relationships.unwrap();
    assert!(rels.contains(r#"Id="rId2""#) && rels.contains(r#"Target="numbering.xml""#));
    assert!(
        refuse(
            &doc,
            vec![EditOperation::InsertParagraphs {
                target: body("00000001"),
                at: TargetEdge::End,
                paragraphs: vec![item("deep", Some(ListKind::Bullet), 9)],
            }],
        )
        .failure
        .code
            == EditFailureCode::InvalidStep
    );
}

#[test]
fn delete_paragraphs_removes_the_tables_inside_the_span() {
    let doc = open(&format!(
        "{}{}{}{}{}{}",
        p("00000001", "Heading"),
        p("00000002", "First"),
        table("inside"),
        p("00000003", "Last"),
        table("after"),
        p("00000004", "Next"),
    ));
    assert_eq!(tables(&doc), 2);
    let applied = apply(
        &doc,
        vec![EditOperation::DeleteParagraphs {
            story: "body".to_owned(),
            first_para_id: "00000002".to_owned(),
            last_para_id: "00000003".to_owned(),
        }],
    );
    assert_eq!(texts(&doc, "body"), ["Heading", "Next"]);
    assert_eq!(tables(&doc), 1);
    let removed = &applied.receipts[0].removed_stories;
    assert_eq!(removed.len(), 1);
    assert!(applied.changed_stories.contains(&removed[0]));
    assert!(
        doc.read_paragraphs(&ReadParagraphsRequest {
            story: Some(removed[0].clone()),
            para_ids: None,
            view: EditTextView::Accepted,
        })
        .is_err()
    );
}

#[test]
fn delete_table_removes_the_table_beside_a_paragraph() {
    let doc = open(&format!(
        "{}{}{}",
        p("00000001", "Heading"),
        table("only"),
        p("00000002", "Next"),
    ));
    let missing = refuse(
        &doc,
        vec![EditOperation::DeleteTable {
            target: body("00000002"),
            at: TargetEdge::End,
        }],
    );
    assert_eq!(missing.failure.code, EditFailureCode::MissingTarget);
    let applied = apply(
        &doc,
        vec![EditOperation::DeleteTable {
            target: body("00000001"),
            at: TargetEdge::End,
        }],
    );
    assert_eq!(tables(&doc), 0);
    assert_eq!(texts(&doc, "body"), ["Heading", "Next"]);
    assert_eq!(applied.receipts[0].removed_stories.len(), 1);

    let doc = open(&format!(
        "{}{}{}",
        p("00000001", "Heading"),
        table("only"),
        p("00000002", "Next"),
    ));
    apply(
        &doc,
        vec![EditOperation::DeleteTable {
            target: body("00000002"),
            at: TargetEdge::Start,
        }],
    );
    assert_eq!(tables(&doc), 0);
}

#[test]
fn a_new_table_can_be_deleted_in_a_later_batch() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Body")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("x")]],
        )],
    );
    apply(
        &doc,
        vec![EditOperation::DeleteTable {
            target: body("00000002"),
            at: TargetEdge::Start,
        }],
    );
    assert_eq!(tables(&doc), 0);
}

#[test]
fn delete_paragraphs_still_refuses_a_block_control_in_the_span() {
    let doc = open(&format!(
        r#"{}<w:sdt><w:sdtPr><w:tag w:val="block"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>{}{}"#,
        p("00000001", "First"),
        p("00000002", "Inside"),
        p("00000003", "Last"),
        p("00000004", "Next"),
    ));
    let refused = refuse(
        &doc,
        vec![EditOperation::DeleteParagraphs {
            story: "body".to_owned(),
            first_para_id: "00000001".to_owned(),
            last_para_id: "00000003".to_owned(),
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::Unsupported);
}

#[test]
fn saving_defines_only_the_lists_batches_create() {
    let dangling = r#"<w:p w14:paraId="00000001"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr><w:r><w:t>Dangling</w:t></w:r></w:p>"#;
    let doc = EditingDoc::new(9000);
    seed_from_docx(&doc, &package(dangling, Some(NUMBERING))).unwrap();
    assert!(!doc.lists_need_numbering());
    let patch = |doc: &EditingDoc| {
        doc.patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            Some(NUMBERING),
            CONTENT_TYPES,
            Some(DOCUMENT_RELS),
        )
        .unwrap()
    };
    assert!(patch(&doc).is_none());
    apply(
        &doc,
        vec![EditOperation::InsertParagraphs {
            target: body("00000001"),
            at: TargetEdge::End,
            paragraphs: vec![item("new", Some(ListKind::Bullet), 0)],
        }],
    );
    assert_eq!(read(&doc, "body")[1].list.as_ref().unwrap().num_id, "8");
    assert!(doc.lists_need_numbering());
    let xml = patch(&doc).unwrap().numbering;
    assert!(xml.contains(r#"<w:num w:numId="8">"#), "{xml}");
    assert!(!xml.contains(r#"<w:num w:numId="7">"#), "{xml}");
}

#[test]
fn concurrent_replicas_allocate_different_list_ids() {
    let ids: Vec<String> = [9001, 9002]
        .into_iter()
        .map(|client| {
            let doc = EditingDoc::new(client);
            seed_from_docx(&doc, &package(&p("00000001", "Lists"), None)).unwrap();
            apply(
                &doc,
                vec![EditOperation::InsertParagraphs {
                    target: body("00000001"),
                    at: TargetEdge::End,
                    paragraphs: vec![item("a", Some(ListKind::Number), 0)],
                }],
            );
            read(&doc, "body")[1].list.as_ref().unwrap().num_id.clone()
        })
        .collect();
    assert_ne!(ids[0], ids[1]);
}

#[test]
fn list_items_carry_their_level_indent() {
    let doc = open(&p("00000001", "Lists"));
    let applied = apply(
        &doc,
        vec![EditOperation::InsertParagraphs {
            target: body("00000001"),
            at: TargetEdge::End,
            paragraphs: vec![item("nested", Some(ListKind::Bullet), 1)],
        }],
    );
    let id = &applied.receipts[0].new_paragraphs[0].para_id;
    let properties = doc
        .paragraphs("body")
        .unwrap()
        .into_iter()
        .find(|paragraph| &paragraph.para_id == id)
        .unwrap()
        .properties;
    assert_eq!(
        properties.get("indentLeft"),
        Some(&yrs::Any::Number(1440.0))
    );
    assert_eq!(
        properties.get("indentFirstLine"),
        Some(&yrs::Any::Number(-360.0))
    );
    assert_eq!(properties.get("hangingIndent"), Some(&yrs::Any::Bool(true)));
}

#[test]
fn steps_inside_a_removed_table_conflict_with_its_removal() {
    let doc = open(&format!(
        "{}{}{}",
        p("00000001", "Heading"),
        p("00000002", "Body"),
        p("00000003", "Tail")
    ));
    let applied = apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("x")]],
        )],
    );
    let inside = applied.receipts[0].table.as_ref().unwrap().cells[0][0].clone();
    let edit_inside = EditOperation::InsertText {
        runs: None,
        target: docx_edit::TextTarget::Paragraph(inside),
        at: TargetEdge::End,
        text: "y".to_owned(),
    };
    let refused = refuse(
        &doc,
        vec![
            EditOperation::DeleteTable {
                target: body("00000002"),
                at: TargetEdge::Start,
            },
            edit_inside.clone(),
        ],
    );
    assert_eq!(refused.failure.code, EditFailureCode::OverlappingSteps);
    let refused = refuse(
        &doc,
        vec![
            edit_inside,
            EditOperation::DeleteParagraphs {
                story: "body".to_owned(),
                first_para_id: "00000001".to_owned(),
                last_para_id: "00000002".to_owned(),
            },
        ],
    );
    assert_eq!(refused.failure.code, EditFailureCode::OverlappingSteps);
    assert_eq!(tables(&doc), 1);
}

#[test]
fn delete_table_refuses_a_bookmark_leaving_it_or_a_control_in_it() {
    let crossing = format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:bookmarkStart w:id="5" w:name="mark"/><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p w14:paraId="00000002"><w:r><w:t>Next</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>"#,
        p("00000001", "Heading"),
    );
    let control = format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:sdt><w:sdtPr><w:tag w:val="block"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p/></w:tc></w:tr></w:tbl>{}"#,
        p("00000001", "Heading"),
        p("00000002", "Next"),
    );
    for body_xml in [crossing, control] {
        let doc = open(&body_xml);
        assert_eq!(tables(&doc), 1);
        let refused = refuse(
            &doc,
            vec![EditOperation::DeleteTable {
                target: body("00000001"),
                at: TargetEdge::End,
            }],
        );
        assert_eq!(
            refused.failure.code,
            EditFailureCode::Unsupported,
            "{body_xml}"
        );
        assert_eq!(tables(&doc), 1);
    }
}

fn listed(doc: &EditingDoc) {
    apply(
        doc,
        vec![EditOperation::InsertParagraphs {
            target: body("00000001"),
            at: TargetEdge::End,
            paragraphs: vec![item("a", Some(ListKind::Bullet), 0)],
        }],
    );
}

#[test]
fn delete_table_refuses_a_table_with_one_pending_row() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("kept")], vec![cell("gone")]],
        )],
    );
    doc.delete_row(
        &EditCtx::local("A", "2026-01-01T00:00:00Z").suggesting(),
        &TableRange::cell(CellLoc::new("body", 0, 1, 0)),
    )
    .unwrap();
    for step in [
        EditOperation::DeleteTable {
            target: body("00000002"),
            at: TargetEdge::Start,
        },
        EditOperation::DeleteParagraphs {
            story: "body".to_owned(),
            first_para_id: "00000001".to_owned(),
            last_para_id: "00000002".to_owned(),
        },
    ] {
        refuse(&doc, vec![step]);
    }
    assert_eq!(tables(&doc), 1);
}

#[test]
fn a_row_delete_refuses_a_cell_the_whole_table_delete_would_refuse() {
    let doc = open(&p("00000001", "Heading"));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![
                vec![cell("keep"), cell("keep")],
                vec![cell("target"), cell("commented")],
            ],
        )],
    );
    let stories = cell_stories(&doc);
    let (target, commented) = (stories[2].clone(), stories[3].clone());
    // The target cell itself stays writable; its neighbour in the row carries
    // the comment, which only a check of every removed cell sees.
    doc.apply_raw_ops(
        &commented,
        vec![RawOp::SetComment {
            id: "1".to_owned(),
            ranges: vec![(0, 1)],
            author: "Ann".to_owned(),
            date: String::new(),
            body: yrs::Any::Null,
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    let para_id = read(&doc, &target)[0].para_id.clone();
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: target,
                para_id,
            },
            action: TableAction::DeleteRow,
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::Unsupported);
}

#[test]
fn a_merge_endpoint_must_sit_in_the_same_table() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "First"),
        p("00000002", "Second")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::Start,
            vec![vec![cell("a"), cell("b")]],
        )],
    );
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("c"), cell("d")]],
        )],
    );
    let first = cell_stories(&doc)[0].clone();
    let other = table_cell_stories(&doc, 1)[0].clone();
    let para_id = read(&doc, &first)[0].para_id.clone();
    let through_id = read(&doc, &other)[0].para_id.clone();
    // Both cells sit in `body`, so only the table itself tells them apart.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: first,
                para_id,
            },
            action: TableAction::MergeCells {
                through: ParagraphTarget {
                    story: other,
                    para_id: through_id,
                },
            },
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::InvalidStep);
}

#[test]
fn a_split_counts_its_new_cells_against_the_paragraph_budget() {
    let doc = open(&p("00000001", "Heading"));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![vec![cell("one")]],
        )],
    );
    let story = cell_stories(&doc)[0].clone();
    let para_id = read(&doc, &story)[0].para_id.clone();
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::SplitCell {
                rows: 2048,
                columns: 1,
            },
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::LimitExceeded);
}

#[test]
fn a_merge_reports_the_cell_that_survives_it() {
    let doc = open(&p("00000001", "Heading"));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![vec![cell("left"), cell("right")]],
        )],
    );
    let stories = cell_stories(&doc);
    let (left, right) = (stories[0].clone(), stories[1].clone());
    let para_id = read(&doc, &left)[0].para_id.clone();
    let through_id = read(&doc, &right)[0].para_id.clone();
    let applied = apply(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: left.clone(),
                para_id,
            },
            action: TableAction::MergeCells {
                through: ParagraphTarget {
                    story: right,
                    para_id: through_id,
                },
            },
        }],
    );
    // The survivor holds the merged content, so a consumer refreshing from
    // changedStories has to hear about it.
    assert!(
        applied.changed_stories.contains(&left),
        "{:?}",
        applied.changed_stories
    );
}

#[test]
fn a_table_outline_reaches_past_a_merged_cell() {
    let doc = open(&p("00000001", "Heading"));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![vec![cell("a"), cell("b"), cell("c")]],
        )],
    );
    let stories = cell_stories(&doc);
    let (first, second, third) = (stories[0].clone(), stories[1].clone(), stories[2].clone());
    let first_id = read(&doc, &first)[0].para_id.clone();
    let second_id = read(&doc, &second)[0].para_id.clone();
    // Two stored cells over three grid columns once the first two merge.
    apply(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: first.clone(),
                para_id: first_id.clone(),
            },
            action: TableAction::MergeCells {
                through: ParagraphTarget {
                    story: second,
                    para_id: second_id,
                },
            },
        }],
    );
    apply(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: first,
                para_id: first_id,
            },
            action: TableAction::SetTableBorders {
                style: "single".to_owned(),
                color: Some("FF0000".to_owned()),
                size: Some(8),
            },
        }],
    );
    let payload = format!(
        "{:?}",
        doc.table_payload(&docx_edit::TableLocator::new("body", 0))
            .expect("the table")
    );
    // Counting stored cells would stop at the merged pair and leave the last
    // cell without the outline's right edge.
    assert!(
        !read(&doc, &third).is_empty(),
        "the third cell is still there"
    );
    let right = cell_border_side(&doc, 0, 1, "right")
        .unwrap_or_else(|| panic!("the last cell has no right border: {payload}"));
    assert_eq!(
        right.color.and_then(|color| color.rgb),
        Some("FF0000".to_owned())
    );
    assert!(!payload.contains("insideV"), "{payload}");
}

#[test]
fn an_empty_insert_column_still_counts_the_cells_it_fills() {
    let rows: String = (0..1200)
        .map(|row| format!(r#"<w:tr><w:tc><w:p><w:r><w:t>r{row}</w:t></w:r></w:p></w:tc></w:tr>"#))
        .collect();
    let doc = open(&format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>{rows}</w:tbl>"#,
        p("00000001", "Heading")
    ));
    let story = cell_stories(&doc)[0].clone();
    let para_id = read(&doc, &story)[0].para_id.clone();
    // The step supplies nothing and still fills one cell per row, so the
    // paragraphs it authors have to be counted against the limit.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::InsertColumn {
                cells: Vec::new(),
                after: true,
            },
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::LimitExceeded);
}

#[test]
fn a_merge_refuses_a_source_cell_in_a_row_pending_deletion() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("keep")], vec![cell("going")]],
        )],
    );
    let stories = cell_stories(&doc);
    let (survivor, going) = (stories[0].clone(), stories[1].clone());
    let para_id = read(&doc, &survivor)[0].para_id.clone();
    let through_id = read(&doc, &going)[0].para_id.clone();
    doc.delete_row(
        &EditCtx::local("A", "2026-01-01T00:00:00Z").suggesting(),
        &TableRange::cell(CellLoc::new("body", 0, 1, 0)),
    )
    .unwrap();
    // Merging would move the pending row's text into the survivor, where
    // accepting the deletion would no longer reach it.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: survivor,
                para_id,
            },
            action: TableAction::MergeCells {
                through: ParagraphTarget {
                    story: going,
                    para_id: through_id,
                },
            },
        }],
    );
    assert_eq!(
        refused.failure.code,
        EditFailureCode::TrackedRevisionConflict
    );
}

#[test]
fn a_merge_refuses_a_survivor_in_a_row_pending_deletion() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("going")], vec![cell("keep")]],
        )],
    );
    let stories = cell_stories(&doc);
    let (upper, lower) = (stories[0].clone(), stories[1].clone());
    let upper_id = read(&doc, &upper)[0].para_id.clone();
    let lower_id = read(&doc, &lower)[0].para_id.clone();
    doc.delete_row(
        &EditCtx::local("A", "2026-01-01T00:00:00Z").suggesting(),
        &TableRange::cell(CellLoc::new("body", 0, 0, 0)),
    )
    .unwrap();
    // The target is the writable lower cell, but the merge always survives in
    // the top-left one, which is the cell pending deletion.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: lower,
                para_id: lower_id,
            },
            action: TableAction::MergeCells {
                through: ParagraphTarget {
                    story: upper,
                    para_id: upper_id,
                },
            },
        }],
    );
    assert_eq!(
        refused.failure.code,
        EditFailureCode::TrackedRevisionConflict
    );
}

#[test]
fn a_border_refuses_a_neighbour_pending_deletion() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("going")], vec![cell("keep")]],
        )],
    );
    let stories = cell_stories(&doc);
    let lower = stories[1].clone();
    let lower_id = read(&doc, &lower)[0].para_id.clone();
    doc.delete_row(
        &EditCtx::local("A", "2026-01-01T00:00:00Z").suggesting(),
        &TableRange::cell(CellLoc::new("body", 0, 0, 0)),
    )
    .unwrap();
    // The lower cell is writable, but its top edge is mirrored onto the
    // bottom edge of the row pending deletion.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: lower,
                para_id: lower_id,
            },
            action: TableAction::SetCellBorders {
                through: None,
                style: "single".to_owned(),
                color: None,
                size: None,
            },
        }],
    );
    assert_eq!(
        refused.failure.code,
        EditFailureCode::TrackedRevisionConflict
    );
}

#[test]
fn a_new_row_refuses_values_a_merged_cell_leaves_no_slot_for() {
    let doc = open(&p("00000001", "Heading"));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![
                vec![cell("a"), cell("b"), cell("c")],
                vec![cell("d"), cell("e"), cell("f")],
            ],
        )],
    );
    let stories = cell_stories(&doc);
    // Column 0 merged down rows 0-1, so a row inserted below row 0 runs
    // through it and gets two cells, not three.
    doc.merge_cells(
        &EditCtx::local("A", "2026-01-01T00:00:00Z"),
        &TableRange::new(CellLoc::new("body", 0, 0, 0), CellLoc::new("body", 0, 1, 0)),
    )
    .unwrap();
    let story = stories[1].clone();
    let para_id = read(&doc, &story)[0].para_id.clone();
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::InsertRow {
                below: true,
                cells: vec![cell("A"), cell("B"), cell("C")],
            },
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::InvalidStep);
}

#[test]
fn a_border_refuses_a_style_word_cannot_read() {
    let doc = open(&p("00000001", "Heading"));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![vec![cell("one"), cell("two")]],
        )],
    );
    let story = cell_stories(&doc)[0].clone();
    let para_id = read(&doc, &story)[0].para_id.clone();
    // Saved as given, the file holds <w:top w:val="thick-ish"/> and Word
    // refuses to open it.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::SetCellBorders {
                through: None,
                style: "thick-ish".to_owned(),
                color: None,
                size: None,
            },
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::InvalidStep);
}

#[test]
fn a_border_refuses_a_colour_word_cannot_read() {
    let doc = open(&p("00000001", "Heading"));
    apply(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![vec![cell("one"), cell("two")]],
        )],
    );
    let story = cell_stories(&doc)[0].clone();
    let para_id = read(&doc, &story)[0].para_id.clone();
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::SetCellBorders {
                through: None,
                style: "single".to_owned(),
                color: Some("red".to_owned()),
                size: None,
            },
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::InvalidStep);
}

#[test]
fn insert_table_refuses_more_columns_than_a_table_reads() {
    let doc = open(&p("00000001", "Heading"));
    let refusal = refuse(
        &doc,
        vec![insert_table(
            "00000001",
            TargetEdge::End,
            vec![(0..1001).map(|_| cell("x")).collect()],
        )],
    );
    assert_eq!(refusal.failure.code, EditFailureCode::LimitExceeded);
}

#[test]
fn a_full_table_fits_before_an_existing_paragraph() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    let rows = (0..32)
        .map(|_| (0..32).map(|_| cell("x")).collect())
        .collect();
    apply(
        &doc,
        vec![insert_table("00000002", TargetEdge::Start, rows)],
    );
    assert_eq!(tables(&doc), 1);
}

#[test]
fn a_self_closing_numbering_part_takes_new_lists() {
    let doc = open(&p("00000001", "Lists"));
    listed(&doc);
    let patch = doc
        .patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            Some(r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" />"#),
            CONTENT_TYPES,
            Some(DOCUMENT_RELS),
        )
        .unwrap()
        .unwrap();
    assert!(patch.numbering.starts_with(
        r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum "#
    ));
    assert!(patch.numbering.ends_with(r#"</w:num></w:numbering>"#));

    let patch = doc
        .patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            Some(r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:x" x:note='a>b'/>"#),
            CONTENT_TYPES,
            Some(DOCUMENT_RELS),
        )
        .unwrap()
        .unwrap();
    assert!(patch.numbering.starts_with(
        r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:x="urn:x" x:note='a>b'><w:abstractNum "#
    ));
}

#[test]
fn a_hyperlink_named_like_the_numbering_part_does_not_link_it() {
    let doc = open(&p("00000001", "Lists"));
    listed(&doc);
    let rels = DOCUMENT_RELS.replace(
        "</Relationships>",
        r#"<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="numbering.xml" TargetMode="External"/></Relationships>"#,
    );
    let patch = doc
        .patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            None,
            CONTENT_TYPES,
            Some(&rels),
        )
        .unwrap()
        .unwrap();
    assert!(patch.relationships.unwrap().contains(
        r#"<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>"#
    ));
}

#[test]
fn a_nested_numbering_part_is_linked_by_its_path_from_the_document() {
    let doc = open(&p("00000001", "Lists"));
    listed(&doc);
    let patch = |part: &str, rels: &str| {
        doc.patch_numbering_parts("word/document.xml", part, None, CONTENT_TYPES, Some(rels))
            .unwrap()
            .unwrap()
            .relationships
    };
    let numbering = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
    let linked = DOCUMENT_RELS.replace(
        "</Relationships>",
        &format!(r#"<Relationship Id="rId2" Type="{numbering}" Target="lists/numbering.xml"/></Relationships>"#),
    );
    assert_eq!(patch("word/lists/numbering.xml", &linked), None);
    assert!(
        patch("word/lists/numbering.xml", DOCUMENT_RELS)
            .unwrap()
            .contains(r#"Target="lists/numbering.xml""#)
    );
    assert!(
        patch("lists/numbering.xml", DOCUMENT_RELS)
            .unwrap()
            .contains(r#"Target="/lists/numbering.xml""#)
    );
}

#[test]
fn an_existing_unlinked_numbering_part_gets_linked() {
    let doc = open(&p("00000001", "Lists"));
    listed(&doc);
    let patch = doc
        .patch_numbering_parts(
            "word/document.xml",
            "word/numbering.xml",
            Some(NUMBERING),
            CONTENT_TYPES,
            Some(DOCUMENT_RELS),
        )
        .unwrap()
        .unwrap();
    assert!(
        patch
            .content_types
            .unwrap()
            .contains(r#"PartName="/word/numbering.xml""#)
    );
    assert!(
        patch
            .relationships
            .unwrap()
            .contains(r#"Target="numbering.xml""#)
    );
}

#[test]
fn the_numbering_part_comes_from_the_documents_relationships() {
    let numbering = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
    let rels = |relationship: &str| {
        DOCUMENT_RELS.replace(
            "</Relationships>",
            &format!("{relationship}</Relationships>"),
        )
    };
    assert_eq!(
        docx_edit::numbering_part_path("word/document.xml", None),
        "word/numbering.xml"
    );
    assert_eq!(
        docx_edit::numbering_part_path(
            "word/document.xml",
            Some(&rels(&format!(
                r#"<Relationship Id='rId2' Type = '{numbering}' Target = '../lists/numbering.xml'/>"#
            )))
        ),
        "lists/numbering.xml"
    );
    assert_eq!(
        docx_edit::numbering_part_path(
            "word/document.xml",
            Some(&rels(&format!(
                r#"<Relationship Id="rId2" Type="{numbering}" Target="https://example.com/n.xml" TargetMode="External"/>"#
            )))
        ),
        "word/numbering.xml"
    );
}

#[test]
fn edit_table_grows_and_shrinks_the_table_a_cell_sits_in() {
    let doc = open(&format!(
        "{}{}{}",
        p("00000001", "Heading"),
        table("only"),
        p("00000002", "Next"),
    ));
    let rows = |doc: &EditingDoc| match doc
        .table_payload(&docx_edit::TableLocator::new("body", 0))
        .unwrap()
        .get("rows")
    {
        Some(yrs::Any::Array(rows)) => rows.len(),
        other => panic!("table without rows: {other:?}"),
    };
    let a_cell = |doc: &EditingDoc| {
        let story = cell_stories(doc)[0].clone();
        let para_id = read(doc, &story)[0].para_id.clone();
        ParagraphTarget { story, para_id }
    };

    // A body paragraph is not in a cell, so it names no table.
    let missing = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: body("00000002"),
            action: TableAction::InsertRow {
                below: true,
                cells: Vec::new(),
            },
        }],
    );
    assert_eq!(missing.failure.code, EditFailureCode::MissingTarget);

    let before = rows(&doc);
    let grown = apply(
        &doc,
        vec![EditOperation::EditTable {
            target: a_cell(&doc),
            action: TableAction::InsertRow {
                below: true,
                cells: Vec::new(),
            },
        }],
    );
    assert_eq!(rows(&doc), before + 1);
    // The new row's cells come back as targets to write into.
    let new_cells = grown.receipts[0]
        .table
        .as_ref()
        .expect("the new row's cells")
        .cells
        .concat();
    assert_eq!(new_cells.len(), 1);
    assert!(
        texts(&doc, &new_cells[0].story)
            .iter()
            .all(String::is_empty)
    );

    apply(
        &doc,
        vec![EditOperation::EditTable {
            target: new_cells[0].clone(),
            action: TableAction::DeleteRow,
        }],
    );
    assert_eq!(rows(&doc), before);
    assert_eq!(texts(&doc, "body"), ["Heading", "Next"]);
    assert_eq!(tables(&doc), 1);
}

/// Every cell story of the body's first table, row by row.
/// The border the save path reads off `side` of the table's first cell.
fn border_side(doc: &EditingDoc, side: &str) -> docx_parse::borders::BorderSpec {
    cell_border_side(doc, 0, 0, side).expect("a border the save path accepts")
}

/// The border the save path reads off `side` of the cell at `row`, `cell`,
/// or None where that cell has none.
fn cell_border_side(
    doc: &EditingDoc,
    row: usize,
    cell: usize,
    side: &str,
) -> Option<docx_parse::borders::BorderSpec> {
    let payload = doc
        .table_payload(&docx_edit::TableLocator::new("body", 0))
        .expect("the table");
    let mut json = String::new();
    yrs::Any::from(std::collections::HashMap::from_iter(payload)).to_json(&mut json);
    let value: serde_json::Value = serde_json::from_str(&json).expect("the payload");
    serde_json::from_value(value["rows"][row]["cells"][cell]["tcPr"]["borders"][side].clone()).ok()
}

fn cell_stories(doc: &EditingDoc) -> Vec<String> {
    table_cell_stories(doc, 0)
}

/// The cell stories of the body's table at `index`, row by row.
fn table_cell_stories(doc: &EditingDoc, index: u32) -> Vec<String> {
    let payload = doc
        .table_payload(&docx_edit::TableLocator::new("body", index))
        .unwrap();
    let Some(yrs::Any::Array(rows)) = payload.get("rows") else {
        panic!("table without rows: {payload:?}");
    };
    rows.iter()
        .flat_map(|row| {
            let yrs::Any::Map(row) = row else {
                panic!("row is not a map: {row:?}");
            };
            let Some(yrs::Any::Array(cells)) = row.get("cells") else {
                panic!("row without cells: {row:?}");
            };
            cells
                .iter()
                .map(|cell| match cell {
                    yrs::Any::Map(cell) => match cell.get("story") {
                        Some(yrs::Any::String(story)) => story.to_string(),
                        other => panic!("cell without story: {other:?}"),
                    },
                    other => panic!("cell is not a map: {other:?}"),
                })
                .collect::<Vec<_>>()
        })
        .collect()
}

#[test]
fn edit_table_leaves_the_document_laid_out() {
    let bytes = package(
        &format!(
            "{}{}{}",
            p("00000001", "Heading"),
            table("only"),
            p("00000002", "Next"),
        ),
        None,
    );
    let (engine, request) = fixture::laid_out(&bytes, 9001);
    let doc = engine.doc();
    let story = cell_stories(doc)[0].clone();
    let para_id = read(doc, &story)[0].para_id.clone();
    // The row's values travel with the action, so one batch both makes and fills it.
    let grown = apply(
        doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::InsertRow {
                below: true,
                cells: vec![cell("Sprocket")],
            },
        }],
    );
    let made = grown.receipts[0]
        .table
        .as_ref()
        .expect("the new row's cells")
        .cells
        .concat();
    assert_eq!(texts(doc, &made[0].story), ["Sprocket"]);
    engine
        .layout_document_with_regions_retained_json(&request)
        .expect("the table's new row lays out");
    engine
        .export_structured_with_pages(&docx_edit::structured::PageExportOptions::new(
            docx_edit::structured::RevisionView::Markup,
        ))
        .expect("the editor can read the body back");
}

#[test]
fn borders_reach_every_edge_of_the_cell() {
    let doc = open(&format!("{}{}", p("00000001", "Heading"), table("only")));
    let story = cell_stories(&doc)[0].clone();
    let para_id = read(&doc, &story)[0].para_id.clone();
    apply(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::SetCellBorders {
                through: None,
                style: "single".to_owned(),
                color: Some("FF0000".to_owned()),
                size: Some(8),
            },
        }],
    );
    let payload = format!(
        "{:?}",
        doc.table_payload(&docx_edit::TableLocator::new("body", 0))
            .unwrap()
    );
    for side in ["top", "bottom", "left", "right"] {
        assert!(
            payload.contains(&format!("\"{side}\": Map(")),
            "{side} border: {payload}"
        );
    }
    let border = border_side(&doc, "top");
    assert_eq!(border.style, "single");
    assert_eq!(
        border.color.and_then(|color| color.rgb),
        Some("FF0000".to_owned())
    );
    assert_eq!(border.size, Some(8.0));
}

#[test]
fn a_new_row_is_listed_among_the_table_cells() {
    let bytes = package(
        &format!("{}{}", p("00000001", "Heading"), table("only")),
        None,
    );
    let (engine, _request) = fixture::laid_out(&bytes, 9001);
    let doc = engine.doc();
    let story = cell_stories(doc)[0].clone();
    let para_id = read(doc, &story)[0].para_id.clone();
    apply(
        doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::InsertRow {
                below: true,
                cells: vec![cell("Sprocket")],
            },
        }],
    );
    let listed = cell_stories(doc);
    let found: Vec<String> = listed
        .iter()
        .flat_map(|story| texts(doc, story))
        .filter(|text| text == "Sprocket")
        .collect();
    assert_eq!(found, ["Sprocket"], "listed cells: {listed:?}");
}

#[test]
fn a_table_outline_leaves_the_lines_between_its_cells() {
    let bytes = package(
        &format!("{}{}", p("00000001", "Heading"), table("only")),
        None,
    );
    let (engine, _request) = fixture::laid_out(&bytes, 9001);
    let doc = engine.doc();
    let story = cell_stories(doc)[0].clone();
    let para_id = read(doc, &story)[0].para_id.clone();
    apply(
        doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::SetTableBorders {
                style: "double".to_owned(),
                color: Some("FF0000".to_owned()),
                size: Some(8),
            },
        }],
    );
    let payload = format!(
        "{:?}",
        doc.table_payload(&docx_edit::TableLocator::new("body", 0))
            .expect("the table")
    );
    let border = border_side(doc, "top");
    assert_eq!(border.style, "double");
    assert_eq!(
        border.color.and_then(|color| color.rgb),
        Some("FF0000".to_owned())
    );
    // The inside keys are left out, so a cell's inner edges keep what they had.
    assert!(!payload.contains("insideH"), "{payload}");
}

#[test]
fn a_column_insert_refuses_a_row_pending_deletion() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("first")], vec![cell("going")], vec![cell("last")]],
        )],
    );
    let stories = cell_stories(&doc);
    let first = stories[0].clone();
    let para_id = read(&doc, &first)[0].para_id.clone();
    doc.delete_row(
        &EditCtx::local("A", "2026-01-01T00:00:00Z").suggesting(),
        &TableRange::cell(CellLoc::new("body", 0, 1, 0)),
    )
    .unwrap();
    // The new column authors a cell in every row, the pending one included;
    // accepting its deletion would take that value and shift the rest.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: first,
                para_id,
            },
            action: TableAction::InsertColumn {
                cells: vec![cell("a"), cell("b"), cell("c")],
                after: true,
            },
        }],
    );
    assert_eq!(
        refused.failure.code,
        EditFailureCode::TrackedRevisionConflict
    );
    assert_eq!(cell_stories(&doc).len(), 3, "the table is unchanged");
}

#[test]
fn a_merge_refuses_a_through_paragraph_the_cell_does_not_hold() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![
                vec![cell("one"), cell("two")],
                vec![cell("three"), cell("four")],
            ],
        )],
    );
    let stories = cell_stories(&doc);
    let (survivor, far) = (stories[0].clone(), stories[3].clone());
    let para_id = read(&doc, &survivor)[0].para_id.clone();
    // The story is real and in the same table, but holds no such paragraph.
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget {
                story: survivor,
                para_id,
            },
            action: TableAction::MergeCells {
                through: ParagraphTarget {
                    story: far,
                    para_id: "FFFFFFFF".to_owned(),
                },
            },
        }],
    );
    assert_eq!(cell_stories(&doc).len(), 4, "the table is unchanged");
    assert_ne!(refused.failure.code, EditFailureCode::LimitExceeded);
}

#[test]
fn a_split_with_no_rows_is_refused_rather_than_failing() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", "Heading"),
        p("00000002", "Next")
    ));
    apply(
        &doc,
        vec![insert_table(
            "00000002",
            TargetEdge::Start,
            vec![vec![cell("only")]],
        )],
    );
    let story = cell_stories(&doc)[0].clone();
    let para_id = read(&doc, &story)[0].para_id.clone();
    let refused = refuse(
        &doc,
        vec![EditOperation::EditTable {
            target: ParagraphTarget { story, para_id },
            action: TableAction::SplitCell {
                rows: 0,
                columns: 1,
            },
        }],
    );
    assert_eq!(refused.failure.code, EditFailureCode::InvalidStep);
}
