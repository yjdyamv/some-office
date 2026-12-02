//! End-to-end checks against real files: our own WPS-written samples plus, when
//! present, the Microsoft-authored files shipped with Office.
//!
//! Every test skips silently when the file is missing, so the suite still works
//! on a machine without Office installed.

use std::path::PathBuf;

fn sample(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../samples")
        .join(name)
}

fn office16(rel: &str) -> PathBuf {
    PathBuf::from(r"C:\Program Files\Microsoft Office\root\Office16").join(rel)
}

/// The snippet from docs/README.md: one entry point for all three formats.
fn read_any(path: &std::path::Path) -> Result<String, Box<dyn std::error::Error>> {
    let bytes = std::fs::read(path)?;
    let cfb = office_cfb::Cfb::parse(bytes.clone())?;
    if cfb.stream("WordDocument").is_ok() {
        Ok(office_doc::parse(&bytes)?.plain_text())
    } else if cfb.stream("Workbook").is_ok() || cfb.stream("Book").is_ok() {
        Ok(office_xls::parse(&bytes)?.plain_text())
    } else {
        let doc = cfb.stream("PowerPoint Document")?;
        let user = cfb.stream("Current User").ok();
        Ok(office_ppt::parse_stream(&doc, user.as_deref())?.plain_text())
    }
}

#[test]
fn doc_sample_roundtrips() {
    let p = sample("hello.doc");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    assert_eq!(doc.fib.n_fib, 0x00C1);
    assert_eq!(doc.fib.table_stream, "0Table");
    assert_eq!(doc.fib.ccp_text, 82);
    assert_eq!(doc.pieces.len(), 1);
    assert!(!doc.pieces[0].compressed, "hello.doc stores UTF-16");
    let text = doc.plain_text();
    assert!(text.contains("HELLO-DOC-001"), "{text}");
    assert!(text.contains("中文测试 Ω≈ç√"), "{text}");
    assert!(text.contains("END-MARKER-42"), "{text}");
}

#[test]
fn xls_sample_cells_and_formula_cache() {
    use office_xls::CellValue;

    let p = sample("hello.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    assert_eq!(wb.biff_version, 0x0600);
    assert_eq!(wb.sst.len(), 3);

    let data = wb.sheet("Data").expect("Data sheet");
    let a1 = data.cells.iter().find(|c| (c.row, c.col) == (0, 0)).unwrap();
    assert_eq!(a1.value, CellValue::Text("HELLO-XLS-001".into()));
    let a3 = data.cells.iter().find(|c| (c.row, c.col) == (2, 0)).unwrap();
    assert_eq!(a3.value, CellValue::Number(1234.5));
    let b3 = data.cells.iter().find(|c| (c.row, c.col) == (2, 1)).unwrap();
    match &b3.value {
        CellValue::Formula { cached, .. } => {
            assert_eq!(*cached, office_xls::CachedValue::Number(3.0))
        }
        other => panic!("B3 should be a formula, got {other:?}"),
    }
    // BOUNDSHEET order is tab order, not physical order.
    assert_eq!(wb.sheets[0].name, "Sheet2");
    assert_eq!(wb.sheets[1].name, "Data");
}

#[test]
fn ppt_sample_slides_in_persist_order() {
    use office_ppt::TextKind;

    let p = sample("hello.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let data = cfb.stream("PowerPoint Document").unwrap();
    let user = cfb.stream("Current User").ok();
    let deck = office_ppt::parse_stream(&data, user.as_deref()).unwrap();

    assert!(deck.ordered_by_persist_directory);
    assert_eq!(deck.slides.len(), 2);
    assert_eq!(deck.slides[0].texts[0].kind, TextKind::Title);
    assert_eq!(deck.slides[0].texts[0].text, "HELLO-PPT-001");
    assert_eq!(deck.slides[1].texts[0].text, "Second slide");
    assert!(deck.plain_text().contains("中文幻灯片内容"));
}

#[test]
fn read_any_handles_all_three() {
    for name in ["hello.doc", "hello.xls", "hello.ppt"] {
        let p = sample(name);
        if !p.exists() {
            continue;
        }
        let text = read_any(&p).unwrap_or_else(|e| panic!("{name}: {e}"));
        assert!(!text.trim().is_empty(), "{name} produced no text");
    }
}

#[test]
fn microsoft_word_template() {
    let p = office16(r"2052\PROTTPLN.DOC");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    // Microsoft writes this one with the 1Table stream, WPS uses 0Table.
    assert_eq!(doc.fib.table_stream, "1Table");
    assert!(doc.plain_text().contains("权限"), "{}", doc.plain_text());
}

#[test]
fn microsoft_excel_samples() {
    let p = office16(r"SAMPLES\SOLVSAMP.XLS");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    assert_eq!(wb.sheets.len(), 6);
    assert!(wb.sst.len() > 100, "sst={}", wb.sst.len());
    let mix = wb.sheet("Product Mix").unwrap();
    assert!(mix.cells.len() > 50);
}

#[test]
fn microsoft_powerpoint_template() {
    let p = office16(r"2052\PROTTPLN.PPT");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let data = cfb.stream("PowerPoint Document").unwrap();
    let user = cfb.stream("Current User").ok();
    let deck = office_ppt::parse_stream(&data, user.as_deref()).unwrap();
    assert_eq!(deck.slides.len(), 1);
    assert!(deck.ordered_by_persist_directory);
}

// --- formatting, formulas, stories, pictures -------------------------------

#[test]
fn doc_character_formatting_survives_the_fkp_walk() {
    let p = sample("formatted.doc");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    let paras = doc.paragraphs_rich();
    assert_eq!(paras.len(), 5, "five paragraphs, the trailing mark dropped");

    let first = &paras[0];
    assert_eq!(first.text, "Bold red heading");
    let run = first.runs.first().expect("a formatted run");
    assert_eq!(run.props.bold, Some(true));
    assert_eq!(run.props.size_half_points, Some(36)); // 18 pt
    assert_eq!(run.props.color, Some(0x0000_00FF)); // RGB(255,0,0) as 0x00BBGGRR

    let second = &paras[1];
    assert!(second
        .runs
        .iter()
        .any(|r| r.props.italic == Some(true) && r.props.underline == Some(1)));
    // The "mixed " span is bold on top of italic+underline.
    assert!(second
        .runs
        .iter()
        .any(|r| r.props.bold == Some(true)
            && r.props.italic == Some(true)
            && r.text(&second.text) == "mixed "));

    // Paragraph properties live in the PAPX page: one run per paragraph mark.
    // Every run must have its *own* `BX`, which is a 13-byte entry — reading
    // the offset array with a stride of 1 gives every run the first run's
    // properties and silently loses all of these.
    assert_eq!(doc.para_runs.len(), 6);
    let paras = doc.paragraphs_rich();
    assert_eq!(paras.len(), 5);
    assert_eq!(paras[2].text, "Centered paragraph");
    assert_eq!(paras[2].props.justify, Some(1), "paragraph 3 is centred");
    assert_eq!(paras[3].text, "Indented paragraph");
    assert_eq!(paras[3].props.dxa_left, Some(720), "0.5 inch left indent");
    assert_eq!(paras[3].props.dxa_left_first, Some(360));
}

#[test]
fn doc_style_names_come_from_the_style_sheet() {
    let p = sample("formatted.doc");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let doc = office_doc::parse(&bytes).unwrap();
    // The style sheet is `cstd` `STD` records; Word omits the definition of a
    // built-in style that is still at its default, so only some have names.
    assert_eq!(doc.styles.len(), 15);
    // The style itself carries properties: WPS stores the paragraph
    // justification and the body size in `STD.grupe`, not in the `PAPX`.
    let body = doc.style_props(0).expect("style 0");
    assert_eq!(body.para.justify, Some(3), "正文 is justified");
    assert_eq!(body.char.size_half_points, Some(21), "正文 is 10.5 pt");
    assert_eq!(doc.style_name(0), Some("正文"));
    assert_eq!(doc.style_name(10), Some("默认段落字体"));
    assert_eq!(doc.style_name(11), Some("普通表格"));
    assert_eq!(doc.style_name(1), None);
    // Every paragraph of the sample uses the default paragraph style.
    let paras = doc.paragraphs_rich();
    assert_eq!(paras.len(), 5);
    for para in &paras {
        assert_eq!(para.style_name.as_deref(), Some("正文"), "{:?}", para.text);
    }
}

#[test]
fn microsoft_word_style_sheet_is_parsed_too() {
    let p = office16(r"2052\PROTTPLN.DOC");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    assert_eq!(doc.style_name(0), Some("Normal"));
    assert_eq!(doc.style_name(10), Some("Default Paragraph Font"));
    assert_eq!(doc.style_name(16), Some("Table Grid"));
    assert_eq!(doc.style_name(17), Some("Balloon Text"));
}

/// A style's own property block opens with its `istd`; Word's
/// `samples/ms/styles.doc` carries `标题 6` in bold and `标题` at 28 pt, and
/// both only appear when that prefix is skipped.
#[test]
fn microsoft_word_styles_carry_their_own_properties() {
    let p = sample(r"ms\styles.doc");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    assert_eq!(doc.style_name(6), Some("标题 6"));
    assert_eq!(doc.style_props(6).unwrap().char.bold, Some(true), "标题 6 is bold");
    assert_eq!(doc.style_name(24), Some("标题"));
    let title = doc.style_props(24).unwrap();
    assert_eq!(title.para.justify, Some(1), "标题 is centred");
    assert_eq!(title.char.size_half_points, Some(56), "标题 is 28 pt");
}

#[test]
fn doc_text_stream_splits_into_stories() {
    let p = sample("stories.doc");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    assert_eq!(doc.fib.ccp_counts[0..3], [57, 19, 33]);
    let kinds: Vec<&str> = doc.stories().iter().map(|(k, _)| k.name()).collect();
    assert_eq!(kinds, ["main", "footnote", "header"]);
    assert!(doc.story(office_doc::Story::Header).contains("HEADER-MARK-11"));
}

#[test]
fn xls_formulas_and_number_formats() {
    let p = sample("formulas.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    let f = wb.sheet("F").expect("sheet F");
    let formula = |row: u16| {
        f.cells
            .iter()
            .find(|c| c.row == row && c.col == 1)
            .and_then(|c| match &c.value {
                office_xls::CellValue::Formula { text, .. } => Some(text.clone()),
                _ => None,
            })
            .unwrap_or_default()
    };
    assert_eq!(formula(0), "A1+A2");
    assert_eq!(formula(2), "SUM(A1:A2)");
    assert_eq!(formula(5), r#"IF(A1>5,"big","small")"#);
    assert_eq!(formula(11), "ROUND(A3,1)");
    assert_eq!(formula(12), "SUM(A1:A2)*2");
    assert_eq!(formula(14), "A1<>A2");
    // A cross-sheet reference in column C: =SUM(G!A1,3)
    let c2 = f.cells.iter().find(|c| c.row == 1 && c.col == 2).unwrap();
    assert_eq!(wb.formula_text(c2), Some("SUM(G!A1,3)"));

    let a3 = f.cells.iter().find(|c| c.row == 2 && c.col == 0).unwrap();
    assert_eq!(wb.cell_text(a3), "1234.57"); // number format "0.00"
    let a5 = f.cells.iter().find(|c| c.row == 4 && c.col == 0).unwrap();
    assert_eq!(wb.cell_text(a5), "2024-03-05"); // "yyyy-mm-dd"
}

#[test]
fn ppt_pictures_are_extracted_from_the_pictures_stream() {
    let p = sample("image.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let pics = office_ppt::pictures(&cfb.stream("Pictures").unwrap());
    assert_eq!(pics.len(), 1);
    assert_eq!(pics[0].index, 1);
    assert_eq!(pics[0].kind, office_ppt::PictureKind::Png);
    assert!(pics[0].data.starts_with(&[0x89, b'P', b'N', b'G']));

    let deck = office_ppt::parse_stream(
        &cfb.stream("PowerPoint Document").unwrap(),
        cfb.stream("Current User").ok().as_deref(),
    )
    .unwrap();
    assert_eq!(deck.slides[0].pictures, [1]); // the pib property points at picture 1
}

#[test]
fn encrypted_files_open_only_with_the_right_password() {
    let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples");

    // .doc — legacy RC4 v1.1, header in the table stream.
    let doc_path = format!("{dir}/encrypted.doc");
    if let Ok(bytes) = std::fs::read(&doc_path) {
        assert!(office_doc::parse(&bytes).is_err(), "must not parse without a password");
        assert!(
            office_doc::parse_with_password(&bytes, "wrong").is_err(),
            "a wrong password must be rejected"
        );
        let doc = office_doc::parse_with_password(&bytes, "secret123").expect("decrypt .doc");
        assert!(doc.plain_text().contains("ENCRYPTED-DOC-777"));
        assert_eq!(doc.encryption.as_ref().map(|s| s.name()), Some("RC4 (legacy, v1.1)"));
    }

    // .xls — FILEPASS record, record headers stay in the clear.
    let xls_path = format!("{dir}/encrypted.xls");
    if let Ok(bytes) = std::fs::read(&xls_path) {
        assert!(office_xls::parse(&bytes).is_err(), "must not parse without a password");
        let wb = office_xls::parse_with_password(&bytes, "secret123").expect("decrypt .xls");
        let sheet = &wb.sheets[0];
        assert_eq!(sheet.name, "Secret");
        let text: String = sheet.cells.iter().map(|c| wb.cell_text(c)).collect::<Vec<_>>().join(" ");
        assert!(text.contains("ENCRYPTED-XLS-888"), "text was {text}");
    }

    // .ppt — per-persist-object RC4 CryptoAPI, header in a CryptSession10Container.
    let ppt_path = format!("{dir}/encrypted.ppt");
    if let Ok(bytes) = std::fs::read(&ppt_path) {
        let cfb = office_cfb::Cfb::parse(bytes).expect("cfb");
        let stream = cfb.stream("PowerPoint Document").expect("stream");
        let user = cfb.stream("Current User").ok();
        assert!(office_ppt::parse_stream(&stream, user.as_deref()).is_err());
        let deck =
            office_ppt::parse_stream_with_password(&stream, user.as_deref(), "secret123")
                .expect("decrypt .ppt");
        assert!(deck.plain_text().contains("ENCRYPTED-PPT-999"));
        assert_eq!(deck.encryption.as_ref().map(|s| s.name()), Some("RC4 CryptoAPI (128-bit)"));
    }
}

#[test]
fn doc_pictures_are_extracted_from_the_data_stream() {
    let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/picture.doc");
    let Ok(bytes) = std::fs::read(path) else { return };
    let doc = office_doc::parse(&bytes).expect("parse .doc");
    assert!(!doc.data.is_empty(), "the Data stream must not be empty");

    let pics = doc.pictures();
    assert_eq!(pics.len(), 1, "one inline picture");
    assert_eq!(pics[0].kind, office_blip::PictureKind::Png);
    // The stored bytes are the original file, unchanged.
    let png = std::fs::read(concat!(env!("CARGO_MANIFEST_DIR"), "/../../samples/pixel.png"))
        .expect("pixel.png");
    assert_eq!(pics[0].data, png);
}

#[test]
fn doc_tables_are_read_from_the_cell_marks() {
    let p = sample("table.doc");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let doc = office_doc::parse(&bytes).unwrap();
    let paras = doc.paragraphs_rich();
    // Word ends every cell with 0x07 and every row with one extra 0x07 whose
    // properties carry `sprmPFTtp`.
    assert_eq!(paras.len(), 10);
    assert_eq!(paras[0].text, "Before table.");
    assert_eq!(paras[0].props.in_table, None);
    let cells: Vec<&str> = paras
        .iter()
        .filter(|p| p.props.in_table == Some(true) && p.props.ttp != Some(true))
        .map(|p| p.text.as_str())
        .collect();
    assert_eq!(cells, ["H1", "H2", "H3", "a", "b", "c"]);
    let rows = paras.iter().filter(|p| p.props.ttp == Some(true)).count();
    assert_eq!(rows, 2, "two rows, one terminator each");
    // The row-end paragraph carries `TDefTable`: three ~2841-twip columns.
    let terminator = paras.iter().find(|p| p.props.ttp == Some(true)).unwrap();
    assert_eq!(terminator.props.col_widths, vec![-108, 2732, 5573, 8414]);
    assert_eq!(paras[9].text, "After table.");
    assert_eq!(paras[9].props.in_table, None);
}

#[test]
fn doc_nested_tables_are_paragraphs_one_depth_deeper() {
    let p = sample("ms/table-nested.doc");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let doc = office_doc::parse(&bytes).unwrap();
    // Word writes no container for a nested table: the inner rows are ordinary
    // paragraphs with `sprmPItap` = 2, which is what the reader splits on.
    let depths: Vec<Option<u16>> = doc
        .paragraphs_rich()
        .iter()
        .filter(|p| p.props.in_table == Some(true))
        .map(|p| p.props.itap)
        .collect();
    assert_eq!(depths.iter().filter(|d| **d == Some(2)).count(), 6);
    let tables = doc.tables();
    assert_eq!(tables.len(), 1, "one table at the top level");
    let cell = &tables[0].rows[1].cells[0];
    assert_eq!(cell.tables.len(), 1, "the cell holds one nested table");
    assert_eq!(
        cell.tables[0].text_rows(),
        vec![
            vec!["in-11".to_string(), "in-12".to_string()],
            vec!["in-21".to_string(), "in-22".to_string()],
        ]
    );
}

#[test]
fn ppt_speaker_notes_come_from_the_notes_persist_objects() {
    let p = sample("notes.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let stream = cfb.stream("PowerPoint Document").unwrap();
    let user = cfb.stream("Current User").ok();
    let deck = office_ppt::parse_stream(&stream, user.as_deref()).unwrap();
    assert_eq!(deck.slides.len(), 2);
    assert_eq!(deck.slides[0].texts[0].text, "NOTES-SLIDE-1");
    // Notes are a separate `Notes` persist object listed by the
    // SlideListWithText of instance 2, in slide order.
    assert_eq!(deck.slides[0].notes_plain_text(), "SPEAKER-NOTE-1 hidden text");
    assert_eq!(deck.slides[1].notes_plain_text(), "SPEAKER-NOTE-2 hidden text");
}

#[test]
fn xls_sst_continue_records_survive() {
    let p = sample("longstr.xls");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    let sheet = wb.sheet("Long").unwrap();
    let cell = sheet.cell(0, 0).unwrap();
    let text = wb.cell_text(cell);
    // A 9000-character string cannot fit in one record: BIFF8 continues it in
    // CONTINUE records, each of which repeats the high-byte flag.
    assert_eq!(text.len(), 9000);
    assert!(text.starts_with("ABCDEFGHIJ"));
    assert_eq!(wb.cell_text(sheet.cell(1, 0).unwrap()), "tail-after-continue");
}

#[test]
fn doc_multi_page_text_is_complete() {
    let p = sample("long.doc");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let doc = office_doc::parse(&bytes).unwrap();
    let paras = doc.paragraphs();
    assert_eq!(paras.len(), 60);
    assert!(paras[0].starts_with("Paragraph 1 of the long document."));
    assert!(paras[59].starts_with("Paragraph 60 of the long document."));
    assert_eq!(doc.text.chars().count(), doc.fib.ccp_text as usize);
}

/// `.ppt` character formatting comes from `StyleTextPropAtom`.
///
/// The sample is written by WPS: the title is bold 32 pt red, one four-character
/// run in the body is bold, and the second slide's title is italic.
#[test]
fn ppt_text_formatting_comes_from_the_style_atom() {
    let p = sample("pptfmt.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let doc = cfb.stream("PowerPoint Document").unwrap();
    let user = cfb.stream("Current User").ok();
    let deck = office_ppt::parse_stream(&doc, user.as_deref()).unwrap();
    assert_eq!(deck.slides.len(), 2);

    let title = &deck.slides[0].texts[0];
    assert_eq!(title.kind, office_ppt::TextKind::Title);
    assert_eq!(title.text, "FMT-TITLE");
    assert_eq!(title.format.bold, Some(true));
    assert_eq!(title.format.size, Some(32));
    assert_eq!(title.format.colour, Some((0xFF, 0x00, 0x00)));
    assert_eq!(title.format.align, Some(1), "centred title");

    // The body is split at the bold run.
    let body: Vec<&office_ppt::TextRun> = deck.slides[0]
        .texts
        .iter()
        .filter(|r| r.kind == office_ppt::TextKind::Body)
        .collect();
    let bold = body
        .iter()
        .find(|r| r.format.bold == Some(true))
        .expect("one bold run in the body");
    assert_eq!(bold.text, "BOLD");

    // Formatting splits the body into three runs, but they are one paragraph.
    assert_eq!(deck.slides[0].paragraphs()[1], "plain then BOLD run");

    let second = &deck.slides[1].texts[0];
    assert_eq!(second.text, "FMT-2");
    assert_eq!(second.format.italic, Some(true));
    assert_eq!(second.format.size, Some(60));
}

/// A deck written by real Microsoft PowerPoint, not WPS.
///
/// `samples/你好.ppt` has a 60 pt red centred title and a 24 pt subtitle; it is
/// the file that confirmed the `StyleTextPropAtom` layout in the first place.
#[test]
fn microsoft_powerpoint_text_formatting() {
    let p = sample("你好.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let doc = cfb.stream("PowerPoint Document").unwrap();
    let user = cfb.stream("Current User").ok();
    let deck = office_ppt::parse_stream(&doc, user.as_deref()).unwrap();
    assert_eq!(deck.slides.len(), 1);
    let title = &deck.slides[0].texts[0];
    assert_eq!(title.text, "你好");
    assert_eq!(title.format.size, Some(60));
    assert_eq!(title.format.colour, Some((0xFF, 0x00, 0x00)));
    assert_eq!(title.format.align, Some(1));
    let sub = &deck.slides[0].texts[1];
    assert_eq!(sub.text, "这是副标题");
    assert_eq!(sub.format.size, Some(24));
}

/// The master's `TextMasterStyleAtom`s give the placeholder defaults: a
/// Microsoft deck says 44 pt for the title and a 28/24/20/18 ladder for body
/// text, which is what PowerPoint shows before any run states its own size.
#[test]
fn ppt_master_styles_are_parsed() {
    let p = sample("你好.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let doc = cfb.stream("PowerPoint Document").unwrap();
    let user = cfb.stream("Current User").ok();
    let deck = office_ppt::parse_stream(&doc, user.as_deref()).unwrap();

    let title = deck
        .master_styles
        .get(&office_ppt::TextKind::Title)
        .expect("title master style");
    assert_eq!(title[0].size, Some(44));
    assert_eq!(title[0].colour, Some((0, 0, 0)));

    let body = deck
        .master_styles
        .get(&office_ppt::TextKind::Body)
        .expect("body master style");
    let sizes: Vec<Option<u16>> = body.iter().take(4).map(|f| f.size).collect();
    assert_eq!(sizes, vec![Some(28), Some(24), Some(20), Some(18)]);

    // What the run states itself wins over the master.
    assert_eq!(deck.slides[0].texts[0].format.size, Some(60));
}

/// A run that states no size inherits it from the master's body level 0.
#[test]
fn ppt_runs_inherit_the_master_size() {
    let p = sample("hello.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let doc = cfb.stream("PowerPoint Document").unwrap();
    let user = cfb.stream("Current User").ok();
    let deck = office_ppt::parse_stream(&doc, user.as_deref()).unwrap();
    let master = deck
        .master_styles
        .get(&office_ppt::TextKind::Body)
        .expect("body master style");
    let default_size = master[0].size.expect("master body size");
    let second = deck.slides[1]
        .texts
        .iter()
        .find(|r| r.kind == office_ppt::TextKind::Body)
        .expect("body run on slide 2");
    assert_eq!(second.format.size, Some(default_size));
}

// ---------------------------------------------------------------------------
// Files written by *Microsoft* Office (see tools/ms_samples.ps1), which pin the
// parts of each format that WPS gets wrong or never exercises.
// ---------------------------------------------------------------------------

fn ms_sample(name: &str) -> PathBuf {
    sample("ms").join(name)
}

/// Excel 95 really does write BIFF5 when asked for `xlExcel9795` — this file is
/// the only real BIFF5 workbook the reader has ever seen.
#[test]
fn microsoft_excel95_is_biff5() {
    let p = ms_sample("excel95.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    assert_eq!(wb.biff_version, 0x0500);
    let sheet = wb.sheet("Old").expect("sheet Old");
    assert!(sheet.cells.iter().any(|c| matches!(
        &c.value,
        office_xls::CellValue::Text(t) if t == "BIFF5-TEXT"
    )));
    // BIFF5 keeps the column in one byte and the relative flags in the row word.
    assert!(wb
        .sheets
        .iter()
        .flat_map(|s| &s.cells)
        .any(|c| wb.formula_text(c) == Some("A2*2")));
}

/// A write-protected Excel 95 workbook is XOR-obfuscated, not RC4-encrypted.
#[test]
fn microsoft_xor_workbook_opens_with_the_password() {
    let p = ms_sample("xor.xls");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    assert!(office_xls::parse(&bytes).is_err(), "must refuse without a password");
    assert!(office_xls::parse_with_password(&bytes, "wrong").is_err());
    let wb = office_xls::parse_with_password(&bytes, "secret123").expect("xor workbook");
    assert_eq!(wb.encryption.as_ref().map(|s| s.name()), Some("XOR obfuscation"));
    assert_eq!(wb.sheets[0].name, "Xor");
    assert!(wb
        .sheets[0]
        .cells
        .iter()
        .any(|c| matches!(&c.value, office_xls::CellValue::Text(t) if t == "XOR-SECRET")));
}

/// Word 97 with a password written by Microsoft uses RC4 CryptoAPI at 128 bits,
/// so the CryptoAPI key schedule is now checked against a Microsoft header.
#[test]
fn microsoft_cryptoapi_document_opens() {
    let p = ms_sample("locked.doc");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    assert!(office_doc::parse(&bytes).is_err());
    let doc = office_doc::parse_with_password(&bytes, "secret123").expect("locked doc");
    assert_eq!(
        doc.encryption.as_ref().map(|s| s.name()),
        Some("RC4 CryptoAPI (128-bit)")
    );
    assert!(doc.plain_text().contains("MS-LOCKED-DOC-777"));
}

/// One pass over the plain Microsoft-written files: text, formulas, notes.
#[test]
fn microsoft_written_samples_parse() {
    let doc = ms_sample("hello.doc");
    if doc.exists() {
        let d = office_doc::parse(&std::fs::read(&doc).unwrap()).unwrap();
        assert_eq!(d.fib.table_stream, "1Table");
        assert!(d.plain_text().contains("MS-DOC-001"));
    }
    let xls = ms_sample("formulas.xls");
    if xls.exists() {
        let wb = office_xls::parse(&std::fs::read(&xls).unwrap()).unwrap();
        let sheet = wb.sheet("F").expect("sheet F");
        let texts: Vec<&str> = sheet
            .cells
            .iter()
            .filter_map(|c| wb.formula_text(c))
            .collect();
        for want in [
            "A1+A2",
            "A1*A2",
            "SUM(A1:A2)",
            "IF(A1>5,\"big\",\"small\")",
            "ROUND(A3,1)",
            "SUM(A1:A2)*2",
            "G!A1",
            "SUM(G!A1,3)",
        ] {
            assert!(texts.contains(&want), "missing {want} in {texts:?}");
        }
    }
    let ppt = ms_sample("formatted.ppt");
    if ppt.exists() {
        let bytes = std::fs::read(&ppt).unwrap();
        let cfb = office_cfb::Cfb::parse(bytes).unwrap();
        let doc = cfb.stream("PowerPoint Document").unwrap();
        let user = cfb.stream("Current User").ok();
        let deck = office_ppt::parse_stream(&doc, user.as_deref()).unwrap();
        assert_eq!(deck.slides.len(), 2);
        assert!(deck.slides.iter().any(|s| !s.notes.is_empty()));
        assert!(deck.slides.iter().any(|s| !s.pictures.is_empty()));
    }
}

/// Microsoft-written `.doc` puts the piece offset in `fc` **unhalved** for
/// compressed text (`0x40001000` where WPS writes `0x800`) and writes every
/// bold run as `ToggleOperand 0x81`. Both used to lose all formatting and the
/// whole table, so this test pins the rendering.
#[test]
fn microsoft_document_formatting_and_tables() {
    let p = ms_sample("formatted.doc");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    let paras = doc.paragraphs_rich();

    let heading = &paras[0];
    assert!(heading.text.ends_with("Bold red heading"), "{}", heading.text);
    let span = heading.runs.last().expect("a run over the heading text");
    assert_eq!(span.props.bold, Some(true));
    assert_eq!(span.props.size_half_points, Some(36));
    assert_eq!(span.props.color, Some(0x0000_00FF));

    assert_eq!(paras[1].runs[0].props.italic, Some(true));
    assert_eq!(paras[1].runs[0].props.underline, Some(1));
    assert_eq!(paras[2].props.justify, Some(1));

    let cells: Vec<&str> = paras
        .iter()
        .filter(|p| p.props.in_table == Some(true) && p.props.ttp != Some(true))
        .map(|p| p.text.as_str())
        .collect();
    assert_eq!(cells, ["H1", "H2", "H3", "a", "b", "c"]);
    let rows: Vec<&office_doc::fmt::Paragraph> = paras
        .iter()
        .filter(|p| p.props.ttp == Some(true))
        .collect();
    assert_eq!(rows.len(), 2);
    assert_eq!(rows[0].props.col_widths.len(), 4);
}

/// A chart substream states its type by *which record is present*, not by a
/// field (MS-XLS 2.2.3.4): `Line` 0x1018, `Pie` 0x1019 with `pcDonut`,
/// `Bar` 0x1017 with `fTranspose`, `Scatter` 0x101B (Excel 2016) or 0x103A
/// (older writers). Verified against Excel writing five known `ChartType` values.
#[test]
fn microsoft_charts_are_typed_from_their_records() {
    let p = ms_sample("charts.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    let kinds: Vec<&str> = wb.charts.iter().map(|c| c.kind_name()).collect();
    // BOUNDSHEET order when Excel saved: Scatter, Bar, Pie, Column, Line.
    assert_eq!(kinds, ["scatter", "bar", "pie", "column", "line"]);
    for c in &wb.charts {
        assert_eq!(c.series, ["Sales"]);
        assert!(c.title.as_deref().is_some_and(|t| t.starts_with("T-")));
    }
}

/// Excel stores no legend position field: the preset is the *geometry* of the
/// legend's frame inside the chart area's frame. Verified against a donor built
/// by driving `Legend.Position` through COM, one chart per preset.
#[test]
fn microsoft_legends_sit_where_their_frames_put_them() {
    let p = ms_sample("chart-legends.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    let positions: Vec<&str> =
        wb.charts.iter().map(|c| c.legend_pos.map(|p| p.name()).unwrap_or("-")).collect();
    // The first chart is the one COM created with the legend where Excel puts it
    // (right); the rest carry the titles "LEG-<position>".
    assert_eq!(positions, ["right", "corner", "bottom", "top", "left", "right"]);
    let titled: Vec<(&str, &str)> = wb
        .charts
        .iter()
        .filter_map(|c| {
            let title = c.title.as_deref()?.strip_prefix("LEG-")?;
            Some((title, c.legend_pos?.name()))
        })
        .collect();
    assert_eq!(
        titled,
        [
            ("corner", "corner"),
            ("bottom", "bottom"),
            ("top", "top"),
            ("left", "left"),
            ("right", "right")
        ]
    );
}

/// A chart can carry its numbers instead of pointing at cells: Excel then
/// writes the trailing `DataFormat` group (`0x0200`, `0x0204` labels, `0x0203`
/// values, `0x1065` switching). A donor built by assigning `Series.Values` an
/// array — never a range — is the only way to see that shape (§33.11).
#[test]
fn microsoft_charts_can_cache_their_own_numbers() {
    let p = ms_sample("chart-array.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    let chart = wb.charts.first().expect("one chart");
    assert!(chart.values.is_none(), "no cell range is named");
    assert_eq!(chart.inline_values, [5.0, 15.0, 25.0, 35.0]);
    assert_eq!(chart.inline_categories, ["alpha", "beta", "gamma", "delta"]);
    assert!(chart.summary().contains("values=[5,15,25,35]"));
}

/// A shared string can carry several fonts inside it (`fRichSt`): the `SST`
/// keeps one `(ich, ifnt)` pair per change of font, and the cell must expose the
/// fonts it names (`docs/xls.md` §36).
#[test]
fn xls_rich_text_runs() {
    // Excel's own file: "plain BOLD tail" changes font at 6 and 10, "big red"
    // at 3.
    let bytes = std::fs::read(sample("ms/rich.xls")).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    let ichs: Vec<u16> = wb.sst_runs[0].iter().map(|(ich, _)| *ich).collect();
    assert_eq!(ichs, vec![6, 10, 11]);
    let cell = wb.sheets[0]
        .cells
        .iter()
        .find(|c| matches!(&c.value, office_xls::CellValue::Text(t) if t == "plain BOLD tail"))
        .expect("the rich cell");
    let runs = cell.runs.as_ref().expect("runs read back");
    assert_eq!(runs[0].0, 6);
    assert_eq!(runs[0].1.italic, true, "{:?}", runs[0].1);
    // What we write: bold from character 6, plain from 10, a size change on the
    // second cell, and a colour the builtin table cannot name (14pt italic
    // there too, because the colour itself never reaches Excel — docs/xls.md
    // §36.4).
    let bytes = std::fs::read(sample("written-rich.xls")).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    let bold = wb.sheets[0]
        .cells
        .iter()
        .find(|c| matches!(&c.value, office_xls::CellValue::Text(t) if t == "plain BOLD tail"))
        .unwrap()
        .runs
        .clone()
        .expect("runs read back");
    assert!(bold[0].1.bold);
    assert!(!bold[1].1.bold);
    let big = wb.sheets[0]
        .cells
        .iter()
        .find(|c| matches!(&c.value, office_xls::CellValue::Text(t) if t == "big red"))
        .unwrap()
        .runs
        .clone()
        .unwrap();
    assert_eq!(big[0].1.size, 18.0);
    assert_eq!(big[0].1.colour, Some((0xFF, 0x00, 0x00)));
    let odd = wb.sheets[0]
        .cells
        .iter()
        .find(|c| matches!(&c.value, office_xls::CellValue::Text(t) if t == "odd colour"))
        .unwrap()
        .runs
        .clone()
        .unwrap();
    assert_eq!(odd[0].1.colour, Some((0x12, 0x34, 0x56)));
    assert_eq!(odd[0].1.size, 14.0);
    assert!(odd[0].1.italic);
    assert_eq!(odd[1].0, 6, "the run list is where the plain face resumes");
}

/// A tab colour is a `SHEETLAYOUT` record holding a 16-byte `Color`, so any
/// RGB survives — `#123456` has no palette entry and still round-trips
/// (docs/xls.md §37).
#[test]
fn xls_tab_colours_read_and_write() {
    let bytes = std::fs::read(sample("written-tabs.xls")).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    assert_eq!(wb.sheets[0].tab_colour, None);
    assert_eq!(wb.sheets[1].tab_colour, Some((0xFF, 0x00, 0x00)));
    assert_eq!(wb.sheets[2].tab_colour, Some((0x12, 0x34, 0x56)));
}

/// A note's own runs number `FONT` from 1 and carry
/// `ich | ifnt | 2 uninitialised bytes`; the plain tail is `0x7FFD`.
#[test]
fn xls_comment_styles_read_and_write() {
    let bytes = std::fs::read(sample("written-note-style.xls")).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    let note = &wb.sheets[0].comments[0];
    assert_eq!(note.author, "bob");
    assert_eq!(note.text, "plain BOLD red tail");
    let got: Vec<(u16, f64, bool, Option<(u8, u8, u8)>)> = note
        .runs
        .iter()
        .map(|(ich, f)| (*ich, f.size, f.bold, f.colour))
        .collect();
    assert_eq!(
        got,
        vec![(0, 14.0, true, None), (6, 12.0, true, Some((0xFF, 0, 0))), (17, 10.0, false, None)]
    );
}

#[test]
fn xls_links_carry_tips_and_sub_addresses() {
    let bytes = std::fs::read(sample("written-links.xls")).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    let links = &wb.sheets[0].hyperlinks;
    assert_eq!(links.len(), 4, "{links:?}");
    assert_eq!(links[0].url, "https://example.com/page");
    assert_eq!(links[0].tip, "go to example");
    assert_eq!(links[1].url, "mailto:someone@example.com");
    assert_eq!(links[1].tip, "");
    assert_eq!(links[2].url, "");
    assert_eq!(links[2].sub_address, "A9");
    assert_eq!(links[2].tip, "jump there");
    // The last link stretches over three columns and two rows.
    assert_eq!(links[3].first, (7, 1));
    assert_eq!(links[3].last, (8, 3));
}

/// A defined name is a `NAME` record whose text is a `ShortXLUnicodeString`
/// (a width flag and then the characters, no second count) — reading it one
/// byte off lost the first character of every name.
#[test]
fn xls_defined_names_read_and_write() {
    let bytes = std::fs::read(sample("written-names.xls")).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    let got: Vec<(&str, &str)> = wb
        .defined_names
        .iter()
        .map(|n| (n.name.as_str(), n.formula.as_str()))
        .collect();
    assert_eq!(
        got,
        vec![
            ("MyRange", "Data!$A$1:$B$3"),
            ("Rate", "0.07"),
            ("Other", "Rates!$A$1:$A$2"),
            ("HiddenOne", "Data!$C$3"),
            ("Dbl", "Rate*2"),
        ]
    );
    assert!(wb.defined_names[3].hidden);
    // The reader used to mangle Excel's own names the same way.
    let bytes = std::fs::read(sample("ms/print.xls")).unwrap();
    let wb = office_xls::parse(&bytes).unwrap();
    let print_area = wb
        .defined_names
        .iter()
        .find(|n| n.builtin == Some(0x06))
        .expect("Print_Area");
    assert_eq!(print_area.name, "Print_Area");
    assert_eq!(print_area.formula, "Sheet1!$A$1:$C$5");
}

/// Several literal series share one cache group: the writer must give each its
/// own `Series` block and the reader must keep their points apart.
#[test]
fn charts_carry_several_literal_series() {
    let p = sample("written-chart-series.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    let chart = wb.charts.first().expect("one chart");
    assert!(chart.values.is_none(), "no cell range is named");
    assert_eq!(chart.series, ["First", "Second", "Third"]);
    assert_eq!(chart.inline_series, [vec![5.0, 15.0, 25.0, 35.0], vec![10.0, 20.0, 30.0, 40.0], vec![7.0, 17.0, 27.0, 37.0]]);
    assert_eq!(chart.inline_categories, ["alpha", "beta", "gamma", "delta"], "one label list for all three");
}

/// The `flt` code beside each field comes from `PlcffldMom`, so the reader can
/// name a field's kind without pattern-matching its instruction, and a file Word
/// mis-typed shows up as a wrong code rather than as a bare instruction.
#[test]
fn doc_samples_carry_their_field_type_codes() {
    let p = sample("written-fieldtypes.doc");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    let parsed = doc.fields();
    let fields: Vec<(u8, &str)> = parsed.iter().map(|f| (f.kind, f.code.as_str())).collect();
    assert_eq!(
        fields,
        [
            (33, "PAGE"),
            (26, "NUMPAGES"),
            (27, "NUMWORDS"),
            (31, "DATE"),
            (32, "TIME"),
            (29, "FILENAME"),
            (15, "TITLE"),
            (17, "AUTHOR"),
            (12, "SEQ Chapter"),
            (3, "REF Chapter"),
            (10, "STYLEREF \"Heading 1\""),
            (7, "IF 1 = 1 \"yes\" \"no\""),
            (34, "= 2 * 3"),
            (54, "AUTONUM"),
            (53, "AUTONUMLGL"),
            (52, "AUTONUMOUT"),
            (90, "LISTNUM"),
            (35, "QUOTE \"said\""),
            (85, "DOCPROPERTY \"Title\""),
            (57, "SYMBOL 0x41"),
            (0, "NOSUCHFIELD x"),
        ]
    );
    // `Doc::field_marks` is the same table keyed by CP, for callers that walk the
    // text themselves instead of calling `fields()`.
    let marks: Vec<u8> = doc.field_marks.iter().map(|(_, kind)| *kind).collect();
    assert_eq!(marks, fields.iter().map(|(kind, _)| *kind).collect::<Vec<u8>>());
}

/// Fields Word wrote itself carry the same codes, so the table is not just our
/// own convention: a hyperlink is `flt` 88.
#[test]
fn microsoft_fields_carry_their_type_codes() {
    let p = ms_sample("hyperlink.doc");
    if !p.exists() {
        return;
    }
    let doc = office_doc::parse(&std::fs::read(&p).unwrap()).unwrap();
    let field = doc.fields().remove(0);
    assert_eq!(field.kind, 88, "{:?}", field.code);
    assert!(field.code.starts_with("HYPERLINK"));
}

/// A chart sheet carries the title, the axis titles and the series names in
/// `SeriesText` records; only the nesting depth tells them apart.
#[test]
fn microsoft_chart_sheet_title_and_axes() {
    let p = ms_sample("chart.xls");
    if !p.exists() {
        return;
    }
    let wb = office_xls::parse(&std::fs::read(&p).unwrap()).unwrap();
    let chart = wb.charts.first().expect("one chart");
    assert_eq!(chart.kind_name(), "line");
    assert_eq!(chart.title.as_deref(), Some("CHART-TITLE-XLS"));
    assert_eq!(chart.axis_titles, ["月份", "Sales"]);
    assert_eq!(chart.series, ["Sales"]);
    // This deck's chart is *embedded* in the worksheet (no BOUNDSHEET with
    // dt = 2), so it is found by scanning every `BOF dt = 0x0020` substream.
    assert!(wb.sheets.iter().all(|s| s.kind != office_xls::SheetKind::Chart));
    assert_eq!(wb.sheets.len(), 1);
}

/// `samples/obfuscated.doc` is `hello.doc` with Word's XOR obfuscation turned
/// on (`fEncrypted | fObfuscated`, verifier in `FibBase.lKey`). It is built by
/// `crates/officedump/examples/obf.rs`, so this test proves the *plumbing*
/// (flags → verifier → deobfuscation → parse) rather than the key schedule,
/// which is pinned separately against a Microsoft-written XOR workbook.
#[test]
fn xor_obfuscated_document_opens_with_the_password() {
    let bytes = std::fs::read(sample("obfuscated.doc")).unwrap();
    match office_doc::parse(&bytes) {
        Err(office_doc::Error::Encrypted) => {}
        other => panic!("expected Encrypted, got {other:?}"),
    }
    assert!(matches!(
        office_doc::parse_with_password(&bytes, "nope"),
        Err(office_doc::Error::WrongPassword)
    ));

    let d = office_doc::parse_with_password(&bytes, "secret123").unwrap();
    let scheme = d.encryption.as_ref().expect("scheme");
    assert_eq!(scheme.name(), "XOR obfuscation");
    assert_eq!(d.fib.flags & 0x8000, 0x8000, "fObfuscated stays set");
    assert!(d.text.contains("HELLO-DOC-001"));
    assert!(d.text.contains("中文测试"));
    assert!(d.text.contains("END-MARKER-42"));
}

#[test]
fn xor_obfuscation_round_trips_at_the_stream_level() {
    // Independent of any file: obfuscate then deobfuscate, with the FIB prefix
    // kept readable.
    let plain: Vec<u8> = (0..700u32).map(|i| (i * 11 + 5) as u8).collect();
    let arr = office_crypto::xor::array("secret123");
    let mut enc = office_crypto::xor::encrypt_run(&plain, &arr, 0, false);
    enc[..0x44].copy_from_slice(&plain[..0x44]);
    let back = office_doc::deobfuscate_stream(&enc, "secret123", 0x44);
    assert_eq!(back, plain);
}

/// PowerPoint cross-checks `TextSpecialInfoAtom`'s leading character count
/// against the text atom; a stale count makes the whole file "damaged".
#[test]
fn written_presentation_text_special_info_matches_the_text() {
    let path = ms_sample("minimal.ppt");
    if !path.exists() {
        return;
    }
    let bytes = std::fs::read(&path).unwrap();
    let deck = vec![
        office_ppt::write::SlideSpec::new("WRITER-PPT-001").with_body(&["first body line", "second line"]),
        office_ppt::write::SlideSpec::new("第二页").with_body(&["中文正文"]),
    ];
    let out = office_ppt::write::write_from_slide_template(&bytes, &deck).unwrap();
    let cfb = office_cfb::Cfb::parse(out.clone()).unwrap();
    let stream = cfb.stream("PowerPoint Document").unwrap().to_vec();
    let deck = office_ppt::parse_stream(&stream, None).unwrap();
    assert_eq!(deck.slides.len(), 2);
    assert_eq!(deck.slides[0].texts[0].text, "WRITER-PPT-001");
    assert_eq!(deck.slides[0].paragraphs()[1], "first body line\rsecond line");
    assert_eq!(deck.slides[1].texts[0].text, "第二页");
    assert_eq!(deck.slides[1].paragraphs()[1], "中文正文");

    // Inside each of our slides, every 0x0FAA must carry the length of the text
    // atom it follows (PowerPoint rejects the file otherwise).
    let mut checked = 0;
    for slide in &deck.slides {
        let from = slide.offset;
        let to = (from + 2000).min(stream.len());
        let mut pos = from;
        let mut last = None;
        while pos + 8 <= to {
            let vi = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
            let kind = u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]);
            let len = u32::from_le_bytes([stream[pos + 4], stream[pos + 5], stream[pos + 6], stream[pos + 7]]) as usize;
            let body = pos + 8;
            if vi & 0xF == 0xF {
                pos += 8;
                continue;
            }
            if kind == 0x0FA8 {
                last = Some(len);
            } else if kind == 0x0FA0 {
                last = Some(len / 2);
            } else if kind == 0x0FAA {
                let cch = u32::from_le_bytes([stream[body], stream[body + 1], stream[body + 2], stream[body + 3]]) as usize;
                assert_eq!(Some(cch), last, "TextSpecialInfoAtom at {pos} disagrees with its text atom");
                checked += 1;
            }
            pos = body + len;
        }
    }
    assert!(checked >= 4, "expected at least 4 TextSpecialInfoAtom, found {checked}");
}

/// The writer compiles formula text into `rgce`; the reader decompiles it back.
/// Excel is the real judge (tools/roundtrip.ps1), this keeps it regression-tested.
#[test]
fn written_workbook_formulas_survive_the_round_trip() {
    use office_xls::{CachedValue, Cell, CellValue};

    let formula = |row: u16, text: &str, cached: f64| Cell {
        row,
        col: 1,
        xf: 15,
        value: CellValue::Formula {
            cached: CachedValue::Number(cached),
            rgce: Vec::new(),
            text: text.into(),
        }, runs: None };
    let cells = vec![
        Cell { row: 0, col: 0, xf: 15, value: CellValue::Number(10.0), runs: None },
        Cell { row: 1, col: 0, xf: 15, value: CellValue::Number(20.0), runs: None },
        formula(0, "A1+A2", 30.0),
        formula(1, "SUM(A1:A2)*2", 60.0),
        formula(2, "IF(A1>5,\"big\",\"small\")", 0.0),
    ];
    let bytes = office_xls::write_minimal("Formulas", &cells);
    let wb = office_xls::parse(&bytes).expect("the writer must produce something the reader accepts");
    let sheet = &wb.sheets[0];
    assert_eq!(sheet.cells.len(), 5);

    let texts: Vec<String> = sheet.cells.iter().map(|c| wb.cell_text(c)).collect();
    assert_eq!(texts[2], "=A1+A2");
    assert_eq!(texts[3], "=SUM(A1:A2)*2");
    assert_eq!(texts[4], "=IF(A1>5,\"big\",\"small\")");

    // The cached value is written too, so a reader that does not evaluate still
    // has something to show.
    match &sheet.cells[3].value {
        CellValue::Formula { cached, rgce, .. } => {
            assert!(matches!(cached, CachedValue::Number(n) if (*n - 60.0).abs() < 1e-9));
            assert!(!rgce.is_empty(), "the token array must be present");
        }
        other => panic!("expected a formula, got {other:?}"),
    }
}

/// Emphasis, exit and motion-path effects come back from the committed sample,
/// one per slide, on the body shape (docs/ppt.md §9.30).
#[test]
fn ppt_effects_come_from_the_slide_timing_tree() {
    let bytes = std::fs::read(sample("written-effects.ppt")).unwrap();
    let deck = office_ppt::parse(&bytes).unwrap();
    assert_eq!(deck.slides.len(), 3);
    let kinds: Vec<&str> = deck
        .slides
        .iter()
        .map(|slide| slide.effects.first().map(|e| e.kind.name()).unwrap_or("none"))
        .collect();
    assert_eq!(kinds, vec!["emphasis", "exit", "motion-path"]);
    for slide in &deck.slides {
        assert_eq!(slide.effects.len(), 1);
        // The body is the second shape of the cluster, so the id ends in 2.
        assert_eq!(slide.effects[0].spid & 0x3FF, 2, "the effect names the body");
    }
}

/// The clone path gives every slide its own drawing cluster, which is what makes
/// PowerPoint show an effect on a slide other than the first (§9.30.3).
#[test]
fn ppt_cloned_slides_keep_their_own_clusters() {
    let bytes = std::fs::read(sample("written-effects-template.ppt")).unwrap();
    let deck = office_ppt::parse(&bytes).unwrap();
    assert_eq!(deck.slides.len(), 3);
    let mut clusters: Vec<u32> = deck
        .slides
        .iter()
        .map(|slide| {
            assert_eq!(slide.effects.len(), 1, "every cloned slide is animated");
            assert_eq!(slide.effects[0].kind.name(), "exit");
            slide.effects[0].spid >> 10
        })
        .collect();
    clusters.sort_unstable();
    clusters.dedup();
    assert_eq!(clusters.len(), 3, "one cluster per slide, got {clusters:?}");
}

#[test]
fn ppt_notes_pages_are_the_masters_placeholders() {
    let p = sample("ms/notes2.ppt");
    if !p.exists() {
        return;
    }
    let bytes = std::fs::read(&p).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let stream = cfb.stream("PowerPoint Document").unwrap();
    let deck = office_ppt::parse_stream(&stream, None).unwrap();
    assert_eq!(deck.slides.len(), 3);
    assert_eq!(deck.slides[0].notes_plain_text(), "speaker note for slide 1");

    // Every notes page holds the group shape plus the notes master's three
    // placeholders (picture, notes body, page number), and only the body and
    // the number carry text boxes (`docs/ppt.md` §9.25.2).
    let pages: Vec<_> = office_ppt::records(&stream, 0, stream.len())
        .into_iter()
        .filter(|r| r.kind == 0x03F0)
        .filter(|r| {
            // The notes master is the big one; the pages are ~1 KB.
            r.len < 4096
        })
        .collect();
    assert_eq!(pages.len(), 3, "one notes page per slide");
    for page in pages {
        let (mut shapes, mut boxes) = (0usize, 0usize);
        let mut stack = vec![(page.offset + 8, page.offset + 8 + page.len)];
        while let Some((start, end)) = stack.pop() {
            for rec in office_ppt::records(&stream, start, end) {
                if rec.kind == 0xF00A {
                    shapes += 1;
                }
                if rec.kind == 0xF00D {
                    boxes += 1;
                }
                if rec.ver == 0xF {
                    stack.push((rec.offset + 8, rec.offset + 8 + rec.len));
                }
            }
        }
        assert_eq!(shapes, 4, "group plus three placeholders");
        assert_eq!(boxes, 2, "the notes body and the page number");
    }
}
