//! Regenerate the files that the *writers* produce.
//!
//! Usage: `cargo run --example mkfiles`
//!
//! The files are produced from scratch by `office_doc::write_document` and
//! `office_xls::write_minimal`; `tools/roundtrip.ps1` opens them in Word and
//! Excel to prove the bytes are valid, not merely self-consistent.
use office_doc::fmt::{CharProps, ParaProps, Shading};
use office_doc::write::{write_document, Paragraph, Run};

fn main() {
    // Plain text.
    let text = "WRITER-DOC-001\rSecond line from the writer.\rEND-WRITER-9\r";
    let doc = office_doc::write_minimal(text);
    std::fs::write("samples/written.doc", &doc).unwrap();
    println!("samples/written.doc ({} bytes)", doc.len());

    // The same, with character and paragraph formatting.
    let red_bold = CharProps {
        bold: Some(true),
        size_half_points: Some(36),
        color: Some(0x0000_00FF),
        ..CharProps::default()
    };
    let italic = CharProps {
        italic: Some(true),
        underline: Some(1),
        ..CharProps::default()
    };
    let paras = vec![
        Paragraph::styled(
            vec![Run::styled("Formatted by our writer", red_bold)],
            ParaProps {
                justify: Some(1),
                ..ParaProps::default()
            },
        ),
        Paragraph::styled(
            vec![
                Run::new("plain "),
                Run::styled("italic", italic),
                Run::new(" plain"),
            ],
            ParaProps {
                dxa_left: Some(720),
                dxa_left_first: Some(360),
                ..ParaProps::default()
            },
        ),
        Paragraph::text("WRITER-FMT-END"),
    ];
    let doc = write_document(&paras);
    std::fs::write("samples/written-formatted.doc", &doc).unwrap();
    println!("samples/written-formatted.doc ({} bytes)", doc.len());

    // Character shading: every colour has to land on Word's 16-colour palette,
    // because Word paints a character's fill from the Word 6/95 record.
    let shaded = |text: &'static str, rgb: (u8, u8, u8)| {
        Paragraph::styled(
            vec![Run::styled(
                text,
                CharProps {
                    shading: Some(Shading::fill(rgb)),
                    ..CharProps::default()
                },
            )],
            ParaProps::default(),
        )
    };
    let paras = vec![
        Paragraph::text("plain"),
        shaded("yellow", (255, 255, 0)),
        shaded("red", (255, 0, 0)),
        shaded("gray25", (192, 192, 192)),
        Paragraph::text("auto"),
    ];
    let doc = write_document(&paras);
    std::fs::write("samples/written-shading.doc", &doc).unwrap();
    println!("samples/written-shading.doc ({} bytes)", doc.len());

    // Enough paragraphs to need several formatting pages, alternating bold.
    let bold = CharProps { bold: Some(true), ..CharProps::default() };
    let mut long: Vec<Paragraph> = Vec::new();
    for i in 0..120 {
        let text = format!("paragraph {i:03}");
        long.push(if i % 3 == 0 {
            Paragraph::styled(vec![Run::styled(text, bold.clone())], ParaProps::default())
        } else {
            Paragraph::text(text)
        });
    }
    // Two sections: A4 portrait, then the same paper turned on its side.
    {
        use office_doc::write::{write_document_sections, SectionSpec};
        use office_doc::PageSetup;
        let first = vec![Paragraph::text("Portrait section.")];
        let second = vec![Paragraph::text("Landscape section.")];
        let sections = [
            SectionSpec::new(&first).page(PageSetup::a4()),
            SectionSpec::new(&second).page(PageSetup::a4().landscape()),
        ];
        let bytes = write_document_sections(&sections);
        std::fs::write("samples/written-sections.doc", &bytes).unwrap();
        println!("samples/written-sections.doc ({} bytes)", bytes.len());
    }

    let doc = write_document(&long);
    std::fs::write("samples/written-long.doc", &doc).unwrap();
    println!("samples/written-long.doc ({} bytes)", doc.len());

    use office_ppt::write::{
        write_from_slide_template, write_presentation, Animation, AutoShape, AutoShapeSpec,
        EffectKind,
        SlideSpec, Transition, TransitionKind,
    };
    let deck = vec![
        SlideSpec::new("WRITER-PPT-001").with_body(&["first body line", "second line"]),
        SlideSpec::new("WRITER-PPT-002").with_body(&["第二页正文"]),
    ];
    // Self-contained: the template is baked into the crate, and each slide's
    // shape tree is generated (docs/ppt.md §9.24).
    let scratch = write_presentation(&deck).unwrap();
    std::fs::write("samples/written-scratch.ppt", &scratch).unwrap();
    println!("samples/written-scratch.ppt ({} bytes)", scratch.len());

    // Speaker notes: one notes page per slide that has them (docs §9.25).
    let noted = vec![
        SlideSpec::new("WRITER-PPT-NOTES")
            .with_body(&["a slide with notes"])
            .with_notes(&["remember to mention the shape tree"]),
        SlideSpec::new("WRITER-PPT-002").with_body(&["no notes on this one"]),
        SlideSpec::new("WRITER-PPT-003")
            .with_body(&["two note paragraphs"])
            .with_notes(&["first note paragraph", "second note paragraph"]),
    ];
    let notes = write_presentation(&noted).unwrap();
    std::fs::write("samples/written-notes.ppt", &notes).unwrap();
    println!("samples/written-notes.ppt ({} bytes)", notes.len());

    if let Ok(template) = std::fs::read("samples/ms/minimal.ppt") {
        let ppt = write_from_slide_template(&template, &deck).unwrap();
        std::fs::write("samples/written.ppt", &ppt).unwrap();
        println!("samples/written.ppt ({} bytes)", ppt.len());
    }

    if let Ok(png) = std::fs::read("samples/pixel.png") {
        let deck = vec![
            SlideSpec::new("WRITER-PPT-PIC")
                .with_body(&["a picture below"])
                .with_picture(png.clone(), 96, 96),
            SlideSpec::new("Second page").with_picture(png, 48, 48),
        ];
        let ppt = write_presentation(&deck).unwrap();
        std::fs::write("samples/written-picture.ppt", &ppt).unwrap();
        println!("samples/written-picture.ppt ({} bytes)", ppt.len());
    }

    use office_xls::{Cell, CellValue};
    let cells = vec![
        Cell { row: 0, col: 0, xf: 15, value: CellValue::Text("WRITER-XLS-001".into()), runs: None },
        Cell { row: 1, col: 0, xf: 15, value: CellValue::Number(1234.5), runs: None },
        Cell { row: 2, col: 0, xf: 15, value: CellValue::Number(42.0), runs: None },
        Cell { row: 3, col: 0, xf: 15, value: CellValue::Bool(true), runs: None },
    ];
    // A table: paragraphs whose mark is the cell mark, plus a row-end mark
    // carrying TDefTable.
    let table = office_doc::Table::new(&[&["H1", "H2", "H3"], &["a", "b", "c"]]);
    let doc = office_doc::write_table_document("Before table.", &table, "After table.");
    std::fs::write("samples/written-table.doc", &doc).unwrap();
    println!("samples/written-table.doc ({} bytes)", doc.len());

    // A document with a repeating header and footer.
    {
        let body = vec![
            office_doc::write::Paragraph::text("HEADER-DOC-123 body text."),
            office_doc::write::Paragraph::text("Second body paragraph."),
        ];
        let header = vec![office_doc::write::Paragraph::text("Draft header")];
        let footer = vec![office_doc::write::Paragraph::text("Draft footer")];
        let doc = office_doc::write::write_document_with(
            &body,
            &office_doc::write::HeaderFooter { header: &header, footer: &footer },
        );
        std::fs::write("samples/written-header.doc", &doc).unwrap();
        println!("samples/written-header.doc ({} bytes)", doc.len());
    }

    // A document with three kinds of header: the one every page uses, one for
    // the first page and one for even-numbered pages.
    {
        let body = vec![office_doc::write::Paragraph::text("VARIANT-DOC body text.")];
        let header = vec![office_doc::write::Paragraph::text("Every-page header")];
        let footer = vec![office_doc::write::Paragraph::text("Every-page footer")];
        let first = vec![office_doc::write::Paragraph::text("First-page header")];
        let even = vec![office_doc::write::Paragraph::text("Even-page header")];
        let documents = office_doc::write::Documents::new(&header, &footer)
            .first_page(&first, &[])
            .even_pages(&even, &[]);
        let doc = office_doc::write::write_document_and(&body, &documents);
        std::fs::write("samples/written-variants.doc", &doc).unwrap();
        println!("samples/written-variants.doc ({} bytes)", doc.len());
    }

    // A document with footnotes: the body carries `0x02` marks where the notes
    // are referenced, and the notes themselves ride in the footnote story.
    {
        use office_doc::write::{write_document_with_footnotes, Documents, Paragraph, FOOTNOTE_MARK};
        let body = vec![
            Paragraph::text(format!("WRITER-DOC-001 carries a note.{FOOTNOTE_MARK}")),
            Paragraph::text(format!("WRITER-DOC-002 has the second one.{FOOTNOTE_MARK}")),
            Paragraph::text("No note on this paragraph."),
        ];
        let notes = vec![
            vec![Paragraph::text("note one")],
            vec![Paragraph::text("note two, with more words")],
        ];
        let doc = write_document_with_footnotes(&body, &Documents::default().notes(&notes));
        std::fs::write("samples/written-footnotes.doc", &doc).unwrap();
        println!("samples/written-footnotes.doc ({} bytes)", doc.len());
    }

    // Footnotes with custom reference marks: a star and a dagger next to one
    // auto-numbered note, so a reader can see Word tell the two apart.
    {
        use office_doc::write::{write_document_with_footnotes, Documents, Paragraph, FOOTNOTE_MARK};
        let body = vec![
            Paragraph::text(format!("WRITER-DOC-101 is starred.{FOOTNOTE_MARK}")),
            Paragraph::text(format!("WRITER-DOC-102 is numbered.{FOOTNOTE_MARK}")),
            Paragraph::text(format!("WRITER-DOC-103 has a dagger.{FOOTNOTE_MARK}")),
        ];
        let notes = vec![
            vec![Paragraph::text("starred note")],
            vec![Paragraph::text("numbered note")],
            vec![Paragraph::text("dagger note")],
        ];
        let marks = [Some('*'), None, Some('\u{2020}')];
        let documents = Documents::default().notes(&notes).note_marks(&marks);
        let doc = write_document_with_footnotes(&body, &documents);
        std::fs::write("samples/written-footnote-marks.doc", &doc).unwrap();
        println!("samples/written-footnote-marks.doc ({} bytes)", doc.len());
    }

    // A hyperlink, written as a `HYPERLINK` field so Word makes it clickable
    // on open (doc.md §14.14).
    {
        use office_doc::write::{hyperlink, write_document, Paragraph};
        let body = vec![
            Paragraph::text("WRITER-DOC-201 has a link below."),
            Paragraph::text(format!(
                "Read the {} for the details.",
                hyperlink("https://example.com/guide", "the guide")
            )),
        ];
        let doc = write_document(&body);
        std::fs::write("samples/written-hyperlink.doc", &doc).unwrap();
        println!("samples/written-hyperlink.doc ({} bytes)", doc.len());
    }

    // A document with both kinds of note: `ENDNOTE_MARK` in the source becomes
    // the same `0x02` in the stream, and only the PLC pairs tell the two apart.
    {
        use office_doc::write::{
            write_document_with_footnotes, Documents, Paragraph, ENDNOTE_MARK, FOOTNOTE_MARK,
        };
        let body = vec![
            Paragraph::text(format!("WRITER-DOC-003 has a footnote.{FOOTNOTE_MARK}")),
            Paragraph::text(format!("WRITER-DOC-004 has an endnote.{ENDNOTE_MARK}")),
            Paragraph::text("No note on this paragraph."),
        ];
        let notes = vec![vec![Paragraph::text("footnote text")]];
        let endnotes = vec![vec![Paragraph::text("endnote text")]];
        let documents = Documents::default().notes(&notes).endnotes(&endnotes);
        let doc = write_document_with_footnotes(&body, &documents);
        std::fs::write("samples/written-endnotes.doc", &doc).unwrap();
        println!("samples/written-endnotes.doc ({} bytes)", doc.len());

        // The same document with a header and a footer as well: the header
        // story sits between the footnote and endnote stories, so this is the
        // combination where the `ccp*` arithmetic has to be exactly right.
        let header = vec![Paragraph::text("Draft header")];
        let footer = vec![Paragraph::text("Draft footer")];
        let documents = Documents::new(&header, &footer).notes(&notes).endnotes(&endnotes);
        let doc = write_document_with_footnotes(&body, &documents);
        std::fs::write("samples/written-notes-header.doc", &doc).unwrap();
        println!("samples/written-notes-header.doc ({} bytes)", doc.len());
    }

    // Two endnotes, one with a custom `*` mark and one auto-numbered, which
    // mirrors `samples/ms/endnote-custom.doc`.
    {
        use office_doc::write::{Documents, Paragraph, ENDNOTE_MARK, write_document_with_footnotes};
        let body = vec![
            Paragraph::text(format!("WRITER-DOC-005 custom endnote.{ENDNOTE_MARK}")),
            Paragraph::text(format!("WRITER-DOC-006 numbered endnote.{ENDNOTE_MARK}")),
            Paragraph::text("No note on this paragraph."),
        ];
        let endnotes = vec![
            vec![Paragraph::text("star endnote")],
            vec![Paragraph::text("numbered endnote")],
        ];
        let marks = [Some('*'), None];
        let documents = Documents::default().endnotes(&endnotes).endnote_marks(&marks);
        let doc = write_document_with_footnotes(&body, &documents);
        std::fs::write("samples/written-endnote-marks.doc", &doc).unwrap();
        println!("samples/written-endnote-marks.doc ({} bytes)", doc.len());
    }

    // A document with two Word comments, each anchored at a `COMMENT_MARK`.
    {
        use office_doc::write::{write_document_and, CommentSpec, Documents, Paragraph, COMMENT_MARK};
        let body = vec![
            Paragraph::text(format!("WRITER-DOC-201 first para with a note.{COMMENT_MARK}")),
            Paragraph::text(format!("WRITER-DOC-202 second para also noted.{COMMENT_MARK}")),
        ];
        let comments = [
            CommentSpec { author: "Jamie Yates", initials: "jy", text: "please cite this" },
            CommentSpec { author: "Alex Lee", initials: "al", text: "second remark here" },
        ];
        let documents = Documents::new(&[], &[]).comments(&comments);
        let doc = write_document_and(&body, &documents);
        std::fs::write("samples/written-comments.doc", &doc).unwrap();
        println!("samples/written-comments.doc ({} bytes)", doc.len());
    }

    // A document with three bookmarks: a word, a whole paragraph and a phrase.
    {
        use office_doc::write::{write_document_and, BookmarkSpec, Documents, Paragraph};
        let body = vec![
            Paragraph::text("Alpha target line."),
            Paragraph::text("Beta target line."),
            Paragraph::text("Tail line."),
        ];
        let bookmarks = [
            BookmarkSpec { name: "alpha", start: (0, 6), end: (0, 12) },
            BookmarkSpec { name: "beta", start: (1, 0), end: (1, 4) },
            BookmarkSpec { name: "tail", start: (2, 0), end: (2, 5) },
        ];
        let documents = Documents::new(&[], &[]).bookmarks(&bookmarks);
        let doc = write_document_and(&body, &documents);
        std::fs::write("samples/written-bookmarks.doc", &doc).unwrap();
        println!("samples/written-bookmarks.doc ({} bytes)", doc.len());
    }

    // Hyperlinks that point at bookmarks instead of URLs: Word's `HYPERLINK`
    // field with the `\l` switch, which jumps inside the document.
    {
        use office_doc::write::{
            hyperlink_to, write_document_and, BookmarkSpec, Documents, Paragraph,
        };
        let body = vec![
            Paragraph::text(format!("Jump: {}", hyperlink_to("alpha", "see the target"))),
            Paragraph::text("Alpha target line."),
            Paragraph::text("Tail line."),
        ];
        let bookmarks = [BookmarkSpec { name: "alpha", start: (1, 6), end: (1, 12) }];
        let documents = Documents::new(&[], &[]).bookmarks(&bookmarks);
        let doc = write_document_and(&body, &documents);
        std::fs::write("samples/written-bookmark-link.doc", &doc).unwrap();
        println!("samples/written-bookmark-link.doc ({} bytes)", doc.len());
    }

    // Two styles of our own on top of Word's built-in sheet: a heading and a
    // body style. Word shows them in the styles gallery by these names.
    {
        use office_doc::write::{write_document_and, Documents, Paragraph, StyleSpec};
        let heading = StyleSpec::new("Heading 1")
            .para(ParaProps {
                dya_before: Some(480),
                dya_after: Some(80),
                outline_level: Some(0),
                ..ParaProps::default()
            })
            .char_props(CharProps { bold: Some(true), size_half_points: Some(28), ..CharProps::default() });
        let body_style = StyleSpec::new("Body Text");
        let styles = [heading, body_style];
        let body = vec![
            Paragraph {
                props: ParaProps { style_id: Some(15), ..ParaProps::default() },
                ..Paragraph::text("STYLE-HEADING-001")
            },
            Paragraph {
                props: ParaProps { style_id: Some(16), ..ParaProps::default() },
                ..Paragraph::text("STYLE-BODY-002 in the body style.")
            },
        ];
        let documents = Documents::new(&[], &[]).styles(&styles);
        let doc = write_document_and(&body, &documents);
        std::fs::write("samples/written-styles.doc", &doc).unwrap();
        println!("samples/written-styles.doc ({} bytes)", doc.len());
    }

    // A character style: only character properties, joined by a run.
    {
        use office_doc::fmt::CharProps;
        use office_doc::write::{write_document_and, Documents, Paragraph, Run, StyleSpec};
        let emphasis = StyleSpec::character("Emphasis2").char_props(CharProps {
            bold: Some(true),
            italic: Some(true),
            size_half_points: Some(26),
            ..CharProps::default()
        });
        let styles = [emphasis];
        let body = vec![Paragraph::styled(
            vec![
                Run::new("CHARSTYLE-001 the word "),
                Run::styled("style", CharProps { style_id: Some(15), ..CharProps::default() }),
                Run::new(" is bold italic 13."),
            ],
            Default::default(),
        )];
        let documents = Documents::new(&[], &[]).styles(&styles);
        let doc = write_document_and(&body, &documents);
        std::fs::write("samples/written-charstyle.doc", &doc).unwrap();
        println!("samples/written-charstyle.doc ({} bytes)", doc.len());
    }

    // Line spacing: a multiple of a line, then a fixed height.
    {
        use office_doc::fmt::{LineSpacing, ParaProps};
        use office_doc::write::{write_document, Paragraph};
        let spacing = [
            LineSpacing::single(),
            LineSpacing::one_and_a_half(),
            LineSpacing::double(),
            LineSpacing::Exactly(360),
        ];
        let body: Vec<Paragraph> = spacing
            .iter()
            .enumerate()
            .map(|(i, spacing)| Paragraph {
                props: ParaProps { line_spacing: Some(*spacing), ..ParaProps::default() },
                ..Paragraph::text(format!("LINES-00{} spaced line.", i + 1))
            })
            .collect();
        let doc = write_document(&body);
        std::fs::write("samples/written-linespacing.doc", &doc).unwrap();
        println!("samples/written-linespacing.doc ({} bytes)", doc.len());
    }

    // Character spacing, horizontal scaling, baseline shift and kerning.
    {
        use office_doc::fmt::{CharProps, ParaProps};
        use office_doc::write::{write_document, Paragraph, Run};
        let body = vec![Paragraph::styled(
            vec![
                Run::new("CHARSPACE-001 plain "),
                Run::styled("spaced", CharProps { spacing: Some(40), ..CharProps::default() }),
                Run::new(" "),
                Run::styled("scaled", CharProps { scale: Some(150), ..CharProps::default() }),
                Run::new(" "),
                Run::styled("raised", CharProps { position: Some(6), ..CharProps::default() }),
                Run::new(" "),
                Run::styled("kerned", CharProps { kerning: Some(24), ..CharProps::default() }),
                Run::new(" end."),
            ],
            ParaProps::default(),
        )];
        let doc = write_document(&body);
        std::fs::write("samples/written-charspace.doc", &doc).unwrap();
        println!("samples/written-charspace.doc ({} bytes)", doc.len());
    }

    // A table with borders and one shaded cell.
    {
        use office_doc::write::{Table, write_table_document};
        use office_doc::{Border, Shading, TableBorders};
        let table = Table::new(&[&["A1", "B1"], &["A2", "B2"]])
            .borders(TableBorders::all(Border::single(8, (0xFF, 0, 0))))
            .cell_shading(0, 0, Shading::fill((0xFF, 0xFF, 0)));
        let doc = write_table_document("TABLE-FORMAT above", &table, "below");
        std::fs::write("samples/written-table-format.doc", &doc).unwrap();
        println!("samples/written-table-format.doc ({} bytes)", doc.len());
    }

    // Paragraphs that keep together, keep with the next one and break pages.
    {
        use office_doc::fmt::{CharProps, ParaProps};
        use office_doc::write::{Paragraph, Run, write_document};
        let para = |text: &str, props: ParaProps| Paragraph {
            runs: vec![Run { text: text.into(), props: CharProps::default(), picture: None }],
            props,
            mark: '\r',
        };
        let body = vec![
            para("FLOW-1 plain", ParaProps::default()),
            para("FLOW-2 keep with next", ParaProps { keep_with_next: true, ..ParaProps::default() }),
            para("FLOW-3 keep together", ParaProps { keep_together: true, ..ParaProps::default() }),
            para("FLOW-4 page break before", ParaProps { page_break_before: true, ..ParaProps::default() }),
            para("FLOW-5 plain again", ParaProps::default()),
        ];
        let doc = write_document(&body);
        std::fs::write("samples/written-pageflow.doc", &doc).unwrap();
        println!("samples/written-pageflow.doc ({} bytes)", doc.len());
    }

    // A table of contents field plus two built-in Heading 1 paragraphs (istd 1)
    // for Word to collect.
    {
        use office_doc::fmt::{CharProps, ParaProps};
        use office_doc::write::{Paragraph, Run, table_of_contents, write_document};
        let heading = |text: &str| Paragraph {
            runs: vec![Run { text: text.into(), props: CharProps::default(), picture: None }],
            props: ParaProps { style_id: Some(1), ..ParaProps::default() },
            mark: '\r',
        };
        let mut body = table_of_contents(&[]);
        body.push(heading("Chapter one"));
        body.push(Paragraph::text("first chapter body"));
        body.push(heading("Chapter two"));
        body.push(Paragraph::text("second chapter body"));
        let doc = write_document(&body);
        std::fs::write("samples/written-toc.doc", &doc).unwrap();
        println!("samples/written-toc.doc ({} bytes)", doc.len());
    }

    // A table of contents that already carries its entries: the field's result
    // is the list, each line a `HYPERLINK \l` whose page number is a nested
    // `PAGEREF` (docs/doc.md §14.14.2).
    {
        use office_doc::fmt::{CharProps, ParaProps};
        use office_doc::write::{
            Paragraph, Run, TocEntry, table_of_contents_with, write_document,
        };
        let heading = |text: &str| Paragraph {
            runs: vec![Run { text: text.into(), props: CharProps::default(), picture: None }],
            props: ParaProps { style_id: Some(1), ..ParaProps::default() },
            mark: '\r',
        };
        let mut body = table_of_contents_with(&[
            TocEntry::new("Chapter one", 1),
            TocEntry::new("A sub-section", 1).level(1),
            TocEntry::new("Chapter two", 2),
        ]);
        body.push(heading("Chapter one"));
        body.push(Paragraph::text("first chapter body"));
        body.push(heading("A sub-section"));
        body.push(Paragraph::text("the sub-section body"));
        body.push(heading("Chapter two"));
        body.push(Paragraph::text("second chapter body"));
        let doc = write_document(&body);
        std::fs::write("samples/written-toc-pages.doc", &doc).unwrap();
        println!("samples/written-toc-pages.doc ({} bytes)", doc.len());
    }

    // Three columns of unequal width.
    {
        use office_doc::write::{Documents, Paragraph, write_document_with_footnotes};
        use office_doc::{Columns, PageSetup};
        let body = vec![
            Paragraph::text("COLS-UNEQUAL one"),
            Paragraph::text("COLS-UNEQUAL two"),
            Paragraph::text("COLS-UNEQUAL three"),
        ];
        let page = PageSetup::a4().columns(Columns::new(3, 360).widths(&[2200, 1800, 2600]));
        let doc = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
        std::fs::write("samples/written-cols-unequal.doc", &doc).unwrap();
        println!("samples/written-cols-unequal.doc ({} bytes)", doc.len());
    }

    // Two sections, the second starting on an odd page.
    {
        use office_doc::write::{SectionSpec, write_document_sections};
        use office_doc::{PageSetup, SectionStart};
        let first = vec![Paragraph::text("SEC-A first section")];
        let second = vec![Paragraph::text("SEC-B second section")];
        let sections = [
            SectionSpec::new(&first),
            SectionSpec::new(&second)
                .page(PageSetup::a4().start(SectionStart::OddPage)),
        ];
        let doc = write_document_sections(&sections);
        std::fs::write("samples/written-sections-breaks.doc", &doc).unwrap();
        println!("samples/written-sections-breaks.doc ({} bytes)", doc.len());
    }

    // A page with a red box around it.
    {
        use office_doc::write::{Documents, Paragraph, write_document_with_footnotes};
        use office_doc::{Border, PageBorder, PageSetup};
        let body = vec![Paragraph::text("PAGE-BORDER-001 text inside a boxed page.")];
        let page = PageSetup::a4()
            .border(PageBorder::boxed(Border::single(12, (0xFF, 0, 0)).spacing(24)));
        let doc = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
        std::fs::write("samples/written-page-border.doc", &doc).unwrap();
        println!("samples/written-page-border.doc ({} bytes)", doc.len());
    }

    // A table with two cells merged across.
    {
        use office_doc::write::{Table, write_table_document};
        let table = Table::new(&[&["SPAN", "", "C1"], &["A2", "B2", "C2"]])
            .borders(office_doc::TableBorders::all(office_doc::Border::single(4, (0, 0, 0xFF))))
            .horizontal_merge(0, 0, 2);
        let doc = write_table_document("TABLE-SPAN above", &table, "below");
        std::fs::write("samples/written-table-span.doc", &doc).unwrap();
        println!("samples/written-table-span.doc ({} bytes)", doc.len());
    }

    // A table with one cell merged downwards.
    {
        use office_doc::write::{Table, write_table_document};
        let table = Table::new(&[&["MERGED", "B1"], &["", "B2"], &["", "B3"]])
            .borders(office_doc::TableBorders::all(office_doc::Border::single(4, (0, 0, 0xFF))))
            .vertical_merge(0, 0, 3);
        let doc = write_table_document("TABLE-MERGE above", &table, "below");
        std::fs::write("samples/written-table-merge.doc", &doc).unwrap();
        println!("samples/written-table-merge.doc ({} bytes)", doc.len());
    }

    // A table whose rows ask for heights: row 2 exactly 40 points (`-800`,
    // Word's sign for "exactly"), row 3 at least 25 points (`500`).
    {
        use office_doc::write::{Table, write_table_document};
        let table = Table::new(&[&["R1C1", "R1C2"], &["R2C1", "R2C2"], &["R3C1", "R3C2"]])
            .borders(office_doc::TableBorders::all(office_doc::Border::single(4, (0, 0, 0xFF))))
            .row_height(1, -800)
            .row_height(2, 500);
        let doc = write_table_document("TABLE-HEIGHT above", &table, "below");
        std::fs::write("samples/written-table-height.doc", &doc).unwrap();
        println!("samples/written-table-height.doc ({} bytes)", doc.len());
    }

    // A two-column section with a rule between the columns.
    {
        use office_doc::write::{Documents, Paragraph, write_document_with_footnotes};
        use office_doc::{Columns, PageSetup};
        let body = vec![
            Paragraph::text("COLUMN-001 the first column of text runs down the page and then"),
            Paragraph::text("COLUMN-002 the second column continues where the first one stopped."),
        ];
        let page = PageSetup::a4().columns(Columns::new(2, 360).line_between());
        let doc = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
        std::fs::write("samples/written-columns.doc", &doc).unwrap();
        println!("samples/written-columns.doc ({} bytes)", doc.len());
    }

    // Paragraph shading and borders.
    {
        use office_doc::fmt::{Border, Borders, ParaProps, Shading};
        use office_doc::write::{Paragraph, write_document};
        let body = vec![
            Paragraph::text("plain paragraph"),
            Paragraph {
                props: ParaProps {
                    shading: Some(Shading::fill((255, 255, 0))),
                    ..ParaProps::default()
                },
                ..Paragraph::text("yellow shaded paragraph")
            },
            Paragraph {
                props: ParaProps {
                    borders: Borders::boxed(Border::single(8, (255, 0, 0))),
                    dxa_left: Some(360),
                    dxa_right: Some(360),
                    ..ParaProps::default()
                },
                ..Paragraph::text("red bordered paragraph")
            },
        ];
        let doc = write_document(&body);
        std::fs::write("samples/written-frames.doc", &doc).unwrap();
        println!("samples/written-frames.doc ({} bytes)", doc.len());
    }

    // Custom tab stops, one per alignment, with a leader on one of them.
    {
        use office_doc::fmt::{ParaProps, TabAlignment, TabLeader, TabStop};
        use office_doc::write::{write_document, Paragraph};
        let tabs = vec![
            TabStop::new(1440, TabAlignment::Left),
            TabStop::new(2880, TabAlignment::Centre),
            TabStop::new(4320, TabAlignment::Right).leader(TabLeader::Dots),
            TabStop::new(5760, TabAlignment::Decimal),
        ];
        let body = vec![Paragraph {
            props: ParaProps { tabs, ..ParaProps::default() },
            ..Paragraph::text("	left	centre	right	1.5")
        }];
        let doc = write_document(&body);
        std::fs::write("samples/written-tabs.doc", &doc).unwrap();
        println!("samples/written-tabs.doc ({} bytes)", doc.len());
    }

    // A document carrying File > Properties metadata in both property sets.
    {
        use office_doc::write::{write_document_and, Documents, Paragraph};
        let body = vec![Paragraph::text("WRITER-DOC-301 has metadata.")];
        let summary = office_oleps::Summary {
            title: "Quarterly report".into(),
            subject: "Budget".into(),
            author: "Jamie Yates".into(),
            last_author: "Alex Lee".into(),
            keywords: "budget, q3".into(),
            comments: "Written for the board.".into(),
            template: "Normal".into(),
            revision: "2".into(),
            application: "some-office".into(),
            created: 0x01DD_7E38_968B_DE00,
            saved: 0x01DD_7E38_968B_DE00,
            pages: 1,
            words: 5,
            characters: 26,
            doc_security: 0,
        };
        let doc_summary = office_oleps::DocSummary {
            manager: "Robin Fox".into(),
            company: "Example Ltd".into(),
            paragraphs: 1,
            lines: 1,
            ..office_oleps::DocSummary::default()
        };
        let documents = Documents::new(&[], &[]).summary(summary).doc_summary(doc_summary);
        let doc = write_document_and(&body, &documents);
        std::fs::write("samples/written-metadata.doc", &doc).unwrap();
        println!("samples/written-metadata.doc ({} bytes)", doc.len());
    }

    // A workbook and a deck carrying File > Properties metadata.
    {
        use office_xls::write::{write_workbook_with, SheetData};
        let summary = office_oleps::Summary {
            title: "Sales ledger".into(),
            author: "Jamie Yates".into(),
            template: "".into(),
            revision: "3".into(),
            application: "some-office".into(),
            pages: 1,
            ..office_oleps::Summary::new()
        };
        let doc_summary = office_oleps::DocSummary {
            company: "Example Ltd".into(),
            manager: "Robin Fox".into(),
            ..office_oleps::DocSummary::default()
        };
        let cells = vec![office_xls::Cell {
            row: 0,
            col: 0,
            xf: 15,
            value: office_xls::CellValue::Text("XLS-META-001".into()), runs: None }];
        let sheet = SheetData::new("Ledger", &cells);
        let bytes = write_workbook_with(&[sheet], Some(&summary), Some(&doc_summary));
        std::fs::write("samples/written-xls-metadata.xls", &bytes).unwrap();
        println!("samples/written-xls-metadata.xls ({} bytes)", bytes.len());
    }
    {
        use office_ppt::write::{write_presentation_with, SlideSpec};
        let summary = office_oleps::Summary {
            title: "Quarterly deck".into(),
            author: "Jamie Yates".into(),
            application: "some-office".into(),
            ..office_oleps::Summary::new()
        };
        let doc_summary = office_oleps::DocSummary {
            company: "Example Ltd".into(),
            slides: 1,
            ..office_oleps::DocSummary::default()
        };
        let slides = vec![SlideSpec::new("PPT-META-001").with_body(&["one body line"])];
        let bytes = write_presentation_with(&slides, Some(&summary), Some(&doc_summary)).unwrap();
        std::fs::write("samples/written-ppt-metadata.ppt", &bytes).unwrap();
        println!("samples/written-ppt-metadata.ppt ({} bytes)", bytes.len());
    }

    // A workbook with a print setup: A4 landscape, custom margins and a
    // centred header and footer.
    {
        use office_xls::write::{write_workbook, SheetData};
        let cells = vec![
            office_xls::Cell {
                row: 0,
                col: 0,
                xf: 15,
                value: office_xls::CellValue::Text("PRINT-XLS-001".into()), runs: None },
            office_xls::Cell { row: 1, col: 0, xf: 15, value: office_xls::CellValue::Number(42.0), runs: None },
        ];
        let mut print = office_xls::PrintSetup::a4();
        print.landscape = true;
        print.left_margin = 0.5;
        print.right_margin = 0.75;
        print.top_margin = 0.25;
        print.bottom_margin = 1.5;
        print.header = "&CPRINT-HEADER".into();
        print.footer = "&CPRINT-FOOTER".into();
        // A print area is a built-in name, not a sheet record.
        let area = office_xls::PrintArea { first: (0, 0), last: (4, 2) };
        let titles = office_xls::PrintTitles { rows: Some((0, 0)), cols: None };
        let sheet = SheetData::new("Print", &cells)
            .with_print(&print)
            .with_print_area(area)
            .with_print_titles(titles);
        let bytes = write_workbook(&[sheet]);
        std::fs::write("samples/written-print.xls", &bytes).unwrap();
        println!("samples/written-print.xls ({} bytes)", bytes.len());
    }

    // A document on a Letter page with one-inch margins all round: the page
    // setup lives in the section properties (`SEPX`), which is why this needs
    // `write_document_with_footnotes` rather than `write_document`.
    {
        use office_doc::write::{write_document_with_footnotes, Documents};
        let paragraphs = vec![
            office_doc::write::Paragraph::text("PAGE-DOC-001 sits on a Letter page."),
            office_doc::write::Paragraph::text("Margins are one inch all round."),
        ];
        let page = office_doc::PageSetup::letter().margins(1440, 1440, 1440, 1440);
        let documents = Documents::default().page_setup(page);
        let doc = write_document_with_footnotes(&paragraphs, &documents);
        std::fs::write("samples/written-page.doc", &doc).unwrap();
        println!("samples/written-page.doc ({} bytes)", doc.len());
    }

    // A document with two lists: a bulleted one and a numbered one. The list
    // definitions live in `PlfLst` (FIB pair 73) and the overrides in `PlfLfo`
    // (pair 74); each paragraph joins them with `ilfo`/`ilvl` in its PAPX.
    {
        use office_doc::write::{write_document_and, Documents, ListSpec, Paragraph};
        let lists = [ListSpec::bullets('\u{2022}'), ListSpec::numbers("1.")];
        let item = |text: &str, ilfo: u16| Paragraph {
            props: ParaProps { ilfo: Some(ilfo), ilvl: Some(0), ..ParaProps::default() },
            ..Paragraph::text(text)
        };
        let paragraphs = vec![
            Paragraph::text("Bullets:"),
            item("WRITER-DOC-101 first bullet", 1),
            item("WRITER-DOC-102 second bullet", 1),
            Paragraph::text("Numbers:"),
            item("WRITER-DOC-103 first number", 2),
            item("WRITER-DOC-104 second number", 2),
        ];
        let documents = Documents::new(&[], &[]).lists(&lists);
        let bytes = write_document_and(&paragraphs, &documents);
        std::fs::write("samples/written-lists.doc", &bytes).unwrap();
        println!("samples/written-lists.doc ({} bytes)", bytes.len());
    }

    // A document with an inline picture: the PNG goes into the `Data` stream and
    // the text carries a picture mark.
    if let Ok(png) = std::fs::read("samples/pixel.png") {
        let paragraphs = vec![
            office_doc::write::Paragraph::text("PICTURE-DOC-777 before the image"),
            office_doc::write::Paragraph::styled(
                vec![office_doc::write::Run::picture(
                    office_doc::write::InlinePicture::new(png.clone(), 480, 480),
                )],
                office_doc::fmt::ParaProps::default(),
            ),
            office_doc::write::Paragraph::text("after the image"),
        ];
        let doc = office_doc::write::write_document(&paragraphs);
        std::fs::write("samples/written-picture.doc", &doc).unwrap();
        println!("samples/written-picture.doc ({} bytes)", doc.len());
    }

    let xls = office_xls::write_minimal("Writer", &cells);
    std::fs::write("samples/written.xls", &xls).unwrap();
    println!("samples/written.xls ({} bytes)", xls.len());

    // Formulas: the text is compiled into a real `rgce` token array, so Excel
    // recalculates instead of showing a frozen number.
    use office_xls::CachedValue;
    let formula = |row: u16, text: &str, cached: f64| Cell {
        row,
        col: 1,
        xf: 15,
        value: CellValue::Formula {
            cached: CachedValue::Number(cached),
            rgce: Vec::new(),
            text: text.into(),
        },
        runs: None,
    };
    let cells = vec![
        Cell { row: 0, col: 0, xf: 15, value: CellValue::Number(10.0), runs: None },
        Cell { row: 1, col: 0, xf: 15, value: CellValue::Number(20.0), runs: None },
        Cell { row: 2, col: 0, xf: 15, value: CellValue::Number(1234.5678), runs: None },
        formula(0, "A1+A2", 30.0),
        formula(1, "A1*A2", 200.0),
        formula(2, "ROUND(A3,1)", 1234.6),
        formula(3, "IF(A1>5,\"big\",\"small\")", 0.0),
        formula(4, "SUM(A1:A2)/2", 15.0),
    ];
    let xls = office_xls::write_minimal("Formulas", &cells);
    std::fs::write("samples/written-formulas.xls", &xls).unwrap();
    println!("samples/written-formulas.xls ({} bytes)", xls.len());

    let cells = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(45356.0), runs: None },
        Cell { row: 1, col: 0, xf: 1, value: CellValue::Number(0.25), runs: None },
        Cell { row: 2, col: 0, xf: 2, value: CellValue::Number(1234.5), runs: None },
        Cell { row: 3, col: 0, xf: 3, value: CellValue::Number(-42.0), runs: None },
    ];
    let xls = office_xls::write_with_formats(
        "Formats",
        &cells,
        &["yyyy-mm-dd", "0.00%", "#,##0.00", "0.00"],
    );
    std::fs::write("samples/written-formats.xls", &xls).unwrap();
    println!("samples/written-formats.xls ({} bytes)", xls.len());

    // A header with PAGE and NUMPAGES fields: field characters are plain text
    // (`docs/doc.md` §14.12).
    {
        let paragraphs = [Paragraph::text("Fields in the header.")];
        let page = office_doc::write::page_field("1");
        let total = office_doc::write::numpages_field("3");
        let header = [Paragraph::text(format!("Page {page} of {total}"))];
        let doc = office_doc::write::write_document_with(
            &paragraphs,
            &office_doc::write::HeaderFooter { header: &header, footer: &[] },
        );
        std::fs::write("samples/written-fields.doc", &doc).unwrap();
        println!("samples/written-fields.doc ({} bytes)", doc.len());
    }

    // One field per instruction the writer maps to a `wdField*` code, so Word
    // can be asked what `Field.Type` it reads (`docs/doc.md` §14.14.2).
    {
        let specs: &[(&str, &str)] = &[
            ("PAGE", "7"),
            ("NUMPAGES", "9"),
            ("NUMWORDS", "123"),
            ("DATE", "2024-01-01"),
            ("TIME", "12:00"),
            ("FILENAME", "ftypes.doc"),
            ("TITLE", "a title"),
            ("AUTHOR", "me"),
            ("SEQ Chapter", "3"),
            ("REF Chapter", "3"),
            ("STYLEREF \"Heading 1\"", "Heading text"),
            ("IF 1 = 1 \"yes\" \"no\"", "yes"),
            ("= 2 * 3", "6"),
            ("AUTONUM", "4"),
            ("AUTONUMLGL", "iv"),
            ("AUTONUMOUT", "IV"),
            ("LISTNUM", "1"),
            ("QUOTE \"said\"", "said"),
            ("DOCPROPERTY \"Title\"", "prop"),
            ("SYMBOL 0x41", "A"),
            ("NOSUCHFIELD x", "cached"),
        ];
        let paragraphs: Vec<Paragraph> = specs
            .iter()
            .enumerate()
            .map(|(i, (code, cached))| {
                Paragraph::text(format!("{}. {}\r", i + 1, office_doc::write::field(code, cached)))
            })
            .collect();
        let doc = write_document(&paragraphs);
        std::fs::write("samples/written-fieldtypes.doc", &doc).unwrap();
        println!("samples/written-fieldtypes.doc ({} bytes)", doc.len());
    }

    // Sheet furniture: a merged title, two column widths, two row heights and
    // frozen panes (docs/xls.md §15.4).
    let cells = [
        Cell { row: 0, col: 0, xf: 15, value: CellValue::Text("WRITER-XLS-LAYOUT".into()), runs: None },
        Cell { row: 2, col: 0, xf: 15, value: CellValue::Text("left".into()), runs: None },
        Cell { row: 2, col: 1, xf: 15, value: CellValue::Number(42.0), runs: None },
        Cell { row: 2, col: 2, xf: 15, value: CellValue::Text("wide".into()), runs: None },
    ];
    let layout = office_xls::write::Layout::default()
        .merge(0, 0, 0, 2)
        .column(0, 20.0)
        .column(1, 5.0)
        .column(2, 30.0)
        .row(0, 40.0)
        .row(2, 22.5)
        .freeze(1, 1);
    let xls = office_xls::write::write_with_layout("Layout", &cells, &[], &layout);
    std::fs::write("samples/written-layout.xls", &xls).unwrap();
    println!("samples/written-layout.xls ({} bytes)", xls.len());

    // Slides with transitions: fade (click), dissolve advancing after 2 s,
    // blinds (click) and a plain slide with no transition.
    {
        let slides = vec![
            SlideSpec::new("Fade in").with_body(&["waits for a click"]).with_transition(
                Transition::new(TransitionKind::Fade),
            ),
            SlideSpec::new("Dissolve in").with_body(&["advances after 2 s"]).with_transition(
                Transition::new(TransitionKind::Dissolve).after(2000),
            ),
            SlideSpec::new("Blinds in").with_transition(
                Transition::new(TransitionKind::Blinds),
            ),
            SlideSpec::new("No transition"),
        ];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-transitions.ppt", &bytes).unwrap();
        println!("samples/written-transitions.ppt ({} bytes)", bytes.len());
    }

    // Slide animations: a fade on the title, and a body that is built level by
    // level, dims after it appears and waits 1.5 s.
    {
        let slides = vec![
            SlideSpec::new("Fades in")
                .with_body(&["one line", "then another"])
                .with_title_animation(Animation::entry(1793))
                .with_body_animation(
                    Animation::entry(1537)
                        .with_text_level(2)
                        .with_after(2)
                        .with_dim([0x80, 0x80, 0x80])
                        .with_delay_ms(1500),
                ),
            SlideSpec::new("Wipes in")
                .with_body(&["a wipe from the left"])
                .with_title_animation(Animation::entry(2817)),
            SlideSpec::new("No animation"),
        ];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-animations.ppt", &bytes).unwrap();
        println!("samples/written-animations.ppt ({} bytes)", bytes.len());
    }

    // The same animations through the template path, which clones the
    // template's shape tree instead of generating one (docs/ppt.md §9.29).
    if let Ok(template) = std::fs::read("samples/ms/minimal.ppt") {
        let slides = vec![
            SlideSpec::new("Cloned fade")
                .with_body(&["one line", "then another"])
                .with_title_animation(Animation::entry(1793))
                .with_body_animation(
                    Animation::entry(1537).with_text_level(2).with_after(2).with_dim([0x80, 0x80, 0x80]),
                ),
            SlideSpec::new("Cloned wipe").with_title_animation(Animation::entry(2817)),
        ];
        let bytes = write_from_slide_template(&template, &slides).unwrap();
        std::fs::write("samples/written-animations-template.ppt", &bytes).unwrap();
        println!("samples/written-animations-template.ppt ({} bytes)", bytes.len());
    }

    // The three effects that live in the slide's own timing tree (§9.30):
    // emphasis, exit and a motion path, one per slide, written from scratch.
    {
        let slides = vec![
            SlideSpec::new("Emphasis")
                .with_body(&["This one grows."])
                .with_body_effect(EffectKind::Emphasis),
            SlideSpec::new("Exit")
                .with_body(&["This one leaves."])
                .with_body_effect(EffectKind::Exit),
            SlideSpec::new("Motion path")
                .with_body(&["This one moves."])
                .with_body_effect(EffectKind::MotionPath),
        ];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-effects.ppt", &bytes).unwrap();
        println!("samples/written-effects.ppt ({} bytes)", bytes.len());
    }

    // The same effect through the clone path: every cloned slide needs a drawing
    // cluster of its own, which is what `cloned_slides_each_get_their_own_cluster`
    // guards.
    {
        let template = std::fs::read("samples/ms/minimal.ppt").unwrap();
        let slides = vec![
            SlideSpec::new("Exit one")
                .with_body(&["First."])
                .with_body_effect(EffectKind::Exit),
            SlideSpec::new("Exit two")
                .with_body(&["Second."])
                .with_body_effect(EffectKind::Exit),
            SlideSpec::new("Exit three")
                .with_body(&["Third."])
                .with_body_effect(EffectKind::Exit),
        ];
        let bytes = write_from_slide_template(&template, &slides).unwrap();
        std::fs::write("samples/written-effects-template.ppt", &bytes).unwrap();
        println!(
            "samples/written-effects-template.ppt ({} bytes)",
            bytes.len()
        );
    }

    // A slide with two plain auto shapes: a filled rectangle and an ellipse.
    {
        let slides = vec![SlideSpec::new("Shapes")
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 200, 90)
                    .at(60, 140)
                    .colour(0x00FF_0000),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 150, 90).at(300, 140).colour(0x0000_FF00),
            ),
        SlideSpec::new("More shapes")
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::RoundedRectangle, 140, 90)
                    .at(40, 160)
                    .colour(0x00FF_0000),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Triangle, 140, 90)
                    .at(210, 160)
                    .colour(0x0000_FF00),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Arrow, 140, 90)
                    .at(380, 160)
                    .colour(0x0000_00FF),
            )
        ];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-shapes.ppt", &bytes).unwrap();
        println!("samples/written-shapes.ppt ({} bytes)", bytes.len());
    }

    // One shape per outline/fill option, so real PowerPoint can report them.
    {
        let slides = vec![SlideSpec::new("Outlines")
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 120, 60)
                    .at(40, 120)
                    .colour(0x0000_FF00)
                    .line_colour(0x00_0000_FF)
                    .line_width(3.0),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 120, 60)
                    .at(200, 120)
                    .colour(0x0000_FF00)
                    .line_dash(4),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 120, 60)
                    .at(360, 120)
                    .colour(0x0000_FF00)
                    .no_line(),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 120, 60)
                    .at(40, 240)
                    .unfilled()
                    .line_colour(0x00_00FF_00)
                    .line_width(2.0),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Triangle, 120, 60)
                    .at(200, 240)
                    .colour(0x0000_FF00)
                    .line_width(6.0)
                    .line_dash(2),
            )];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-outlines.ppt", &bytes).unwrap();
        println!("samples/written-outlines.ppt ({} bytes)", bytes.len());
    }

    // Text drawn inside an auto shape.
    {
        let slides = vec![SlideSpec::new("Shapes with text")
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 240, 90)
                    .at(40, 120)
                    .colour(0x0000_FF00)
                    .line_width(2.0)
                    .text("hello", 20),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 240, 90)
                    .at(320, 120)
                    .colour(0x00_FFFF_00)
                    .text("oval", 28),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::RoundedRectangle, 240, 90)
                    .at(40, 240)
                    .colour(0x0000_00FF)
                    .text("rounded 14", 14),
            )];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-shape-text.ppt", &bytes).unwrap();
        println!("samples/written-shape-text.ppt ({} bytes)", bytes.len());
    }

    // Rotation and mirroring, one case per shape.
    {
        let slides = vec![SlideSpec::new("Turned")
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 100, 50).at(20, 120).rotated(30),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 100, 50).at(140, 120).rotated(90),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 100, 50).at(260, 120).rotated(180),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 100, 50).at(380, 120).rotated(270),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 100, 50).at(20, 240).flipped(),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 100, 50).at(140, 240).flipped_vertical(),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Triangle, 100, 50)
                    .at(260, 240)
                    .rotated(45)
                    .flipped(),
            )];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-rotated.ppt", &bytes).unwrap();
        println!("samples/written-rotated.ppt ({} bytes)", bytes.len());
    }

    // Drop shadows: none, down-right, and one that falls up-left.
    {
        let slides = vec![SlideSpec::new("Shadows")
            .with_auto_shape(AutoShapeSpec::new(AutoShape::Rectangle, 100, 50).at(20, 120))
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 100, 50)
                    .at(160, 120)
                    .shadow(3.0, 3.0),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 100, 50).at(300, 120).shadow(10.0, 5.0),
            )
            .with_auto_shape(
                AutoShapeSpec::new(AutoShape::Oval, 100, 50).at(440, 120).shadow(-4.0, -4.0),
            )];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-shadows.ppt", &bytes).unwrap();
        println!("samples/written-shadows.ppt ({} bytes)", bytes.len());
    }

    // A 16:9 deck: the size lives in the `DocumentAtom` (docs/ppt.md §9.6.6),
    // dimensions plus the slide-size type they imply.
    {
        use office_ppt::write::{write_presentation_sized, SlideSize};
        let slides = vec![
            SlideSpec::new("WRITER-PPT-WIDE").with_body(&["a widescreen slide"]),
            SlideSpec::new("WRITER-PPT-WIDE-2").with_body(&["still sixteen by nine"]),
        ];
        let bytes = write_presentation_sized(&slides, SlideSize::sixteen_by_nine()).unwrap();
        std::fs::write("samples/written-wide.ppt", &bytes).unwrap();
        println!("samples/written-wide.ppt ({} bytes)", bytes.len());
    }

    // Shapes with click actions: two hyperlinks (their URLs shared through the
    // Document's `ExObjList`) and a jump to the next slide (docs/ppt.md §9.31).
    {
        use office_ppt::write::Jump;
        let slides = vec![
            SlideSpec::new("Actions")
                .with_auto_shape(
                    AutoShapeSpec::new(AutoShape::Rectangle, 180, 60)
                        .at(40, 120)
                        .text("example.com", 14)
                        .hyperlink("https://example.com/ppt"),
                )
                .with_auto_shape(
                    AutoShapeSpec::new(AutoShape::Oval, 180, 60)
                        .at(260, 120)
                        .text("next", 14)
                        .jump(Jump::NextSlide),
                ),
            SlideSpec::new("Second").with_auto_shape(
                AutoShapeSpec::new(AutoShape::Rectangle, 180, 60)
                    .at(40, 120)
                    .hyperlink("https://example.com/second"),
            ),
        ];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-actions.ppt", &bytes).unwrap();
        println!("samples/written-actions.ppt ({} bytes)", bytes.len());
    }

    // A hyperlink over part of a shape's text: characters 4..13 of the text
    // ("the guide") link out, the rest stays plain (docs/ppt.md §9.31.1).
    {
        let slides = vec![SlideSpec::new("Text links").with_auto_shape(
            AutoShapeSpec::new(AutoShape::Rectangle, 320, 60)
                .at(40, 120)
                .text("see the guide now", 14)
                .text_link("https://example.com/guide", 4, 13),
        )];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-text-links.ppt", &bytes).unwrap();
        println!("samples/written-text-links.ppt ({} bytes)", bytes.len());
    }

    // Slides hidden from the show: PowerPoint keeps the pages but skips them.
    {
        let slides = vec![
            SlideSpec::new("Shown").with_body(&["played in the show"]),
            SlideSpec::new("Hidden").with_body(&["kept in the file, skipped"]).hidden(),
            SlideSpec::new("Hidden and fading")
                .with_transition(Transition::new(TransitionKind::Fade))
                .hidden(),
        ];
        let bytes = write_presentation(&slides).unwrap();
        std::fs::write("samples/written-hidden-slide.ppt", &bytes).unwrap();
        println!("samples/written-hidden-slide.ppt ({} bytes)", bytes.len());
    }

    // A sheet with a hidden column and a hidden row.
    {
        let cells = vec![
            Cell { row: 0, col: 0, xf: 15, value: CellValue::Text("A1".into()), runs: None },
            Cell { row: 0, col: 1, xf: 15, value: CellValue::Text("hidden column".into()), runs: None },
            Cell { row: 1, col: 0, xf: 15, value: CellValue::Text("hidden row".into()), runs: None },
        ];
        let layout = office_xls::write::Layout::default()
            .column(1, 12.0)
            .hide_column(1)
            .hide_row(1);
        let xls = office_xls::write::write_with_layout("Hidden", &cells, &[], &layout);
        std::fs::write("samples/written-hidden.xls", &xls).unwrap();
        println!("samples/written-hidden.xls ({} bytes)", xls.len());
    }

    // An outline: rows 2..4 in level 1, rows 3..4 also in level 2, row 5 is the
    // collapsed summary, columns B..C in level 1 (docs/xls.md §30).
    {
        use office_xls::write::{write_with_layout, Layout};
        let cells: Vec<Cell> = (0..8u16)
            .map(|row| Cell { row, col: 0, xf: 0, value: CellValue::Number(f64::from(row) + 1.0), runs: None })
            .collect();
        let layout = Layout::default()
            .group_rows(1, 3, 1)
            .group_rows(2, 3, 2)
            .collapse_rows(1, 3)
            .group_columns(1, 2, 1);
        let xls = write_with_layout("Grouped", &cells, &[], &layout);
        std::fs::write("samples/written-grouped.xls", &xls).unwrap();
        println!("samples/written-grouped.xls ({} bytes)", xls.len());
    }

    // Sheet view: no gridlines, no headings, no outline symbols, 125% zoom
    // (docs/xls.md §31).
    {
        use office_xls::write::{write_with_layout, Layout};
        let cells = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("VIEW-001".into()), runs: None }];
        let layout = Layout::default()
            .gridlines(false)
            .headings(false)
            .outline_symbols(false)
            .zoom(125);
        let xls = write_with_layout("View", &cells, &[], &layout);
        std::fs::write("samples/written-view.xls", &xls).unwrap();
        println!("samples/written-view.xls ({} bytes)", xls.len());
    }

    // A protected sheet: A1 stays locked, A2 is marked unlocked.
    {
        let cells = vec![
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("locked".into()), runs: None },
            Cell { row: 1, col: 0, xf: 1, value: CellValue::Number(0.5), runs: None },
        ];
        // The unlocked entry also carries a number format, so the sample shows
        // that clearing the lock bits does not cost the format.
        let xfs = [
            office_xls::write::XfSpec::plain(),
            office_xls::write::XfSpec::format("0.00%").unlocked(),
        ];
        let sheet = office_xls::write::SheetData::new("Guard", &cells)
            .with_xfs(&xfs)
            .with_protection("abc");
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-protected.xls", &xls).unwrap();
        println!("samples/written-protected.xls ({} bytes)", xls.len());
    }

    // Conditional formatting: a bold yellow cell-value rule, a red formula
    // rule and a thin box (docs/xls.md §29).
    {
        let cells: Vec<Cell> = (0..6u16)
            .flat_map(|row| {
                let value = 10.0 + 10.0 * f64::from(row);
                [
                    Cell { row, col: 0, xf: 0, value: CellValue::Number(value), runs: None },
                    Cell { row, col: 1, xf: 0, value: CellValue::Number(value), runs: None },
                ]
            })
            .collect();
        use office_xls::write::{ConditionOperator, ConditionalSpec, Dxf};
        let rules = [
            ConditionalSpec::compare(
                (0, 0),
                (5, 0),
                ConditionOperator::Greater,
                "40",
                Dxf::default().bold().background((255, 255, 0)),
            ),
            ConditionalSpec::formula(
                (0, 1),
                (5, 1),
                "A1>30",
                Dxf::default().colour((255, 0, 0)),
            ),
            ConditionalSpec::between(
                (7, 0),
                (7, 2),
                "1",
                "50",
                Dxf::default().border(office_xls::BoxBorder::thin_box()),
            ),
        ];
        let sheet = office_xls::write::SheetData::new("Conditions", &cells).with_conditional(&rules);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-cf.xls", &xls).unwrap();
        println!("samples/written-cf.xls ({} bytes)", xls.len());
    }

    // A sheet with two cell comments, each with its own author (docs/xls.md §32).
    {
        use office_xls::write::{CommentSpec, SheetData};
        use office_xls::Font;
        let cells = [
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("remark target".into()), runs: None },
            Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("second target".into()), runs: None },
            Cell { row: 2, col: 0, xf: 0, value: CellValue::Number(42.0), runs: None },
        ];
        let notes = [
            CommentSpec::new(0, 0, "first remark").author("bob"),
            CommentSpec::new(1, 0, "second remark
line two").author("amy"),
        ];
        let sheet = SheetData::new("Notes", &cells).with_comments(&notes);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-notes.xls", &xls).unwrap();
        println!("samples/written-notes.xls ({} bytes)", xls.len());

        // A note that styles part of itself (`docs/xls.md` §32.5). The first
        // run starts at 0 so the whole first line is bold and large; the rest
        // keeps the box's own face.
        let bold = Font { name: "Arial".into(), size: 14.0, bold: true, ..Font::default() };
        let red = Font { size: 12.0, colour_index: 10, colour: Some((0xFF, 0, 0)), ..bold.clone() };
        let runs = [(0u16, bold.clone()), (6, red), (17, Font::default_face())];
        let cells = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("styled target".into()),
            runs: None,
        }];
        let notes = [CommentSpec::new(0, 0, "plain BOLD red tail").author("bob").styled(&runs)];
        let sheet = SheetData::new("Styled", &cells).with_comments(&notes);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-note-style.xls", &xls).unwrap();
        println!("samples/written-note-style.xls ({} bytes)", xls.len());
    }

    // Comment boxes with explicit anchors: Excel's default hangs one column
    // right and four rows down; these two sit elsewhere and read back with
    // their corners (docs/xls.md §32.6).
    {
        use office_xls::write::{CommentSpec, SheetData};
        let cells = [Cell {
            row: 1,
            col: 1,
            xf: 0,
            value: CellValue::Text("boxes below".into()), runs: None }];
        let notes = [
            CommentSpec::new(1, 1, "default box").author("me"),
            CommentSpec::new(1, 1, "wide box elsewhere").anchored((0, 3), (6, 8)),
            CommentSpec::new(1, 1, "tall box").anchored((9, 0), (14, 2)),
        ];
        let sheet = SheetData::new("Boxes", &cells).with_comments(&notes);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-note-box.xls", &xls).unwrap();
        println!("samples/written-note-box.xls ({} bytes)", xls.len());
    }

    // A charted sheet: the chart is a substream of its own, and what the sheet
    // holds is the frame plus the `Obj` that names it (docs/xls.md §33).
    {
        use office_xls::write::{ChartKind, ChartSpec, SheetData};
        let mut cells: Vec<Cell> = [
            (0u16, 0u16, "Month"),
            (0, 1, "Sales"),
            (1, 0, "Jan"),
            (2, 0, "Feb"),
            (3, 0, "Mar"),
            (4, 0, "Apr"),
            (5, 0, "May"),
            (6, 0, "Jun"),
        ]
        .into_iter()
        .map(|(row, col, text)| Cell {
            row,
            col,
            xf: 0,
            value: CellValue::Text(text.to_string()), runs: None })
        .collect();
        for row in 1u16..=6 {
            cells.push(Cell {
                row,
                col: 1,
                xf: 0,
                value: CellValue::Number(f64::from(row) * 10.0), runs: None });
        }
        let charts = [
            ChartSpec::new(ChartKind::Line, (1, 6, 1, 1), (8, 0))
                .categories(1, 6, 0)
                .title("WRITER-CHART")
                .series("Sales")
                .axis(0.0, 100.0, 20.0),
            ChartSpec::new(ChartKind::Column, (1, 6, 1, 1), (8, 6))
                .title("WRITER-SECOND")
                .series("Sales")
                .legend(),
        ];
        let sheet = SheetData::new("Chart", &cells).with_charts(&charts);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-chart.xls", &xls).unwrap();
        println!("samples/written-chart.xls ({} bytes)", xls.len());
    }

    // A chart can carry its numbers itself instead of pointing at cells
    // (`docs/xls.md` §33.11): the data rides in the substream's trailing
    // DataFormat group, so the sheet needs no cells behind the chart.
    {
        use office_xls::write::{ChartKind, ChartSpec, SheetData};
        let cells = vec![Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("no cells needed".to_string()), runs: None }];
        let charts = [
            ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (2, 0))
                .inline(&[5.0, 15.0, 25.0, 35.0])
                .inline_categories(&["alpha", "beta", "gamma", "delta"])
                .title("WRITER-INLINE")
                .series("Inline")
                .legend(),
            ChartSpec::new(ChartKind::Pie, (1, 3, 1, 1), (2, 6))
                .inline(&[10.0, 20.0, 30.0])
                .inline_categories(&["Rent", "Food", "Fun"])
                .title("WRITER-INLINE-PIE")
                .series("Shares"),
        ];
        let sheet = SheetData::new("Inline", &cells).with_charts(&charts);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-chart-inline.xls", &xls).unwrap();
        println!("samples/written-chart-inline.xls ({} bytes)", xls.len());
    }

    // Several literal series share one cache group, told apart by the series
    // word every cached point carries (`docs/xls.md` §33.14).
    {
        use office_xls::write::{ChartKind, ChartSpec, SheetData};
        let cells = vec![Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("three literal series".to_string()), runs: None }];
        let charts = [ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (2, 0))
            .inline(&[5.0, 15.0, 25.0, 35.0])
            .inline_categories(&["alpha", "beta", "gamma", "delta"])
            .inline_series("Second", &[10.0, 20.0, 30.0, 40.0])
            .inline_series("Third", &[7.0, 17.0, 27.0, 37.0])
            .title("WRITER-SERIES")
            .series("First")
            .legend()];
        let sheet = SheetData::new("Series", &cells).with_charts(&charts);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-chart-series.xls", &xls).unwrap();
        println!("samples/written-chart-series.xls ({} bytes)", xls.len());
    }

    // Defined names: Excel's name box, three kinds of payload in one record
    // (a range, a constant and a formula that names another name).
    {
        use office_xls::write::{DefinedNameSpec, SheetData};
        let data: Vec<Cell> = [(0u16, 0.0), (1, 1.0), (2, 2.0)]
            .into_iter()
            .map(|(row, value)| Cell {
                row,
                col: 0,
                xf: 0,
                value: CellValue::Number(value), runs: None })
            .collect();
        let rates: Vec<Cell> = [(0u16, 10.0), (1, 20.0)]
            .into_iter()
            .map(|(row, value)| Cell {
                row,
                col: 0,
                xf: 0,
                value: CellValue::Number(value), runs: None })
            .collect();
        let names = [
            DefinedNameSpec::new("MyRange", "Data!$A$1:$B$3"),
            DefinedNameSpec::new("Rate", "0.07"),
            DefinedNameSpec::new("Other", "Rates!$A$1:$A$2"),
            DefinedNameSpec::new("HiddenOne", "Data!$C$3").hidden(),
            DefinedNameSpec::new("Dbl", "Rate*2"),
        ];
        let sheets = [
            SheetData { defined_names: &names, ..SheetData::new("Data", &data) },
            SheetData::new("Rates", &rates),
        ];
        let xls = office_xls::write::write_workbook(&sheets);
        std::fs::write("samples/written-names.xls", &xls).unwrap();
        println!("samples/written-names.xls ({} bytes)", xls.len());
    }

    // Rich text: one shared string, several fonts inside it. A run names a
    // `FONT` record; the text before the first run keeps the cell's own font
    // (docs/xls.md §36).
    {
        use office_xls::write::SheetData;
        use office_xls::Font;
        let plain = Font::default_face();
        let bold = Font { bold: true, ..plain.clone() };
        let big_red =
            Font { size: 18.0, colour: Some((0xFF, 0x00, 0x00)), ..plain.clone() };
        // A colour the 56-entry default table cannot name: Excel pins its own
        // table, so this one comes back black (docs/xls.md §36.4). The size and
        // the italic still arrive, which is why the run is worth keeping.
        let odd = Font {
            size: 14.0,
            italic: true,
            colour: Some((0x12, 0x34, 0x56)),
            ..plain.clone()
        };
        let cells = [
            Cell {
                row: 0,
                col: 0,
                xf: 0,
                value: CellValue::Text("plain BOLD tail".into()),
                runs: Some(vec![(6, bold.clone()), (10, plain.clone())]),
            },
            Cell {
                row: 1,
                col: 0,
                xf: 0,
                value: CellValue::Text("big red".into()),
                runs: Some(vec![(0, big_red), (4, plain.clone())]),
            },
            Cell {
                row: 2,
                col: 0,
                xf: 0,
                value: CellValue::Text("odd colour".into()),
                runs: Some(vec![(0, odd), (6, plain.clone())]),
            },
        ];
        let xls = office_xls::write::write_workbook(&[SheetData::new("Rich", &cells)]);
        std::fs::write("samples/written-rich.xls", &xls).unwrap();
        println!("samples/written-rich.xls ({} bytes)", xls.len());
    }

    // Tab colours: the sheet's `SHEETLAYOUT` record carries a `Color`, not a
    // palette index, so any RGB survives (docs/xls.md §37).
    {
        use office_xls::write::SheetData;
        let plain = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("plain".into()),
            runs: None,
        }];
        let red = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("red".into()),
            runs: None,
        }];
        let odd = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("odd".into()),
            runs: None,
        }];
        let xls = office_xls::write::write_workbook(&[
            SheetData::new("Plain", &plain),
            SheetData::new("Red", &red).with_tab_colour((0xFF, 0x00, 0x00)),
            SheetData::new("Odd", &odd).with_tab_colour((0x12, 0x34, 0x56)),
        ]);
        std::fs::write("samples/written-tabs.xls", &xls).unwrap();
        println!("samples/written-tabs.xls ({} bytes)", xls.len());
    }

    // Data labels: the label block lives inside the series, so it comes from
    // the template like the legend does; a label's custom number format is a
    // workbook-level `FORMAT` record the chart points at (docs/xls.md §33.10).
    {
        use office_xls::write::{ChartKind, ChartSpec, SheetData};
        let mut cells: Vec<Cell> = [(0u16, 0u16, "Month"), (0, 1, "Sales")]
            .into_iter()
            .map(|(row, col, text)| Cell {
                row,
                col,
                xf: 0,
                value: CellValue::Text(text.to_string()), runs: None })
            .collect();
        for row in 1u16..=3 {
            cells.push(Cell {
                row,
                col: 0,
                xf: 0,
                value: CellValue::Text(format!("Q{row}")), runs: None });
            cells.push(Cell {
                row,
                col: 1,
                xf: 0,
                value: CellValue::Number(f64::from(row) * 0.125), runs: None });
        }
        let charts = [
            ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (6, 0))
                .categories(1, 3, 0)
                .title("WRITER-LABELS")
                .series("Sales")
                .labels(),
            ChartSpec::new(ChartKind::Bar, (1, 3, 1, 1), (6, 5))
                .title("WRITER-LABEL-FORMAT")
                .series("Sales")
                .legend()
                .label_format("0.0%"),
        ];
        let sheet = SheetData::new("Labels", &cells).with_charts(&charts);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-chart-labels.xls", &xls).unwrap();
        println!("samples/written-chart-labels.xls ({} bytes)", xls.len());
    }

    // A scatter chart plots one column against another: the series' Y values
    // are link `id = 1`, its X values link `id = 2` (docs/xls.md §33.11).
    {
        use office_xls::write::{ChartKind, ChartSpec, SheetData};
        let mut cells = vec![
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("X".to_string()), runs: None },
            Cell { row: 0, col: 1, xf: 0, value: CellValue::Text("Y".to_string()), runs: None },
        ];
        for row in 1u16..=6 {
            cells.push(Cell { row, col: 0, xf: 0, value: CellValue::Number(f64::from(row)), runs: None });
            cells.push(Cell {
                row,
                col: 1,
                xf: 0,
                value: CellValue::Number(f64::from(row) * 10.0), runs: None });
        }
        let charts = [
            ChartSpec::new(ChartKind::Scatter, (1, 6, 1, 1), (8, 0))
                .categories(1, 6, 0)
                .title("WRITER-SCATTER")
                .series("Sales"),
            ChartSpec::new(ChartKind::Scatter, (1, 6, 1, 1), (8, 6))
                .categories(1, 6, 0)
                .title("WRITER-SCATTER-LEGEND")
                .series("Sales")
                .legend(),
        ];
        let sheet = SheetData::new("Scatter", &cells).with_charts(&charts);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-scatter.xls", &xls).unwrap();
        println!("samples/written-scatter.xls ({} bytes)", xls.len());
    }

    // A radar chart is its own group record (`RadarChart`, 0x103E); it plots
    // one value column against a category column (docs/xls.md §33.13).
    {
        use office_xls::write::{ChartKind, ChartSpec, SheetData};
        let mut cells = vec![
            Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("Cat".to_string()), runs: None },
            Cell { row: 0, col: 1, xf: 0, value: CellValue::Text("Sales".to_string()), runs: None },
        ];
        for row in 1u16..=6 {
            cells.push(Cell {
                row,
                col: 0,
                xf: 0,
                value: CellValue::Text(format!("M{}", row + 1)), runs: None });
            cells.push(Cell {
                row,
                col: 1,
                xf: 0,
                value: CellValue::Number(f64::from(row) * 10.0), runs: None });
        }
        let charts = [
            ChartSpec::new(ChartKind::Radar, (1, 6, 1, 1), (8, 0))
                .categories(1, 6, 0)
                .title("WRITER-RADAR")
                .series("Sales"),
            ChartSpec::new(ChartKind::Radar, (1, 6, 1, 1), (8, 6))
                .categories(1, 6, 0)
                .title("WRITER-RADAR-LEGEND")
                .series("Sales")
                .legend(),
        ];
        let sheet = SheetData::new("Radar", &cells).with_charts(&charts);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-radar.xls", &xls).unwrap();
        println!("samples/written-radar.xls ({} bytes)", xls.len());
    }

    // Two sheets, the second one hidden: Excel keeps its tab but does not
    // show it (`BOUNDSHEET.hsState = 1`).
    {
        let cells = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("on the visible sheet".to_string()), runs: None }];
        let hidden_cells = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("on the hidden sheet".to_string()), runs: None }];
        let sheets = [
            office_xls::write::SheetData::new("Visible", &cells),
            office_xls::write::SheetData::new("Hidden", &hidden_cells).hidden(),
        ];
        let xls = office_xls::write::write_workbook(&sheets);
        std::fs::write("samples/written-hidden-sheets.xls", &xls).unwrap();
        println!("samples/written-hidden-sheets.xls ({} bytes)", xls.len());
    }

    // A worksheet with pictures: the image itself goes into the workbook's
    // drawing group, the sheet keeps a frame over a range of cells.
    if let Ok(png) = std::fs::read("samples/pixel.png") {
        let cells = [Cell {
            row: 0,
            col: 0,
            xf: 0,
            value: CellValue::Text("a picture below".to_string()), runs: None }];
        let pictures = [office_xls::write::PictureSpec::new(&png, (2, 1), (3, 2))];
        let sheet = office_xls::write::SheetData::new("Picture", &cells).with_pictures(&pictures);
        let xls = office_xls::write::write_workbook(&[sheet]);
        std::fs::write("samples/written-picture.xls", &xls).unwrap();
        println!("samples/written-picture.xls ({} bytes)", xls.len());
    }

    // Several sheets in one workbook, each with its own cells, formats and
    // furniture (docs/xls.md §17).
    let first = [
        // `xf` indexes the sheet's `formats`; 15 is past the end, so the
        // title stays General (docs/xls.md §17).
        Cell { row: 0, col: 0, xf: 15, value: CellValue::Text("WRITER-XLS-SHEETS".into()), runs: None },
        Cell { row: 1, col: 0, xf: 0, value: CellValue::Number(45356.0), runs: None },
        Cell { row: 2, col: 0, xf: 1, value: CellValue::Number(0.25), runs: None },
    ];
    let second = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("second sheet".into()), runs: None },
        Cell { row: 1, col: 0, xf: 0, value: CellValue::Bool(true), runs: None },
    ];
    let third = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(3.0), runs: None }];
    let xls = office_xls::write::write_workbook(&[
        office_xls::write::SheetData::new("First", &first)
            .with_formats(&["yyyy-mm-dd", "0.00%"]),
        office_xls::write::SheetData::new("Second", &second),
        office_xls::write::SheetData::new("Third", &third)
            .with_layout(office_xls::write::Layout::default().column(0, 24.0)),
    ]);
    std::fs::write("samples/written-sheets.xls", &xls).unwrap();
    println!("samples/written-sheets.xls ({} bytes)", xls.len());

    // Fonts: a bold header, an italic line, a larger face and a red one
    // (docs/xls.md §18).
    use office_xls::write::XfSpec;
    use office_xls::Font;
    let cells = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("WRITER-XLS-STYLES".into()), runs: None },
        Cell { row: 1, col: 0, xf: 1, value: CellValue::Text("italic 14pt".into()), runs: None },
        Cell { row: 2, col: 0, xf: 2, value: CellValue::Text("red".into()), runs: None },
        Cell { row: 3, col: 0, xf: 3, value: CellValue::Number(0.25), runs: None },
    ];
    let xfs = [
        XfSpec::plain().font(Font { bold: true, size: 14.0, ..Font::default_face() }),
        XfSpec::plain().font(Font { italic: true, size: 14.0, ..Font::default_face() }),
        XfSpec::plain().font(Font { colour: Some((0xC0, 0x00, 0x00)), ..Font::default_face() }),
        XfSpec::format("0.00%").font(Font { bold: true, ..Font::default_face() }),
    ];
    let xls = office_xls::write::write_workbook(&[office_xls::write::SheetData::new("Styles", &cells)
        .with_xfs(&xfs)
        .with_layout(office_xls::write::Layout::default().column(0, 22.0))]);
    std::fs::write("samples/written-styles.xls", &xls).unwrap();
    println!("samples/written-styles.xls ({} bytes)", xls.len());

    // Borders and alignment (docs/xls.md §19).
    use office_xls::{Align, Border, BorderStyle, BoxBorder, VAlign};
    let cells = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("boxed".into()), runs: None },
        Cell { row: 2, col: 0, xf: 1, value: CellValue::Text("thick".into()), runs: None },
        Cell { row: 4, col: 0, xf: 2, value: CellValue::Text("underline".into()), runs: None },
        Cell { row: 6, col: 0, xf: 3, value: CellValue::Text("centred and wrapped text".into()), runs: None },
        Cell { row: 8, col: 0, xf: 4, value: CellValue::Text("indented".into()), runs: None },
        Cell { row: 10, col: 0, xf: 5, value: CellValue::Text("red edge".into()), runs: None },
        Cell { row: 0, col: 2, xf: 6, value: CellValue::Text("diagonal".into()), runs: None },
        Cell { row: 12, col: 0, xf: 7, value: CellValue::Text("turned 45".into()), runs: None },
        Cell { row: 14, col: 0, xf: 8, value: CellValue::Text("turned -45".into()), runs: None },
        Cell { row: 16, col: 0, xf: 9, value: CellValue::Text("stacked".into()), runs: None },
    ];
    let xfs = [
        XfSpec::plain().border(BoxBorder::thin_box()),
        XfSpec::plain().border(BoxBorder::all(Border::new(BorderStyle::Thick))),
        XfSpec::plain().border(BoxBorder {
            bottom: Border::new(BorderStyle::Double),
            ..BoxBorder::default()
        }),
        XfSpec::plain().align(Align::Centre).valign(VAlign::Centre).wrap(true),
        XfSpec::plain().indent(2),
        XfSpec::plain().border(BoxBorder::all(Border::thin().colour((0xFF, 0x00, 0x00)))),
        XfSpec::plain().border(BoxBorder {
            diagonal: Border::new(BorderStyle::Thin),
            diagonal_down: true,
            ..BoxBorder::default()
        }),
        XfSpec::plain().rotation(45),
        XfSpec::plain().rotation(-45),
        XfSpec::plain().stacked(),
    ];
    let xls = office_xls::write::write_workbook(&[office_xls::write::SheetData::new(
        "Borders", &cells,
    )
    .with_xfs(&xfs)
    .with_layout(office_xls::write::Layout::default().column(0, 26.0).column(2, 12.0))]);
    std::fs::write("samples/written-borders.xls", &xls).unwrap();
    println!("samples/written-borders.xls ({} bytes)", xls.len());

    // ---- .xls cell fills ---------------------------------------------------
    use office_xls::write::{Fill, Pattern};
    let cells = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("solid red".into()), runs: None },
        Cell { row: 2, col: 0, xf: 1, value: CellValue::Text("grey 50%".into()), runs: None },
        Cell { row: 4, col: 0, xf: 2, value: CellValue::Text("dark grid".into()), runs: None },
        Cell { row: 6, col: 0, xf: 3, value: CellValue::Text("light trellis".into()), runs: None },
        Cell { row: 8, col: 0, xf: 4, value: CellValue::Text("no fill".into()), runs: None },
    ];
    let xfs = [
        XfSpec::plain().fill(Fill::solid((0xFF, 0x00, 0x00))),
        XfSpec::plain().fill(Fill {
            pattern: Pattern::Gray50,
            fore: Some((0xC0, 0xC0, 0xC0)),
            back: Some((0xFF, 0xFF, 0xFF)),
        }),
        XfSpec::plain().fill(Fill {
            pattern: Pattern::DarkGrid,
            fore: Some((0x00, 0x00, 0x80)),
            back: None,
        }),
        XfSpec::plain().fill(Fill {
            pattern: Pattern::LightTrellis,
            fore: Some((0xFF, 0xFF, 0x00)),
            back: Some((0x00, 0x80, 0x00)),
        }),
        XfSpec::plain(),
    ];
    let xls = office_xls::write::write_workbook(&[office_xls::write::SheetData::new(
        "Fills", &cells,
    )
    .with_xfs(&xfs)
    .with_layout(office_xls::write::Layout::default().column(0, 26.0))]);
    std::fs::write("samples/written-fills.xls", &xls).unwrap();
    println!("samples/written-fills.xls ({} bytes)", xls.len());

    // ---- .xls hyperlinks ---------------------------------------------------
    use office_xls::write::Link;
    let cells = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("links below".into()), runs: None },
        Cell { row: 1, col: 1, xf: 0, value: CellValue::Text("example.com".into()), runs: None },
        Cell { row: 3, col: 1, xf: 0, value: CellValue::Text("mail us".into()), runs: None },
        Cell { row: 5, col: 1, xf: 0, value: CellValue::Text("jump".into()), runs: None },
        Cell { row: 7, col: 1, xf: 0, value: CellValue::Text("span".into()), runs: None },
    ];
    let links = [
        Link::new(1, 1, "https://example.com/page", "example.com")
            .with_tip("go to example"),
        Link::new(3, 1, "mailto:someone@example.com", "mail us"),
        Link::new(5, 1, "", "jump")
            .to_sheet("A9")
            .with_tip("jump there"),
        Link::new(7, 1, "https://example.com/x", "span").spanning(3, 2),
    ];
    let xls = office_xls::write::write_workbook(&[office_xls::write::SheetData::new(
        "Links", &cells,
    )
    .with_links(&links)]);
    std::fs::write("samples/written-links.xls", &xls).unwrap();
    println!("samples/written-links.xls ({} bytes)", xls.len());

    // ---- .xls data validation ---------------------------------------------
    use office_xls::write::ValidationSpec;
    let cells = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("green".into()), runs: None },
        Cell { row: 2, col: 0, xf: 0, value: CellValue::Number(4.0), runs: None },
        Cell { row: 4, col: 0, xf: 0, value: CellValue::Text("beta".into()), runs: None },
        Cell { row: 0, col: 3, xf: 0, value: CellValue::Text("alpha".into()), runs: None },
        Cell { row: 1, col: 3, xf: 0, value: CellValue::Text("beta".into()), runs: None },
        Cell { row: 2, col: 3, xf: 0, value: CellValue::Text("gamma".into()), runs: None },
    ];
    let choices = ["red", "green", "blue"];
    let rules = [
        ValidationSpec::list((0, 0), (0, 0), &choices)
            .prompt("Colour", "pick one of three")
            .error("Not a colour", "red, green or blue"),
        ValidationSpec::whole_between((2, 0), (2, 0), "1", "10"),
        ValidationSpec::list_from_range((4, 0), (4, 0), "D1:D3"),
    ];
    let xls = office_xls::write::write_workbook(&[office_xls::write::SheetData::new(
        "Validation", &cells,
    )
    .with_validations(&rules)]);
    std::fs::write("samples/written-validation.xls", &xls).unwrap();
    println!("samples/written-validation.xls ({} bytes)", xls.len());

    // ---- .xls AutoFilter ---------------------------------------------------
    use office_xls::AutoFilter;
    let cells = [
        Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("name".into()), runs: None },
        Cell { row: 0, col: 1, xf: 0, value: CellValue::Text("kind".into()), runs: None },
        Cell { row: 0, col: 2, xf: 0, value: CellValue::Text("size".into()), runs: None },
        Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("alpha".into()), runs: None },
        Cell { row: 1, col: 1, xf: 0, value: CellValue::Text("red".into()), runs: None },
        Cell { row: 1, col: 2, xf: 0, value: CellValue::Number(10.0), runs: None },
        Cell { row: 2, col: 0, xf: 0, value: CellValue::Text("beta".into()), runs: None },
        Cell { row: 2, col: 1, xf: 0, value: CellValue::Text("green".into()), runs: None },
        Cell { row: 2, col: 2, xf: 0, value: CellValue::Number(20.0), runs: None },
        Cell { row: 3, col: 0, xf: 0, value: CellValue::Text("gamma".into()), runs: None },
        Cell { row: 3, col: 1, xf: 0, value: CellValue::Text("blue".into()), runs: None },
        Cell { row: 3, col: 2, xf: 0, value: CellValue::Number(30.0), runs: None },
    ];
    let xls = office_xls::write::write_workbook(&[office_xls::write::SheetData::new(
        "Filtered", &cells,
    )
    .with_filter(AutoFilter { first: (0, 0), last: (3, 2) })]);
    std::fs::write("samples/written-filter.xls", &xls).unwrap();
    println!("samples/written-filter.xls ({} bytes)", xls.len());
}
