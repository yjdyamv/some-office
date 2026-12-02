//! Dump the hyperlink bookkeeping of a .ppt: the Document's `ExObjList`
//! (0x0409) subtree and every shape's `ClientData` (0xF011) subtree.
//! `linkdump <file.ppt> [slide-index]`.
use office_ppt::{records, RT_DOCUMENT, RT_PPDRAWING, RT_SLIDE};

fn hex(data: &[u8], at: usize, len: usize) -> String {
    data[at..at + len]
        .iter()
        .map(|b| format!("{b:02x}"))
        .collect::<Vec<_>>()
        .join(" ")
}

fn ascii(data: &[u8], at: usize, len: usize) -> String {
    data[at..at + len]
        .iter()
        .map(|&b| if (0x20..0x7f).contains(&b) { b as char } else { '.' })
        .collect()
}

fn dump(data: &[u8], at: usize, end: usize, depth: usize, hex_leaves: bool) {
    for rec in records(data, at, end) {
        let pad = "  ".repeat(depth);
        let head = format!(
            "{}{:04X} v{:X} i{:X} len={}",
            pad, rec.kind, rec.ver, rec.instance, rec.len
        );
        if rec.is_container() {
            println!("{head}");
            dump(data, rec.offset + 8, rec.offset + 8 + rec.len, depth + 1, hex_leaves);
        } else {
            let mut line = head;
            if hex_leaves && rec.len > 0 {
                let show = rec.len.min(96);
                line.push_str(&format!("  {} | {}", hex(data, rec.offset + 8, show), ascii(data, rec.offset + 8, show)));
                if rec.len > show {
                    line.push_str(&format!(" … (+{})", rec.len - show));
                }
            }
            println!("{line}");
        }
    }
}

fn main() {
    let path = std::env::args().nth(1).expect("path");
    let want_slide: Option<usize> = std::env::args().nth(2).map(|s| s.parse().unwrap());
    let data = std::fs::read(&path).expect("read");
    let cfb = office_cfb::Cfb::parse(data).expect("cfb");
    let stream = cfb.stream("PowerPoint Document").expect("stream").to_vec();
    let top = records(&stream, 0, stream.len());

    // The Document's ExObjList (0x0409), if it has one.
    let doc = top.iter().find(|r| r.kind == RT_DOCUMENT).expect("Document");
    for rec in records(&stream, doc.offset + 8, doc.offset + 8 + doc.len) {
        if rec.kind == 0x0409 {
            println!("== ExObjList @{}", rec.offset);
            dump(&stream, rec.offset + 8, rec.offset + 8 + rec.len, 1, true);
        }
    }

    // Every Slide's shape ClientData (0xF011) subtrees.
    let mut index = 0usize;
    for top_rec in top.iter().filter(|r| r.kind == RT_SLIDE) {
        if let Some(want) = want_slide {
            if index != want {
                index += 1;
                continue;
            }
        }
        println!("== slide {index} @{}", top_rec.offset);
        index += 1;
        for rec in records(&stream, top_rec.offset + 8, top_rec.offset + 8 + top_rec.len) {
            if rec.kind != RT_PPDRAWING {
                continue;
            }
            walk_shapes(&stream, rec.offset + 8, rec.offset + 8 + rec.len);
        }
    }
}

fn walk_shapes(data: &[u8], at: usize, end: usize) {
    for rec in records(data, at, end) {
        if rec.is_container() {
            walk_shapes(data, rec.offset + 8, rec.offset + 8 + rec.len);
        } else if rec.kind == 0xF011 || rec.kind == 0xF00D {
            println!("  {:04X} @{} len={}", rec.kind, rec.offset, rec.len);
            dump(data, rec.offset + 8, rec.offset + 8 + rec.len, 2, true);
        }
    }
}
