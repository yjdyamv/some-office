//! Patch experiments for the nested-table mystery (doc.md §14.32).
//! `docpatch IN.doc OUT.doc clx-prm-zero` zeroes the piece table's `Prm`.
use office_cfb::Cfb;

fn main() {
    let mut args = std::env::args().skip(1);
    let input = args.next().expect("input");
    let output = args.next().expect("output");
    let what = args.next().expect("what");
    let bytes = std::fs::read(&input).unwrap();
    let cfb = Cfb::parse(bytes).unwrap();
    let mut bodies: Vec<(String, Vec<u8>)> = Vec::new();
    for entry in cfb.entries() {
        if entry.kind != office_cfb::EntryKind::Stream {
            continue;
        }
        let name = entry.name.clone();
        let mut body = cfb.stream(&name).unwrap().to_vec();
        if name == "1Table" || name == "0Table" {
            // The CLX sits at FIB pair 33 of the WordDocument stream; find the
            // piece table's Prm words: they are the 2 bytes before each 4-byte
            // fc in the Pcd array at the end of the CLX. With one piece the
            // Prm sits at clx_end - 4 - 2.
            let word = cfb.stream("WordDocument").unwrap().to_vec();
            let pair = 0x9A + 33 * 8;
            let fc = u32::from_le_bytes(word[pair..pair + 4].try_into().unwrap());
            let lcb = u32::from_le_bytes(word[pair + 4..pair + 8].try_into().unwrap());
            let clx = &body[fc as usize..(fc + lcb) as usize];
            // The piece table's `Pcd` ends 8 bytes before the CLX ends, and
            // its `Prm` is the first two of those eight (our writer's layout).
            let prm_at = fc as usize + lcb as usize - 8;
            println!(
                "CLX tail: {} | prm @{} = {:02x} {:02x}",
                clx.iter().map(|b| format!("{b:02x}")).collect::<Vec<_>>().join(" "),
                prm_at, body[prm_at], body[prm_at + 1]
            );
            if what == "clx-prm-zero" {
                body[prm_at] = 0;
                body[prm_at + 1] = 0;
            }
            if what == "clx-prm-280" {
                // The donor's piece carries `Prm = 0x0280` on every paragraph.
                body[prm_at] = 0x80;
                body[prm_at + 1] = 0x02;
            }
        }
        bodies.push((name, body));
    }
    let streams: Vec<office_cfb::OutputStream> = bodies
        .iter()
        .map(|(name, body)| office_cfb::OutputStream::new(name, body))
        .collect();
    std::fs::write(&output, office_cfb::write(&streams)).unwrap();
    println!("saved {output}");
}
