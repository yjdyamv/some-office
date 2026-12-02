//! Patch experiments for the nested-table mystery (doc.md §14.32).
//! `docpatch IN.doc OUT.doc clx-prm-zero` zeroes the piece table's `Prm`.
use office_cfb::Cfb;

fn main() {
    let mut args = std::env::args().skip(1);
    let input = args.next().expect("input");
    let output = args.next().expect("output");
    let what = args.next().expect("what");
    let donor_mirror: Option<Vec<u8>> = if what == "inner-mirror-donor" {
        // The donor file's inner-row mirror: its Data stream at 0x3C, 56
        // bytes (cbGrpprl + the row's sprms).
        let donor_path = args.next().expect("donor .doc path");
        let donor_cfb = Cfb::parse(std::fs::read(&donor_path).unwrap()).unwrap();
        let donor_data = donor_cfb.stream("Data").unwrap().to_vec();
        Some(donor_data[0x3C..0x72].to_vec())
    } else {
        None
    };
    let donor_stsh: Option<Vec<u8>> = if what == "stsh-donor" {
        // The donor file's whole STSH: FIB pair 0 of its table stream.
        let donor_path = args.next().expect("donor .doc path");
        let donor_cfb = Cfb::parse(std::fs::read(&donor_path).unwrap()).unwrap();
        let donor_word = donor_cfb.stream("WordDocument").unwrap().to_vec();
        let donor_table = donor_cfb.stream("1Table").or_else(|_| donor_cfb.stream("0Table")).unwrap().to_vec();
        let o = 0x9A;
        let fc = u32::from_le_bytes(donor_word[o..o + 4].try_into().unwrap());
        let lcb = u32::from_le_bytes(donor_word[o + 4..o + 8].try_into().unwrap());
        Some(donor_table[fc as usize..(fc + lcb) as usize].to_vec())
    } else {
        None
    };
    let donor_dop: Option<Vec<u8>> = if what == "dop-donor" {
        // The donor file's DOP: FIB pair 31 of its table stream.
        let donor_path = args.next().expect("donor .doc path");
        let donor_cfb = Cfb::parse(std::fs::read(&donor_path).unwrap()).unwrap();
        let donor_word = donor_cfb.stream("WordDocument").unwrap().to_vec();
        let donor_table = donor_cfb.stream("1Table").or_else(|_| donor_cfb.stream("0Table")).unwrap().to_vec();
        let o = 0x9A + 31 * 8;
        let fc = u32::from_le_bytes(donor_word[o..o + 4].try_into().unwrap());
        let lcb = u32::from_le_bytes(donor_word[o + 4..o + 8].try_into().unwrap());
        Some(donor_table[fc as usize..(fc + lcb) as usize].to_vec())
    } else {
        None
    };
    let bytes = std::fs::read(&input).unwrap();
    let cfb = Cfb::parse(bytes).unwrap();
    let mut bodies: Vec<(String, Vec<u8>)> = Vec::new();
    for entry in cfb.entries() {
        if entry.kind != office_cfb::EntryKind::Stream {
            continue;
        }
        let name = entry.name.clone();
        let mut body = cfb.stream(&name).unwrap().to_vec();
        if (name == "1Table" || name == "0Table") && what == "clx-prm-zero" {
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
            body[prm_at] = 0;
            body[prm_at + 1] = 0;
        }
        if (name == "1Table" || name == "0Table") && what == "stdf11-40" {
            // Walk the STSH slots and set bit 14 of the istd-11 style's STDF
            // (Word's own "Normal Table" carries 0x4069 where ours has
            // 0x0069).
            let word = cfb.stream("WordDocument").unwrap().to_vec();
            let pair = 0x9A;
            let fc = u32::from_le_bytes(word[pair..pair + 4].try_into().unwrap());
            let lcb = u32::from_le_bytes(word[pair + 4..pair + 8].try_into().unwrap());
            let stsh_at = fc as usize;
            let cb_stshi = u16::from_le_bytes(body[stsh_at..stsh_at + 2].try_into().unwrap()) as usize;
            let mut pos = stsh_at + 2 + cb_stshi;
            for istd in 0..15u16 {
                let cb_std = u16::from_le_bytes(body[pos..pos + 2].try_into().unwrap()) as usize;
                if istd == 11 {
                    let stdf_at = pos + 2;
                    println!(
                        "istd 11 STDF @{} = {:02x} {:02x} -> ",
                        stdf_at, body[stdf_at], body[stdf_at + 1]
                    );
                    body[stdf_at + 1] |= 0x40;
                    println!("{:02x} {:02x}", body[stdf_at], body[stdf_at + 1]);
                }
                pos += 2 + cb_std as usize;
            }
        }
        if (name == "1Table" || name == "0Table") && what == "dop-donor" {
            // Overwrite our DOP (84 bytes at FIB pair 31's fc) with the
            // donor's first 84 bytes: the lcb stays, no pointers move.
            let word = cfb.stream("WordDocument").unwrap().to_vec();
            let dop_pair = 0x9A + 31 * 8;
            let fc = u32::from_le_bytes(word[dop_pair..dop_pair + 4].try_into().unwrap());
            let lcb = u32::from_le_bytes(word[dop_pair + 4..dop_pair + 8].try_into().unwrap()) as usize;
            let dop = donor_dop.as_ref().unwrap();
            let n = lcb.min(dop.len());
            println!("DOP: overwriting {n} bytes at {fc} with the donor's");
            body[fc as usize..fc as usize + n].copy_from_slice(&dop[..n]);
        }
        if (name == "1Table" || name == "0Table") && what == "stsh-donor" {
            // Splice the donor's STSH in at offset 0 (where our writer puts
            // its own) and shift every other table-stream FIB pointer by the
            // length delta.
            let stsh = donor_stsh.as_ref().unwrap();
            let delta = stsh.len() as i64 - body.len() as i64;
            let mut new_body = stsh.clone();
            new_body.extend_from_slice(&body);
            body = new_body;
            let mut word = cfb.stream("WordDocument").unwrap().to_vec();
            for o in (0x9A..0x380).step_by(8) {
                let fc = u32::from_le_bytes(word[o..o + 4].try_into().unwrap());
                let lcb = u32::from_le_bytes(word[o + 4..o + 8].try_into().unwrap());
                if lcb == 0 {
                    continue;
                }
                if fc == 0 {
                    // The STSH itself: same position (offset 0), new length.
                    word[o + 4..o + 8].copy_from_slice(&(stsh.len() as u32).to_le_bytes());
                    continue;
                }
                if fc >= 2246 {
                    let shifted = (fc as i64 + delta) as u32;
                    word[o..o + 4].copy_from_slice(&shifted.to_le_bytes());
                }
            }
            bodies.push(("WordDocument".to_string(), word));
        }
        if name == "Data" {
            if let Some(mirror) = &donor_mirror {
                let at = body.len();
                body.extend_from_slice(mirror);
                println!("donor mirror ({} bytes) appended at {at}", mirror.len());
            }
        }
        if name == "WordDocument" {
            if let Some(mirror) = &donor_mirror {
                // Repoint the two inner row ends' `sprmPTableProps` operands
                // (0x20 and 0x43 in the Data stream) at the transplanted
                // mirror.
                let at = 134u32; // the Data stream's length before the append
                let mut pos = 0usize;
                let mut hits = 0usize;
                while pos + 6 <= body.len() {
                    if body[pos] == 0x6b && body[pos + 1] == 0x64 {
                        let offset = u32::from_le_bytes(body[pos + 2..pos + 6].try_into().unwrap());
                        if offset == 0x20 || offset == 0x43 {
                            body[pos + 2..pos + 6].copy_from_slice(&at.to_le_bytes());
                            hits += 1;
                        }
                        pos += 6;
                    }
                    pos += 1;
                }
                println!("repointed {hits} inner mirrors");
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
