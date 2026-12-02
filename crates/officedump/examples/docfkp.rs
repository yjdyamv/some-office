//! Dump the raw PAPX grpprls of a `.doc` and the bytes of its `Data` stream:
//! `docfkp FILE.doc`. Made for the nested-table mystery (doc.md §14.32).
//! `--empty-mirror OUT` repoints every inner row's `0x646B` at an empty
//! `PrcData`, to test whether Word needs the mirror's contents.
use office_cfb::Cfb;

fn main() {
    let mut args = std::env::args().skip(1);
    let path = args.next().expect("path");
    let patch = args.next().is_some_and(|a| a == "--empty-mirror");
    let out = if patch { args.next().expect("out") } else { String::new() };
    let bytes = std::fs::read(&path).unwrap();
    let cfb = Cfb::parse(bytes).unwrap();
    let mut word = cfb.stream("WordDocument").unwrap().to_vec();
    let which = u16::from_le_bytes([word[0x0A], word[0x0B]]);
    let table_name = if which & 0x0200 != 0 { "1Table" } else { "0Table" };
    let table = cfb.stream(table_name).unwrap().to_vec();
    let data = cfb.stream("Data").unwrap_or_default().to_vec();

    if patch {
        // Repoint every `0x646B` whose PrcData is not the first in the Data
        // stream (the outer rows sit at 0) at an empty `PrcData` appended at
        // the end, then rebuild the container.
        let word = &mut word;
        let at = data.len();
        let mut patched = data.clone();
        patched.extend_from_slice(&0u16.to_le_bytes()); // cbGrpprl = 0
        let mut hits = 0usize;
        let mut pos = 0usize;
        while pos + 6 <= word.len() {
            if word[pos] == 0x6b && word[pos + 1] == 0x64 {
                let offset = u32::from_le_bytes(word[pos + 2..pos + 6].try_into().unwrap());
                if offset != 0 {
                    word[pos + 2..pos + 6].copy_from_slice(&(at as u32).to_le_bytes());
                    hits += 1;
                }
                pos += 6;
            }
            pos += 1;
        }
        println!("patched {hits} mirrors -> offset {at}");
        let mut bodies: Vec<(String, Vec<u8>)> = Vec::new();
        for entry in cfb.entries() {
            if entry.kind != office_cfb::EntryKind::Stream {
                continue;
            }
            let body = match entry.name.as_str() {
                "WordDocument" => word.clone(),
                "Data" => patched.clone(),
                other => cfb.stream(other).unwrap().to_vec(),
            };
            bodies.push((entry.name.clone(), body));
        }
        let streams: Vec<office_cfb::OutputStream> = bodies
            .iter()
            .map(|(name, body)| office_cfb::OutputStream::new(name, body))
            .collect();
        std::fs::write(&out, office_cfb::write(&streams)).unwrap();
        println!("saved {out}");
        return;
    }
    let data = &data;

    // The STSH: FIB pairs 2/3 (fcStshfOrig, unused) and 3/3... pair 2 is
    // fcStshf/lcbStshf in the modern numbering (`0x9A + 2*8` is pair 2 =
    // fcStshfOrig; Word writes the real STSH at pair 3's fc). Dump the first
    // one the file points at with a nonzero length, then decode the slot
    // table: cstd slots, each `cbStd` bytes, and print every NONEMPTY one.
    for pair in 0..2 {
        let o = 0x9A + pair * 8;
        let (fc, lcb) = (
            u32::from_le_bytes(word[o..o + 4].try_into().unwrap()),
            u32::from_le_bytes(word[o + 4..o + 8].try_into().unwrap()),
        );
        if lcb == 0 {
            continue;
        }
        println!("STSH pair {pair} fc={fc} lcb={lcb}");
        let stsh = &table[fc as usize..(fc + lcb) as usize];
        let cb_stshi = u16::from_le_bytes(stsh[0..2].try_into().unwrap()) as usize;
        let cstd = u16::from_le_bytes(stsh[2..4].try_into().unwrap()) as usize;
        let cb_base = u16::from_le_bytes(stsh[4..6].try_into().unwrap()) as usize;
        println!("  cbStshi={cb_stshi} cstd={cstd} cbSTDBaseInFile={cb_base}");
        let mut pos = 2 + cb_stshi;
        for istd in 0..cstd {
            let Some(cb_std) = stsh.get(pos..pos + 2).map(|b| u16::from_le_bytes(b.try_into().unwrap())) else { break };
            if cb_std as usize > 2 && istd >= 10 {
                let def = &stsh[pos + 2..(pos + 2 + cb_std as usize).min(stsh.len())];
                // The name lives after the STDBase: cch (2 bytes, UTF-16).
                let name_at = 2 + cb_base;
                let name = if let Some(cch) = def.get(name_at..name_at + 2).map(|b| u16::from_le_bytes(b.try_into().unwrap())) {
                    let chars: Vec<char> = def[name_at + 2..]
                        .chunks_exact(2)
                        .take(cch as usize)
                        .map(|c| char::from_u32(u16::from_le_bytes(c.try_into().unwrap()) as u32).unwrap_or('?'))
                        .collect();
                    chars.into_iter().collect::<String>()
                } else {
                    String::new()
                };
                println!("  istd={istd} cbStd={cb_std} name=[{name}] head={}",
                    def.iter().take(12).map(|b| format!("{b:02x}")).collect::<Vec<_>>().join(" "));
            }
            pos += 2 + cb_std as usize;
        }
        break;
    }

    // The DOP: FIB pair 31.
    let dop_pair = 0x9A + 31 * 8;
    let (dfc, dlcb) = (
        u32::from_le_bytes(word[dop_pair..dop_pair + 4].try_into().unwrap()),
        u32::from_le_bytes(word[dop_pair + 4..dop_pair + 8].try_into().unwrap()),
    );
    println!("DOP fc={dfc} lcb={dlcb}");
    if let Some(dop) = table.get(dfc as usize..(dfc + dlcb) as usize) {
        for (i, chunk) in dop.chunks(16).take(8).enumerate() {
            let hex: Vec<String> = chunk.iter().map(|b| format!("{b:02x}")).collect();
            println!("  {:04x}  {}", i * 16, hex.join(" "));
        }
    }

    // FIB head: nFib, flags, the story lengths and the piece-table pointer.
    println!("FIB nFib={:#06x} flags={:#010x}", {
        let n = u16::from_le_bytes(word[2..4].try_into().unwrap());
        n
    }, u32::from_le_bytes(word[6..10].try_into().unwrap()));
    println!(
        "FIB head 0x00..0x30: {}",
        word[..0x30].iter().map(|b| format!("{b:02x}")).collect::<Vec<_>>().join(" ")
    );
    println!(
        "FIB 0x080..0x0C0:    {}",
        word[0x80..0xC0].iter().map(|b| format!("{b:02x}")).collect::<Vec<_>>().join(" ")
    );
    for (name, at) in [("ccpText", 0x4C), ("ccpFtn", 0x50), ("ccpHdd", 0x54), ("ccpAtn", 0x5C), ("ccpEdn", 0x60)] {
        let v = u32::from_le_bytes(word[at..at + 4].try_into().unwrap());
        println!("FIB {name}={v}");
    }
    let clx_pair = 0x9A + 33 * 8;
    let (cfc, clcb) = (
        u32::from_le_bytes(word[clx_pair..clx_pair + 4].try_into().unwrap()),
        u32::from_le_bytes(word[clx_pair + 4..clx_pair + 8].try_into().unwrap()),
    );
    println!("FIB fcClx={cfc} lcb={clcb}");
    if let Some(clx) = table.get(cfc as usize..(cfc + clcb) as usize) {
        // The CLX ends with one Pcd per piece: [fc(4) | prm(2)]; the piece's
        // fc carries the compression flag in its low bit.
        let tail = clx.len() - 4;
        let pieces = (clx[tail..] != [0xFD, 0xFF, 0xFF, 0xFF][..]).then_some(());
        let _ = pieces;
        let count = ((clcb as usize) - 4 - 4) / (4 + 8) * 0 + {
            // last 4 bytes are the final fc; before them: 8-byte Pcds after a
            // RgPieceStart... simpler: the Pcd array is (clcb-4-4)/12 entries
            // after the (variable) RgPrc — print the tail instead.
            0
        };
        let _ = count;
        let from = clx.len().saturating_sub(64);
        println!("CLX tail (from {from}, {} bytes):", clx.len() - from);
        for (i, chunk) in clx[from..].chunks(16).enumerate() {
            let hex: Vec<String> = chunk.iter().map(|b| format!("{b:02x}")).collect();
            println!("  {:04x}  {}", from + i * 16, hex.join(" "));
        }
    }

    // FIB pair 13 = PlcfBtePapx (docs: 0x9A + 13*8).
    let o = 0x9A + 13 * 8;
    let fc = u32::from_le_bytes(word[o..o + 4].try_into().unwrap());
    let lcb = u32::from_le_bytes(word[o + 4..o + 8].try_into().unwrap());
    let plc = &table[fc as usize..(fc + lcb) as usize];
    let n = (plc.len() - 4) / 8;
    let mut pages = Vec::new();
    for i in 0..n {
        let pn = u32::from_le_bytes(plc[(n + 1) * 4 + i * 4..(n + 1) * 4 + i * 4 + 4].try_into().unwrap());
        pages.push(pn as usize * 512);
    }
    for start in pages {
        let page = &word[start..start + 512];
        let crun = page[511] as usize;
        println!("PAPX FKP @{} crun={}", start, crun);
        for i in 0..crun {
            let fc = u32::from_le_bytes(page[i * 4..i * 4 + 4].try_into().unwrap());
            let bo = page[(crun + 1) * 4 + i * 13] as usize;
            if bo == 0 {
                println!("  fc={:#06x} bo=0 (no PAPX)", fc);
                continue;
            }
            let off = bo * 2;
            let cb = page[off] as usize;
            let (payload_at, len) = if cb == 0 {
                (off + 2, page[off + 1] as usize * 2)
            } else {
                (off + 1, cb * 2 - 1)
            };
            let grpprl = &page[payload_at..(payload_at + len).min(512)];
            println!(
                "  fc={:#06x} bo={} len={} {}",
                fc,
                bo,
                grpprl.len(),
                grpprl.iter().map(|b| format!("{b:02x}")).collect::<Vec<_>>().join(" ")
            );
        }
    }
    if let Ok(data) = cfb.stream("Data") {
        println!("Data stream ({} bytes):", data.len());
        for (i, chunk) in data.chunks(16).enumerate() {
            let hex: Vec<String> = chunk.iter().map(|b| format!("{b:02x}")).collect();
            let ascii: String = chunk
                .iter()
                .map(|&b| if (0x20..0x7f).contains(&b) { b as char } else { '.' })
                .collect();
            println!("  {:04x}  {:<47}  {}", i * 16, hex.join(" "), ascii);
        }
    } else {
        println!("no Data stream");
    }
}

