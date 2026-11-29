//! Dump the character sprms Word actually wrote, run by run.

fn main() {
    let path = std::env::args().nth(1).expect("usage: sprmdump FILE.doc");
    let bytes = std::fs::read(&path).expect("read");
    let cfb = office_cfb::Cfb::parse(bytes).expect("cfb");
    let wd = cfb.stream("WordDocument").expect("WordDocument");
    let table = cfb
        .stream(if wd[0x0B] & 0x02 != 0 { "1Table" } else { "0Table" })
        .expect("table stream");
    let u32_at = |d: &[u8], i: usize| u32::from_le_bytes([d[i], d[i + 1], d[i + 2], d[i + 3]]);
    let plc_fc = u32_at(&wd, 0x9A + 12 * 8) as usize;
    let plc_lcb = u32_at(&wd, 0x9A + 12 * 8 + 4) as usize;
    let plc = &table[plc_fc..plc_fc + plc_lcb];
    let n = (plc_lcb - 4) / 8;
    for i in 0..n {
        let pn = (u32_at(plc, (n + 1) * 4 + i * 4) & 0x3FF_FFFF) as usize;
        let page = &wd[pn * 512..pn * 512 + 512];
        let crun = page[511] as usize;
        for j in 0..crun {
            let start = u32_at(page, j * 4) as usize;
            let end = u32_at(page, (j + 1) * 4) as usize;
            let off = page[4 * (crun + 1) + j] as usize * 2;
            let cb = page[off] as usize;
            let grpprl = &page[off + 1..(off + 1 + cb).min(511)];
            print!("fc {start:#06x}..{end:#06x} off {off:#04x}: ");
            let mut at = 0;
            while at + 2 <= grpprl.len() {
                let sprm = u16::from_le_bytes([grpprl[at], grpprl[at + 1]]);
                let spra = (sprm >> 13) & 0x7;
                let len = match spra {
                    0 | 1 => 1,
                    2 | 4 | 5 => 2,
                    3 => 4,
                    7 => 3,
                    _ => {
                        let cb = grpprl[at + 2] as usize;
                        print!(
                            "sprm {sprm:#06x} var[{cb}]={:02x?} ",
                            &grpprl[at + 3..(at + 3 + cb).min(grpprl.len())]
                        );
                        at += 3 + cb;
                        continue;
                    }
                };
                if at + 2 + len <= grpprl.len() {
                    print!("sprm {sprm:#06x}={:02x?} ", &grpprl[at + 2..at + 2 + len]);
                }
                at += 2 + len;
            }
            println!();
        }
    }
}

