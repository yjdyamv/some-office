//! Dump the `Workbook` stream, or strip the 2007 chart extensions from the chart
//! substream: `stripchart <in.xls> <out-stream.bin> [strip]`.
fn main() {
    let mut args = std::env::args().skip(1);
    let (src, out) = (args.next().unwrap(), args.next().unwrap());
    let strip = args.next().is_some();
    let bytes = std::fs::read(&src).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let data = cfb.stream("Workbook").unwrap().to_vec();
    if !strip {
        std::fs::write(&out, &data).unwrap();
        return;
    }
    const DROP: [u16; 11] = [
        0x0850, 0x0852, 0x0853, 0x0856, 0x089C, 0x089D, 0x089E, 0x08A4, 0x08A5, 0x08A6, 0x08A7,
    ];
    let mut res = Vec::with_capacity(data.len());
    let mut at = 0usize;
    let mut chart_start: Option<usize> = None;
    while at + 4 <= data.len() {
        let kind = u16::from_le_bytes([data[at], data[at + 1]]);
        let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
        if kind == 0x0809 && len >= 4 {
            let dt = u16::from_le_bytes([data[at + 6], data[at + 7]]);
            if dt == 0x0020 && chart_start.is_none() {
                chart_start = Some(at);
            }
        }
        let inside = chart_start.is_some_and(|s| at >= s);
        let drop = inside && DROP.contains(&kind);
        if !drop {
            res.extend_from_slice(&data[at..at + 4 + len]);
        }
        at += 4 + len;
    }
    std::fs::write(&out, &res).unwrap();
    println!("{out}: {} -> {} bytes", data.len(), res.len());
}
