//! Cut one chart template out of an Excel-written donor:
//!
//! ```console
//! $ cargo run -q -p officedump --example cuttemplate -- \
//!       tools/donor-scatter.xls scatter
//! $ cargo run -q -p officedump --example cuttemplate -- \
//!       tools/donor-scatter-legend.xls scatter --legend
//! ```
//!
//! The substream keeps every record a BIFF8 reader needs and drops the 2007
//! extensions; what follows the chart's `EOF` is the sheet's own tail, which
//! the writer carries along (`docs/xls.md` §33.1).
use std::fs;

const DROP: [u16; 11] = [
    0x0850, 0x0852, 0x0853, 0x0856, 0x089C, 0x089D, 0x089E, 0x08A4, 0x08A5, 0x08A6, 0x08A7,
];

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let donor = args.first().cloned().unwrap_or_else(|| "tools/donor-scatter.xls".into());
    let kind = args.get(1).cloned().unwrap_or_else(|| "scatter".into());
    let legend = args.iter().any(|a| a == "--legend");
    let labels = args.iter().any(|a| a == "--labels");
    let bytes = fs::read(&donor).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let data = cfb.stream("Workbook").unwrap().to_vec();

    let mut at = 0usize;
    let mut start = None;
    while at + 4 <= data.len() {
        let id = u16::from_le_bytes([data[at], data[at + 1]]);
        let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
        if id == 0x0809
            && len >= 4
            && u16::from_le_bytes([data[at + 6], data[at + 7]]) == 0x0020
        {
            start = Some(at);
            break;
        }
        at += 4 + len;
    }
    let start = start.expect("chart substream");
    let mut out = Vec::new();
    let mut at = start;
    while at + 4 <= data.len() {
        let id = u16::from_le_bytes([data[at], data[at + 1]]);
        let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
        if !DROP.contains(&id) {
            out.extend_from_slice(&data[at..at + 4 + len]);
        }
        at += 4 + len;
        if id == 0x000A {
            // The chart's `EOF` ends the substream, but the sheet that follows
            // still has its own tail (`WINDOW2`, `SELECTION`, `EOF`); a sheet
            // with a chart carries no tail of its own, so the template must.
            while at + 4 <= data.len() {
                let id = u16::from_le_bytes([data[at], data[at + 1]]);
                let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
                out.extend_from_slice(&data[at..at + 4 + len]);
                at += 4 + len;
                if id == 0x000A {
                    break;
                }
            }
            break;
        }
    }
    let suffix = match (legend, labels) {
        (false, false) => "",
        (true, false) => "-legend",
        (false, true) => "-labels",
        (true, true) => "-legend-labels",
    };
    let name = format!("chart-{kind}{suffix}.bin");
    fs::write(format!("crates/office-xls/templates/{name}"), &out).unwrap();
    println!("{name} {} bytes", out.len());
}
