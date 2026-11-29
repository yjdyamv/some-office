//! Cut the chart templates out of Excel-written donors: for each donor, the
//! chart substream (minus the 2007 extensions) plus the sheet's chart frame,
//! its `Obj`, and the globals' drawing group.
use std::fs;

const DROP: [u16; 11] = [
    0x0850, 0x0852, 0x0853, 0x0856, 0x089C, 0x089D, 0x089E, 0x08A4, 0x08A5, 0x08A6, 0x08A7,
];

fn main() {
    let out_dir = "crates/office-xls/templates";
    fs::create_dir_all(out_dir).unwrap();
    for kind in ["line", "column", "bar", "pie", "area", "doughnut"] {
        let path = format!("tools/donor-{kind}.xls");
        let bytes = fs::read(&path).unwrap();
        let cfb = office_cfb::Cfb::parse(bytes).unwrap();
        let data = cfb.stream("Workbook").unwrap();
        // Find the chart substream.
        let mut at = 0usize;
        let mut start = None;
        let mut end = None;
        while at + 4 <= data.len() {
            let kind_id = u16::from_le_bytes([data[at], data[at + 1]]);
            let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
            if kind_id == 0x0809 && len >= 4 {
                let dt = u16::from_le_bytes([data[at + 6], data[at + 7]]);
                if dt == 0x0020 && start.is_none() {
                    start = Some(at);
                } else if dt == 0x0010 && start.is_some() && end.is_none() {
                    end = Some(at);
                }
            }
            at += 4 + len;
        }
        let start = start.expect("chart substream");
        let end = end.unwrap_or(data.len());
        let mut chart = Vec::new();
        let mut at = start;
        while at < end {
            let kind_id = u16::from_le_bytes([data[at], data[at + 1]]);
            let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
            let inside_chart = at >= start;
            if !(inside_chart && DROP.contains(&kind_id)) {
                chart.extend_from_slice(&data[at..at + 4 + len.min(data.len() - at - 4)]);
            }
            at += 4 + len;
        }
        fs::write(format!("{out_dir}/chart-{kind}.bin"), &chart).unwrap();
        println!("chart-{kind}.bin {} bytes", chart.len());
        if kind == "line" {
            // Sheet-side pieces, from the same donor.
            let mut at = 0usize;
            let mut sheet = None;
            let mut frame = None;
            let mut obj = None;
            let mut group = None;
            while at + 4 <= data.len() {
                let kind_id = u16::from_le_bytes([data[at], data[at + 1]]);
                let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
                if kind_id == 0x0809 {
                    let dt = u16::from_le_bytes([data[at + 6], data[at + 7]]);
                    if dt == 0x0010 && sheet.is_none() {
                        sheet = Some(at);
                    }
                }
                let body = &data[at + 4..at + 4 + len];
                match (kind_id, sheet) {
                    (0x00EC, Some(s)) if at > s && frame.is_none() => frame = Some(body.to_vec()),
                    (0x005D, Some(s)) if at > s && obj.is_none() => obj = Some(body.to_vec()),
                    (0x00EB, None) if at < sheet.unwrap_or(usize::MAX) => group = Some(body.to_vec()),
                    _ => {}
                }
                at += 4 + len;
            }
            fs::write(format!("{out_dir}/chart-frame.bin"), frame.unwrap()).unwrap();
            fs::write(format!("{out_dir}/chart-obj.bin"), obj.unwrap()).unwrap();
            fs::write(format!("{out_dir}/chart-group.bin"), group.unwrap()).unwrap();
            println!("frame/obj/group written");
        }
    }
}
