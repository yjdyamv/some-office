//! Cut the *legend-bearing* chart templates out of one donor that holds six
//! charts (`tools/legend-charts.xls`, one per kind, each `HasLegend = true`).
//!
//! A legend changes the chart's text objects: the entry text is not a record of
//! its own (the legend shows the series name) and the chart title stays the last
//! framed text — so the writer's "series name first, title second" rule still
//! holds, which this example prints to check.
use std::fs;

/// The 2007 extension records a BIFF8 reader has no use for.
const DROP: [u16; 11] = [
    0x0850, 0x0852, 0x0853, 0x0856, 0x089C, 0x089D, 0x089E, 0x08A4, 0x08A5, 0x08A6, 0x08A7,
];

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let donor = args.first().map(String::as_str).unwrap_or("tools/legend-charts.xls");
    let write = args.iter().any(|a| a == "--write");
    let out_dir = "crates/office-xls/templates";
    let bytes = fs::read(donor).unwrap();
    let cfb = office_cfb::Cfb::parse(bytes).unwrap();
    let data = cfb.stream("Workbook").unwrap().to_vec();

    // Where every chart substream begins (the sheet's own BOF is `dt = 0x0010`).
    let mut starts = Vec::new();
    let mut at = 0usize;
    while at + 4 <= data.len() {
        let kind = u16::from_le_bytes([data[at], data[at + 1]]);
        let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
        if kind == 0x0809 && len >= 4 && u16::from_le_bytes([data[at + 6], data[at + 7]]) == 0x0020 {
            starts.push(at);
        }
        at += 4 + len;
    }

    let mut cut: Vec<(String, Vec<u8>)> = Vec::new();
    let mut tail = Vec::new();
    for (i, &start) in starts.iter().enumerate() {
        let stop = starts.get(i + 1).copied().unwrap_or(data.len());
        let mut chart = Vec::new();
        let mut texts: Vec<(usize, String)> = Vec::new();
        let mut depth = 0usize;
        let mut framed = false;
        let mut at = start;
        while at + 4 <= stop {
            let kind = u16::from_le_bytes([data[at], data[at + 1]]);
            let len = u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
            let body = &data[at + 4..(at + 4 + len).min(data.len())];
            if kind == 0x104F {
                framed = true;
            }
            if kind == 0x100D && body.len() >= 4 {
                let cch = body[2] as usize;
                let d = &body[4..];
                let text = if body[3] & 1 != 0 && d.len() >= cch * 2 {
                    let u: Vec<u16> =
                        d[..cch * 2].chunks(2).map(|c| u16::from_le_bytes([c[0], c[1]])).collect();
                    String::from_utf16_lossy(&u)
                } else {
                    String::from_utf8_lossy(&d[..cch.min(d.len())]).to_string()
                };
                texts.push((depth, format!("{text} framed={framed}")));
                framed = false;
            }
            if kind == 0x1033 {
                depth += 1;
            } else if kind == 0x1034 {
                depth = depth.saturating_sub(1);
            }
            if !DROP.contains(&kind) {
                chart.extend_from_slice(&data[at..at + 4 + len]);
            }
            at += 4 + len;
            if kind == 0x000A {
                break;
            }
        }

        let (mut line, mut pie, mut donut, mut area, mut bar) = (false, false, false, false, None);
        let mut a = start;
        while a + 4 <= at {
            let kind = u16::from_le_bytes([data[a], data[a + 1]]);
            let len = u16::from_le_bytes([data[a + 2], data[a + 3]]) as usize;
            let body = &data[a + 4..(a + 4 + len).min(data.len())];
            match kind {
                0x1018 => line = true,
                0x1019 => {
                    pie = true;
                    donut = body.get(2).copied().unwrap_or(0) != 0;
                }
                0x101A => area = true,
                0x1017 => bar = Some(body.get(4).copied().unwrap_or(0) != 0),
                _ => {}
            }
            a += 4 + len;
        }
        let name = if line {
            "line"
        } else if pie {
            if donut {
                "doughnut"
            } else {
                "pie"
            }
        } else if area {
            "area"
        } else if bar == Some(true) {
            "bar"
        } else if bar.is_some() {
            "column"
        } else {
            "other"
        };
        // The last chart is followed by the charted sheet's own end records, which
        // the writer appends after the final chart — every template carries them so
        // a one-chart workbook has them too.
        if i + 1 == starts.len() {
            tail = data[at..].to_vec();
        }
        println!("== chart {i} -> {name}: {} bytes, texts {texts:?}", chart.len());
        cut.push((name.to_string(), chart));
    }
    for (name, mut chart) in cut {
        chart.extend_from_slice(&tail);
        println!("chart-{name}-legend.bin {} bytes", chart.len());
        if write {
            fs::write(format!("{out_dir}/chart-{name}-legend.bin"), &chart).unwrap();
        }
    }
}
