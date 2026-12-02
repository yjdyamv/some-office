//! Replace the `PowerPoint Document` stream of a `.ppt`:
//! `packppt <base.ppt> <stream.bin> <out.ppt>`.

fn main() {
    let mut args = std::env::args().skip(1);
    let (base, stream, out) = match (args.next(), args.next(), args.next()) {
        (Some(a), Some(b), Some(c)) => (a, b, c),
        _ => {
            eprintln!("usage: packppt <base.ppt> <stream.bin> <out.ppt>");
            std::process::exit(2);
        }
    };
    let cfb = office_cfb::Cfb::parse(std::fs::read(&base).unwrap()).unwrap();
    let doc = std::fs::read(&stream).unwrap();
    let mut bodies: Vec<(String, Vec<u8>)> = Vec::new();
    for entry in cfb.entries() {
        if entry.kind != office_cfb::EntryKind::Stream {
            continue;
        }
        let body = if entry.name.eq_ignore_ascii_case("PowerPoint Document") {
            doc.clone()
        } else {
            cfb.stream(&entry.name).unwrap()
        };
        bodies.push((entry.name.clone(), body));
    }
    let streams: Vec<office_cfb::OutputStream> = bodies
        .iter()
        .map(|(name, body)| office_cfb::OutputStream::new(name, body))
        .collect();
    let bytes = office_cfb::write(&streams);
    std::fs::write(&out, &bytes).unwrap();
    println!("{out} {} bytes", bytes.len());
}
