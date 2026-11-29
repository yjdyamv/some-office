//! Copy one byte range out of a compound file's stream.
//!
//! `slice <file> <stream> <start> <len> <out>` — the offsets `xlsrecs` prints are
//! already stream offsets, so this is how a record's exact bytes get inspected
//! (or turned into a template) without a hex editor for the container.
fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    if args.len() != 5 {
        eprintln!("usage: slice <in> <stream> <start> <len> <out>");
        std::process::exit(2);
    }
    let cfb = office_cfb::Cfb::parse(std::fs::read(&args[0]).unwrap()).unwrap();
    let stream = cfb.stream(&args[1]).unwrap();
    let start: usize = args[2].parse().unwrap();
    let len: usize = args[3].parse().unwrap();
    std::fs::write(&args[4], &stream[start..start + len]).unwrap();
    eprintln!("{} bytes at {} -> {}", len, start, args[4]);
}
