//! Readers must never panic on a damaged file.
//!
//! A `.doc`/`.xls`/`.ppt` that a mail filter cut in half, or a byte that a bad
//! write flipped, has to come back as `Err` — a panic would force every caller
//! to wrap a parser in `catch_unwind` before pointing it at untrusted input.
//! Two sweeps run over every sample: truncation (prefixes at 24 lengths) and
//! corruption (a handful of random bytes changed, 24 rounds). Files over 300 KB
//! are skipped to keep the test in the second range.

use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::{Path, PathBuf};

fn samples(dir: &Path, out: &mut Vec<PathBuf>) {
    let Ok(entries) = std::fs::read_dir(dir) else {
        return;
    };
    for entry in entries.flatten() {
        let path = entry.path();
        if path.is_dir() {
            samples(&path, out);
        } else if matches!(
            path.extension().and_then(|e| e.to_str()),
            Some("doc" | "xls" | "ppt")
        ) && path.metadata().is_ok_and(|m| m.len() <= 300_000)
        {
            out.push(path);
        }
    }
}

fn parse(path: &Path, bytes: &[u8]) {
    match path.extension().and_then(|e| e.to_str()) {
        Some("doc") => drop(office_doc::parse(bytes)),
        Some("xls") => drop(office_xls::parse(bytes)),
        _ => drop(office_ppt::parse(bytes)),
    }
}

/// xorshift64, so the sweep is repeatable without a dependency.
fn next(state: &mut u64) -> u64 {
    let mut x = *state;
    x ^= x << 13;
    x ^= x >> 7;
    x ^= x << 17;
    *state = x;
    x
}

fn all() -> Vec<PathBuf> {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../samples");
    let mut out = Vec::new();
    samples(&root, &mut out);
    out.sort();
    assert!(out.len() > 20, "only {} samples found", out.len());
    out
}

#[test]
fn a_truncated_file_is_an_error() {
    for path in all() {
        let bytes = std::fs::read(&path).unwrap();
        let step = (bytes.len() / 24).max(1);
        let mut cut = 0;
        while cut < bytes.len() {
            let prefix = &bytes[..cut];
            let result = catch_unwind(AssertUnwindSafe(|| parse(&path, prefix)));
            assert!(
                result.is_ok(),
                "{} panicked when truncated to {cut} of {} bytes",
                path.display(),
                bytes.len()
            );
            cut += step;
        }
    }
}

#[test]
fn a_corrupted_file_is_an_error() {
    for path in all() {
        let bytes = std::fs::read(&path).unwrap();
        let mut state = 0x2545_F491_4F6C_DD1D;
        for round in 0..24 {
            let mut copy = bytes.clone();
            let hits = 3 + (next(&mut state) % 20) as usize;
            let mut changed = Vec::with_capacity(hits);
            for _ in 0..hits {
                let at = (next(&mut state) as usize) % copy.len();
                copy[at] = (next(&mut state) & 0xFF) as u8;
                changed.push(at);
            }
            let result = catch_unwind(AssertUnwindSafe(|| parse(&path, &copy)));
            assert!(
                result.is_ok(),
                "{} panicked with bytes {changed:?} changed (round {round})",
                path.display()
            );
        }
    }
}
