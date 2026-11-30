"""Dump every Word story of one or more .doc files with CP labels.

Usage: python tools/storydump.py a.doc [b.doc ...]

Prints, per file: the eight `ccp*` counts, the CLX piece table, the note PLCs
and each story's characters (control characters as <xx>). The story bounds come
from the running sum of `ccp*`, i.e. exactly the walk a reader does, so this
shows whether a story's characters land where its PLCs say they do.
"""
import os
import struct
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cfb_list import CFB


def u32(d, o):
    return struct.unpack_from('<I', d, o)[0]


def u16(d, o):
    return struct.unpack_from('<H', d, o)[0]


def load(path):
    c = CFB(path)
    wd = c.read('WordDocument')
    flags = u16(wd, 0x0A)
    table = c.read('1Table' if flags & 0x0200 else '0Table')
    ccp = [u32(wd, 0x4C + 4 * i) for i in range(8)]
    off = 0x9A + 33 * 8
    fc_clx, lcb = u32(wd, off), u32(wd, off + 4)
    clx = table[fc_clx:fc_clx + lcb]
    at = 0
    while at < len(clx) and clx[at] == 1:
        at += 3 + u16(clx, at + 1)
    lcb2 = u32(clx, at + 1)
    plc = clx[at + 5:at + 5 + lcb2]
    n = (lcb2 - 4) // 12
    pieces = []
    for i in range(n):
        a, b = u32(plc, i * 4), u32(plc, (i + 1) * 4)
        base = (n + 1) * 4 + i * 8
        fl = u16(plc, base)
        fcraw = u32(plc, base + 2)
        pieces.append((a, b, fcraw & 0x3FFFFFFF, (fcraw >> 30) & 1, fl))
    return wd, table, ccp, pieces


def chars(wd, pieces, a, b):
    out = []
    for cp in range(a, b):
        for x, y, base, comp, _fl in pieces:
            if x <= cp < y:
                rel = cp - x
                if comp:
                    out.append(wd[base // 2 + rel])
                else:
                    out.append(u16(wd, base + 2 * rel))
                break
        else:
            out.append(None)
    return out


def plc(wd, table, pair, elemsize):
    off = 0x9A + pair * 8
    fc, lcb = u32(wd, off), u32(wd, off + 4)
    if not lcb:
        return None
    d = table[fc:fc + lcb]
    n = (lcb - 4) // (4 + elemsize)
    cps = [u32(d, i * 4) for i in range(n + 1)]
    ents = [] if elemsize == 0 else [u16(d, (n + 1) * 4 + i * elemsize) for i in range(n)]
    return cps, ents


def fmt(s):
    out = []
    for i, c in enumerate(s):
        if c is None:
            out.append('%x:??' % i)
        elif c < 0x20:
            out.append('%x:<%02x>' % (i, c))
        else:
            out.append('%x:%s' % (i, chr(c)))
    return ''.join(out)


STORIES = [
    ('body', 0),
    ('ftn', 1),
    ('hdd', 2),
    ('macro', 3),
    ('atn', 4),
    ('edn', 5),
    ('txbx', 6),
    ('hdrtxbx', 7),
]


def main():
    for path in sys.argv[1:]:
        wd, table, ccp, pieces = load(path)
        print('==', path)
        print('   ccp', ccp, 'sum', sum(ccp), 'wd', len(wd), 'table', len(table))
        for a, b, base, comp, fl in pieces:
            print('   piece %d..%d fc=0x%X comp=%d fl=0x%04x' % (a, b, base, comp, fl))
        # Pairs 12/13 are the CHPX/PAPX format-page BTEs, not the annotations;
        # comments live in pairs 4 (`PlcfandRef`) and 5 (`PlcfandTxt`).
        # FRD is 2 bytes; the comment reference carries a 30-byte `ATRDPre10`.
        for pair, es, name in [(2, 2, 'fndRef'), (3, 0, 'fndTxt'), (4, 30, 'andRef'),
                               (5, 0, 'andTxt'), (46, 2, 'endRef'), (47, 0, 'endTxt')]:
            print('   %-7s' % name, plc(wd, table, pair, es))
        for pair, name in [(11, 'PlcfHdd'), (6, 'PlcfSed')]:
            off = 0x9A + pair * 8
            fc, lcb = u32(wd, off), u32(wd, off + 4)
            d = table[fc:fc + lcb] if lcb else b''
            print('   %-7s' % name, [u32(d, i * 4) for i in range(lcb // 4)] if lcb else None)
        at = 0
        for name, i in STORIES:
            n = ccp[i]
            if not n:
                continue
            s = chars(wd, pieces, at, at + n)
            print('   %-7s cp %d..%d' % (name, at, at + n), fmt(s))
            at += n


if __name__ == '__main__':
    main()
