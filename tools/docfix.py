"""In-place patching of a .doc (CFB) stream, for experiments.

`stream_off` turns an offset inside a CFB stream into a file offset, so a patch
of the same length needs no rebuild of the compound file.
"""
import struct
import sys

sys.path.insert(0, 'tools')
from cfb_list import CFB
from cfbw import stream_map


def word_off(c, name):
    """File offsets of every byte of stream `name`, in stream order."""
    out = []
    for off, ln in stream_map(c, name):
        out.extend(range(off, off + ln))
    return out


def patch(path, dst, edits):
    """edits: list of (stream name, stream offset, bytes)."""
    c = CFB(path)
    d = bytearray(open(path, 'rb').read())
    for name, off, data in edits:
        m = word_off(c, name)
        assert off + len(data) <= len(m), (name, off, len(data), len(m))
        for i, b in enumerate(data):
            d[m[off + i]] = b
    open(dst, 'wb').write(bytes(d))
    return dst


def table_name(wd):
    return '1Table' if struct.unpack_from('<H', wd, 0x0A)[0] & 0x0200 else '0Table'


def pair(wd, idx):
    off = 0x9A + idx * 8
    return struct.unpack_from('<II', wd, off)
