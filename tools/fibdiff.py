"""Compare the FIB field tables of two .doc files.

Usage: python tools/fibdiff.py a.doc b.doc

Prints nFib, flags, ccp counts, tlen/wdlen and, for every `fc/lcb` pair that
differs, the slice each file points at. Word writes pairs this writer leaves at
zero, so the tail of the table is expected to differ; the useful signal is a
pair whose *slice* differs while the text is meant to be the same.
"""
import struct,sys
sys.path.insert(0,'tools')
from cfb_list import CFB
def u32(d,o): return struct.unpack_from('<I',d,o)[0]
def u16(d,o): return struct.unpack_from('<H',d,o)[0]
def dump(path):
    c=CFB(path); wd=c.read('WordDocument')
    flags=u16(wd,0x0A)
    t=c.read('1Table' if flags&0x0200 else '0Table')
    nfib=u16(wd,2); csw=u16(wd,0x20)
    ccp=[u32(wd,0x4C+4*i) for i in range(8)]
    off=0x20+2+csw*2
    cslw=u16(wd,off); off+=2+cslw*4
    cbRgFcLcb=u16(wd,off); off+=2
    n=cbRgFcLcb*2
    pairs={}
    for i in range(n):
        fc,lcb=u32(wd,off+i*8),u32(wd,off+i*8+4)
        if lcb: pairs[i]=(fc,lcb)
    return dict(path=path,nfib=nfib,flags=flags,ccp=ccp,pairs=pairs,tlen=len(t),wdlen=len(wd),t=t)
a=dump(sys.argv[1]); b=dump(sys.argv[2])
for k in ['nfib','flags','ccp','tlen','wdlen']:
    print("%-6s A=%-30s B=%s"%(k,a[k],b[k]))
keys=sorted(set(a['pairs'])|set(b['pairs']))
print("\npair  A(fc,lcb)                B(fc,lcb)               note")
for i in keys:
    pa=a['pairs'].get(i); pb=b['pairs'].get(i)
    note=''
    if pa and pb:
        ta=a['t'][pa[0]:pa[0]+pa[1]]; tb=b['t'][pb[0]:pb[0]+pb[1]]
        note='SAME' if ta==tb else 'DIFF len %d/%d'%(pa[1],pb[1])
    elif pa: note='only A'
    else: note='only B'
    print("%4d  %-24s %-24s %s"%(i,pa,pb,note))
