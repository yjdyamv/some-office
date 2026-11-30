import struct,sys
sys.path.insert(0,'tools')
from cfb_list import CFB
def stream_map(c,name):
    """return list of (abs_file_offset, length) segments for stream data"""
    e=[x for x in c.entries if x[1]==name and x[2]==2][0]
    st,sz=e[3],e[4]
    segs=[]
    if sz<c.cutoff:
        root=[x for x in c.entries if x[2]==5][0]
        mbase=(root[3]+1)*c.ssz
        s=st
        while s<0xFFFFFFFA and s<len(c.minifat) and sz>0:
            take=min(c.mssz,sz)
            segs.append((mbase+s*c.mssz,take)); sz-=take; s=c.minifat[s]
    else:
        s=st
        while s<0xFFFFFFFA and s<len(c.fat) and sz>0:
            take=min(c.ssz,sz)
            segs.append(((s+1)*c.ssz,take)); sz-=take; s=c.fat[s]
    return segs
def offsets(c,name):
    out=[]
    for off,ln in stream_map(c,name):
        out.extend(range(off,off+ln))
    return out
