# .doc：Word 97-2003 二进制文档

`WordDocument` 流是"目录"，`0Table` / `1Table` 流是"附录"。两者配合才能拿到正文：

```
WordDocument 流
  0x0000  FIB（File Information Block，约 2 KB）
  0x0800  正文（piece 指向这里）
  ...     CHPX / PAPX / 各种 FKPs
0Table (或 1Table)
  CLX → PlcPcd（piece table）→ 每个 piece 的 fc
  SttbfFfn（字体表）、PlcfSed（节）、Dop（文档属性）...
```

本仓库实现：`crates/office-doc/src/lib.rs`。

## 1. FIB 布局

`hello.doc` 的关键字段（`WordDocument` 前 0x1B0 字节）：

| 偏移 | 大小 | 字段 | hello.doc | 说明 |
|---|---|---|---|---|
| 0x00 | 2 | wIdent | 0xA5EC | 魔数，Word 文档固定 |
| 0x02 | 2 | nFib | 0x00C1 | 0xC1 = Word 97；< 0xC1 是 Word 6/95 |
| 0x06 | 2 | lid | 0x0804 | 语言 ID（简体中文） |
| 0x0A | 2 | flags | 0x5014 | 见下 |
| 0x0C | 2 | nFibBack | 0x00BF | 能读这个文件的最低版本 |
| 0x18 | 4 | fcMin | 0x0800 | 正文起点 |
| 0x1C | 4 | fcMac | 0x08A4 | 正文终点 |
| 0x20 | 2 | csw | 0x000E | 后面有 14 个 u16 |
| 0x22 | 28 | fibRgW97 | | 14 × u16，含 lidFE 等 |
| 0x3E | 2 | cslw | 0x0016 | 后面有 22 个 u32 |
| 0x40 | 4 | cbMac | 3630 | **等于 WordDocument 流长度**（自检用） |
| 0x44 | 8 | reserved1/2 | 0 | |
| 0x4C | 4 | ccpText | 82 | 主文档字符数 |
| 0x50 | 4 | ccpFtn | 0 | 脚注字符数 |
| 0x54 | 4 | ccpHdd | 0 | 页眉页脚 |
| 0x5C | 4 | ccpAtn | 0 | 批注 |
| 0x60 | 4 | ccpEdn | 0 | 尾注 |
| 0x64 | 4 | ccpTxbx | 0 | 文本框 |
| 0x68 | 4 | ccpHdrTxbx | 0 | 页眉文本框 |
| 0x98 | 2 | cbRgFcLcb | 164 / 183 | **不可信**，见 §2 |
| 0x9A | 8×N | fibRgFcLcb | | (fc, lcb) 对，索引 33 = fcClx |
| 0x1A2 | 4 | fcClx | 0x52A | CLX 在 table 流中的偏移 |
| 0x1A6 | 4 | lcbClx | 21 | CLX 字节数 |

`flags` 位：

| 位 | 名字 | 含义 |
|---|---|---|
| 2 | fComplex | 有 piece table（几乎总是 1） |
| 8 | fEncrypted | 文档加密（本仓库不处理） |
| 9 | fWhichTblStm | **1 → 用 `1Table`，0 → 用 `0Table`** |
| 12 | fExtChar | 使用扩展字符集 |
| 14 | fFarEast | 远东版式 |

hello.doc 是 `0x5014`：bit2=1、bit4=1、bit12=1、bit14=1，bit9=0 → `0Table`。
Microsoft 的 `PROTTPLN.DOC` 是 `0xF012`：bit9=1 → `1Table`。两个分支都要实现。

## 2. 坑：cbRgFcLcb 不可信

规范说 nFib=0xC1 时 `cbRgFcLcb = 0x005D`（93 对）。实测：

| 文件 | 写入者 | 0x98 处的值 |
|---|---|---|
| samples/hello.doc | WPS | 164 (0xA4) |
| PROTTPLN.DOC | Microsoft | 183 (0xB7) |

都不是 93，也不是 8 的倍数。结论：**不要用它算 fibRgFcLcb 的长度**，直接按 nFib
决定读多少对，或者按固定索引取字段。fcClx 永远是第 33 对（0 起算）：

```rust
const FC_CLX_PAIR: usize = 33;
let off = 0x9A + FC_CLX_PAIR * 8;   // 0x1A2
```

## 3. CLX：piece table

CLX 在 table 流的 `[fcClx, fcClx+lcbClx)`。开头可能有若干 `Prc`（clxt=0x01，
后跟 2 字节 cbGrpprl），真正的数据是 `Pcdt`（clxt=0x02）：

```
hello.doc 的 CLX（0Table 0x52A，21 字节）:
02           clxt = 0x02 (Pcdt)
10 00 00 00  lcb = 16   （PlcPcd 的字节数）
00 00 00 00  CP[0] = 0
52 00 00 00  CP[1] = 0x52 = 82      <- ccpText
00 00        PCD.flags
00 08 00 00  PCD.fc = 0x800
00 00        PCD.prm
```

`PlcPcd` = (n+1) 个 `u32` 的 CP 数组 + n 个 8 字节 PCD，`n = (lcb - 4) / 12`。
第 i 个 piece 覆盖字符区间 `[CP[i], CP[i+1])`。

### PCD.fc 的两个位

```
fc = 0x00000800   bit30 = 0 → UTF-16LE
fc = 0x40000000   bit30 = 1 → 8-bit(CP1252)，真实偏移 = (fc & 0x3FFFFFFF) / 2
```

**8-bit 情况下偏移要除以 2**，因为 Word 用"字节偏移 × 2"来统一表示两种编码的
位置（一个 8-bit 字符占半个"字符槽"）。漏掉这一步，读出来的全是乱码，而且不会报错。

## 4. 解码正文

```rust
for p in &doc.pieces {
    // p.cp_start..p.cp_end 是逻辑字符区间
    // p.fc 已经换算成 WordDocument 流里的字节偏移
    // p.compressed 决定 8-bit / UTF-16
}
```

- 8-bit：`decode_cp1252(&wd[p.fc .. p.fc + (cp_end-cp_start)])`
- UTF-16：`decode_utf16le(&wd[p.fc .. p.fc + 2*(cp_end-cp_start)])`

hello.doc 只有 1 个 piece：CP 0..82，fc=0x800，UTF-16LE，82 字符 = 164 字节
（0x800..0x8A4，正好是 fcMac）。

## 5. 控制字符

正文里夹着控制字符，直接打印会看到方块：

| 字节 | 含义 | 建议输出 |
|---|---|---|
| 0x0D | 段落结束 | `\n` |
| 0x07 | 单元格/行结束 | `\t` |
| 0x0B | 软回车（Shift+Enter） | `\n` |
| 0x0C | 分页/分节 | 丢弃或 `\n` |
| 0x13/0x14/0x15 | 域开始/分隔/结束 | 丢弃 |
| 0x01 | 图片 | 丢弃 |
| 0x02 | 脚注引用 | 丢弃 |
| 0x08 | 图形 | 丢弃 |

本仓库 `Doc::plain_text()` / `paragraphs()` 就是这么做的。

## 6. Word 6/95（nFib < 0xC1）

老文档没有 CLX（`fComplex` 通常为 0），正文就是 `WordDocument[fcMin..fcMac]` 的
原始 8-bit 字节，直接 CP1252 解码。本仓库用 `fib.n_fib < 0xC1` 走这条分支。

## 7. 其他流

| 流 | 内容 |
|---|---|
| `\x05SummaryInformation` | 属性集：标题、作者、页数、创建时间 |
| `Data` | 老版本用，现代 Word 常为空（hello.doc 的 size = 0） |
| `WpsCustomData` | WPS 私有，可忽略 |
| `1Table`/`0Table` | 见上 |

## 8. 字符与段落格式：CHPX / PAPX / sprm

正文的字符位置有了，格式还得另一套结构。Word 用**格式页**（formatting page，FKP）
把「字节偏移区间 → 属性」存成 512 字节一页，再用 PLC 把页号串起来：

| 索引（`fibRgFcLcb97`） | 结构 | 页内容 |
|---|---|---|
| 12 | `PlcfBteChpx` | CHPX 页：字符属性 |
| 13 | `PlcfBtePapx` | PAPX 页：段落属性 |

**注意**：这两个 PLC 的 `fc/lcb` 在 **WordDocument 流**的 FIB 里（`0x9A + 12*8`、`0x9A + 13*8`），
不在 table 流里。PLC 本身很小：`n = (lcb - 4) / 8`，`n+1` 个 `fc` 后跟 `n` 个页号
（`hello.doc` 两个 PLC 都是 `lcb = 12` → 1 页）。

格式页（以 PAPX 为例，`crun` 在 `page[511]`）：

```text
0x000  rgfc[(crun+1)]     u32 × (crun+1)   每段的起止字节偏移
       rgbx[crun]         13 B each        bOffset(u8) + PHE(12 B)
       page[bOffset*2..]  PAPX             cb(u8) → istd(u16) → grpprl
```

`cb == 0` 表示「长度放不下 1 字节」，真实长度是下一个字节 ×2。CHPX 页更简单：
`crun` 之后是 `crun+1` 个 `fc`、`crun` 个 `u8` 偏移（同样 ×2），每个 CHPX 是
`cb(u8) + grpprl`。

`grpprl` 是 sprm 序列。sprm 是 16 位：

```text
sprm = sgc(3) | spra(3) | sgc/spra 之外的 10 位操作码
spra = (sprm >> 13) & 7   → 操作数长度
  0,1 → 1 字节      2,4,5 → 2 字节      3 → 4 字节
  6   → 首字节是长度，后面是数据        7 → 3 字节
```

**关键结论（样本推翻了我的第一版实现）：CHPX / PAPX 条目之间不累加。**
每个条目描述的是「该区间完整的属性增量」，套用时要从一个空的属性集开始。
`formatted.doc` 的第 2 段是斜体+下划线、没有粗体，而它前面一段是粗体——如果按
「继承上一个条目的属性」实现，后面所有段落都会变粗。这个错误我在第一版里真的写出来了，
靠对照样本才发现。

`formatted.doc` 第 1 段的 CHPX 原样字节（第 5 页，`fc 0x800`）：

```text
42 2a 06                    sprmCIco   = 6        红色（16 色调色板索引）
70 68 ff 00 00 00           sprmCCv    = 0x0000FF RGB，sprmCCv 是 0x00BBGGRR
43 4a 24 00                 sprmCHps   = 0x24     36 半点 = 18 pt
35 08 01                    sprmCFBold = 1
6f 28 01 / 6e 48 04 08 / 74 48 04 08   WPS 私有 sprm，按 spra 长度跳过
```

常用 sprm（本仓库实现了这些）：

| sprm | 含义 | 类型 |
|---|---|---|
| `0x0835` | 粗体 | bool |
| `0x0836` | 斜体 | bool |
| `0x0837` / `0x2A53` | 删除线 / 双删除线 | bool |
| `0x2A3E` | 下划线类型（0 无 … 1 单线 … 10 波浪） | u8 |
| `0x4A43` | 字号（半点） | u16 |
| `0x6870` | 文字颜色 `0x00BBGGRR` | u32 |
| `0x2A42` | 调色板颜色索引 | u8 |
| `0x4A4F` | 字体序号（→ `SttbfFfn`） | u16 |
| `0x2A48` | 上下标（0 正常 1 上 2 下） | u8 |
| `0x2403` | 对齐（0 左 1 中 2 右 3 两端 4 分散） | u8 |
| `0x840E/0x840F/0x8411` | 右/左/首行缩进（twips） | i16 |
| `0xA413/0xA414` | 段前/段后间距（twips） | u16 |
| `0x2417` | 表格行结束标记 | bool |
| `0x260A` / `0x460B` | 列表级别 / 列表覆盖 | u8 / u16 |

**坑：WPS 把段落格式写进了样式表，PAPX 里一个 sprm 都没有。**
`formatted.doc` 的 6 个 PAPX 条目全部只有 `istd`、没有 `grpprl`（居中、缩进都在 STSH 里）。
段落格式的完整取值应当是「样式属性 + PAPX sprms」，所以只读 PAPX 会漏掉格式；
本仓库读得到 `istd`，再由 §8.1 的样式表拿到样式名。

**坑：`bOffset == 0` 的 PAPX 条目不是「无格式」，而是「同上一条」。**
`formatted.doc` 的 PAPX 页有 6 个 run，只有第 0 个带数据。Word 靠这个把连续同样格式的
段落压缩成一条；如果把它当成默认属性，第 2 段之后的样式名、缩进、对齐会全部丢失。
同理，PAPX 页里没有被任何 run 覆盖的段落标记，也继承上一段。

### 8.1 样式表：STSH / STD / Xstz

样式表位置是 `fibRgFcLcb97` 的**第 1 对**（`0x9A + 8`），在表流里：

| 偏移 | 字段 | 说明 |
|---|---|---|
| 0 | `cbStshi` u16 | **STSHI 结构自身的长度**（实测 1118 / 1062） |
| 2 | `cstd` u16 | 样式条目数（实测 18 / 15 / 19） |
| 4 | `cbSTDBaseInFile` u16 | 每个 `STD` 的固定头长度（实测 18） |
| 6 | `flags` u16 | bit0 `fStdStylenamesWritten` |
| 8 | `stiMaxWhenSaved` u16 | 保存时的内置样式上限（267 / 260） |
| 10 | `istdMaxFixedWhenSaved` u16 | 15 |
| 12 | `nVerBuiltInNamesWhenSaved` u16 | 7 / 4 |
| 14 | `rgftcStandardChpStsh[3]` u16×3 | 标准字符样式字体 |

`STD` 数组从 `2 + cbStshi` 开始，每条是 `cbStd u16` + `cbStd` 字节：

```text
STD = STDBase(cbSTDBaseInFile 字节) | Xstz(cch u16 + UTF-16 字符 + NUL u16) | grupe(UPX 数组)
```

所以样式名就在 `STD + cbSTDBaseInFile` 处。**`cbStd == 0` 表示该 `istd` 只有编号、
定义没写进文件**（Word 会省略仍处于默认值的内置样式），这一条没有名字。

```rust
let doc = office_doc::parse(&bytes)?;
assert_eq!(doc.style_name(0), Some("正文"));            // WPS 样例
assert_eq!(doc.style_name(0), Some("Normal"));          // PROTTPLN.DOC
for para in doc.paragraphs_rich() {
    println!("{:?} -> {:?}", para.text, para.style_name);
}
```

#### `grupe`：样式自己带的格式

名字后面（`Xstz` 的 NUL 之后）就是 `grupe`：一串 `UPX`，每个是 `cbUPX u16` + 这么多字节的
`grpprl`——和 `CHPX`/`PAPX` 里的格式**完全同一套 sprm 编码**，所以直接复用同一个解析器。
Word 会在数组前写一个 `cupx` 计数；WPS 不写，而且第一个 `cbUPX` 多算 2 个填充字节、
块之间还夹 1 个多余字节。

因此 `fmt::style_upx()` 用「**只接受能被 sprm 恰好走完的块**」这条判据做容错扫描：

```rust
for upx in fmt::style_upx(&body[rest..limit]) {
    fmt::apply_para_sprms(&mut style.para, upx);   // 段属性
    fmt::apply_char_sprms(&mut style.char, upx);   // 字符属性
}
```

两个 walker 各自只认自己的 sprm id，所以**不需要判断这块是段落还是字符属性**——喂给两边即可。

样式属性位于「直接格式」**之下**：`paragraphs_rich()` 先取样式属性，再把 `PAPX`/`CHPX`
的 sprm 合并上去（`CharProps::merge` / `ParaProps::merge`，后者覆盖前者）。

实测结果：

```text
$ officedump styles samples/formatted.doc
istd  name
0     正文  [justify=3 size=10.5pt]
10    默认段落字体
11    普通表格

$ officedump styles ".../PROTTPLN.DOC"
0     Normal  [size=12pt]
11    Table Normal
17    Balloon Text  [size=8pt]
```

`cargo run -p officedump -- styles samples/formatted.doc`：

```text
istd  name
0     正文
10    默认段落字体
11    普通表格
```

**规范对照**：MS-DOC 2.9.272 的 `STSHI` 第一个字段就是 `cstd`，但两个真实文件
（微软的 `PROTTPLN.DOC` 与 WPS 生成的样例）都在最前面多写了一个 `cbStshi`。
只有按「`2 + cbStshi` 起、`cbSTDBaseInFile` 偏移取名」走，`STD` 数组才**恰好**走完
`lcb` 个字节（1118+…=1642、1062+…=1298），否则第一步就跑到别人的数据里。
**段落样式的第一块 `UPX` 以样式自己的 `istd` 开头**（MS-DOC 2.9.272 `STD.grupe`：
`stk` 为 1、`cupx` 为 2 时，第一块前面有两个字节的 `istd`，也计入 `cbUPX`）。
把这两个字节当成 sprm 读，整块属性就往前错一对字节，于是「样式里写的对齐/字号」
一个也读不出来——`0f 00 03 24 03 00`（我们写的一条 `istd` 15 + `sprmPJc` 3）会被
读成 sprm `0x000F` 加一个字节、再一个 `0x2403` 把补位字节当操作数。Word 自己
（`samples/ms/styles.doc` 的 `标题 1`：`01 00 05 24 01 ...`）和 WPS
（`samples/formatted.doc` 的 `正文`：`00 00 61 24 03 ...`）都写这两个字节，
所以解析器在「第一块、`stk == 1`、`cupx >= 1`、且这两个字节恰好等于该条的 `istd`」
时跳过它们，其余情况一律照 sprm 走（字符样式的第一块没有这个前缀）。

## 9. 文本故事（stories）：脚注、页眉、文本框

Word 把所有「故事」**拼成一条文本流**，靠 FIB 里的字符数切开：

```text
[ 主文档 ccpText ][ 脚注 ccpFtn ][ 页眉页脚 ccpHdd ][ 宏 ccpMcr ]
[ 批注 ccpAtn ][ 尾注 ccpEdn ][ 文本框 ccpTxbx ][ 页眉文本框 ccpHdrTxbx ]
```

这 8 个计数在 `fibRgLw97` 里，从 `0x4C` 开始每 4 字节一个（`0x4C` = ccpText，
`0x50` = ccpFtn，`0x54` = ccpHdd，`0x58` = ccpMcr，`0x5C` = ccpAtn，`0x60` = ccpEdn，
`0x64` = ccpTxbx，`0x68` = ccpHdrTxbx）。piece table 覆盖整条流，所以只要把
piece 文本按顺序拼起来，再按这些计数切片即可——不需要额外结构。

`samples/stories.doc`（页眉 `HEADER-MARK-11`、页脚 `FOOTER-MARK-22`、脚注
`FOOTNOTE-MARK-33`）实测：

```text
ccp_counts = [57, 19, 33, 0, 0, 0, 0]
0..57    "Body paragraph one.\rBody paragraph two.\rFOOTNOTE-MARK-33\r"
57..76   "FOOTNOTE-MARK-33 \r\r"
76..109  "HEADER-MARK-11\r\rFOOTER-MARK-22\r\r\r\r"
```

两个观察：

1. **页眉和页脚是同一个故事**（`ccpHdd`）。要分开得看 `Plcfhdd`（索引 11 = FIB
   `0xF2`）：它的 CP 序列把这条流切成槽位，每槽以 `\r` 结束。槽位不是六段而是
   「六个文档级分隔槽 + 每节六槽 + 结尾槽」，节内顺序是「偶数页头、primary 头、
   偶数页脚、primary 脚、首页头、首页脚」——详见 §14.7（用 Word 逐槽造样本实测）。
2. **WPS 把脚注正文又写了一份进主文档区间**（字符 40..57），所以 `story(Main)`
   里会看到脚注文字。按 FIB 计数切分是规范做法（Word 自己就这么读），这里照做并记录
   这个现象。

## 10. 图片：Data 流 + PICF + OfficeArt

`.doc` 的图片**不在 `WordDocument` 里**，而在独立的 `Data` 流。链路是：

```text
CHPX ──sprmCPicLocation(0x6A03, 4 字节)──▶ Data 流的字节偏移
Data[偏移] = PICF 头（68 字节）
           ├ lcb        u32  @0   = 整个图片的总长度（含头部）
           ├ cbHeader   u16  @4   = 0x44（68）
           ├ mfHeader   u16  @6
           ├ bm_rcWinMF 8 B  @8   （WMF 边界矩形）
           ├ dxaGoal/dyaGoal/mx/my （显示尺寸）
           └ 裁剪、brcl …
PICF 头之后是 OfficeArt 记录：
   OfficeArtSpContainer (0xF004) ──▶ Sp(0xF00A) / FOPT(0xF00B) / ClientAnchor
   OfficeArtFBSE        (0xF007) ──▶ BLIP 记录 ──▶ 图片字节
```

实测 `samples/picture.doc`（WPS 插入一张 16×16 PNG）：

```text
Data 流 831 B
0x000  PICF  lcb=831  cbHeader=0x44
0x044  SpContainer 0xF004 len=138
0x0D6  FBSE        0xF007 len=609
         payload: btWin32 btMacOS rgbUid(16) tag size cRef foDelay … cbName
         0x102  BLIP 0xF01E len=565   ← 记录类型说 TIFF，其实是 PNG
         0x11A  rgbUid(16) + tag(0xFF) + "89 50 4E 47 0D 0A 1A 0A"
```

两点与 `.ppt` 完全一致，所以共用 `office-blip` crate：

1. **图片类型只看 magic bytes**，`0xF01E` 这类记录类型会说谎（这里明明是 PNG）；
2. **BLIP 负载前面有 16 字节 `rgbUid`**（有时再加 1 字节 tag），所以要扫描前几十字节找图片头。

```rust
let doc = office_doc::parse(&bytes)?;
for pic in doc.pictures() {
    println!("{:?} {} bytes", pic.kind, pic.data.len());   // Png 548 bytes
}
```

```console
$ cargo run -q -p officedump -- media samples/picture.doc out
out/image1.png  (Png, 548 bytes)
```

导出的 PNG 与插入的源文件**逐字节相同**。

## 10.1 表格

表格没有单独的流：它完全由**段落标记的属性**和**单元格标记 0x07** 表达。

- 每个单元格以 `0x07` 结尾，`0x07` 之前的文字就是单元格内容；
- 每行再多一个 `0x07`（这一条是"空单元格"），它的段落属性带 `sprmPFTtp`（`0x2417`）
  和 `sprmTDefTable`（`0xD608`，列宽）；
- 表格内的普通单元格段落带 `sprmPFInTable`（`0x2416`）。

所以读表格只要把 `0x07` 也当成段落边界，再看这两个 sprm：

```text
samples/table.doc 的文本流：
  "Before table.
"                     ← 不在表里
  "H1" "H2" "H3" ""   ← 第一行：3 个单元格 + 行结束
  "a"  "b"  "c"  ""   ← 第二行
  "After table.
"
```

```rust
let doc = office_doc::parse(&bytes)?;
for para in doc.paragraphs_rich() {
    if para.props.in_table == Some(true) {
        let row_end = para.props.ttp == Some(true);
        println!("{:?} row_end={row_end}", para.text);
    }
}
```

`officedump html` 会把连续的 `in_table` 段落渲染成 `<table>`，行结束标记不开 `<td>`：

```html
<p style="text-align:justify;">Before table.</p>
<table>
<tr><td>H1</td><td>H2</td><td>H3</td></tr>
<tr><td>a</td><td>b</td><td>c</td></tr>
</table>
<p style="text-align:justify;">After table.</p>
```

列宽在行结束标记的 `sprmTDefTable`（`0xD608`）里，实测布局是：

```text
TDefTable = <未文档化的 1 字节> itcMac(u8) dxaCenter[itcMac+1](i16, twips) TC[itcMac](20 字节)
```

`samples/table.doc` 的实测操作数是 `00 03 94 ff ac 0a c5 15 de 20 …` → `itcMac = 3`，
边界 `[-108, 2732, 5573, 8414]`（相邻差 2841 twips ≈ 142pt，三列等宽）。

两个坑：

1. `itcMac` 是 **1 字节**，按 `u16` 读会得到 768，边界全部错位；
2. 声明长度可能**大于实际字节数**（这一条声明 70 字节，实际只写了 57 字节），
   解析器必须夹取而不是整条丢弃，否则整张表都读不出来。

`sprm` 走查里的夹取就一行：

```rust
let end = (start + n).min(grpprl.len());
```

WPS 还会额外写 `0xD634`（本实现不解释，只跳过），所以 HTML 里除了 `<colgroup>` 的宽度
之外不依赖它：

```html
<table>
<colgroup><col style="width:142pt"><col style="width:142.05pt"><col style="width:142.05pt"></colgroup>
<tr><td>H1</td><td>H2</td><td>H3</td></tr>
<tr><td>a</td><td>b</td><td>c</td></tr>
</table>
```

## 11. 加密文档

`flags` 的 bit 8（`0x0100`，fEncrypted）置位时，`WordDocument` 与表流都按 **512 字节块**
用 RC4 加密，但 `WordDocument[0..0x44)` 的 FIB 头保持明文（否则连 `nFib` 都读不到）。
加密头（52 字节旧式 / CryptoAPI 变长）放在**表流的开头**，表流的选择仍然看 bit 9。

```rust
let doc = office_doc::parse_with_password(&bytes, "secret123")?;
```

细节（密钥派生、`(h0[:5]+salt)*16`、连续 RC4 校验）见 [`encryption.md`](encryption.md)。

## 12. 已知坑

1. `fWhichTblStm` 选错流 → CLX 位置读到垃圾，表现为 piece 数量离谱。
2. `cbRgFcLcb` 不可信（§2）。
3. 8-bit piece 的 `fc` 要 `/2`（§3）。
4. `fcMin/fcMac` 只对老文档/无 piece 的情况有效，**有 piece table 时以 piece 为准**。
5. `ccpText` 只是主文档字符数，脚注/页眉/文本框在 ccpFtn/ccpHdd/ccpTxbx 里，CP 区间
   在 `ccpText` 之后继续延伸；只取 `[0, ccpText)` 会漏掉它们。
6. 加密文档（flags bit8）的 FIB 之外全部被加密，`fcClx` 指向垃圾——先判断再解析。
7. CHPX/PAPX 条目之间**不累加**（§8），这是最容易写错的地方。
8. 段落格式可能只存在于样式表里（WPS 就是这样），PAPX 空不代表没有格式（§8）；
   `bOffset == 0` 的 PAPX 条目表示「同上一条」，不是「无格式」。
9. 只取 `[0, ccpText)` 会丢掉脚注/页眉/文本框，它们在同一条文本流后面（§9）。
10. **PAPX 页的 `BX` 是 13 字节**（1 字节 `bOffset` + 12 字节 `PHE`），CHPX 页才是 1 字节。
    按 1 字节步长读 `bOffset` 会让每个 run 都拿到**第一个 run** 的属性——单段落文档
    测不出来，多段落文档里所有段落的格式会整体"漂移"到错误的段落上（本仓库踩过）。
11. 表格不是独立结构，而是 `0x07` 单元格标记 + `sprmPFInTable` / `sprmPFTtp`（§10.1）。
12. **压缩片段的 `fc` 是否已经折半，两个写入器不一致**：WPS 写 `0x800`（已经是字节偏移），
    微软写 `0x40001000`（`bit30` 只表示 `fCompressed`，偏移还得 `/2`）。
    拿 `fc & 0x3FFFFFFF` 直接和 CHPX/PAPX 页里的字节偏移比较，微软写的文件会
    **一条 run 都命中不了**——格式全丢、表格全不认，而且不报错（本仓库踩过）。
    正确做法：`let raw = fc & 0x3FFFFFFF; let piece_fc = if compressed { raw / 2 } else { raw };`
13. **`ToggleOperand` 的 `0x81` 是「取反」，不是「关」**（MS-DOC 2.6.1）：
    `0`=关、`1`=开、`0x80`=保持原状、`0x81`=相对默认值取反。微软 Word 对**每一个**加粗 run
    都写 `sprmCFBold = 0x81`，按「非零且不等于 0x81 才算开」读，微软写的文件会全部丢粗体/斜体。

## 13. Rust API

```rust
use office_doc::parse;

// 入参是整份 .doc 文件（CFB 容器）的字节，不是 WordDocument 流
let doc = parse(&std::fs::read("samples/hello.doc")?)?;
println!("nFib={:#06X} pieces={}", doc.fib.n_fib, doc.pieces.len());
println!("{}", doc.plain_text());
for p in doc.paragraphs() { println!("{p}"); }
for piece in &doc.pieces {
    println!("cp {}..{} fc {:#X} compressed={}",
        piece.cp_start, piece.cp_end, piece.fc, piece.compressed);
}

// 带格式的段落：每段有段落属性 + 若干字符 span
for p in doc.paragraphs_rich() {
    println!("{:?} justify={:?} 缩进={:?}/{:?}",
        p.text, p.props.justify, p.props.dxa_left, p.props.dxa_left_first);
    for span in &p.runs {
        println!("  {:?} bold={:?} italic={:?} size={:?} color={:?}",
            span.text(&p.text), span.props.bold, span.props.italic,
            span.props.size_half_points, span.props.color);
    }
}

// 各故事分开取：主文档 / 脚注 / 页眉页脚 …
for (story, text) in doc.stories() {
    println!("--- {} ({} 字符) ---
{}", story.name(), text.chars().count(), text);
}
```

`parse(bytes)` 内部先走 `office_cfb`，再按 `fWhichTblStm` 自己挑 `0Table` / `1Table`，
调用方不用关心。

CLI：

```console
$ cargo run -q -p officedump -- text samples/hello.doc
$ cargo run -q -p officedump -- info samples/hello.doc --json
$ cargo run -q -p officedump -- html samples/formatted.doc > /tmp/fmt.html   # 带格式
$ cargo run -q -p officedump -- stories samples/stories.doc                  # 分故事
```

## 14. 写：自己生成一个 Word 能打开的 .doc

`office_doc::write_minimal(text) -> Vec<u8>` 从零生成一个 Word 97 文档，只依赖
`office-cfb` 的写入器。目标不是"能写多少"，而是**把读模型反过来验证一遍**：读和写
两侧对同一批字节达成一致，才说明字段语义没理解错。

### 14.1 Word 到底强制要求什么（切除实验）

拿 `samples/hello.doc` 逐对把 FIB 的 `fc/lcb` 清零，再用自己的 CFB 写入器重打包，
交给 Word 打开：

| 清掉的对 | 索引 | Word 的反应 |
|---|---|---|
| `PlcfBteChpx` + `PlcfBtePapx` | 12, 13 | **挂死**（COM 调用 90 秒无返回） |
| 只清 `PlcfBteChpx` | 12 | 挂死 |
| 只清 `PlcfBtePapx` | 13 | 挂死 |
| `StshfOrig` + `Stshf` | 0, 1 | 打开失败 |
| `PlcfSed` | 6 | 打开失败 |

结论：格式页（FKP）不是"可选优化"，**没有它 Word 连文件都不打开**；样式表与节表
则是硬性字段。反过来，`Data`、`SummaryInformation`、`CompObj` 全都可以不要。

### 14.2 写出来的结构

| 位置 | 内容 |
|---|---|
| `WordDocument[0x000..0x380]` | FIB：`wIdent 0xA5EC`、`nFib 0x00C1`、`flags 0x1204`（fComplex｜fWhichTblStm｜fExtChar）、`cbRgFcLcb 0x005D` |
| `WordDocument[0x800..]` | 文本，UTF-16LE，`
` 作段落标记 |
| `WordDocument` 下一页 | CHPX FKP：`crun 1`，`rgfc = [fcMin, fcMac]`，`rgb[0] = 0`（无字符属性） |
| `WordDocument` 再下一页 | PAPX FKP：`crun = 段落数`，每段一条 `rgfc`，`BX` 步长 13 字节 |
| `1Table` | CLX（单片段）→ STSH（只有 `Normal`）→ PlcfSed（一节）→ PlcfBteChpx/Papx |

`flags` 里的 **fComplex（bit 2）必须置位**：只要存在 CLX，Word 就按"复杂文档"读，
否则它会忽略 CLX、把 `fcMin..fcMac` 当成一整段 8 位文本。

### 14.3 三个踩过的坑

1. **`rgfc` 是 UTF-16 码元偏移，不是 UTF-8 字节偏移。** 用
   `text.char_indices()` 的字节下标算 `fc` 时，一个汉字占 3 字节而流里只占 2，
   于是段落边界越算越大（实测出现 `rgfc = 2198 > fcMac = 2146`），Word 只读出第一段。
   正确写法是按 `ch.len_utf16()` 累计：
   ```rust
   let mut units = 0u32;
   for ch in text.chars() {
       units += ch.len_utf16() as u32;
       if ch == '
' { marks.push(TEXT_AT as u32 + units * 2); }
   }
   ```
2. **`cbMac` 要包含格式页。** 它等于 `WordDocument` 整个流的长度，不是文本结尾。
3. **PAPX 的 `BX` 是 13 字节**（`bOffset` + 12 字节 `PHE`），一个 512 字节页最多放
   29 条；超过就退回"整篇一条"，让 Word 自己按段落标记切分。

### 14.4 验证

```bash
cargo run --example mkfiles      # 生成 samples/written.doc / written.xls
pwsh tools/roundtrip.ps1         # 交给真的 Word / Excel 打开
```

```
word   paragraphs=3 chars=57
  [1] WRITER-DOC-001
  [2] Second line from the writer.
  [3] END-WRITER-9
excel  sheet=Writer used=A1:A4
```

`cargo test` 里另有 `writes_the_formatting_pages_word_insists_on`：把生成的文件用
自己的读取器走一遍，断言 `para_runs.len() == 3`、段落边界是
`[0x808, 0x810, 0x814]`（UTF-16 码元），这样"文件里有格式页"和"文件声称有格式页"
就能区分开。

### 14.5 写表格

表格不是一种"对象"，就是一批**以 `U+0007` 结尾的普通段落**：每个单元格一个段落，
行末再来一个空段落，它带 `sprmPFTtp` 和 `sprmTDefTable`（列宽）。读取侧
（§10.1）就是这么认的，写入侧因此不需要新机制，只要让段落标记变成 `0x07`。

```rust
let table = office_doc::Table::new(&[&["H1", "H2", "H3"], &["a", "b", "c"]]);
let bytes = office_doc::write_table_document("Before table.", &table, "After table.");
```

生成的文本流与 Word 自己写的一模一样：

```text
Before table.\r
H1\x07H2\x07H3\x07\x07      <- 三个单元格 + 行末标记
a\x07b\x07c\x07\x07
After table.\r
```

每个表格段落的 PAPX 必须带三条 sprm，少一条 Word 就拒绝打开：

| sprm | 含义 | 值 |
|---|---|---|
| `0x2416` | `sprmPFInTable` | 1 |
| `0x6649` | `sprmPItap`（表格深度） | 1 |
| `0x2417` | `sprmPFTtp`（只在行末段落） | 1 |

行末段落另外带 `0xD608`（`sprmTDefTable`）。它是 spra 6 的可变长 sprm，**操作数前面
要有一个长度字节**（`08 d6 | 46 | …`），操作数本身是：

```text
00            <- 未文档化的前导字节，实测恒为 0
03            <- itcMac（列数，1 字节）
94 ff ac 0a c5 15 de 20   <- itcMac+1 个单元格边界（twips）
<itcMac × 20 字节 TC>     <- 全 0 = 无边框、无合并
```

三个坑：

1. **`sprmPItap` 不能省**。只写 `fInTable` + `fTtp` 时我们的读取器能读回表格，
   但 Word 报「值不在预期的范围内」并拒绝打开 —— 这是必须靠真实程序才能发现的。
2. **`0xD608` 的长度字节**。用通用的 `push_sprm` 直接塞操作数会让读取器把首字节
   （那个前导 0）当成长度，列宽变成空数组。
3. **列宽是"边界"不是"宽度"**：`itcMac + 1` 个从左边距起算的坐标，
   因此 3 列 4 个值。

验证（`tools/roundtrip.ps1`）：

```text
word   table: paras=10 rows=2 cols=3
  [1] H1 | H2 | H3
  [2] a | b | c
```

限制：不写边框（`TC` 全 0）、不写合并单元格、不写表格样式。

### 14.6 写图片：`Data` 流 + `sprmCPicLocation`

`.doc` 的图片不放在 `WordDocument` 里，而是集中在 **`Data` 流**中；正文里只有一个 `` 字符，
它的 CHPX 用两个 sprm 指向图片：

| sprm | 名字 | 操作数 |
|---|---|---|
| `0x6A03` | `sprmCPicLocation` | `u32`，图片在 `Data` 流里的偏移 |
| `0x0855` | `sprmCFSpec` | `u8` = 1（这个字符是"特殊字符"） |

`Data` 流里一条图片的结构（`samples/picture.doc` 实测，共 831 字节）：

| 偏移 | 内容 | 说明 |
|---|---|---|
| `0x000` | `PICF`（68 字节） | `lcb`@0 = 831（含自己）、`cbHeader`@4 = 0x44、`mm`@6 = 100、`dxaGoal`@0x1C / `dyaGoal`@0x1E = 显示尺寸（twips） |
| `0x044` | `OfficeArtSpContainer`（`0xF004`，146 字节） | 形状属性：`Sp`、`FOPT`、`ClientAnchor` |
| `0x0D6` | `OfficeArtFBSE`（`0xF007`，617 字节） | 36 字节字段（rgbUid、tag、size、cRef…）+ 内嵌的 BLIP |
| `0x102` | BLIP（565 字节） | `ver_inst 0x6E00`、**`recType 0xF01E`（TIFF 编号，装的却是 PNG）**、`rgbUid` 16 字节、`0xFF`、图片本体 |

`crates/office-doc/src/write.rs` 的 `Run::picture(...)` 现在把这 831 字节**从零算出来**
（不再携带从真 Word 文件里剪出的模板 `picture-data.bin`，版权上彻底干净）：
`PICF` 各字段、`SpContainer` 的 `F00A`/`F00B`（九条属性 + 两份形状名，都是自己的
`"picture"`，donor 里的 `"pixel"`/`"图片 1"` 已被替换）、
`F122`、`F010` 锚点（`0x80000000`）、`FBSE`（`ver_inst 0x0062`、btWin32/btMacOS=6、
自选 uid）与 BLIP（按魔数选 `0xF01E`/`0xF01F`/`0xF02A`，实例值 0x6E0/0x46A/0x216）
全部由代码计算。与原模板逐字节比对，唯一差异是
uid 和 `dxaGoal`/`dyaGoal`。Word 实测（生成版与模板版行为一致）：

```text
word   picture: paras=3 shapes=0 inline=1
  inline 1 type=3 w=0 h=0
```

`type=3` 是 `wdInlineShapePicture`；`w/h` 经 COM 报 0 是 Word 对我们这类
`Data` 流内嵌图的固有表现（模板版同样报 0），图片本身正常渲染。

三个坑：

1. **Escher 记录头是 `[ver_inst][kind][len]`**，不是 `[kind][ver_inst][len]` —— 写反了整体错位 2 字节。
2. **`OfficeArtFBSE` 后面还有 2 个多余字节**（`62 00`），所以内嵌 BLIP 的偏移是 `0xD6` 而不是 `0xD8`；
   读取器因此改成"从 `payload[34]` 起扫描 BLIP 魔数"，不再依赖 `cbName` 推算。
3. **`recType` 会说谎**：Word 把 PNG 写在 `0xF01E`（TIFF）里，判断图片格式只能看魔数。
4. **BLIP 实例值跟类型走**：PNG `0x6E0`、JPEG `0x46A`、DIB `0x216`（原模板只写 PNG 的，
   生成版按魔数选对）。

### 14.7 写页眉和页脚

页眉页脚不是一个对象，而是文本流末尾的一段故事（`ccpHdd`），再靠 `PlcfHdd`
的 CP 序列切成槽位。

```rust
let header = vec![Paragraph::text("Draft header")];
let footer = vec![Paragraph::text("Draft footer")];
let bytes = office_doc::write::write_document_with(
    &body,
    &office_doc::write::HeaderFooter { header: &header, footer: &footer },
);
```

#### 槽位顺序（实测，与规范措辞不同）

拿 Word 2016 单独设每一个 `Headers.Item(i)` / `Footers.Item(i)` 造六份样本
（`samples/ms/hdd-{hdr,ftr}-{primary,firstpage,evenpages}.doc`）加一份双节样本
（`hdd-twosections.doc`），用 `examples/hdrdump.rs` 读出 CP 与逐槽文本：

```text
hdd-hdr-primary.doc   cps = [0,3,6,6,9,12,12,14,23,25,34,36,38,38]
  slot 1  "MARK-hdr-primary"      <- primary 页眉在 slot 1，不是 slot 0
  slot 3  "MARK-ftr-primary"      <- primary 页脚在 slot 3
twosections.doc       cps(20) = [0,3,6,6,9,12,12,14,23,25,34,36,38,38,38,38,38,38,38,41]
  slot 7  "MARK-h2"
  slot 9  "MARK-f2"
```

顺序是：

| CP 段 | 内容 |
|---|---|
| 0..5 | 六个**文档级分隔槽**：`U+0003` + 两个 `\r`、`U+0004` + 两个 `\r`、空段，重复一遍 |
| 6..11 | 每节六槽：偶数页头、**primary 头**、偶数页脚、**primary 脚**、首页头、首页脚 |
| 末段 | 一个结尾槽（三个 `\r`） |

所以单节文档要写 **13 个 CP**（6 个分隔 + 6 个节槽 + 结尾）。只写 7 个（一节六槽 +
结尾）会被 Word 判定为文件损坏。

#### 五条硬性要求

1. **CP 是页眉故事内的相对偏移**，写绝对偏移会让 Word 报「Word 无法读取文档中的
   页眉/页脚」。
2. **每个槽至少要有一个段落符**。空槽必须写成 `U+0003`+`\r\r`、`U+0004`+`\r\r`
   或 `\r\r`，零长度槽同样被拒。
3. **`ccpHdd` 恰好比页眉故事的文本短 2，最后一个 CP 落在故事末尾**。Word 自己
   写 `ccpHdd=49`、末 CP 51（故事 51 字符）。把 `ccpHdd` 写成故事长度（51）会让
   Word 打开文档时**没有页眉**，而正文完全正常 —— 只有 `tools/check_header.ps1`
   能看出来。
4. **piece table 必须按故事切分**。一条 piece 跨过故事边界会让正文全变成乱码，
   CLX 因此要写两条 piece（正文一条、页眉故事一条），PCD 的 `fc` 各自加偏移。
5. **没有页眉时不要写这个故事**。Word 接受 `ccpHdd=0`，此时 `PlcfHdd` 也应该不写
   —— 我们的写入器只在任一槽非空时才生成它，普通文档的字节因此完全不变。
   但**有脚注或尾注时必须写**：`ccpHdd=0` 时 Word 会报「无法读取页眉/页脚」。

#### 有尾注时页眉会消失 —— CLX 末 CP 必须比 `ccp*` 之和多 1

症状：有尾注（或有批注）的文档，Word 打开后正文和尾注都正常，**页眉页脚整个
不显示**；`tools/check_header.ps1` 读出 `section 1 header: []`。`tools/check_stories.ps1`
把 `StoryRanges` 全列出来才看出真正的差别 —— 这样的文件里 Word 根本没造出
`wdHeaderFooterPrimary`（story type 7/9）这两个故事：

```text
samples/written-notes-header.doc  stories=7   type 1,2,3,12,13,15,16     <- 没有 7/9
samples/ms/header-note.doc        stories=9   type 1,2,3,7,9,12,13,15,16  <- Word 自己的文件
```

病因不在页眉故事本身（`ccpHdd`、`PlcfHdd`、分节属性、SED、FIB flags 逐个改过
都不影响），而在 **CLX 的末 CP**：

- 只要文档带任何子故事（脚注、页眉、批注、尾注），Word 自己写的 piece table
  都覆盖到 `sum(ccp*) + 1`，那个多出来的字符在流里真实存在（故事末尾多一个
  `\r`）。`samples/ms/header-note.doc` 的 `ccp*` 之和是 171，piece 是 `0..172`。
- 我们的写入器原来让末 piece 正好停在 `sum(ccp*)` 上，Word 于是不给这些文件
  造页眉故事。把 Word 自己的文件按同样方式改短（末 CP 172 → 171）也能把它的
  页眉弄没 —— 反向验证成立。
- 修法：末尾故事（批注、尾注）写两个 `\r`，其中一个计入 `ccp*`、另一个不计入。
  页眉故事自己本来就有余量（`PlcfHdd` 的末 CP 落在 `ccpHdd + 2`，见 §14.16.1），但
  那两个字符只有在页眉是最后一个故事时才落在页眉身上；后面还有故事时它们属于
  下一个故事，所以余量必须由最后一个故事自己带。

真 Word 复核（`tools/check_header.ps1` + `check_endnote.ps1`，Word 2016）：

```text
--- samples/written-header.doc      header: [Draft header\r]   footer: [Draft footer\r]
--- samples/written-footnotes.doc   header: [\r]               （没有页眉内容，故事存在）
--- samples/written-notes-header.doc header: [Draft header\r]  endnote 1: [endnote text]
--- samples/written-endnotes.doc    header: [\r]               endnote 1: [endnote text]
```

再检查一遍的捷径：`StoryRanges` 里有 9 个故事（含 7 和 9）就是对的。写侧形状由
`write::tests::notes_and_a_header_share_one_stream` 与
`write::tests::an_endnote_story_starts_where_the_counts_put_it` 钉住。

顺带记录两条**不成立**的猜测，省得以后再走一遍：把 FIB flags 从 `0x1204` 改成
Word 的 `0x52F0`、把四条 piece 合并成 Word 那样的一条压缩 piece，页眉都不会
回来；`SED.fn`、DOP 那几对 `fclcb` 清空也一样。

读取侧对应 API：

```rust
let doc = office_doc::open("samples/ms/hdd-hdr-primary.doc")?;
assert_eq!(doc.hdd_slots.len(), 14);
assert_eq!(doc.header_footer(0).unwrap().0, "MARK-hdr-primary");
```

`Doc::hdd_story_slots()` 返回每个槽的原始文本（含分隔槽），`Doc::header_footer(section)`
取出该节的 primary 页眉与页脚，`Doc::hdd_slots` 保留 `PlcfHdd` 的原始 CP。

真 Word 复核（`tools/check_header.ps1`）：

```text
app: C:\Program Files\Microsoft Office\Root\Office16
sections=1 pages=1
  body: HEADER-DOC-123 body text.
  body: Second body paragraph.
  section 1 header: [Draft header\r]
  section 1 footer: [Draft footer\r]
```

### 14.8 写脚注

脚注是文本流里的第二段故事（`ccpFtn`，紧跟正文），靠两张 PLC 与正文挂上钩：
`PlcffndRef` 说每个标记落在正文的哪个 CP，`PlcffndTxt` 说每条注释的文本落在脚注
故事里的哪个位置。

```rust
use office_doc::write::{write_document_with_footnotes, Documents, Paragraph, FOOTNOTE_MARK};
let body = vec![
    Paragraph::text(format!("Body one carries a note.{FOOTNOTE_MARK}")),
    Paragraph::text("No note here."),
];
let notes = vec![vec![Paragraph::text("the note")]];
let bytes = write_document_with_footnotes(&body, &Documents::default().notes(&notes));
```

调用方负责把 `FOOTNOTE_MARK`（`U+0002`）放进正文段落，一条注释一个；写入器扫正文
找这些字符，CP 本来就对，不需要额外传位置。`Documents` 同时带页眉、页脚与脚注，
三者一起写才保证字符计数与 PLC 一致：

```rust
write_document_with_footnotes(&body, &Documents::new(&header, &footer).notes(&notes));
```

#### 两张 PLC 的形状（实测）

用 Word 2016 的 `Footnotes.Add` 造两份样本（`samples/ms/footnote2.doc` 一条注释、
`footnote.doc` 两条），再读 Word 自己写的 CP：

```text
           ccpText ccpFtn ccpHdd  PlcfRef CP        FRD     PlcfTxt CP
footnote2   37       12     13    [17, 63]          [1]     [0, 11, 14]
footnote   101       51     13    [31, 75, 166]     [1, 1]  [0, 13, 50, 53]
```

1. **`PlcffndRef` 的 CP 是标记在正文里的位置**，最后再加一个收尾 CP = 所有故事
   长度之和 + 1（`ccpText + ccpFtn + ccpHdd + 1`，上面是 63 与 166）。每个 CP 后面
   跟一个 2 字节 `FRD`，所以 `lcb = 4k + 2(k-1)`：`lcb=10` 是 `[17, 63]` 加一个
   `FRD`。**不能把整段 `lcb` 当 u32 数组读** —— 那样每个 `FRD` 会变成一个假 CP
   （`[17, 63]` 读成 `[17, 65537]`）。
2. **`FRD` 的 bit 0（`fAuto`）为 1 表示自动编号，0 表示自定义标记**。自动编号的
   注释在正文里放 `0x02` 占位、`FRD` 写 1；自定义标记（如 `*`、`†`）则把那个字面
   字符同时写进正文与脚注故事开头，`FRD` 写 0（见 §14.8.1）。
3. **`PlcffndTxt` 是裸 CP 数组**，相对脚注故事起点：一条注释一个起点，然后一对收尾
   CP（`lcb = 4(n+2)`）。最后那个 CP 落在 `ccpFtn + 2`，比故事本身还长两个字符。
4. **`ccpFtn` 是整段故事的长度**。每条注释是「标记 + 文本 + 段落符」，故事末尾还有
   一个段落符；`ccpFtn` 比最后一个起点多 1。少写一个就是「每条脚注少显示最后一个
   字符」（实测 `second note, longer than the firs`）。
5. **`Plcfsed` 的 CP[1] 必须等于 `PlcffndRef` 的收尾 CP**。有子故事时它是
   `ccpText + ccpFtn + ccpHdd + 1`，没有子故事时才是 `ccpText`。两者差 1 时 Word
   的报错会指向页眉（「Word 无法读取文档中的页眉/页脚，请将文档另存为 RTF 格式…」），
   与真正出问题的 PLC 毫无关系 —— 这条浪费了最久。

#### 三条连带要求

1. **故事顺序 = 正文 → 脚注 → 页眉**，所以 CLX 要按故事切成多条 piece（正文一条、
   脚注一条、页眉一条）。跨故事的一条 piece 会让 Word 读到乱码。
2. **有脚注时必须有页眉故事**。Word 的 `footnote2.doc` 自带 13 个字符的纯分隔符
   故事；写成 `ccpHdd = 0` 会被拒收并甩出页眉错误。写入器因此在有脚注时也生成
   分隔槽（`PlcfHdd` 的 CP 相对页眉故事起点 = `ccpText + ccpFtn`）。
3. **没有脚注时两对 FIB 偏移保持 0/0**，普通文档的字节因此完全不变。

#### 读侧 API

```rust
let doc = office_doc::open("samples/ms/footnote.doc")?;
assert_eq!(doc.footnote_slots, vec![31, 75, 166]);       // 正文里的标记位置
assert_eq!(doc.footnote_text_slots, vec![0, 13, 50, 53]); // 脚注故事内的切点
assert_eq!(doc.fib.ccp_counts[1], 51);
assert!(doc.story(office_doc::Story::Footnote).contains("second note"));
```

#### 真 Word 复核（`tools/check_footnote.ps1`）

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
paras=4 footnotes=2 endnotes=0
  para: [WRITER-DOC-001 carries a note.]  codes=...,2,13
  footnote 1: [note one]
  footnote 2: [note two, with more words]
```

Word 会在文末补一个空段落（`paras = 段落数 + 1`），它自己的样本也一样。同一份文件
再叠页眉页脚（`Documents::new(...).notes(...)`）也能被接受，正文、脚注、页眉三者
同时正确。

#### 14.8.1 自定义脚注标记

默认注释是自动编号的：正文里放 `FOOTNOTE_MARK`（`0x02`），`FRD.fAuto = 1`，
Word 排版时算出数字。要换成自定义标记（`*`、`†`、`§`…），用
`Documents::note_marks(&[Option<char>])` 给每条注释一个标记，`None` 表示那条仍自动
编号：

```rust
use office_doc::write::{write_document_with_footnotes, Documents, Paragraph, FOOTNOTE_MARK};
let body = vec![
    Paragraph::text(format!("Starred.{FOOTNOTE_MARK}")),
    Paragraph::text(format!("Numbered.{FOOTNOTE_MARK}")),
];
let notes = vec![vec![Paragraph::text("star note")], vec![Paragraph::text("auto note")]];
let marks = [Some('*'), None];
let documents = Documents::default().notes(&notes).note_marks(&marks);
let bytes = write_document_with_footnotes(&body, &documents);
```

写入器做两件事：把第 i 条自定义标记的字符覆盖到正文里第 i 个 `FOOTNOTE_MARK` 的
位置，并在脚注故事里该条的开头写同一个字符（替换 `0x02`）；`FRD.fAuto` 对应写 0。
自动编号的那条不动。`samples/ms/footnote-custom.doc`（Word 2016 自己写、一条 `*`
一条自动）实测：`FRD = [0, 1]`；正文里是字面 `*`；脚注故事是
`* star note\r\u{2} auto note\r\r`。读侧 `Doc::footnote_marks()` 按 `FRD.fAuto`
回读：自定义的返回那个字符，自动的返回 `None`（`[Some('*'), None]`）。

单测 `write::tests::custom_footnote_marks_ride_in_the_text` 与读侧
`tests::reads_custom_footnote_marks_from_the_sample`；`tools/check_footnote.ps1`
读回 `footnote 1: ref=*`、`footnote 3: ref=†`。

### 14.9 写尾注

尾注和脚注是同一个机制的两次实例：一张 PLC 列出正文里每个标记的 CP
（`PlcffndRef` / `PlcfendRef`），另一张把注释故事切成一条条文本
（`PlcffndTxt` / `PlcfendTxt`）。区别只在**FIB 里占哪一对偏移**，以及故事排在
文本流的哪一段。

```rust
use office_doc::write::{
    write_document_with_footnotes, Documents, Paragraph, ENDNOTE_MARK, FOOTNOTE_MARK,
};
let body = vec![
    Paragraph::text(format!("Body one carries a footnote.{FOOTNOTE_MARK}")),
    Paragraph::text(format!("Body two carries an endnote.{ENDNOTE_MARK}")),
];
let notes = vec![vec![Paragraph::text("footnote text")]];
let endnotes = vec![vec![Paragraph::text("endnote text")]];
let documents = Documents::new(&[], &[]).notes(&notes).endnotes(&endnotes);
let bytes = write_document_with_footnotes(&body, &documents);
```

#### 五条硬性要求

1. **尾注的 PLC 在 FIB 的第 46、47 对**（标记 `fc = 0x9A + 46*8 = 0x20A`、
   `lcb = 0x20E`；文本 `0x212` / `0x216`）。第 4、5 对是 `PlcfandRef` /
   `PlcfandTxt`（批注），结构一模一样 —— 写成那一对，Word 不报错，尾注整个消失。
2. **脚注标记和尾注标记在文本流里都是 `U+0002`**，没有任何一个字节区分它们，
   唯一的区分就是「哪个 PLC 列了这个 CP」。所以调用方用 `U+0005` 标注尾注，
   写入器落笔前改写成 `U+0002`：

   ```rust
   let mark = FOOTNOTE_MARK as u16;
   utf16[character * 2..character * 2 + 2].copy_from_slice(&mark.to_le_bytes());
   ```

3. **故事顺序 = 正文 → 脚注 → 页眉 → 尾注**。`ccp*` 是累加的，读者按
   `ccpText + ccpFtn + ccpHdd + ccpEdn` 定位，所以尾注必须排在页眉之后，CLX 也要
   为它单独切一条 piece（跨故事的 piece 会让正文变乱码）。
4. **`Plcfsed` 的 CP[1] 要算进 `ccpEdn`**：`ccpText + ccpFtn + ccpHdd + ccpEdn + 1`。
   少算这一段，Word 又会甩出那条与真正病因无关的「无法读取文档中的页眉/页脚，
   请将文档另存为 RTF 格式…」。
5. **`ccpEdn` 是整段尾注故事的长度**，`PlcfendTxt` 的末 CP 落在故事末尾 + 2（与
   脚注完全同形）。

#### 尾注的自定义标记

与脚注同一套办法：`Documents::endnote_marks(&[Option<char>])` 给每条尾注一个标记
（`None` = 自动编号）。自定义的那条把字面字符写进正文对应位置，也在尾注故事该条
的开头写同一个字符；它的 `FRD` 写 `fAuto = 0`，自动编号的仍写 `fAuto = 1`。

```rust
let marks = [Some('*'), None];
let documents = Documents::default().endnotes(&endnotes).endnote_marks(&marks);
```

Word 2016 对 `samples/written-endnote-marks.doc` 的读回：

```text
paras=3 footnotes=0 endnotes=2
  para: [WRITER-DOC-005 custom endnote.*]
  para: [WRITER-DOC-006 numbered endnote.]
  endnote 1: [star endnote] ref=[*]
  endnote 2: [numbered endnote] ref=[]
```

读侧对称：`Doc::endnote_auto`（每条一个 `FRD` 位）与 `Doc::endnote_marks()`；
样本 `samples/ms/endnote-custom.doc`（Word 2016 自造，一条 `*`、一条自动）读回
`endnote_auto = [false, true]`、`endnote_marks() = [Some('*'), None]`。
单测 `write::tests::custom_endnote_marks_ride_in_the_text` 与
`lib::tests::reads_custom_endnote_marks_from_the_sample` 钉住这两条。

#### 实测（`examples/hdrdump.rs` 现在也打这两张 PLC）

```text
samples/ms/endnote2.doc         ccp=[37,  0, 13, 0, 0, 15, 0, 0]
  PlcfendRef cps=[17, 66]     PlcfendTxt cps=[0, 14, 17]
samples/ms/both3.doc            ccp=[59, 17, 13, 0, 0, 16, 0, 0]
  PlcfendRef cps=[37, 106]    PlcfendTxt cps=[0, 15, 18]
samples/written-endnotes.doc    ccp=[91, 16, 25, 0, 0, 15, 0, 0]
  PlcfendRef cps=[62, 148]    PlcfendTxt cps=[0, 14, 17]
```

`both3.doc` 是 Word 自己写的「脚注 + 尾注」样本（脚注标记在 CP 18、尾注标记在
CP 37），三张表的形状与我们的输出一致；`sed_end = 91 + 16 + 25 + 15 + 1 = 148`
对得上 `PlcfendRef` 的收尾 CP。`written-endnotes.doc` 的 `ccpHdd` 是 25、piece 收在
148 —— 有尾注时页眉故事少了那两个字符的余量，代价由尾注故事末尾多出的那个
`\r`（不计入 `ccpEdn`）补上，原因见 §14.7「有尾注时页眉会消失」。

#### 一次「Word 一直转圈」的排查

第一版尾注写完后，Word 打开 `samples/written-endnotes.doc` 时界面一直转圈、
没有任何报错。病因不在尾注结构里，而在**段落格式页的 run 覆盖**：

1. 注释的引用标记是单独 push 进文本流的，于是它前面的段落停在标记之前，标记本身
   不属于任何段落 —— `para_ends` 里留下 1 个字符的洞（`gap 2154..2156`、
   `gap 2212..2214`）。
2. 格式页的 `rgfc` 数组只写**第一段的起点**和**每段的终点**，所以页内的洞看不
   出来；只有当分页边界正好落在洞上，后一页的第一个 `rgfc` 才比前一页的最后一
   个多 2 个字节。Word 读到不接续的 `rgfc` 就无限循环。
3. 修法：写完所有故事后把 run 拉平，把标记归给它后面那个段落。

   ```rust
   /// Make the paragraph runs cover `fc_min..fc_mac` without holes.
   fn close_gaps(para_ends: &mut [(u32, u32, ParaProps)], fc_min: u32, fc_mac: u32) {
       if para_ends.is_empty() {
           return;
       }
       para_ends[0].0 = fc_min;
       for i in 1..para_ends.len() {
           if para_ends[i].0 != para_ends[i - 1].1 {
               para_ends[i].0 = para_ends[i - 1].1;
           }
       }
       let last = para_ends.len() - 1;
       if para_ends[last].1 < fc_mac {
           para_ends[last].1 = fc_mac;
       }
   }
   ```

顺带把格式页的布局改成 Word 的样子：**数据紧跟在数组后面**，不再固定在
`0x100`。原来是「数组 `0x00..0x100`、数据 `0x100..0x1FF`」，一页只能装 14 段，
分页边界因此常常落在任意位置；现在装得下就装（`array_len(n) + data <= 511`），
「3 段正文 + 1 条脚注 + 1 条尾注 + 12 个页眉分隔槽」这种组合正好挤进一页。
两条一起改，`samples/written-endnotes.doc` 才被 Word 正常打开
（`paras=3 footnotes=1 endnotes=1`）。

> **验证陷阱**：Word 把打开失败的文件记在
> `HKCU\Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems` 里（按
> **路径**记）。之后再打开同一个路径会直接卡死，哪怕文件已经修好 —— 这次排查
> 里两份 md5 完全相同的文件（`3ecf13a060f267f61386f00c994ac731`），一个每次都
> 打开、另一个每次转圈，`cp` 到新路径后又立刻打开。所有 `tools/check_*.ps1`
> 现在都会先删掉这个键。

#### 读侧 API

```rust
let doc = office_doc::open("samples/ms/both3.doc")?;
assert_eq!(doc.footnote_slots, vec![18, 106]);      // 正文里的标记位置
assert_eq!(doc.endnote_slots, vec![37, 106]);       // 同上，尾注那张 PLC
assert_eq!(doc.endnote_text_slots, vec![0, 15, 18]); // 尾注故事内的切点
assert_eq!(doc.fib.ccp_counts[5], 16);              // ccpEdn
assert!(doc.story(office_doc::Story::Endnote).contains("endnote text"));
```

#### 真 Word 复核（`tools/check_endnote.ps1`）

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
paras=3 footnotes=1 endnotes=1
  para: [WRITER-DOC-003 has a footnote.]
  para: [WRITER-DOC-004 has an endnote.]
  footnote 1: [footnote text] ref=[]
  endnote 1: [endnote text] ref=[]
```

`ref=[]` 是 COM 的怪癖（Word 自己写的 `samples/ms/both3.doc` 也是 `ref=[]`），
不是写入器的问题。

### 14.10 写页面设置

纸张与页边距不是段落属性，而是**节属性**：它们住在 `SEPX` 里，由 `Plcfsed`
的 `fcSepx` 指向。`SEPX` 本身是一个 `cb`（2 字节）+ 一串 sprm。

```rust
let page = office_doc::PageSetup::letter()
    .landscape()                 // 交换宽高，Word 靠形状判断横向
    .margins(1440, 720, 1080, 900); // 左 右 上 下，单位 twip（1/20 pt）
let documents = office_doc::write::Documents::default().page_setup(page);
let bytes = office_doc::write::write_document_with_footnotes(&body, &documents);
```

#### 五个 sprm（`examples/sepxdump.rs` 实测）

拿 Word 2016 造四份样本（`tools/tmp_page.ps1` → `samples/ms/page-{a4,letter,landscape,margins}.doc`），
用 `sepxdump` 读 `fcSepx` 指向的字节：

| sprm | 含义 | A4 样本 | margins 样本 |
|---|---|---|---|
| `0xB01F` | `sprmSXaPage` 纸宽 | 11906 | 11906 |
| `0xB020` | `sprmSYaPage` 纸高 | 16838 | 16838 |
| `0xB021` | `sprmSDxaLeft` 左边距 | 1418 | 2400 |
| `0xB022` | `sprmSDxaRight` 右边距 | 1418 | 800 |
| `0x9023` | `sprmSDyaTop` 上边距 | 1418 | 2000 |
| `0x9024` | `sprmSDyaBottom` 下边距 | 1418 | 1200 |

（70.9 pt = 1418 twip，90 pt = 1800，120 pt = 2400 —— 全部是 `pt × 20`。）
Word 自己还会写 `sprmSFpc`（0xB017）、`sprmSBkc`、`sprmSDxaGutter` 和一串打印机
默认值；这些都不影响 `PageSetup` 报出来的数字，写入器不写。

#### 两个坑

1. **`fcSepx` 指向 `WordDocument` 流，不是表流**。我第一次按表流去读，`cb` 读出
   26126，把 `SEPX` 解析成了垃圾。`Plcfsed` 的 CP 数组在表流里，`SEPX` 本体在
   正文流末尾。
2. **`SED` 是 12 字节，`fcSepx` 在第 2..6 字节**：`fn`(2) + `fcSepx`(4) +
   `fnMpr`(2) + `fcMpr`(4)。按「`fcSepx` 在最前面」去读会拿到 `fn` 的 2 字节，
   于是整个偏移错位。

#### 读侧

```rust
let doc = office_doc::open("samples/ms/page-landscape.doc")?;
let page = doc.page.unwrap();
assert_eq!((page.width, page.height), (15840, 12240));
assert_eq!((page.left, page.right), (1440, 1440));
assert_eq!(page.top, Some(1440));
```

`Doc::page` 取第一节的 `SEPX`；没有节属性时为 `None`。`examples/pages.rs` 把
它打印成 pt：

```text
samples/ms/page-margins.doc: 11906x16838 twips (595.3x841.9 pt), margins L2400 R800 T2000 B1200
samples/written-page.doc:    12240x15840 twips (612.0x792.0 pt), margins L1440 R1440 T1440 B1440
```

#### 真 Word 复核（`tools/check_page.ps1`）

```text
app: C:\Program Files\Microsoft Office\Root\Office16
page: 612 x 792 pt
margins: L72 R72 T72 B72 pt
orientation: 0 (0 portrait, 1 landscape)
```

写入器默认仍是 A4 纸 + 左右 1800 twip（1.25"）、上下交给 Word 的默认值（1440），
所以不设置页面设置时文件的字节与以前完全一致 —— 单测
`write::tests::page_setup_lands_in_the_section_properties` 钉住这一点。

### 14.11 首页与偶数页的不同页眉

`PlcfHdd` 的每节六个槽位里，除了「每页都用」的那一对，还有两对：第 5、6 个槽
是首页页眉/页脚，第 1、3 个是偶数页页眉/页脚。**但只把文字写进槽里 Word 不
显示** —— 两对各有自己的开关，而且开关不在同一个地方。

```rust
let documents = office_doc::write::Documents::new(&header, &footer)
    .first_page(&first_header, &[])   // 首页
    .even_pages(&even_header, &[]);   // 偶数页
let bytes = office_doc::write::write_document_and(&body, &documents);
```

#### 14.11.1 首页开关是节属性

`sprmSFTitlePage = 0x300A`，一个字节的布尔值，放在 `SEPX` 里。用
`examples/sepxdump.rs` 对比 Word 2016 造的两份样本
（`tools/tmp_diffhdr.ps1` → `samples/ms/hdr-{firstpage,evenodd}.doc`）：勾了
「首页不同」的那份多出一条 `sprm 0x300a len=1 value=1`，另一份没有。

#### 14.11.2 奇偶页开关在 `DOP` 里

勾了「奇偶页不同」的样本，`SEPX` 里**一条多余的 sprm 都没有** —— 这个开关是
文档级的 `fFacingPages`，`DOP` 第一个字节的 bit 0。用 `examples/dopdump.rs`
读 `fcDop/lcbDop`（FIB 第 31 对，`0x9A + 31 * 8`）就能看到：

```text
hdr-firstpage.doc  DOP[0] = 0x20
hdr-evenodd.doc    DOP[0] = 0x21   ← fFacingPages
```

所以写入器只在真的需要偶数页页眉时才写 `DOP`（84 字节的 `DopBase`，除 bit 0
之外全零），其余文档的第 31 对保持 0/0 —— 这样没有首页/偶数页页眉的文件字节
不会因为写入器学会了这个功能而变化。

#### 14.11.3 读回来

```rust
let doc = office_doc::open("samples/written-variants.doc")?;
assert_eq!(doc.header_footer(0), Some(("Every-page header".into(), "Every-page footer".into())));
assert_eq!(doc.first_page_header_footer(0), Some(("First-page header".into(), String::new())));
assert_eq!(doc.even_page_header_footer(0), Some(("Even-page header".into(), String::new())));
```

三个方法都是读 `PlcfHdd` 的槽位再裁掉段落符，所以「开关关着但槽里有字」的文件
也会把字读出来 —— 槽位是数据，开关才是显示条件。

#### 14.11.4 验证

`tools/check_variants.ps1`（Word COM，先删注册表键拿真 Word）读
`samples/written-variants.doc`：

```text
app: C:\Program Files\Microsoft Office\Root\Office16
first page header: -1
odd and even:      -1
primary header: [Every-page header]
first header:   [First-page header]
even header:    [Even-page header]
```

单测 `write::tests::first_and_even_headers_land_in_their_slots` 同时盯三件事：
三个槽位的文字、`WordDocument` 流里出现 `sprmSFTitlePage` 的三个字节
（`0A 30 01`）、以及 `DOP` 的 `fFacingPages` 置位。

### 14.12 写域（页码 / 总页数）

域在文本流里就是三个控制字符加两段普通文字：

```text
0x13  " PAGE "  0x14  "1"  0x15      域开始、域代码、分隔符、结果、域结束
```

两句都要：

1. 字符原样放进文本流（`\u{13}` / `\u{14}` / `\u{15}`）；
2. **这三个字符所在的那一跳 CHPX 必须带 `sprmCFSpec`（0x0855）** ——
   没有它 Word 把整段当成普通文字显示（`Fields.Count == 0`，页眉直接印出
   「PAGE 1」字样）。第一版只做了第 1 条，Word 就是这样处理的。

写入器的两个细节：`lay_out` 会把一个段落的 run 整条复制进 CHPX，所以落笔前
`split_field_characters` 先把每个控制字符切成独立的 run 再打 `spec = true`；
控制字符的判定放在 `push_story`（页眉页脚的空槽分隔符）与这个切分里各一份。

```rust
let page = office_doc::write::page_field("1");
let total = office_doc::write::numpages_field("3");
let header = [Paragraph::text(&format!("Page {page} of {total}"))];
let doc = write_document_with(&body, &HeaderFooter { header: &header, footer: &[] });
```

结果里的 `1` / `3` 只是缓存值，Word 打开后按 `Fields.Update` 或打印时重算
（实测：`samples/written-fields.doc` 存的是 `3`，Word 更新后页眉变成
`Page 1 of 1`）。

真 Word 2016 复核（`tools/check_fields.ps1`）：

```text
app: C:\Program Files\Microsoft Office\Root\Office16
header text: [Page 1 of 1]
fields: 2
  field 1: code=[ PAGE 1] result=[1]
  field 2: code=[ NUMPAGES 3] result=[1]
```

单测 `write::tests::field_characters_are_marked_special`（生成的文档里能搜到
`sprmCFSpec` 的字节 `55 08 01`）。

### 14.13 写多节文档

`write_document_sections(&[SectionSpec, ..])` 把文档切成若干节，每节有自己
的纸张与方向。`SectionSpec::new(paragraphs).page(PageSetup)`；页眉、页脚、
脚注、尾注仍然属于整个文档（`write_document_sections_all` 接受 header 槽与两条
注故事），不按节分。

Word 的存储方式（用 `samples/ms/sections2.doc` 实测：A4 纵向一节 + A4 横向一节，
由 Word 2016 自己写出）：

```text
ccpText = 40, 正文 = "Portrait section.\r\u{0c}Landscape section.\r\r\r"
Plcfsed CPs = [0, 19, 40]     节边界落在节标记 0x0C 之后
SEPX #0: 0xb01f 11906  0xb020 16838  0xb021 1800  0xb022 1800  (纵向 A4)
SEPX #1: 0x301d 2  0xb01f 16838  0xb020 11906  0xb021 1440  0xb022 1440
```

四条要点：

1. **节标记 `0x0C`（`\u{0c}`）是正文的一部分**，位于每节最后一个段落符之后、
   下一节第一个字符之前；它算进前一个节，所以 `Plcfsed` 的边界 CP 是「`0x0C`
   之后的下一个位置」。
2. `PlcfSed` 的 CP 数组有 `节数 + 1` 项；最后一项等于 `sed_end`（有脚注/页眉/
   尾注故事时是 `ccp*` 之和 + 1，否则是 `ccpText`），与 `PlcffndRef`、`PlcfHdd`
   的收尾 CP 必须一致。
3. **`sprmSBOrientation`（0x301D）是一字节，值 `2` = 横向**。只把宽高互换
   （`0xb01f` 写 16838、`0xb020` 写 11906）Word 的页面确实是横的，但
   `PageSetup.Orientation` 仍读回 0（纵向）—— 两者都要写。
4. 每个 `SEPX` 在 `WordDocument` 流里紧跟格式页，各自有独立偏移；
   `PlcfSed` 的每条 12 字节 SED 里，`fcSepx` 在第 2..6 字节。一节若没改过
   页面设置，Word 会写 `fcSepx = 0xFFFF0000` 表示「继承上一节」，读侧
   `Doc::sections` 会把上一节的设置重复一遍。

读侧：`Doc::sections: Vec<PageSetup>`（按文档顺序，继承的节重复上一节）；
`Doc::page` 仍等于第一节的设置。验证脚本 `tools/check_sections.ps1`：

```text
sections: 2
  1: 595.3x841.9 pt orient=0 text=[Portrait section.\n<sect>]
  2: 841.9x595.3 pt orient=1 text=[Landscape section.\n]
```

单测 `write::tests::sections_get_their_own_page_setups`。

### 14.14 写超链接

Word 的超链接不是一条独立记录，而是一个**域**：指令 `HYPERLINK "url"` 夹在
`0x13` 与 `0x14` 之间，显示的文本夹在 `0x14` 与 `0x15` 之间（见 §14.12 的域机制）。
所以写超链接不需要新的 PLC 或存储，只要把域字符标成 `sprmCFSpec`，Word 打开时自己
把域变成可点的链接：

```rust
use office_doc::write::{hyperlink, write_document, Paragraph};
let body = vec![
    Paragraph::text("Before the link."),
    Paragraph::text(format!("Read {} for details.", hyperlink("https://example.com/guide", "the guide"))),
];
let bytes = write_document(&body);
```

真 Word 复核（`tools/tmp_hlinkdoc.ps1` 用 COM 打开并打印 `Hyperlinks`）：

```text
hyperlinks=1
  text=[] addr=[https://example.com/guide] sub=[] type=0
```

Word 自己写的样本（`samples/ms/hyperlink.doc`，用 `Hyperlinks.Add` 造）里指令是
`HYPERLINK "https://example.com/guide" \o "the site"` —— 多一个 `\o` 开关带
屏幕提示；我们只写最简单的 `HYPERLINK "url"`，Word 同样认。显示文本 Word 会在末尾
补一个空格再接 `0x15`，读侧 `Doc::hyperlinks()` 会 `trim_end()` 掉。

读侧：`Doc::hyperlinks() -> Vec<(String, String)>`（`(url, 显示文本)`），按域字符切
正文再解析 `HYPERLINK` 指令。单测 `write::tests::a_hyperlink_is_a_field_with_a_url`、
`tests::reads_hyperlinks_as_fields`、`tests::reads_a_word_hyperlink_field_from_the_sample`。
注意与 `.xls` 的区别：那边一个链接是一条 `HLINK` 记录（xls.md §21），这里是域。

### 14.14.1 读任意域

`Doc::fields() -> Vec<Field>` 列正文里的**每一个**域，不只是超链接：

```rust
pub struct Field { pub code: String, pub result: String, pub kind: u8 }
```

`code` 是指令（分隔符前的文字，去首尾空白），`result` 是分隔符与 `0x15` 之间 Word
缓存的结果，`kind` 是 `PlcffldMom` 里那条域自己的 `flt` 类型码（[MS-DOC] §2.9.90，
`0` = 文件没给这条域类型）。目录（`TOC`）、题注（`SEQ`）、交叉引用（`REF`）、
条件域（`IF`）都从这里读得到；`officedump fields <file>` 每次打印一行：

```text
flt=33  PAGE                         "7"
flt=13  TOC \o "1-3" \h              "Chapter one\t1\rChapter two\t2"
flt=37  PAGEREF _Toc90000001 \h      "1"
flt=0   NOSUCHFIELD x                "cached"
```

`kind` 来自 FIB 第 16 对 `PlcffldMom`：那是一张按 CP 排的 PLC，每个域标记一条，
**三条一组**（`0x13` 开始、`0x14` 分隔、`0x15` 结束），`FLD` 的两字节在开始标记上是
`fldch`（低字节 `0x13`）+ `flt`（高字节）。所以同一张表既给读取器类型码，也是写入器
判断「Word 会把这条域当成哪个域」的依据（§14.14.2）。`Doc::field_marks` 直接暴露
`(CP, flt)` 对，供不想走 `fields()` 的调用方使用。

域可以套域，`IF` 的指令里常嵌一个 `PAGE`。解析用栈：`0x13` 压栈、`0x14` 把栈顶切成
「已过分隔符」、`0x15` 弹栈产出一条。两条传播规则让结果与 Word 的显示一致：

- 嵌套域在**外层的结果区**里时，它的结果也并进外层结果（外层显示的就是它）；
- 嵌套域在**外层的指令区**里时，它的原文（含 `0x13`/`0x14`/`0x15`）也并进外层指令，
  所以外层 `code` 与文件里写的完全一样。

单测 `write::tests::every_field_is_read_back_with_its_cached_result` 把三条规则一起
钉住（普通域、超链接、嵌套 `IF { PAGE }`）。

### 14.14.2 写域：缓存结果要靠 `PlcffldMom`

域字符写在正文里，Word 就能认出「这里有个域」——但**只认代码，不认结果**：
`{ PAGE }7` 里的 `7` 会被并回代码（`Fields.Item(1).Code.Text` 变成 `" PAGE 7"`，
`Result.Text` 空），正文里那个位置什么也不显示。

原因不在 CHPX，而在 FIB 的**第 16 对 `fcPlcffldMom`/`lcbPlcffldMom`**：Word 用它列出
正文里每一个域字符的 CP。实测（把一个 Word 自己写的文件的第 16 对清零）：

```text
清空前: field 1 type=33 code=[ PAGE ] result=[1]  content=[page 1 done]
清空后: field 1 type=-1 code=[ PAGE 1] result=[]  content=[page  done]
```

PLC 的形状是「CP 数组 + 每项 2 字节」：**每个域字符（`0x13`、`0x14`、`0x15`）各占一个
CP**，末尾再补一个故事结束的 CP（正文即 `ccpText`）。每项的低字节是域字符本身，高字节
是域的类型：

| 位置 | 高字节 | 例子 |
| --- | --- | --- |
| `0x13`（开始） | `wdField*` 类型码 | `PAGE` = 33 (`0x21`)、`HYPERLINK` = 88 (`0x58`)、`TOC` = 13、`PAGEREF` = 37 |
| `0x14`（分隔） | `0xFF` | 固定 |
| `0x15`（结束） | `0x80` | 固定 |

实测 Word 2016 写的两个文件（`PAGE` 与 `HYPERLINK` 各一个域）：

```text
cp 5  entry 0x2113 [\u{13} PAGE \u{14}1\u{15} done]        // 0x21 = 33
cp 18 entry 0x5813 [\u{13}HYPERLINK "https://example.com"]  // 0x58 = 88
cp 71 entry 0xff14 [\u{14}the site \u{15}for more.]
cp 81 entry 0x8015 [\u{15}for more.]
```

高字节写错（一律 `0x80`）时，Word 会把域报成 `wdFieldEmpty`（`Type = -1`）：代码与结果
分得开，但 `TOC` 不会被当成目录、超链接也不会变成可点的链接。写入器按指令的第一个词查
一张 `wdField*` 表（`crates/office-doc/src/write.rs` 的 `field_type_code`，84 条），
查不到就写 0。

#### 类型码表：[MS-DOC] 的 `flt`，并用 Word 逐条钉过

高字节不是随便一个字节：它是 [MS-DOC] §2.9.90 `flt` 枚举（与 `WdFieldType` /
`wtypes.h` 的 `wdField*` 同一套数字）。写入器的表在
`crates/office-doc/src/write.rs` 的 `field_type_code`，**每一行都对过两个来源**：

1. `tools/tmp_fieldtypes.ps1` 让 Word 自己插入 1..96 号域，读回 `Field.Type` 和它
   写下的指令文本 —— Word 的回答与 `flt` 表逐条一致（`IF`=7、`INDEX`=8、
   `STYLEREF`=10、`AUTONUM`=54、`=`=34、`HYPERLINK`=88…）；
2. `tools/check_fieldtypes.ps1 samples/written-fieldtypes.doc` 再用真 Word 读回
   写入器产出的域，确认写入的码没被 Word 改判。

当初手抄的那张表错了四个常用域，症状是 Word 把域认成**另一个域**（不是
`wdFieldEmpty`，而是错得有理有据）：

| 指令 | 正确的 `flt` | 旧表写的 | 旧值真正属于 |
| --- | --- | --- | --- |
| `IF` | 7 | 8 | `INDEX` |
| `STYLEREF` | 10 | 90 | `LISTNUM` |
| `INCLUDETEXT` | 68 | 79 | `AUTOTEXT` |
| `AUTONUMOUT` | 52 | 56 | `LINK` |
| `AUTONUMLGL` | 53 | 55 | `IMPORT` |

公开的 `flt` 表里没有的几个码，Word 照样会报，所以也收了：`XE`=4、`TC`=9、
`RD`=11、`TA`=74、`PRIVATE`=77、`DISPLAYNFC`=86、`CITATION`=96（`Field.Type`
实测）。

`tools/check_fieldtypes.ps1 samples/written-fieldtypes.doc` 的输出（21 条，节选）：

```text
fields=21 paragraphs=21
  type=33 code=[PAGE] result=[7]
  type=7 code=[IF 1 = 1 "yes" "no"] result=[yes]
  type=10 code=[STYLEREF "Heading 1"] result=[Heading text]
  type=52 code=[AUTONUMOUT] result=[IV]
  type=53 code=[AUTONUMLGL] result=[iv]
  ...
  type=0 code=[NOSUCHFIELD x] result=[cached]
```

单测 `write::tests::field_type_codes_are_what_word_writes` 把这几个曾经错的码钉住。

域字符本身还要带 `sprmCFSpec`（`0x0855` = 1），**开始**那个再带一条
`sprmCPicLocation`（`0x6A03`）= 0（Word 自己就这么写；给分隔符也加上它没有好处）。

真 Word 2016 读回（`tools/check_toc.ps1`）：

```text
field 1 type=33 code=[ PAGE ] result=[7]
content=[page 7]
```

单测：`write::tests::every_field_character_is_listed_in_plcffldmom`（逐项比对
`[0x2113, 0xFF14, 0x8015, 0x5813, 0xFF14, 0x8015]`）。

### 14.15 写列表（项目符号与编号）

列表分两层存：**定义**（每个图标长什么样）和**归属**（哪个段落属于哪个列表的哪一级）。
归属放在段落的 PAPX 里，只两条 sprm：`sprmPIlfo`（0x460B，一基的列表号，0 表示不在
列表里）与 `sprmPIlvl`（0x260A，层级）。定义放在两个 FIB 对里：

| FIB 对 | 名字 | 内容 |
|---|---|---|
| 73 | `fcPlfLst`/`lcbPlfLst` | `PlfLst`：`cLst`（u16）+ `cLst` 个 28 字节 `LSTF`（`lsid`、`tplc`、`rgistdPara[9]`、位域字节 `fSimpleList` bit0、`grfhic`）；**`LVL` 数组紧跟在 `fc+lcb` 处**（`lcb` 只算 `PlfLst` 本体，不含 `LVL`） |
| 74 | `fcPlfLfo`/`lcbPlfLfo` | `PlfLfo`：`lfoMac`（u32）+ `lfoMac` 个 16 字节 `LFO`（`lsid`、`unused1/2`、`clfolvl`、`ibstFltAutoNum`、`grfhic`、`unused3`）+ `lfoMac` 个 `LFOData`（`cp`，无覆盖时 `0xFFFFFFFF`） |

`LVL` = `LVLF`（28 字节）+ `grpprlPapx` + `grpprlChpx` + `Xst`（`cch` u16 + UTF-16）。
`LVLF` 的关键字段：`iStartAt`（i32）、`nfc`（u8，**0x17 = 项目符号，0x00 = 阿拉伯数字**）、
`rgbxchNums[9]`（模板里哪些字符是占位符的**一基**下标，零结尾）、`cbGrpprlChpx`、
`cbGrpprlPapx`。模板 `Xst` 的占位符在文件里是不可打印码点（`U+0000`/`U+0001`…），
读侧换成 `1` 显示。

两个坑，都是从 Word 2016 自写的 `samples/ms/lists.doc` 逐字节比出来的：

1. **项目符号的 `rgbxchNums` 必须是全 0**。项目符号那一级 `nfc = 0x17`、`Xst` 是**单个
   字面字符**（Symbol 字体的圆点是 `U+F06C`），不是占位符。若照数字模板把
   `rgbxchNums[0] = 1`，Word 会把那个字符当占位符换成序号，圆点变「1」。
2. **`lcbPlfLst` 不含 `LVL` 数组**。Word 写的是 `cLst + 2×28 = 58`，`LVL` 从
   `fc + 58` 才起。读侧若按 `lcb` 去找 `LVL` 就会落空。写侧照此填 `lcb`。

写入 API：

```rust
use office_doc::write::{write_document_and, Documents, ListSpec, Paragraph};
use office_doc::fmt::ParaProps;
let lists = [ListSpec::bullets('•'), ListSpec::numbers("1.")];
let item = |text: &str, ilfo: u16| Paragraph {
    props: ParaProps { ilfo: Some(ilfo), ilvl: Some(0), ..ParaProps::default() },
    ..Paragraph::text(text)
};
let body = vec![Paragraph::text("Bullets:"), item("first", 1), item("second", 1),
                Paragraph::text("Numbers:"), item("one", 2), item("two", 2)];
let bytes = write_document_and(&body, &Documents::new(&[], &[]).lists(&lists));
```

`ListSpec::bullets(c)` 造单级项目符号列表，`ListSpec::numbers("1.")` 造单级编号列表
（模板里一个 `1` 是占位，`"1)"`、`"(1)"` 都行），`ListSpec::levels(vec![...])` 造多级。
`ilfo` 是一基的列表号（对应 `&lists` 的顺序），`ilvl` 从 0 起。没有列表时两个 FIB 对
保持 `0/0`，文件字节不变。

读侧：`Doc::lists -> Vec<ListDef>`（每个 `ListDef { lsid, levels: Vec<ListFormat> }`）、
`Doc::list_overrides -> Vec<i32>`（一基的 `ilfo` → `lsid`），`paragraphs_rich()` 里每段
的 `fmt::Paragraph::list: Option<ListFormat>` 已解析好（`kind` 是 `Bullet`/`Number`/`None`，
`level`、`text` 模板、`start` 起始号）。真 Word 复核（`tools/check_lists.ps1`）：

```text
paras=6 listtemplates=2
  para 2: type=2 level=1 listString=[]   text=[WRITER-DOC-101 first bullet]
  para 5: type=3 level=1 listString=[1.] text=[WRITER-DOC-103 first number]
  para 6: type=3 level=1 listString=[2.] text=[WRITER-DOC-104 second number]
```

单测 `write::tests::lists_carry_their_markers_and_levels`、
`write::tests::a_document_without_lists_keeps_the_pairs_at_zero`。另外修了一个读侧
崩溃：列表段落的 PAPX 里 `sprmPIlfo` 只带 **1 个字节**操作数（Word 截断），旧的
`apply_para_sprms` 按 2 字节读会 `index out of bounds`（`fmt.rs`），现在按「拿得到几个
字节算几个」处理。

### 14.16 写批注与读回来

Word 的批注（comment）不是独立对象，而是**锚在正文里的一个引用字符 + 一段批注故事**。
批注的引用字符是 `0x05`：正文里它标出批注位置，批注故事里每条也以 `0x05` 开头。
脚注/尾注用的是 `0x02`，所以批注和脚注在正文里长得不一样，Word 靠这个区分。

写入 API：

```rust
use office_doc::write::{write_document_and, CommentSpec, Documents, Paragraph, COMMENT_MARK};
let body = vec![
    Paragraph::text(format!("First para with a note.{COMMENT_MARK}")),
    Paragraph::text(format!("Second para also noted.{COMMENT_MARK}")),
];
let comments = [
    CommentSpec { author: "Jamie Yates", initials: "jy", text: "please cite this" },
    CommentSpec { author: "Alex Lee", initials: "al", text: "second remark here" },
];
let bytes = write_document_and(&body, &Documents::new(&[], &[]).comments(&comments));
```

`COMMENT_MARK`（`0x06`）是**源文本里的占位**，排版前会被改写成 `0x05`；正文里有几个
`COMMENT_MARK`，就得给几个 `CommentSpec`（顺序对应）。批注正文里用 `\r` 分段。

涉及四样东西，缺一不可：

| FIB 对 | 名字 | 内容 |
|---|---|---|
| 4 | `fcPlcfandRef`/`lcbPlcfandRef` | 正文里每个批注锚点的 CP 数组 + 收尾 CP（= `sed_end`）+ 每条批注 30 字节的 `ATRDPre10` |
| 5 | `fcPlcfandTxt`/`lcbPlcfandTxt` | 批注故事里每条批注的起始 CP + 收尾 CP |
| 36 | `fcGrpXstAtnOwners`/`lcbGrpXstAtnOwners` | 作者名表：一列 `XST`（`cch` u16 + UTF-16），每个作者一条 |
| — | `ccpAtn`（FIB 偏移 0x5C） | 整个批注故事的长度 |

`ATRDPre10`（30 字节，MS-DOC §2.9.1）：`xstUsrInitl` 是 20 字节的 `LPXCharBuffer9`
——**前 2 字节是 `cch`**，随后最多 9 个 UTF-16 首字母；接着 2 字节 `ibst`（作者名在
`GrpXstAtnOwners` 里的 0 基索引）、2 字节 `bitsNotUsed`（0）、2 字节 `grfNotused`（0）、
4 字节 `lTagBkmk`（零长度批注范围写 `-1`）。

四个硬性要求，每一个都单独让 Word 拒收过：

1. **批注锚点必须带 `sprmCFSpec`**。`PlcfandRef` 里记录的每个 CP 都必须是「特殊字符」
   （`sprmCFSpec = 1` 的 run）。写入器把 `0x05`/`0x02` 都当作特殊字符切出独立 run
   （`split_special_characters`），否则 Word 读不到锚点。
2. **`GrpXstAtnOwners` 必须存在**。MS-DOC 原文：文档只要有批注，`fcGrpXstAtnOwners`
   就必须指向一张合法的 `XST` 数组，且每条 `ATRDPre10.ibst` 是它的合法索引。缺了它
   Word 报「文件内容有问题」。
3. **故事顺序是 正文 → 脚注 → 页眉 → 批注 → 尾注**。读侧是按 `ccpText`/`ccpFtn`/
   `ccpHdd`/`ccpMcr`/`ccpAtn`/`ccpEdn` 累加来定位故事的，批注故事必须排在页眉之后、
   尾注之前，`ccpAtn` 才算得对。
4. **CLX 的 piece table 要为批注故事单切一条 piece**。`build_from_stream` 里每多一个
   故事就多一条 piece（正文、脚注、页眉、批注、尾注各一条），否则 Word 用错误的
   fc 去读文本，正文全变问号。

`sed_end` 也要把 `ccpAtn` 算进去：有任何附属故事时 `sed_end = ccpText + ccpFtn +
ccpHdd + ccpAtn + ccpEdn + 1`。

读侧：`Doc::comments -> Vec<DocComment>`，每个 `DocComment { anchor: u32, initials:
String, text: String }`，`anchor` 是正文里 `0x05` 所在的 CP，`initials` 来自 `ATRDPre10`，
`text` 是该条批注故事的文本（去掉开头的 `0x05` 与结尾的段落符）。

真 Word 2016 复核（`tools/check_comments.ps1 samples/written-comments.doc`）：

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
paras=2 comments=2
  para: [WRITER-DOC-201 first para with a note.]
  para: [WRITER-DOC-202 second para also noted.]
  comment 1: author=Jamie Yates initials=jy scope=[] text=[please cite this]
  comment 2: author=Alex Lee initials=al scope=[] text=[second remark here]
```

`scope=[]` 是 COM 的怪癖：我们的批注锚点是零长度范围，`Comment.Scope.Text` 取回来是
空串（Word 自写的同形文件也一样）。批注文字与作者都正确读回。

单测 `write::tests::comments_land_in_the_annotation_story`、
`lib::tests::reads_comments_from_the_sample`（读 `samples/ms/comments.doc` 得到两条批注、
initials 为 `jy`、正文 `0x05` 位置与两个 anchor 一致）。

#### 14.16.1 页眉故事的收尾（批注/尾注共用同一规则）

批注与尾注都排在页眉故事之后，所以「页眉故事写几个收尾段落符」由「后面是否还有故事」
决定，而不是由故事种类决定。Word 自己的两份样本给出了对照：

| 文件 | 页眉故事长度 | `ccpHdd` | 最后一个 `PlcfHdd` CP | 页眉之后 |
|---|---|---|---|---|
| `samples/ms/header.doc` | 51 | 49 | 51 | 无（页眉是最后的故事） |
| `samples/ms/header-note.doc` | 49 | 49 | 51 | 尾注 |

两次都是 `ccpHdd = 49`、末 CP = 51，只有物理收尾段落符的个数不同：页眉是最后一个故事
时写 3 个 `\r`，后面还有故事时写 1 个（因为下一个故事必须正好从 `ccp*` 之和、也就是
`ccpHdd` 开始）。写入器据此判断 `story_follows = !comments.is_empty() ||
!endnotes.is_empty()`。

页眉若是最后一个故事，那两个多出来的字符正是 CLX 需要的「`sum(ccp*) + 1`」余量；
页眉之后还有故事时，余量改由末尾故事（批注或尾注）的第二个 `\r` 提供 —— 它不计入
`ccpAtn` / `ccpEdn`。两个位置任选其一，但整个文件必须有一个（doc.md §14.7）。

### 14.17 文档属性（SummaryInformation）

Word 的每个文件里都有两个属性集流，`文件 > 属性` 对话框显示的就是它们：

```text
\x05SummaryInformation          标题/主题/作者/关键字/备注/模板/修订号/应用程序/时间/页数/字数
\x05DocumentSummaryInformation  类别/经理/公司/行数/段落数/幻灯片数
```

我们的写入器原来从不生成它们（`samples/written*.doc` 的复合文件只有
`Root Entry` / `1Table` / `WordDocument`），读侧也没有解析。现在由
`office-oleps` 这个 crate 统一处理，`.doc` / `.xls` / `.ppt` 共用。

#### 14.17.1 字节布局（MS-OLEPS）

流头 28 字节：

| 偏移 | 长度 | 内容 |
|---|---|---|
| 0 | 2 | 字节序，`0xFFFE` |
| 2 | 2 | 版本，0 |
| 4 | 4 | 系统标识，Word 与 Excel 都写 `0x0002000A` |
| 8 | 16 | CLSID，全 `0` |
| 24 | 4 | 节数 |

随后每个节一项 20 字节：**16 字节 `FMTID` 在前，4 字节节偏移在后**（偏移相对流起点）。
（按「偏移在前」读会把 `FMTID` 的后 4 字节当成偏移，得到一个 40 亿的地址——实测踩过。）

节体：`cbSection u32` + `cProperties u32` + `cProperties × (pid u32, offset u32)`，
offset 相对**节起点**，值 = `VT_` 标签（4 字节）+ 数据。属性按 `pid` 升序，
第一个永远是 `pid 1 = codepage`。

用到的变体：

| 标签 | 名称 | 数据 |
|---|---|---|
| `0x0002` | `VT_I2` | 2 字节，补到 4 |
| `0x0003` | `VT_I4` | 4 字节 |
| `0x001E` | `VT_LPSTR` | `cch u32`（含结尾 NUL）+ 单字节字符 |
| `0x001F` | `VT_LPWSTR` | `cch u32`（含结尾 NUL）+ UTF-16 字符 |
| `0x0040` | `VT_FILETIME` | 8 字节，1601-01-01 起的 100 纳秒数 |

`FMTID_SummaryInformation` = `E0859FF2-F94F-6810-AB91-08002B27B3D9`，
`FMTID_DocSummaryInformation` = `02D5CDD5-9C2E-1B10-9397-08002B2CF9AE`。

#### 14.17.2 两个坑

**① 结尾 NUL 不止一个。** `VT_LPSTR` 的 `cch` 已经含结尾 NUL，Word 还会多补几个：
`samples/ms/header.doc` 的空标题读出来是 `"\0\0\0"`，作者是 `"jd yuan"`、模板是
`"Normal\0"`。按 `cch` 读、只砍一个 NUL 会得到带 `\0` 的字符串（终端上看着像乱码）。
正确做法是把**所有**尾部零字节都修剪掉（窄字符按字节、宽字符按码元）。

**② 编码有两种。** Word 写 `VT_LPSTR` + codepage 936（或 1252），WPS 写
`VT_LPWSTR` + codepage 1200。两者都合法，读侧都要认；写侧统一用 `VT_LPWSTR` +
codepage 1200，这样中文与任何非拉丁文字都不需要码页表。

#### 14.17.3 API

```rust
use office_doc::write::{write_document_and, Documents, Paragraph};

let summary = office_oleps::Summary {
    title: "Quarterly report".into(),
    author: "Jamie Yates".into(),
    template: "Normal".into(),
    revision: "2".into(),
    application: "some-office".into(),
    pages: 1,
    words: 5,
    ..office_oleps::Summary::new()
};
let doc_summary = office_oleps::DocSummary {
    company: "Example Ltd".into(),
    manager: "Robin Fox".into(),
    paragraphs: 1,
    ..office_oleps::DocSummary::default()
};
let documents = Documents::new(&[], &[])
    .summary(summary)
    .doc_summary(doc_summary);
let bytes = write_document_and(&[Paragraph::text("Has metadata.")], &documents);
```

读回来：

```rust
let doc = office_doc::open("samples/written-metadata.doc")?;
let summary = doc.summary.expect("summary stream");
assert_eq!(summary.title, "Quarterly report");
assert_eq!(doc.doc_summary.unwrap().company, "Example Ltd");
```

`Summary` 的字段与属性 id 一一对应（2 标题、3 主题、4 作者、5 关键字、6 备注、
7 模板、8 最后作者、9 修订号、12/13 时间、14 页数、15 字数、16 字符数、18 应用程序、
19 安全性）；空字符串照样写进去，但**没有 `Summary` 就完全不写这个流**，所以
`samples/written.doc` 的字节一个都不变。

#### 14.17.4 验证

两个流是纯附加的：文本、FIB、表流一律不动，因此判断「Word 是否读懂了」最直接的办法
是**让 Word 自己另存一份**，再看元数据还在不在（Word 会把自己不认识的属性丢掉、
并覆盖它自己维护的字段）：

```text
$ powershell -File tools/resave_doc.ps1      # 打开 written-metadata.doc，另存为 tmp-resaved.doc
app path: C:\Program Files\Microsoft Office\Root\Office16
opened paras=1

$ cargo run -q -p officedump --example meta -- samples/written-metadata.doc
    title="Quarterly report" subject="Budget"
    author="Jamie Yates" last_author="Alex Lee"
    keywords="budget, q3" comments="Written for the board."
    template="Normal" revision="2"
    application="some-office"
    pages=1 words=5 chars=26 security=0
  doc summary: manager="Robin Fox" company="Example Ltd" paragraphs=1 lines=1

$ cargo run -q -p officedump --example meta -- samples/tmp-resaved.doc
    title="Quarterly report" subject="Budget"
    author="Jamie Yates" last_author="jd yuan"
    keywords="budget, q3" comments="Written for the board."
    template="Normal" revision="2"
    application="Microsoft Office Word"
    pages=1 words=4 chars=25 security=4
  doc summary: manager="Robin Fox" company="Example Ltd" paragraphs=1 lines=1
```

我们写的标题、主题、作者、关键字、备注、模板、修订号、公司、经理全部被 Word 原样保留；
被改动的只有 Word 自己维护的字段（最后作者、应用程序、时间、字数、安全性）。

`tools/check_metadata.ps1` 想直接读 `Document.BuiltInDocumentProperties`，但这台机器上
该 COM 对象取 `.Count` 就抛「未将对象引用设置到对象的实例」（Word 自己写的文件也一样），
所以验证走「另存 + 读回」这条路。单测是
`write::tests::metadata_lands_in_its_own_streams`、
`write::tests::a_document_without_metadata_has_no_property_streams`、
`lib::tests::reads_the_metadata_word_writes`（后者同时覆盖 Word 的 `VT_LPSTR` 与
WPS 的 `VT_LPWSTR` 两种写法）。

### 14.18 写书签与读回来

书签是「有名字的字符区间」。它和脚注、批注都不一样：**书签不往正文里放任何字符**，
所以一个带书签的文件和同样的文件相比，只有表流里的三张表不同，文本、`ccpText`、
`Plcfsed` 全部原样。

Word 把书签拆成三份存放，三个 FIB 对连在一起：

| FIB 对 | 名字 | 内容 |
|---|---|---|
| 21 | `fcSttbfBkmk` | 书签名表（`STTB`，`fExtend = 0xFFFF` 即名字是 UTF-16） |
| 22 | `fcPlcfBkf` | 每个书签的**起点** CP，按 `ibkl` 索引 |
| 23 | `fcPlcfBkl` | 每个书签的**终点** CP，同样的 `ibkl` 索引 |

`samples/ms/bookmarks.doc`（Word 2016 自造）实测：

```text
SttbfBkmk  fc=7534 lcb=38
  ff ff   fExtend = 0xFFFF（名字是 UTF-16）
  03 00   cData   = 3
  00 00   cbExtra = 0
  05 00 61 00 6c 00 70 00 68 00 61 00   "alpha"
  04 00 62 00 65 00 74 00 61 00         "beta"
  04 00 74 00 61 00 69 00 6c 00         "tail"

PlcfBkf   fc=7572 lcb=28   CPs [6, 19, 31, 51] + 3 × (ibkl u16, bits u16)
PlcfBkl   fc=7600 lcb=16   CPs [12, 23, 36, 51]（没有数据）
```

几个要点：

1. **两个 PLC 的收尾 CP 都是 `ccpText + 2`**（上例 `49 + 2 = 51`）。它比正文末
   还多一个字符，读者不用它，但 Word 自己就是这么写的，照抄最稳。
2. `PlcfBkl` 的 `lcb` 正好是 `4 × (书签数 + 1)`：它只有 CP，没有条目数据。
   按 `(lcb - 4) / 4` 去数条目会得到两倍的个数（实测越界 panic）。
3. `BKF` 的 4 个字节是 `ibkl u16`（书签序号）+ `bits u16`（`fCol` 表示列书签，
   我们写 0）。它是**独立编号**，与 `SttbfBkmk` 的顺序一致。
4. `SttbfBkmk` 的 `fExtend` 是 `0xFFFF`（不是 `fExtend + 字符宽度` 那套），
   所以每项 = `cch u16` + UTF-16 字符。

写：

```rust
use office_doc::write::{write_document_and, BookmarkSpec, Documents, Paragraph};

let body = vec![
    Paragraph::text("Alpha target line."),
    Paragraph::text("Beta target line."),
    Paragraph::text("Tail line."),
];
// (段落下标, 段内字符下标)：区间左闭右开
let bookmarks = [
    BookmarkSpec { name: "alpha", start: (0, 6), end: (0, 12) },
    BookmarkSpec { name: "beta",  start: (1, 0), end: (1, 4) },
    BookmarkSpec { name: "tail",  start: (2, 0), end: (2, 5) },
];
let documents = Documents::new(&[], &[]).bookmarks(&bookmarks);
let bytes = write_document_and(&body, &documents);
```

位置用「段落下标 + 段内字符下标」而不是 CP，是因为调用方手里只有段落；
写入器在排版之后从每个段落记下的 `fc` 反推出 CP（`(fc - TEXT_AT) / 2 + 列`）。
`start == end` 会写出一个零长度书签（Word 里显示为一根竖线）。

读回来：

```rust
let doc = office_doc::open("samples/written-bookmarks.doc")?;
for b in &doc.bookmarks {
    let text: String = doc.text.chars().skip(b.start as usize)
        .take((b.end - b.start) as usize).collect();
    println!("{} = {:?}", b.name, text);
}
// alpha = "target"
// beta  = "Beta"
// tail  = "Tail "
```

真 Word 2016 复核（`tools/check_bookmarks.ps1`，与其它脚本一样先删掉用户的 COM 覆盖键
才拿到微软 Word，并打印 `$app.Path`）：

```text
$ powershell -File tools/check_bookmarks.ps1 samples/written-bookmarks.doc
app path: C:\Program Files\Microsoft Office\Root\Office16
paras=3 bookmarks=3
  alpha = [target] start=6 end=12
  beta = [Beta] start=19 end=23
  tail = [Tail ] start=37 end=42
```

名字与区间都被 Word 认下。没有书签时三个 FIB 对保持 `0/0`，
`samples/written.doc` 的字节一个都不变。单测是
`write::tests::bookmarks_land_in_the_three_tables`、
`write::tests::a_document_without_bookmarks_keeps_the_pairs_at_zero`、
`lib::tests::reads_bookmarks_from_the_sample`。

#### 14.18.1 跳到书签（文档内超链接）

书签最常见的用途是给「目录」做跳转。Word 的文档内超链接还是 `HYPERLINK` 域，
只是把 URL 换成 `\l` 开关加书签名：

```text
<13> HYPERLINK \l "alpha" <14>see the target<15>
```

写入器为此多一个 `hyperlink_to(bookmark, text)`（`hyperlink()` 的姊妹函数，
`hyperlink()` 写 URL 版本）：

```rust
use office_doc::write::{hyperlink_to, write_document_and, BookmarkSpec, Documents, Paragraph};

let body = vec![
    Paragraph::text(format!("Jump: {}", hyperlink_to("alpha", "see the target"))),
    Paragraph::text("Alpha target line."),
];
let bookmarks = [BookmarkSpec { name: "alpha", start: (1, 6), end: (1, 12) }];
let bytes = write_document_and(&body, &Documents::new(&[], &[]).bookmarks(&bookmarks));
```

读侧 `Doc::hyperlinks()` 因此改了取目标的方式：`HYPERLINK` 后面先是一串开关
（`\l`、`\o`、`	`），目标永远是**最后一个引号里的字符串**。按第一个
token 当地址会把开关读成目标（实测读出 `("\l ", ...)`）。`\l` 形式返回的
「目标」就是书签名，与 `Doc::bookmarks` 里的 `name` 对应。

真 Word 2016 复核（`samples/written-bookmark-link.doc`）：

```text
paras=3 bookmarks=1 hyperlinks=1
  link -> subaddress=[alpha] internal=0
```

`samples/ms/hyperlink-internal.doc` 是 Word 自己写的同款文件，读回来是
`[("alpha", "jump")]`，单测 `lib::tests::reads_an_internal_hyperlink_with_its_bookmark`
钉住这件事。

### 14.19 写样式表（`STSH`）与读回来

做到 §14.18 为止，写入器的样式表里只有一个 `Normal`，段落用 `style_id`
也指不到任何有名字的样式。现在调用方可以自己定义样式，Word 的样式面板里
会按这些名字显示：

```rust
use office_doc::fmt::{CharProps, ParaProps};
use office_doc::write::{write_document_and, Documents, Paragraph, StyleSpec};

let heading = StyleSpec::new("Heading 1")
    .para(ParaProps { dya_before: Some(480), dya_after: Some(80), outline_level: Some(0), ..Default::default() })
    .char_props(CharProps { bold: Some(true), size_half_points: Some(28), ..Default::default() });
let styles = [heading, StyleSpec::new("Body Text")];
let body = vec![
    Paragraph { props: ParaProps { style_id: Some(15), ..Default::default() }, ..Paragraph::text("Title") },
    Paragraph { props: ParaProps { style_id: Some(16), ..Default::default() }, ..Paragraph::text("Body.") },
];
let bytes = write_document_and(&body, &Documents::new(&[], &[]).styles(&styles));
```

`style_id` 从 **15** 起：`istd` 0..14 被 Word 的内建样式占着，调用方的样式
排在后面（第 `i` 个 → `15 + i`）。

#### 14.19.1 结构

`STSH` = `cbStshi`（`u16`）+ `Stshif` + `cstd` 条 `STD`：

| `Stshif` 字段 | 值 | 说明 |
|---|---|---|
| `cstd` | 15 + 样式数 | `MUST` ≥ 0x000F |
| `cbSTDBaseInFile` | 0x0012 | 每个 `STD` 都带 8 字节 `StdfPost2000` |
| `flags` | 0x0001 | bit0 `fStdStylenamesWritten` |
| `stiMaxWhenSaved` | 1 | 实测不影响读取 |
| `istdMaxFixedWhenSaved` | 0x000F | `MUST` 15 |
| `nVerBuiltInNamesWhenSaved` | 1 | 实测不影响读取 |
| `rgftc[3]` | 0,0,0 | 实测不影响读取 |

`cbStshi` 写 **1566**（Word 自己也是这个数）：`Stshif` 的文档化字段只有 18
字节，但 Word 在每个文件里都声明 1566 并把 `STD` 放在 `2 + 1566` 处，所以
中间补零（实测把这段尾巴清零，Word 照样读得对，说明它不看这一千多字节）。

每条 `STD` = `cbStd` + `StdfBase`（10）+ `StdfPost2000`（8）+ `Xstz`
（`cch u16` + UTF-16 + NUL 单元）+ `grupe`（`cbUPX u16` + `grpprl` 数组）。

`StdfBase`：

| 字段 | 位 | 说明 |
|---|---|---|
| `sti` | 0..12 | 内建索引；用户样式 0x0FFE；高位 nibble 是 Word 自己的标记，Normal 与用户样式写 0b0110 |
| `fScratch`/`fInvalHeight`/`fHasUpe`/`fMassCopy` | 12..16 | 同上，写在 `sti` 的高 4 位里 |
| `stk` | 低 4 位 | 1 段落、2 字符、3 表格、4 编号 |
| `istdBase` | 高 12 位 | 父样式；0x0FFF 表示无（样式不能当自己的父） |
| `cupx` | 低 4 位 | `grupe` 条数：段落样式 `MUST` 2 |
| `istdNext` | 高 12 位 | 下一个段落用的样式 |
| `bchUpe` | — | `MUST` 等于 `cbStd` |
| `grfstd` | — | Word 的标记位（Normal 0x140C、标题 0x1D0C、字符/表格 0x0D0C） |

内建槽位（`samples/ms/custom-style.doc` 实测）：

| `istd` | `sti` | `stk` | 名字 |
|---|---|---|---|
| 0 | 0x000 | 1 | Normal |
| 1..9 | 0x001..0x009 | 1 | Heading 1..9 |
| 10 | 0x041 | 2 | Default Paragraph Font |
| 11 | 0x069 | 3 | Normal Table |
| 12 | 0x06B | 4 | No List |
| 13, 14 | — | — | 空（`cbStd` = 0），Word 自己也只写这两个 0 |

#### 14.19.2 两个坑

1. **每条 `STD` 必须是偶数长度**。Word 的样式表里每条记录都是偶数
   （66、78、88…），末尾该补一个 0 就补。我们第一版的 `Body Text`
   （`cbStd` = 49）让 Word **把整张样式表丢掉**——段落显示成内建的「页眉」，
   改名字也没反应，像是文件里没有我们的样式。这个症状很有欺骗性：改名
   （同长度、原地改）无效，把 Word 自己的样式表拼进我们的文件却能读出来，
   最后靠「Word 的每条记录都是偶数」才定位到。
2. **段落样式的第一块 `grpprl` 以样式自己的 `istd` 开头**，并把这个 2 字节
   计入 `cbUPX`。Word 的 `custom-style.doc` 里用户样式的 `grupe[0]` 就是
   `02 00 23 00`（`cb` 2，内容只有 `istd` 35）。少了它 Word 也会丢整张表。

`StdfPost2000`：用户样式写 `24 00 05 7B 0A 00 00 00`（Word 的原样），内建
样式写 8 个 0。

#### 14.19.3 读回来

`Doc::styles` 是 `Vec<fmt::StyleDef>`（`name`、`para`、`char`），下标就是
`istd`；`para_runs[i].props.style_id` 给段落的样式号。真 Word 2016 读
`samples/written-styles.doc`（`tools/check_docstyles.ps1`）：

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
paras=2
  style=[Heading 1] outline=1 bold=-1 size=14 text=[STYLE-HEADING-001]
  style=[Body Text] outline=10 bold=0 size=10 text=[STYLE-BODY-002 in the body style.]
```

名字、粗体、14 磅都来自我们写的 `StyleSpec`。单测
`write::tests::styles_land_in_the_sheet_with_their_properties` 钉住名字与
属性（含样式里的对齐与字号——它们就在带 `istd` 前缀的那一块 `UPX` 里），
`lib::tests::a_paragraph_styles_first_upx_opens_with_its_istd` 与
`lib::tests::a_first_upx_without_an_istd_prefix_keeps_its_first_sprm` 钉住
「第一块开头的 `istd` 要跳过、但只在该跳的时候跳」，
`every_style_record_is_an_even_number_of_bytes` 钉住偶数长度，
`a_document_without_styles_still_has_words_own_sheet` 钉住「没有样式时仍然
有 Word 的 15 条内建样式」。

#### 14.19.4 字符样式

`StyleSpec::character(name)` 写一条 `stk = 2` 的样式：只有字符属性（`sprmC*`），
没有段落属性，段落不会继承它。运行（run）通过 `CharProps::style_id` 加入：

```rust
use office_doc::fmt::CharProps;
use office_doc::write::{write_document_and, Documents, Paragraph, Run, StyleSpec};

let emphasis = StyleSpec::character("Emphasis2").char_props(CharProps {
    bold: Some(true), italic: Some(true), size_half_points: Some(26), ..Default::default()
});
let body = vec![Paragraph::styled(
    vec![
        Run::new("the word "),
        Run::styled("style", CharProps { style_id: Some(15), ..Default::default() }),
        Run::new(" is bold italic 13."),
    ],
    Default::default(),
)];
let bytes = write_document_and(&body, &Documents::new(&[], &[]).styles(&[emphasis]));
```

与段落样式的差别（`samples/ms/charstyle.doc` 里 Word 自己写的 `Emphasis2`
逐字段对照，它在 `istd` 35）：

| 字段 | 段落样式 | 字符样式 |
|---|---|---|
| `stk` | 1 | 2 |
| `cupx` | 2（`istd` + 段落 sprms，然后字符 sprms） | 1（只有字符 sprms） |
| `base` | 默认 0（Normal），或 `based_on` | 0x0FFF（无父） |
| `next` | 自己 | 自己 |
| `grfstd` | 0x040C | 0x040C |

字符样式的 `grupe` 只有一块，内容就是字符 sprms（Word 的 `Emphasis2` 是 10
字节：`sprmCFBold`、`sprmCFItalic` 与 13 磅的 `sprmCHps`），**不写**段落样式
那种开头的 `istd` 前缀。

真 Word 2016 读 `samples/written-charstyle.doc`（`tools/check_charstyle.ps1`）：

```text
paras=1
run text=[style] style=[Emphasis2] bold=-1 italic=-1 size=13
```

`style=` 是 Word 对那段文字给出的字符样式名。单测
`write::tests::a_character_style_carries_only_character_properties` 钉住
「样式只带字符属性、段落属性全默认，且 run 的 `style_id` 指到它」。

### 14.19.5 `StdfBase` 首字的标志位（内建样式被 Word 整条丢掉的真因）

`StdfBase` 的第一个 u16 是 `sti:12 | fScratch fInvalHeight fHasUpe fMassCopy`，
高 4 位是四个标志。第一版一律写 `0b0110`（照抄 `Normal`），结果是**内建槽全被 Word
丢掉**：段落套 `istd 1` 在 Word 里显示成「页眉」、大纲级别 10，样式表里那九条标题
等于不存在（自定义样式不受影响，因为它们的 `sti` 是 `0x0FFE`）。

Word 自己的写法（`samples/ms/styles.doc`，逐条实测）：

| istd | 样式 | 高 4 位 |
|---|---|---|
| 0 | `Normal` / 正文 | `0b0110`（6） |
| 1 | `Heading 1` / 标题 1 | `0b0100`（4） |
| 2–9 | `Heading 2`–`9` | `0b0000`（0） |
| 10 | `Default Paragraph Font` | `0b0010`（2） |
| 11 | `Normal Table` | `0b0000`（0） |
| 12 | `No List` | `0b0010`（2） |
| 15+ | 用户样式 | `0b0110`（6） |

按这张表逐条写之后，Word 立刻认得内建标题：`istd 1` → 「标题 1」、大纲级别 1，
`TOC` 域的 `\o "1-3"` 也能直接收集它们（§14.30 的示例因此不再需要自定义样式）。

### 14.20 写行距（`sprmPDyaLine`）

`ParaProps::line_spacing` 是 `Option<LineSpacing>`：

```rust
use office_doc::fmt::{LineSpacing, ParaProps};
use office_doc::write::{write_document, Paragraph};

let body: Vec<Paragraph> = [
    LineSpacing::single(),
    LineSpacing::one_and_a_half(),
    LineSpacing::double(),
    LineSpacing::Exactly(360), // 18 磅
]
.iter()
.map(|spacing| Paragraph {
    props: ParaProps { line_spacing: Some(*spacing), ..Default::default() },
    ..Paragraph::text("spaced line.")
})
.collect();
let bytes = write_document(&body);
```

#### 14.20.1 `LSPD` 的两种规则塞在一个 `dyaLine` 里

`sprmPDyaLine`（0x6412）的 4 字节操作数是 MS-DOC 2.9.126 的 `LSPD`：
`dyaLine`（2 字节）+ `fMultLinespace`（2 字节）。规则由 `dyaLine` 的**取值范围**
决定，不是由 `fMultLinespace` 单独决定：

| `dyaLine` | `fMultLinespace` | 含义 |
|---|---|---|
| 0x0000..0x7BC0 | 1 | 行数倍数 = `dyaLine`/240（240 单倍、360 一倍半、480 两倍） |
| 0x0000..0x7BC0 | 0 | **至少** `dyaLine` 缇（与单倍行距取大） |
| 0x8440..0xFFFF | 0 | **固定** `0x10000 - dyaLine` 缇（即负数取绝对值） |

最后一行是 Word 的编码技巧：**「固定值」写成负的 `dyaLine`**。`samples/ms/linespacing.doc`
里「固定值 18 磅」那段的字节是 `12 64 98 FE 00 00`——`0xFE98` = -360，即 360 缇。
所以 `LineSpacing::Exactly(360).lspd()` 返回 `(0xFFF... 0xFE98, 0)`：

```rust
LineSpacing::Multiple(v) => (v, 1),
LineSpacing::AtLeast(t)   => (t, 0),
LineSpacing::Exactly(t)   => (0u16.wrapping_sub(t), 0),
```

读回来时先看范围再看 `fMultLinespace`，顺序反过来会把「固定值」读成负数倍数。

#### 14.20.2 一个容易漏的继承点

`ParaProps::merge` 用 `macro_rules! take!` 逐个字段覆盖，**新增字段要记得加进
那个列表**。漏掉 `line_spacing` 时症状很隐蔽：四段行距各不相同，读回来却全是
同一个值——样式表里 `Normal` 的 278（Word 的 1.15 倍默认行距）压过了 PAPX 的
直接格式，因为 `paragraphs_rich` 的合并顺序是「样式在下、直接格式在上」。

#### 14.20.3 验证

`cargo run -q -p officedump --example linesp` 读 Word 自己的样本：

```text
para 0: spacing=Some(Multiple(240))  text=[Single spacing line.]
para 1: spacing=Some(Multiple(360))  text=[One and a half.]
para 2: spacing=Some(Multiple(480))  text=[Double spacing.]
para 3: spacing=Some(Exactly(360))   text=[Exactly eighteen points.]
```

真 Word 2016 读 `samples/written-linespacing.doc`（`tools/check_linespacing.ps1`，
`rule` 是 `WdLineSpacing`：0 单倍、1 一倍半、2 两倍、4 固定值）：

```text
paras=4
  para 1 rule=0 spacing=12
  para 2 rule=1 spacing=18
  para 3 rule=2 spacing=24
  para 4 rule=4 spacing=18
```

单测：`write::tests::line_spacing_round_trips`（五种规则往返，含
`Exactly(360).lspd()` 的负数编码）、`lib::tests::reads_line_spacing_from_the_sample`。

### 14.21 字符间距、缩放、位置与字距调整

「字体 → 高级」的那四个旋钮各是一个两字节 `sprm`：

| 旋钮 | `sprm` | 操作数 | `CharProps` 字段 |
|---|---|---|---|
| 字符间距 | `sprmCDxaSpace` 0x8840 | i16 **缇**（负值收紧） | `spacing` |
| 水平缩放 | `sprmCHpsScale` 0x4852 | u16 **百分比** | `scale` |
| 位置（基线偏移） | `sprmCHpsPos` 0x4845 | i16 **半磅**（正数上移） | `position` |
| 字距调整 | `sprmCHpsKern` 0x484B | u16 **半磅**（阈值） | `kerning` |

```rust
use office_doc::fmt::{CharProps, ParaProps};
use office_doc::write::{write_document, Paragraph, Run};

let body = [Paragraph::styled(
    vec![
        Run::new("plain "),
        Run::styled("wide", CharProps { spacing: Some(40), ..Default::default() }),   // 2 磅
        Run::styled("big", CharProps { scale: Some(150), ..Default::default() }),     // 150%
        Run::styled("high", CharProps { position: Some(6), ..Default::default() }),   // 3 磅
        Run::styled("kerned", CharProps { kerning: Some(24), ..Default::default() }), // 12 磅
    ],
    ParaProps::default(),
)];
let bytes = write_document(&body);
```

单位在 Word 的对象模型和文件里不一样，别混：`Font.Spacing`/`Font.Position`/
`Font.Kerning` 都是**磅**（浮点），文件里分别是缇、半磅、半磅；`Font.Scaling` 是
百分比，文件里也是百分比。所以 2 磅 → 40 缇、3 磅 → 6 个半磅、12 磅 → 24 个半磅。

`CHPX` 实测（`samples/ms/charspace.doc`，`chpxhex` 的 `grpprl` 列）：

```text
run [spaced] grpprl=... 40 88 28 00           → 0x8840, 0x0028 = 40 缇
run [scaled] grpprl=... 52 48 96 00           → 0x4852, 0x0096 = 150%
run [raised] grpprl=... 45 48 06 00           → 0x4845, 0x0006 = 6 半磅
run [kerned] grpprl=... 4b 48 18 00           → 0x484B, 0x0018 = 24 半磅
```

（同一条 `grpprl` 里还能看到 `68 15`/`68 16` 携带 4 字节 `a4 32 dd 00`：那是
Word 的修订标记 `sprmCFRMarkIns`/`sprmCFRMarkDel`，读写都不需要碰。）

真 Word 2016 读 `samples/written-charspace.doc`（`tools/check_charspace.ps1`）：

```text
run [spaced] spacing=2 scaling=100 position=0 kerning=0
run [scaled] spacing=0 scaling=150 position=0 kerning=0
run [raised] spacing=0 scaling=100 position=3 kerning=0
run [kerned] spacing=0 scaling=100 position=0 kerning=12
```

注意 `kerning` 在 Word 里有个「没设过就是 1 磅」的默认值（读它自己的
`charspace.doc` 会看到 `kerning=1`），我们只在显式给了 `Some` 时才写这个
`sprm`，所以写出的文件读回是 0。

单测：`write::tests::character_spacing_scaling_position_and_kerning_round_trip`、
读侧由 `crates/officedump/examples/charsp.rs` 对 Word 样本与写出样本双向对拍。

### 14.22 制表位（`sprmPChgTabsPapx`）

```rust
use office_doc::fmt::{ParaProps, TabAlignment, TabLeader, TabStop};
use office_doc::write::{write_document, Paragraph};

let tabs = vec![
    TabStop::new(1440, TabAlignment::Left),                          // 1"
    TabStop::new(2880, TabAlignment::Centre),                        // 2"
    TabStop::new(4320, TabAlignment::Right).leader(TabLeader::Dots), // 3"
    TabStop::new(5760, TabAlignment::Decimal),                       // 4"
];
let body = [Paragraph {
    props: ParaProps { tabs, ..Default::default() },
    ..Paragraph::text("\tleft\tcentre\tright\t1.5")
}];
let bytes = write_document(&body);
```

`ParaProps::tabs` 是一个 `Vec<TabStop>`（位置用缇，`TabStop::new` 加
`.leader(..)`）。空列表表示「只用默认制表位」。

#### 14.22.1 操作数长什么样

`sprmPChgTabsPapx`（0xC60D）的 `spra` 是 6，所以操作数自带一字节长度；这
一字节同时就是 `PChgTabsPapxOperand.cb`：

```text
cb | cTabsDel | rgdxaDel[cTabsDel] | cTabsAdd | rgdxaAdd[cTabsAdd] | rgtbdAdd[cTabsAdd]
```

- `rgdxaDel` 每一项是 2 字节（`XAS`，要**忽略**的默认制表位，即「删掉」）；
- `rgdxaAdd` 每一项也是 2 字节（要添加的制表位，缇）；
- `rgtbdAdd` 紧跟在**整个**位置数组之后，每项 1 字节 `TBD`：
  `jc`（低 3 位：0 左、1 中、2 右、3 小数点、4 竖线、5 列表）+ `tlc`（高位：
  0 无、1 点、2 短划线、3 线、4 粗线、5 中点）。

Word 自己写的四段制表位（`samples/ms/tabs.doc`，`papxhex` 的 `grpprl`）：

```text
00 00                                   istd 0 (Normal)
0d c6                                   sprmPChgTabsPapx
0e                                      cb = 14
00                                      cTabsDel = 0
04                                      cTabsAdd = 4
a0 05  40 0b  e0 10  80 16             1440, 2880, 4320, 5760 缇
00 01 0a 03                             TBD: 左 / 中 / 右+点 / 小数点
67 64 9c 4d 35 00 00                    sprmPPropRMark 的尾巴 + 补零
```

#### 14.22.2 两个必须记住的坑

1. **`PapxInFkp.cb` 计的是 2 字节字，不是字节。** 读侧把它当字节用会静默截断
   任何一条稍长的 `grpprl`——前面的 `sprm` 照常生效，尾巴整段丢失（制表位
   就是这么「消失」的）。写侧同理：`grpprl` 必须是偶数长度，奇数时 Word 补
   一个 `00`（一个不完整的 `sprm` 头，读者循环到它就停）。
2. **`TabStops` 的 COM 集合不能直接 `foreach`**：在 PowerShell 里
   `foreach ($t in $doc.Paragraphs.Item(1).ParagraphFormat.TabStops)` 一条都
   枚举不出来（连 Word 自己的文件也是 0），必须
   `$stops = ...TabStops; for ($i = 1; $i -le $stops.Count; $i++) { $stops.Item($i) }`。

#### 14.22.3 验证

`cargo run -q -p officedump --example tabsdump`（Word 样本与我们写出的样本
读到的东西完全相同）：

```text
samples/ms/tabs.doc:
  [	one	two	three]
    Left Space at 1440 twips
    Centre Space at 2880 twips
    Right Dots at 4320 twips
    Decimal Space at 5760 twips
  [	A	B	C]
    Left Dashes at 720 twips
```

真 Word 2016（`tools/check_tabs.ps1`，位置是磅，`alignment` 是
`wdTabAlignment`、`leader` 是 `wdTabLeader`）：

```text
tabs=10
  tab position=72 alignment=0 leader=0
  tab position=144 alignment=1 leader=0
  tab position=216 alignment=2 leader=1
  tab position=288 alignment=3 leader=0
```

（后 6 条是默认制表位网格：Word 在最后一个自定义制表位之后继续按默认间隔
补，只读也要知道它们会出现。）

单测：`write::tests::tab_stops_round_trip`、
`write::tests::a_long_grpprl_keeps_its_tail`（钉住 `PapxInFkp.cb` 那个 bug）。

### 14.23 段落底纹与边框（`sprmPShd` / `sprmPBrc*`）

```rust
use office_doc::fmt::{Border, Borders, ParaProps, Shading};
use office_doc::write::{write_document, Paragraph};

let body = [
    Paragraph {                                    // 黄色底纹
        props: ParaProps {
            shading: Some(Shading::fill((255, 255, 0))),
            ..Default::default()
        },
        ..Paragraph::text("yellow shaded paragraph")
    },
    Paragraph {                                    // 红色单线四方框
        props: ParaProps {
            borders: Borders::boxed(Border::single(8, (255, 0, 0))),
            dxa_left: Some(360),
            dxa_right: Some(360),
            ..Default::default()
        },
        ..Paragraph::text("red bordered paragraph")
    },
];
let bytes = write_document(&body);
```

#### 14.23.1 五个 sprm

| sprm | 编号 | 操作数 |
|---|---|---|
| `sprmPShd` | `0xC64D` | `Shd`：`cvFore`(4) + `cvBack`(4) + `ipat`(2) |
| `sprmPBrcTop` | `0xC64E` | `Brc`（8 字节） |
| `sprmPBrcLeft` | `0xC64F` | 同上 |
| `sprmPBrcBottom` | `0xC650` | 同上 |
| `sprmPBrcRight` | `0xC651` | 同上 |
| `sprmPBrcBetween` | `0xC652` | 同上 |
| `sprmPBrcBar` | `0xC653` | 同上 |

`Colour` 是 `0x00BBGGRR`（红在最低字节），`0` 表示「自动」。`ipat == 0`
是实心填充，这时只有 `cvBack` 起作用。`Brc` 的五个字段是
`cv`(4) + `dptLineWidth`(1，单位是 1/8 磅) + `brcType`(1：0 无、1 单线、
3 双线、6 点线、7 虚线) + `dptSpace`(1，边框与文字的距离，磅) + 标志位(1)。

**这七个 sprm 的 `spra` 都是 6**，所以每一个后面都跟一字节自己的长度
（`0xC64D` 跟 `10`，`0xC64E` 等跟 `8`），和 `sprmTDefTable` 一样。漏掉这一
字节读者就会把第一个字节当成长度——我们第一次就是这样写的，读回来底纹是
`pattern=11520`、边框只剩一个 `width=1` 的黑框。

Word 自己的 `samples/ms/frames.doc`（第 2 段黄底纹、第 3 段红框）实测：

```text
para sprm 0x442d len=2  [e6, 00]                       Shd80（旧式）
para sprm 0xc64d len=10 [ff,00,00,00, ff,ff,00,00, 00,00]   cvFore=红 cvBack=黄 ipat=0
para sprm 0x6424 len=4  [08, 01, 06, 00]               BrcTop80：宽 8、单线、ico 6=红
para sprm 0xc64e len=8  [ff,00,00,00, 08,01,00,00]     BrcTop：cv=红、宽 8、单线、间距 0
```

#### 14.23.2 旧式双子记录

Office 97 的每个文件同时写两份：现代记录（`0xC64D`..）和 Word 6/95 的旧记
录（`0x442D` `Shd80`、`0x6424`..`0x6429` `Brc80`）。旧记录只能写调色板索引
`ico`（1 黑、2 蓝、3 青、4 绿、5 品红、6 红、7 黄、8 白，9–16 是深蓝、深青、深绿、深紫、深红、深黄、50% 灰、25% 灰），所以我们的写入器
在两个方向上都做了映射（`fmt::colour_ico` / `ico_colour`）。**旧编号从
`0x6424` 起**（`0x6424` 上、`0x6425` 左、`0x6426` 下、`0x6427` 右、
`0x6428` between、`0x6429` bar），不是「现代编号减 `0x20`」那种整齐关系。

#### 14.23.3 验证

`tools/check_frames.ps1`（真 Word 2016，打印 `Shading` 两个颜色与四边
`LineStyle`/`LineWidth`/`Color`）：

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
para 1 shading=0xFF000000/0xFF000000
para 2 shading=0x00FFFF/0x00FFFF
para 3 shading=0xFF000000/0xFF000000
  top style=1 width=8 colour=0x0000FF
  left style=1 width=8 colour=0x0000FF
  bottom style=1 width=8 colour=0x0000FF
  right style=1 width=8 colour=0x0000FF
```

单测：`write::tests::shading_and_borders_round_trip`。

### 14.24 分栏（`sprmSCcolumns` / `sprmSDxaColumns` / `sprmSLBetween`）

```rust
use office_doc::write::{Documents, Paragraph, write_document_with_footnotes};
use office_doc::{Columns, PageSetup};

let page = PageSetup::a4().columns(Columns::new(2, 360).line_between());
let bytes = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
```

分栏是**节**属性，所以它和纸张、页边距一起活在 `SEPX` 里，`PageSetup` 上
的 `columns` 字段就是它。等宽栏只需要三条 sprm（§14.24.1）；宽度不等时
Word 另加一串 `sprmSDxaColWidth`/`sprmSDxaColSpacing`，`Columns::widths`
写的就是它们（§14.24.3）。

#### 14.24.1 三个 sprm

| sprm | 编号 | 操作数 |
|---|---|---|
| `sprmSCcolumns` | `0x500B` | `u16`，等于**栏数 − 1**（`0` 是单栏） |
| `sprmSDxaColumns` | `0x900C` | `XAS_nonNeg`：栏间距，缇 |
| `sprmSLBetween` | `0x3019` | `Bool8`：栏间画竖线 |

Word 自己写的 `samples/ms/columns.doc`（两栏、间距 0.25 英寸、有分隔线）实
测，`sepxdump` 的输出：

```text
sprm 0x500b len=2 bytes=0100 value=1        sprmSCcolumns：2 栏
sprm 0x900c len=2 bytes=6801 value=360      sprmSDxaColumns：360 缇
sprm 0x3019 len=1 bytes=01 value=1          sprmSLBetween：有分隔线
```

两个坑：`sprmSCcolumns` 存的是**栏数减一**（写 2 会得到三栏），而 Word 把
这三个 sprm **追加在**纸张与页边距之后（不是按编号升序），我们照它的顺序写。

#### 14.24.2 验证

`tools/check_columns.ps1`（真 Word 2016）对 Word 样本与我们写出的
`samples/written-columns.doc` 给出**逐字相同**的输出：

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
count=2 spacing=18 lineBetween=-1
  column 1 width=198.65
  column 2 width=198.65
```

（`198.65` 磅 = A4 宽 595.3 减去两边各 90 磅页边距、再分两栏、减栏间距。）

#### 14.24.3 不等宽分栏

```rust
let page = PageSetup::a4().columns(Columns::new(3, 360).widths(&[2200, 1800, 2600]));
```

宽度不等时 Word 不再只写 `sprmSCcolumns`/`sprmSDxaColumns`，而是：

| sprm | 编号 | 操作数 |
|---|---|---|
| `sprmSFEvenlySpaced` | `0x3005` | 1 字节，**0** 表示不等宽 |
| `sprmSDxaColWidth` | `0xF203` | 3 字节：栏序号（0 基）+ 宽度（缇） |
| `sprmSDxaColSpacing` | `0xF204` | 3 字节：栏序号 + 该栏之后的间距 |

`0xF203` 每栏一条（含最后一栏），`0xF204` 只写到**倒数第二栏**为止——最后一栏
后面没有间距。Word 自己写的 `samples/ms/cols-unequal.doc`（110/90/130 磅、
间距 18 磅）实测：

```text
sprm 0x500b len=2 bytes=0200 value=2      ← 3 栏
sprm 0x3005 len=1 bytes=00 value=0        ← 不等宽
sprm 0x900c len=2 bytes=6801 value=360    ← 18 磅
sprm 0xf203 len=3 bytes=009808            ← 第 0 栏 2200 缇
sprm 0xf204 len=3 bytes=006801            ← 第 0 栏后 360 缇
sprm 0xf203 len=3 bytes=010807            ← 第 1 栏 1800 缇
sprm 0xf204 len=3 bytes=016801
sprm 0xf203 len=3 bytes=02280a            ← 第 2 栏 2600 缇
```

真 Word 对我们写的 `samples/written-cols-unequal.doc` 与 Word 样本输出逐字相同：

```text
section 1 start=2 columns=3
  column 1 width=110 spaceAfter=18
  column 2 width=90 spaceAfter=18
  column 3 width=130 spaceAfter=
```

（宽度与 `spaceAfter` 都是**磅**；最后一栏的 `SpaceAfter` 读回空。）

单测：`write::tests::columns_land_in_the_section_properties`、
`write::tests::unequal_columns_land_in_the_section_properties`、
`lib::tests::reads_columns_from_the_sample`、
`lib::tests::reads_unequal_columns_from_the_sample`。

### 14.25 表格的边框与单元格底纹

```rust
use office_doc::write::{Table, write_table_document};
use office_doc::{Border, Shading, TableBorders};

let table = Table::new(&[&["A1", "B1"], &["A2", "B2"]])
    .borders(TableBorders::all(Border::single(8, (0xFF, 0, 0))))
    .cell_shading(0, 0, Shading::fill((0xFF, 0xFF, 0)));
let bytes = write_table_document("above", &table, "below");
```

表格的格式**不在单元格里**，而在每一行的行尾段落（带 `sprmPFTtp` 的那个）
的 `TAP` 里：一张表一套边框，每个单元格一格底纹。

#### 14.25.1 三个 sprm

| sprm | 编号 | 操作数 |
|---|---|---|
| `sprmTTableBorders80` | `0xD605` | 6 × `Brc80`（4 字节），Word 6/95 |
| `sprmTTableBorders` | `0xD613` | 6 × `Brc`（8 字节） |
| `sprmTDefTableShd` | `0xD670` | `itcMac` × `Shd`（10 字节），按列序 |

六个边的顺序是 **上、左、下、右、内横、内竖**（`top, left, bottom, right,
inside_h, inside_v`）。`sprmTDefTableShd` 每条 `Shd` = `cvFore`(4) +
`cvBack`(4) + `ipat`(2)，与段落底纹 `sprmPShd` 同形。

Word 自己写的 `samples/ms/table-format.doc`（2×2、外框红 1 磅、内线 0.5 磅、
A1 黄底）实测：

```text
0xd605 len 24  08 01 06 00 | 08 01 06 00 | 08 01 06 00 | 08 01 06 00 | 04 01 00 00 | 04 01 00 00
0xd613 len 48  ff 00 00 00 08 01 00 00 | … | 00 00 00 ff 04 01 00 00 | 00 00 00 ff 04 01 00 00
0xd670 len 20  00 00 00 ff ff ff 00 00 00 00 | 00 00 00 ff 00 00 00 ff 00 00
```

#### 14.25.2 「自动」是 `0xFF000000`，不是 0

这是唯一一处与段落底纹不同的地方：`sprmPShd` 用 `0` 表示自动色，而表格的
`Shd` 用 **`0xFF000000`**。写成 0 时 Word 会把它当成**黑色**，于是「没底纹
的单元格」变成黑底——真 Word 读回 `Shading.BackgroundPatternColor = 0`，
而 Word 自己的文件是 `-16777216`（`wdUndefined`/自动）。

#### 14.25.3 验证

`tools/check_table_format.ps1` 对 Word 样本与我们写出的
`samples/written-table-format.doc` 输出**逐字相同**：

```text
tables=1
rows=2 columns=2
  Outside lineStyle=1 width=8 color=255
  Inside lineStyle=1 width=8 color=255
  cell 1,1 text=[A1] shading=65535
  cell 1,2 text=[B1] shading=-16777216
  cell 2,1 text=[A2] shading=-16777216
  cell 2,2 text=[B2] shading=-16777216
```

单测：`write::tests::table_borders_and_cell_shading_round_trip`、
`lib::tests::reads_table_borders_and_cell_shading_from_the_sample`。

### 14.26 单元格合并

```rust
use office_doc::write::{Table, write_table_document};

let table = Table::new(&[&["MERGED", "B1"], &["", "B2"], &["", "B3"]])
    .vertical_merge(0, 0, 3);
```

#### 14.26.1 纵向合并：`TCGRF` 的两个位

`TDefTable` 里每个 `TC80` 的头两字节是 `TCGRF`：

| 位 | 名字 | 含义 |
|---|---|---|
| 5 | `fVertMerge` | 这个单元格接着上面那格 |
| 6 | `fVertRestart` | 这个单元格是合并区的**顶**格 |
| 7–8 | `vertAlign` | 顶/中/底对齐 |

所以纵向合并 = 顶格写 `fVertMerge | fVertRestart`、下面的格子只写
`fVertMerge`。**下面的格子仍然存在**（每行一个段落），只是不带文字。

Word 自己写的 `samples/ms/table-merge.doc`（3×3，A2:A3 纵向合并、A1:B1 横向
合并）实测，`TDefTable` 的 `TCGRF`：

```text
row 1: itc=2  centres=[0, 5537, 8306]  cell0 rgf=0x0600 width=5537  cell1 rgf=0x0600
row 2: itc=3  centres=[0, 2768, 5537, 8306]  cell0 rgf=0x0660  ← fVertMerge|fVertRestart
row 3: itc=3                                 cell0 rgf=0x0620  ← fVertMerge
```

普通单元格的基线是 **`0x0600`**（两个保留位被 Word 置 1），我们照写。

#### 14.26.2 横向合并：`itc` 变小，没有标志位

```rust
let table = Table::new(&[&["SPAN", "", "C1"], &["A2", "B2", "C2"]])
    .horizontal_merge(0, 0, 2);
```

注意上面实测里第 1 行只有 **2** 个单元格（3 个中心点），而它的 `TCGRF` 与普通
格一样是 `0x0600`——Word 97 之后的横向合并**不是**用 `fFirstMerged`/`fMerged`
（`TCGRF` 的 bit 0/1）表示的，而是「这一行的 `itc` 少一格、被合并的那格宽度变
宽」。所以每行有自己的列边界：`Table::horizontal_merge` 把该行被覆盖的边界
去掉，被覆盖的单元格文字要留空（Word 只显示第一个格的文字）。

#### 14.26.3 验证

`tools/check_table_merge.ps1`（真 Word 2016）对 `samples/written-table-merge.doc`
读回 3 行 × 2 列、4 个单元格，第一列只剩顶格：

```text
rows=3 columns=2 cells=4
  cell r=1 c=1 text=[MERGED]
  cell r=1 c=2 text=[B1]
  cell r=2 c=2 text=[B2]
  cell r=3 c=2 text=[B3]
```

横向合并的 `tools/check_table_merge.ps1`（`samples/written-table-span.doc`，
3 列 × 2 行、第一行合并两格）：

```text
rows=2 columns=3 cells=5
  cell r=1 c=1 text=[SPAN]
  cell r=1 c=2 text=[C1]
  cell r=2 c=1 text=[A2]
  ...
```

（`5` = 第一行 2 格 + 第二行 3 格；Word 自己的合并样本也是这么数。）

单测：`write::tests::a_vertical_merge_marks_the_cells_below`、
`write::tests::a_horizontal_merge_drops_a_boundary`、
`lib::tests::reads_merges_from_the_sample`。

#### 14.26.4 把表格读回结构：`Doc::tables()`

写入器要能写表格，读取器就得能把表格还原成行列。`Doc::tables()` 返回
`Vec<Table>`，每个 `Table` 有 `columns`（`TDefTable` 的单元格边界，缇）、
`rows`，每行有 `height`、`cell_merge` 和 `cells`；`TableCell` 装的是
`Vec<fmt::Paragraph>`（不是纯文本），所以单元格内的粗体、底纹、多段落都不丢：

```rust
let tables = doc.tables();
assert_eq!(tables[0].column_count(), 3);
assert_eq!(tables[0].text_rows(), vec![
    vec!["H1".to_string(), "H2".to_string(), "H3".to_string()],
    vec!["a".to_string(), "b".to_string(), "c".to_string()],
]);
```

判据全部来自标点，而不是猜测：

| 现象 | 含义 |
|---|---|
| `sprmPFInTable`（`0x2416`）为真 | 这一段在表格里 |
| 段落以**单元格标记**（`U+0007`）结尾 | 一格到此结束 |
| 段落以**段落标记**（`\r`）结尾 | 格内换段，**不是**新的一格 |
| `sprmPFTtp`（`0x2417`）为真 | 这一段是行终止符，不是单元格 |

第二、三行是这次实现的全部难点。早期版本「一个段落 = 一个单元格」，在
我们自己写的 `samples/written-table.doc` 上完全正确（每格一段），但在真 Word
写的 `samples/ms/table-merge.doc` 上就错：Word 2016 读这份文件是

```text
row 1: [11\r12] [13]
row 2: [21\r31] [22] [23]
row 3: [merged] [32] [33]
```

`11` 和 `12` 是同**一格**里的两段（A1:B1 横向合并，格内换行），源文本是
`11<0D>12<07>`：`\r` 换段、`U+0007` 收格。按 `U+0007` 切才对得上。

`Doc::paragraphs_rich()` 已经把段落切在两种标记上，并且**不保留标记本身**，
所以 `tables()` 用私有辅助 `Doc::paragraph_marks()` 再扫一遍 `self.text`，
拿到与段落一一对应的终止字符（`\r` / `U+0007`）。两份序列按下标对齐，
`paragraphs_rich()` 丢掉的末尾空段落用 `truncate` 掐掉。

`column_count()` 优先用 `TDefTable` 的 `itcMac`：横向合并那一行只有 2 个
单元格，但表还是 3 列，`columns.len() - 1` 才是列数。

#### 14.26.5 行高：符号就是规则

`sprmTDyaRowHeight`（`0x9407`，2 字节有符号）的**正负**决定 Word 的
`Row.HeightRule`：

| 值 | Word 的属性 | 含义 |
|---|---|---|
| `-800` | `Height=40` `HeightRule=2` | 正好 40 磅（`wdRowHeightExactly`） |
| `500` | `Height=25` `HeightRule=1` | 至少 25 磅（`wdRowHeightAtLeast`） |
| 缺省 / `0` | `Height=9999999` `HeightRule=0` | 随文字高度 |

这张表是让 Word 自己写出来的（第二行「正好 40 磅」、第三行「至少 25 磅」），
`officedump tables` 读回 `row 2 (-800 twips)` / `row 3 (500 twips)`。写侧对称：
`Table::row_height(row, twips)`（正数=至少、负数=正好），`tools/check_row_height.ps1`
（真 Word 2016）对 `samples/written-table-height.doc` 读回
`row 2 height=40 rule=2`、`row 3 height=25 rule=1`。

命令行：`officedump tables <file.doc>` 打印每张表的列数、行数、列宽和每行的
单元格文本（`\n` 表示格内换段）。

单测：`lib::tests::tables_split_cells_at_the_cell_mark_not_at_every_paragraph`、
`lib::tests::a_written_table_reads_back_row_by_row`、
`lib::tests::a_row_height_carries_its_rule_in_the_sign`、
`write::tests::a_row_height_round_trips_through_the_sign`。

### 14.27 页边框


```rust
use office_doc::write::{Documents, Paragraph, write_document_with_footnotes};
use office_doc::{Border, PageBorder, PageSetup};

let page = PageSetup::a4()
    .border(PageBorder::boxed(Border::single(12, (0xFF, 0, 0)).spacing(24)));
let bytes = write_document_with_footnotes(&body, &Documents::default().page_setup(page));
```

页边框是**节**属性，四个边各一条 `sprm`：

| sprm | 编号 | 边 |
|---|---|---|
| `sprmSPgbBrcTop` | `0xD234` | 上 |
| `sprmSPgbBrcLeft` | `0xD235` | 左 |
| `sprmSPgbBrcBottom` | `0xD236` | 下 |
| `sprmSPgbBrcRight` | `0xD237` | 右 |

`spra` 是 6（自带长度字节），操作数是 8 字节 `Brc`，与段落边框同形；Word
还会各写一条 Word 6/95 的 `Brc80` 双胞胎（`0x702B`–`0x702E`，4 字节）。
`Brc` 的 `dptSpace` 就是「距页边」的磅数（Word 对象模型里的
`Borders.DistanceFromTop`）。

Word 自己写的 `samples/ms/page-border.doc`（红 1.5 磅方框、距页边 24 磅）实测：

```text
sprm 0x702b len=4 bytes=0c010618     ← Brc80：宽 12、线型 1、ico 6（红）、间距 24
sprm 0xd234 len=8 bytes=ff000000 0c011800
```

（`0xD234` 的 `ff 00 00 00` 是 `0x000000FF` 红色，`0c 01 18 00` 是宽 12、线型 1、
间距 24。）

验证：`tools/check_page_border.ps1` 对 Word 样本与我们写出的
`samples/written-page-border.doc` 输出**逐字相同**：

```text
distanceFromTop=24 distanceFromLeft=24
  edge -1 style=1 width=12 color=255
  edge -2 style=1 width=12 color=255
  edge -3 style=1 width=12 color=255
  edge -4 style=1 width=12 color=255
```

单测：`write::tests::a_page_border_lands_in_the_section_properties`、
`lib::tests::reads_a_page_border_from_the_sample`。

### 14.28 分节符的类型

```rust
use office_doc::{PageSetup, SectionStart};
use office_doc::write::{SectionSpec, write_document_sections};

let sections = [
    SectionSpec::new(&first),
    SectionSpec::new(&second).page(PageSetup::a4().start(SectionStart::OddPage)),
];
let bytes = write_document_sections(&sections);
```

分节符的类型是**节的**属性 `sprmSBkc`（`0x3009`，1 字节），存在**新节**的
`SEPX` 里（即「这一节从哪儿开始」）：

| 值 | `SectionStart` | `wdSectionStart` |
|---|---|---|
| 0 | `Continuous` | `wdSectionContinuous` |
| 1 | `NewColumn` | `wdSectionNewColumn` |
| 2 | `NewPage` | `wdSectionNewPage`（Word 默认，**从不写**） |
| 3 | `EvenPage` | `wdSectionEvenPage` |
| 4 | `OddPage` | `wdSectionOddPage` |

`PageSetup::start` 默认 `SectionStart::NewPage`，等于默认值时一个字节都不写——
这样没有分节符设置的文件字节不变。Word 自己造的四个样本
（`samples/ms/sec-{nextpage,continuous,oddpage,evenpage}.doc`）实测：只有
`continuous`/`oddpage`/`evenpage` 的第二节带 `sprm 0x3009`（值 0/4/3），
`nextpage` 的第二节完全没有这条 sprm。

真 Word 读回 `samples/written-sections-breaks.doc`（第二节 `OddPage`）与 Word
样本 `sec-oddpage.doc` 完全一致：

```text
sections=2
section 1 start=2 columns=1
section 2 start=4 columns=1
```

单测：`write::tests::the_section_start_lands_in_the_section_properties`、
`lib::tests::reads_the_section_start_from_the_samples`。

### 14.29 段落的分页控制（`sprmPFKeep*` / `sprmPFPageBreakBefore`）

段落对话框里「分页」那一栏的三个开关，都是 `spra` 1（`Bool8`）的 sprm，
Word **只在不是默认值时**才写，所以读侧「没有这条 sprm」= 关：

| sprm | id | 含义 |
|---|---|---|
| `sprmPFKeep` | `0x2405` | 段中不分页（`KeepTogether`） |
| `sprmPFKeepFollow` | `0x2406` | 与下段同页（`KeepWithNext`） |
| `sprmPFPageBreakBefore` | `0x2407` | 段前分页（`PageBreakBefore`） |

实测（`samples/ms/pageflow.doc`，Word 2016 造：第 2 段与下段同页、第 3 段段中不分页、
第 4 段段前分页）：PAPX 里依次出现 `05 24 01`、`06 24 01`、`07 24 01`，每条三字节。
**这两个 sprm 的编号顺序容易记反**：`0x2405` 是 `Keep`（段中不分页）、`0x2406` 是
`KeepFollow`（与下段同页）。第一版按猜的顺序写，真 Word 读回正好对调，才发现。

```rust
let body = vec![
    Paragraph::text("FLOW-1 plain"),
    Paragraph {
        runs: vec![Run { text: "FLOW-2 keep with next".into(), props: CharProps::default(), picture: None }],
        props: ParaProps { keep_with_next: true, ..ParaProps::default() },
        mark: '\r',
    },
    Paragraph {
        runs: vec![Run { text: "FLOW-3 keep together".into(), props: CharProps::default(), picture: None }],
        props: ParaProps { keep_together: true, ..ParaProps::default() },
        mark: '\r',
    },
];
```

真 Word 2016 读回（`tools/check_pageflow.ps1 samples/written-pageflow.doc`）：

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
paras=5
  [FLOW-1 plain] keepNext=0 keepTogether=0 pageBreakBefore=0
  [FLOW-2 keep with next] keepNext=-1 keepTogether=0 pageBreakBefore=0
  [FLOW-3 keep together] keepNext=0 keepTogether=-1 pageBreakBefore=0
  [FLOW-4 page break before] keepNext=0 keepTogether=0 pageBreakBefore=-1
```

**没有 `widow_control` 的原因**（试过、删掉了）：`sprmPFWidowControl` 是 `0x2461`，
但 Word 2016 只会写 `0x2461 = 1`，把某一段的 `ParagraphFormat.WidowControl` 设成
`False` 之后存盘，文件里**根本没有** `0x2461 = 0`（`samples/ms/pageflow.doc` 里四条
`61 24 01` 全在样式区），再打开时那一段又回到「开」。也就是说 Word 不按段落保存这个
开关的「关」状态，写出去也是白写，所以 API 不提供它。

单测：`write::tests::the_page_flow_switches_round_trip`、
`lib::tests::reads_the_page_flow_switches_from_the_sample`。

### 14.30 目录（`TOC` 域）

目录不是独立记录，就是**一个域**，而且这个域必须**跨段落**：开关在第一个段落里，
收尾的 `0x15` 在最后一个段落里，中间每个条目各占一段。

```text
段 1: 0x13 ' TOC \o "1-3" \h ' 0x14 <第一个条目>
段 2: <第二个条目>
...
段 n: <最后一个条目> 0x15
```

`\o "1-3"` 让 Word 收集大纲级别 1–3 的段落，`\h` 把条目做成可点的超链接。所以
`table_of_contents()` 返回的是 `Vec<Paragraph>`，直接接在正文后面：

```rust
// 内建「标题 1」就是 istd 1，它的 grupe 里已经带 sprmPOutLvl = 0。
let heading = |text: &str| Paragraph {
    runs: vec![Run { text: text.into(), props: CharProps::default(), picture: None }],
    props: ParaProps { style_id: Some(1), ..ParaProps::default() },
    mark: '\r',
};
let mut body = table_of_contents(&[]);          // 只要域，条目交给 Word 填
body.push(heading("Chapter one"));
body.push(Paragraph::text("first chapter body"));
body.push(heading("Chapter two"));
body.push(Paragraph::text("second chapter body"));
let doc = write_document(&body);
```

两个坑：

1. **`\o` 看的是大纲级别，不是样式名。** 把段落套上名字叫 `Heading 1` 的自定义样式
   并不够 —— 那条样式的 `grupe` 里必须有 `sprmPOutLvl`（`0x2640`，0 基的级别）。
   写样式时顺手给九个内建标题槽各加一条 `sprmPOutLvl`，正是这个原因。
2. **缓存结果要么交给 Word，要么写对 `PlcffldMom`。** 给空条目
   （`table_of_contents(&[])`）时，Word 打开后 `doc.Fields.Update()`（或
   `TablesOfContents.Item(1).Update()`）会按大纲级别填好条目和页码。想一打开就有目录，
   用 `table_of_contents_with(&[TocEntry::new("Chapter one", 1), …])`：它把每条写成
   `{ HYPERLINK \l "bookmark" }文字<TAB>{ PAGEREF bookmark \h }页码`，右对齐点线制表位
   加每级 240 缇缩进（§14.14.2 的 `PlcffldMom` 是前提，否则 Word 会把结果并回代码）。

真 Word 2016 读回（`tools/check_pageflow.ps1 samples/written-toc.doc`）：

```text
tablesOfContents=1
  toc before update=[]
  toc after update=[Chapter one -> 1|Chapter two -> 1|]
  toc entries=3
```

（`->` 是把制表符换掉的结果：条目 + 制表位 + 页码。）

真 Word 2016 读回带缓存的版本（`tools/check_toc.ps1 samples/written-toc-pages.doc`）：

```text
fields=7 hyperlinks=3 paragraphs=9
field 1 type=13 code=[ TOC \o "1-3" \h ] result=[Chapter one\t1|A sub-section\t1|Chapter two\t2]
field 2 type=88 code=[ HYPERLINK \l "_Toc90000001" ] result=[Chapter one\t1]
field 3 type=37 code=[ PAGEREF _Toc90000001 \h ] result=[1]
```

更新之后 Word 会用自己的 `_Toc246921939` 一类书签替掉我们生成的名字，条目与页码
照旧（`TablesOfContents.Item(1).Update()`）：

```text
before: Chapter one\t1|A sub-section\t1|Chapter two\t2
after:  Chapter one\t1|A sub-section\t1|Chapter two\t1
link 1 sub=[_Toc246921939]
```

单测：`write::tests::a_table_of_contents_is_a_field_with_cached_entries`、
`write::tests::a_table_of_contents_keeps_its_cached_entries`。

### 14.31 字符底纹（`sprmCShd` / `sprmCShd80`）

```rust
use office_doc::fmt::{CharProps, ParaProps, Shading};
use office_doc::write::{write_document, Paragraph, Run};

let body = [Paragraph::styled(
    vec![
        Run::new("plain "),
        Run::styled(
            "yellow",
            CharProps {
                shading: Some(Shading::fill((255, 255, 0))),
                ..CharProps::default()
            },
        ),
    ],
    ParaProps::default(),
)];
let bytes = write_document(&body);
```

读回来是 `CharProps::shading`（`fmt::Shading`，和段落底纹同一个结构；字符底纹
的颜色落在 `background` 里，`foreground` 由 Word 写成「自动」，所以判色请用
`Shading::colour()`）。

#### 14.31.1 两条记录，顺序不能反

字符底纹和段落底纹一样写两份：旧式 `sprm 0x4866`（`Shd80`，2 字节）在前，
现代 `sprm 0xCA71`（`Shd`，10 字节，`spra` 6 所以操作数自带长度字节 `0x0A`）
在后 —— 这正是 Word 自己的顺序。

```text
sprm 0x4866 = [e0 00]                                  黄色
sprm 0xCA71 var[10] = [00 00 00 ff | ff ff 00 00 | 00 00]
                       cvFore=0xFF000000   cvBack      ipat
```

旧记录的调色板索引在 **bits 5..10**（黄 7 → `0x00E0`、红 6 → `0x00C0`、
绿 4 → `0x0080`、蓝 2 → `0x0040`、25% 灰 16 → `0x0200`）；注意这和段落
`Shd80`（`0x442D`）的 `icoFore<<6 | icoBack<<11` 不是同一套位序，两者都是
量出来的，别互相套用。

#### 14.31.2 Word 画字符底纹时看的是旧记录

这一条最容易翻车：把 `sprmCShd` 的 `cvBack` 写成任意 RGB，Word 的
`Range.Shading.BackgroundPatternColor` 仍然回「自动」；改成同时写旧记录
（调色板索引）才有颜色。最初调色板表只有 8 色，写 (192,192,192) 时索引算成
0（自动），Word 就当成没有底纹 —— 补到 16 色（9–16 是深蓝、深青、深绿、深紫、
深红、深黄、50% 灰、25% 灰）之后一切正常。

所以：**任何颜色都要能在 16 色调色板里找到位置**。现代记录的作用是保真
（我们自己读回拿到精确 RGB），不是给 Word 看的。

#### 14.31.3 读回来别读成段落底纹

```powershell
$p = $doc.Paragraphs.Item(2).Range
$p.Shading.BackgroundPatternColor              # 段落底纹：永远是 -16777216
$doc.Range($p.Start, $p.End - 1).Shading.BackgroundPatternColor   # 字符底纹：正确
```

`Paragraphs.Item(i).Range` 含段落标记，读到的就是**段落**底纹。要验证字符底纹
必须把段落标记排除在外（`End - 1`）。

`tools/check_shading.ps1 samples/written-shading.doc`（真 Word 2016）：

```text
app path: C:\Program Files\Microsoft Office\Root\Office16
1: text=[plain] shading=-16777216
2: text=[yellow] shading=65535
3: text=[red] shading=255
4: text=[gray25] shading=12632256
5: text=[auto] shading=-16777216
```

#### 14.31.4 字符边框：Word 不写在 CHPX 里

`Range.Borders.Enable = $true` 之后，那段文字的 CHPX 只多出
`sprm 0x6865 = [04 01 00 00]` 和 `sprm 0xCA72 var[8] = [00 00 00 ff 04 01 00 00]`
—— 后者的尾 4 字节与前者相同（是日期 `Dttm`，不是 `Brc`），按 `Brc` 解出来
四边 `dg` 全 0。也就是说 Word 把「给一段文字加框」当成了段落边框（§14.23），
字符级边框这个功能没有对应的 CHPX 记录可写，我们也不做。

单测：`write::tests::character_shading_round_trips`。

### 14.32 嵌套表格（读：有；写：Word 不认）

表格里放表格，Word 不用任何容器记录：它只是把内层表格的段落写成**同样的
单元格段落，只是 `sprmPItap`（`0x6649`）大一级**。外层是 1，里面那层是 2。

读侧按深度递归切（`Doc::tables` → `fn table_at`，`TableCell::tables` 存内层表），
两条 Word 自己也不写在文档里的规矩是实测出来的（`samples/ms/table-nested.doc`，
Word 2016 造：外层 2×2，单元格 (2,1) 里再放一个 2×2）：

| 现象 | 外层表格 | 嵌套表格 |
|---|---|---|
| 单元格怎么结尾 | 单元格标记 `U+0007` | **普通段落标记 `\r`** |
| 行尾段落带什么 | `sprmPFTtp`（`0x2417`）+ `TDefTable` | 只有 `TDefTable`，另加 `sprmPFInnerTtp`（`0x244C`） |
| 普通单元格段落带什么 | — | `sprmPFInnerTableCell`（`0x244B`） |

```text
samples/ms/table-nested.doc 的段落深度（`officedump paragraphs` 看不出，用 itap）：
  outer-11   itap=1
  outer-12   itap=1
  (行尾)     itap=1  ttp=true   widths=[0,4153,8306]
  in-11      itap=2  inner_cell=true
  in-12      itap=2  inner_cell=true
  (行尾)     itap=2  inner_ttp=true  widths=[0,1968,3937]
  in-21      itap=2  inner_cell=true
  in-22      itap=2  inner_cell=true
  (行尾)     itap=2  inner_ttp=true  widths=[0,1968,3937]
  (空)       itap=1   ← 外层单元格 (2,1) 自己的单元格标记
  outer-22   itap=1
  (行尾)     itap=1  ttp=true   widths=[0,4153,8306]
```

```rust
let tables = doc.tables();                 // 只有一张顶层表
let cell = &tables[0].rows[1].cells[0];    // 第 2 行第 1 格
assert_eq!(cell.text(), "");
assert_eq!(cell.tables[0].text_rows(), vec![
    vec!["in-11".to_string(), "in-12".to_string()],
    vec!["in-21".to_string(), "in-22".to_string()],
]);
```

`officedump tables samples/ms/table-nested.doc`：

```text
table 1: 2 columns, 2 rows, widths [4153, 4153] twips
  row 1: "outer-11" | "outer-12"
  row 2: "" | "outer-22"
    cell 2.1 inside: 2 columns, 2 rows
    row 1: "in-11" | "in-12"
    row 2: "in-21" | "in-22"
```

**写侧还不做**，但内层行的字节布局这次全部解开了（`crates/officedump/examples/docfkp.rs`
把两份文件的 PAPX FKP 逐条 dump 出来对拍；`samples/ms/table-nested.doc` 为 donor）：

内层**单元格**段落的 PAPX 是三条 sprm：`sprmPFInTable`（`0x2416`）= 1、
`sprmPItap`（`0x6649`）= 2、`sprmPFInnerTableCell`（`0x244B`）= 1——连对齐 sprm
（`0x2403`）都没有。内层**行尾**段落在 flags 之外还有一条紧凑的 `TDefTable`
（`itcMac` + 三个列边界，**不带** `TC80`，与扁平行那 48 字节的全量版不同）、
`sprmTDxaGapHalf`（`0x9602`）= 108、`sprmTWidthBefore`/`sprmTWidthIndent`
（各 3 字节零）与 `sprmTCellPaddingDefault`（`0xD634`），并且**没有** `sprmPFTtp`
（`0x2417`）——行尾标记换成了 `sprmPFInnerTtp`（`0x244C`）。

更大的发现在 `sprmPTableProps`（**`0x646B`**，MS-DOC §3.6 有专页）：Word 2016 在
**每一条**表格行尾（扁平的也一样）的 PAPX 里都写它，操作数是 `Data` 流里的一个
**`PrcData` 偏移**（`cbGrpprl` + grpprl）。规范明说：**能处理这个 sprm 的程序会
忽略该 PAPX 里其余的 Prl，改用 PrcData**——它是行属性的第二份表示。Word 自己的
这份「镜像」甚至可以是陈旧的：donor 的四条镜像全部写着 `TInsert(2, 360)` +
`TDxaCol(1968/1969)`，与 TDefTable 里的 4153/8306 对不上，Word 照样按 TDefTable
显示。把内层镜像改成**空** `PrcData`（cbGrpprl = 0），嵌套结构依然完好——所以
镜像内容并不参与 Word 的嵌套判定。

**仍然不通的地方**：把上面全部 sprm（含镜像）逐字节复刻进我们写的文件之后，
Word 2016 打开仍然只有一张表——重存验证显示内层段落的 `sprmPItap` 被读成 1、
两个 inner 标志被丢弃。donor 被 Word 重存后嵌套原样保留，而我们结构相同的文件
被拍平，说明判定条件在本轮没有覆盖到的地方：候选包括 FIB 的 `csw`（我们写的是
旧式 FIB 布局，`csw` = 0，Word 的是 14）、piece 的 `Prm`（donor 为 `0x280`）、
piece 的压缩方式（donor 压缩、我们 UTF-16）等。写侧依旧不提供 `Table::with_nested`。
单测：`lib::tests::reads_a_nested_table_from_the_sample`、
`crates/officedump/tests/formats.rs::doc_nested_tables_are_paragraphs_one_depth_deeper`。

后续实验记录（`examples/docpatch.rs`，逐项用真 Word 验证）：`fComplex` 清零、
FIB flags 照抄（`0x52F0`）、`FibRgW97` 魔数、始终写 `DOP`、行尾镜像（空/全量/
TInsert 式）——**全部无效**；把 donor 的镜像原样移植进我们的文件反而报
「文件损坏」（镜像里的 `sprmTIstd=11` 指向我们 STSH 中空缺的表格样式槽？）。
移植 donor 的 STSH 则因表内指针搬移不完整而损坏。
`examples/docpatch.rs` 的 `piece-compress` 模式把 piece 原地转成压缩式（文本
减半、`Pcd.fc` 置 bit 30、FKP 的 rgfc 减半），**同样拍平**——且 CHPX FKP 与
文本区交织，补丁式压缩无法保持一致，需要写入器原生支持。
下一轮的路线：给写入器补上压缩 piece 与完整 `FibRgLw97`/`DOP`（对齐 Word 的
输出），或者用 Word 重存一份「最小嵌套表」逐步删到拍平为止，从 surviving 的
部分反推必要条件。`docfkp`/`docpatch` 两个工具保留。
