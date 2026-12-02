# .xls：Excel 97-2003 二进制工作表（BIFF8）

`.xls` 在 CFB 里只有一个有用的流：`Workbook`（Excel 5/95 叫 `Book`）。流的内容是一条
**记录流**（BIFF8），没有索引，只能从头顺序扫。本仓库实现：`crates/office-xls/src/lib.rs`。

## 1. 记录格式

每条记录 4 字节头 + 负载：

```
u16  record id     （小端，如 0x0809 = BOF）
u16  payload len
u8[] payload
```

记录可以跨 CONTINUE（0x003C）续接——字符串超过 8224 字节时就会被切开，SST 尤其常见。

## 2. 两条子流：globals + sheets

```
Workbook 流
  [BOF dt=0x0005 globals]
      CODEPAGE / DATEMODE / FONT / XF / STYLE / BOUNDSHEET / SST / EOF
  [BOF dt=0x0010 worksheet]  <- 偏移由 BOUNDSHEET 给出
      ROW / LABELSST / RK / NUMBER / FORMULA / ... / EOF
  [BOF dt=0x0010 worksheet]
      ...
```

`samples/hello.xls` 的实测布局（`Workbook` 流共 16137 字节）：

| 偏移 | 记录 | 说明 |
|---|---|---|
| 0x0000 | BOF len=16 | version 0x0600 (BIFF8), dt=0x0005 globals |
| 0x0014 | INTERFACEHDR | |
| 0x0024 | WRITEACCESS len=112 | 用户名，定长 |
| 0x0098 | CODEPAGE = 0x04B0 | 1200 = UTF-16，Excel 97 中文版常见 |
| 0x00F0 | DATEMODE = 0 | 0 = 1900 日期系统，1 = 1904 |
| 0x0108 | FONT ×23 len=20 | |
| 0x06C0 | XF ×66 len=20 | 单元格格式索引表 |
| 0x1A7A | STYLE + ... | |
| 0x39F7 | BOUNDSHEET len=20 | "Sheet2" @ 0x3AB6 |
| 0x3A0F | BOUNDSHEET len=16 | "Data" @ 0x3C72 |
| 0x3A53 | SST len=77 | 3 个字符串 |
| 0x3AA4 | EXTSST | SST 加速表（可忽略） |
| 0x3AB2 | EOF | globals 结束 |
| 0x3AB6 | BOF dt=0x0010 | 工作表 "Sheet2" |
| 0x3C72 | BOF dt=0x0010 | 工作表 "Data" |
| 0x3F05 | EOF | 文件结束 |

**BOUNDSHEET 的顺序就是标签页顺序**，与工作表在流里的物理顺序无关（本例标签页
"Sheet2" 在前、"Data" 在后，物理顺序相同，但 SOLVSAMP.XLS 里就不一定了）。

## 3. BOF

```
00 06        version（0x0600 = BIFF8，0x0500 = BIFF5/7）
05 00        dt：0x0005 globals，0x0010 worksheet，0x0020 chart，0x0040 macro
...          其余字段可跳过
```

判断"这是不是 BIFF8"就看第一个 BOF 的 version。BIFF5 的字符串是 8-bit + 代码页，
没有 SST（用 LABEL 0x0204 直接内联），本仓库只完整支持 BIFF8。

## 4. BOUNDSHEET（0x0085）

```
u32  lbPlyPos     该工作表 BOF 在流中的绝对偏移
u8   grbit        低 2 位：0 可见 / 1 隐藏 / 2 很深隐藏
u8   dt           0 工作表 / 1 Excel4 宏表 / 2 图表 / 6 VBA 模块
u8   cch          名字字符数
u8   grbitName    bit0 = 1 → 名字是 UTF-16，否则 8-bit
u8[cch]          名字
```

`hello.xls` 的第一条：`b6 3a 00 00 | 00 | 00 | 06 | 01 | 53 00 68 00 65 00 65 00 74 00 32 00`
→ 偏移 0x3AB6、可见、worksheet、6 字符、UTF-16、"Sheet2"。

## 5. SST（0x00FC）+ CONTINUE

**这是全格式最容易写错的地方：两个计数器各占 4 字节，不是 2 字节。**

```
u32 cstTotal    字符串总数（含重复）
u32 cstUnique   唯一字符串数
然后 cstUnique 个 XLUnicodeRichExtendedString：
  u16 cch
  u8  grbit    bit0 fHighByte(1=UTF-16) / bit2 fExtSt / bit3 fRichSt
  [u16 cRun]   仅 fRichSt
  [u32 cbExtRst] 仅 fExtSt
  cch 个字符（UTF-16LE 或 8-bit）
  [4*cRun]     格式索引
  [cbExtRst]   扩展数据
```

`hello.xls` 的 SST（0x3A53，77 字节）：

```
03 00 00 00   cstTotal = 3
03 00 00 00   cstUnique = 3
0c 00 01      cch=12, grbit=1 (UTF-16)
73 00 65 00 63 00 6f 00 6e 00 64 00 2d 00 73 00 68 00 65 00 65 00 74 00   "second-sheet"
0d 00 01      cch=13  "HELLO-XLS-001"
05 00 01      cch=5   "中文单元格"
```

注意：WPS 把纯 ASCII 字符串也写成 UTF-16（grbit=1）；Microsoft Excel 通常对纯 ASCII
用 8-bit（grbit=0）以省空间。两种都要处理。

读成 `u16` 时 `cstUnique` 会变成 0，于是整个字符串池为空、所有文本单元格显示空白——
而且不报错。本仓库第一版就踩了这个坑。

**CONTINUE 的陷阱**：字符串被切开时，新段开头会**重复一个 grbit 字节**表示该段用
8-bit 还是 UTF-16。所以不能简单地把所有 CONTINUE 负载拼接起来再解析，必须按段读取、
每段独立处理字符宽度。

## 6. 单元格记录

| id | 名称 | 负载 |
|---|---|---|
| 0x00FD | LABELSST | row u16, col u16, xf u16, isst u32 |
| 0x0204 | LABEL | row, col, xf, 字符串（BIFF8 里 XLUnicodeString） |
| 0x027E | RK | row, col, xf, rk u32 |
| 0x0203 | NUMBER | row, col, xf, f64 |
| 0x0205 | BOOLERR | row, col, xf, value u8, isError u8 |
| 0x0201 | BLANK | row, col, xf |
| 0x00BD | MULRK | row, colFirst, (xf u16, rk u32)×n, colLast |
| 0x00BE | MULBLANK | row, colFirst, xf×n, colLast |
| 0x0006 | FORMULA | row, col, xf, result 8B, grbit u16, chn u32, cce u16, rgce |
| 0x0207 | STRING | 字符串结果（紧跟在文本类 FORMULA 之后） |
| 0x0208 | ROW | 行属性（高度、隐藏等） |

行号列号都从 0 开始。`hello.xls` 的 "Data" 表（0x3C72 起）：

```
0x3E04 LABELSST  A1  isst=1  -> "HELLO-XLS-001"
0x3E12 MULRK     B1..B2     -> 1, 2
0x3E28 LABELSST  A2  isst=2  -> "中文单元格"
0x3E36 RK        A3          -> 1234.5
0x3E44 RK        C1          -> 45356 (日期 2024-03-05)
0x3E52 FORMULA   B3          -> 缓存值 3.0, cce=13
0x3E79 RK        A4          -> 42
0x3E87 RK        A5          -> -7
```

## 7. RK 解码

RK 用 32 位塞一个 double 或一个小整数：

```rust
fn decode_rk(rk: u32) -> f64 {
    let mut v = if rk & 0x02 != 0 {
        // 整数：高 30 位是有符号整数
        ((rk as i32) >> 2) as f64
    } else {
        // 浮点：这 32 位是 double 的高 32 位，低 32 位为 0
        f64::from_bits((rk as u64 & 0xFFFF_FFFC) << 32)
    };
    if rk & 0x01 != 0 { v /= 100.0; }
    v
}
```

实测：`0x40000000` → 2.0；`0x40934A00` → 1234.5；`0xC01C0000` → -7.0；
整数形式 `(0x00000005 << 2) | 2 = 0x16` → 1。

## 8. FORMULA（0x0006）：缓存值 + RPN

Excel 不保存公式文本，只保存**上次计算结果**和 RPN token 流（`rgce`）。
记录载荷的偏移（注意 `cce` 在 20，`rgce` 在 22——我第一次按 18/20 读，结果每个公式
都是空的）：

```text
0  row      u16
2  col      u16
4  xf       u16
6  result   8 B    数字是 f64；字符串/布尔/错误是特殊标记
14 grbit    u16    bit0 fAlwaysCalc, bit1 fCalcOnLoad, bit2 fShrFmla
16 chn      u32
20 cce      u16    rgce 字节数
22 rgce     cce B
```

结果若是字符串，缓存区前两字节是 `0xFFFF`，真值在下一条 `STRING`（0x0207）里。

### 8.1 token 流怎么读

每个 token 首字节是「类 + 操作码」：**bit5-6 是类**，低 5 位才是操作码。

| 类 | 值 | 含义 |
|---|---|---|
| 0x00 | `0x01..0x1F` | 基础 token（Exp / Add / Str / Attr / Func …） |
| 0x20 | `0x21..0x3F` | 引用类（Ref / Area / NameX / Ref3d） |
| 0x40 | `0x41..0x5F` | 值类（Func / FuncVar / Number / Str） |
| 0x60 | `0x61..0x7F` | 数组类 |

所以同一个「函数调用」可能是 `0x21`、`0x41`、`0x61`，取决于上下文。实现里把
`id = 0x80 | (b & 0x1F)` 做归一化，`0x01`（ptgExp）和 `0x21`（ptgFunc）就不会在
同一个 `match` 里撞车——这是本仓库 `formula.rs` 的核心技巧。

实现过的 token：

| token | 名称 | 载荷 | 说明 |
|---|---|---|---|
| `0x01` | ptgExp | row u16, col u16 | 共享公式的「从属」格子 |
| `0x03..0x08` | Add/Sub/Mul/Div/Pow/Concat | — | 二元运算，需要优先级表 |
| `0x0D/0x0E/0x0F..0x12` | GT/NE/LE/GE/LT/EQ | — | 比较 |
| `0x13` | Uminus | — | 一元负号 |
| `0x17` | ptgStr | cch u8, grbit u8, chars | grbit bit0 = UTF-16 |
| `0x19` | ptgAttr | grbit u8, data u16 | **4 字节**（见坑 4） |
| `0x1C/0x1D` | ptgErr / ptgBool | u8 | |
| `0x1E` | ptgInt | u16 | |
| `0x1F` | ptgNum | f64 | |
| `0x24/0x44/0x64` | ptgRef | row u16, col u16(+flags) | **存绝对行列**，见下 |
| `0x25` | ptgArea | 2×4 B | 同上 |
| `0x39/0x59/0x79` | ptgNameX | ixti u16, nameidx u32 | 跨表名字 |
| `0x3A` | ptgRef3d | ixti u16, row, col | `Sheet!A1` |
| `0x3B` | ptgArea3d | ixti u16, 2×4 B | `Sheet!A1:B2` |
| `0x41` | ptgFunc | iftab u16 | 固定参数个数 |
| `0x42` | ptgFuncVar | cparams u8, iftab u16 | 变参（SUM/IF/…） |

**ptgRef 存的是绝对行列 + 相对标志，不是相对偏移。** `=A1+A2` 在 B1 里的 rgce 是：

```text
44 00 00 00 c0    ptgRef row=0 col=0 grbit=0xC000（行相对|列相对）
44 01 00 00 c0    ptgRef row=1 col=0
03                Add
```

grbit 高位：`0x8000` 行绝对、`0x4000` 列绝对（`$A$1` 两个都置位）。共享公式（从属格子
的 `ptgExp`）才需要 `shift_relative()` 按偏移量改写行列。

**ptgAttr 只有 4 字节。** 规范写 `grbit u16 + data u16`，但真实文件里
`IF(A1>5,"big","small")` 的 attr 是 `19 02 0d 00`——只有按 `grbit u8 = 0x02`
（tAttrIf）、`data u16 = 13`（跳转长度）读，两个分支才能对上；按 5 字节读会立刻跑飞。
`grbit` 的位：`0x01` volatile、`0x02` if、`0x04` choose、`0x08` goto、`0x10` sum、
`0x20` assign。`0x10`（tAttrSum）表示「把栈顶区域求和」，也就是 `SUM(D17:F17)`
被压缩成 `ptgArea + tAttrSum`。

实测（`samples/formulas.xls`，18 个公式全部对上 WPS 写入的原文）：

```text
=A1+A2              =IF(A1>5,"big","small")     =SUM(G!A1,3)
=SUM(A1:A2)         =ROUND(A3,1)                =A1&"x"
=SUM(A1:A2)*2       =ABS(A1-A2)                 =A1<>A2
```

优先级：`^` 7 > 一元负号 8 > `*` `/` 6 > `+` `-` 5 > `&` 4 > 比较 3。生成文本时按
优先级决定是否加括号，否则 `(A1+A2)*2` 会变成 `A1+A2*2`。

## 9. 数字格式与日期

`FORMAT`（0x041E）存自定义格式串，`XF`（0x00E0）把格式串挂到单元格上：

```text
XF 载荷: 0 font u16 | 2 ifmt u16 | 4 之后是 alignment/border/pattern…
```

`ifmt < 164` 是内置格式（`164` 起才是自定义），但**WPS 连标准编号都写 FORMAT 记录**，
所以查表顺序必须是「先自定义表，再内置表」。

内置表里值得记的几个：0 `General`、1 `0`、2 `0.00`、9 `0%`、10 `0.00%`、
14 `m/d/yyyy`（区域相关）、22 `m/d/yyyy h:mm`、49 `@`（文本）。

日期序列号换算（`hello.xls` C1 = 45356 → 2024-03-05）：

```text
1900 系统: serial 1 = 1900-01-01，serial 60 = 1900-02-29（Excel 的幽灵闰日）
           serial >= 61 时 天数 = serial - 25569（1970-01-01 基准）
           serial <  61 时 天数 = serial - 25568
1904 系统: 天数 = serial - 24107
```

`%` 会把数值 ×100，`,#` 是千分位，负号段带括号时输出 `(1,234.50)`。本仓库实现了
`y/yy/yyyy`、`d/dd/ddd/dddd`、`m/mm/mmm/mmmm`（分钟与月份的歧义靠「前面是 h 或
后面是 s」判定）、`h/hh`、`s/ss`、`AM/PM`、`[h]`（累计小时），以及 `_`/`*` 占位跳过。


## 10. Rust API

```rust
use office_xls::{parse, CellValue};

let wb = parse(&std::fs::read("samples/hello.xls")?)?;
println!("biff={:#06X} sheets={}", wb.biff_version, wb.sheets.len());
for sheet in &wb.sheets {
    for row in sheet.rows() {
        for cell in row {
            match &cell.value {
                CellValue::Text(t) => print!("{t}\t"),
                CellValue::Number(n) => print!("{n}\t"),
                other => print!("{other}\t"),
            }
        }
        println!();
    }
}
```

公式文本在 `CellValue::Formula { text }` 里；`wb.formula_text(cell)` 直接取：

```rust
if let Some(f) = wb.formula_text(cell) {
    println!("= {f}");       // 例: SUM(A1:A2)*2
}
```

CLI：

```console
$ cargo run -q -p officedump -- text samples/hello.xls
$ cargo run -q -p officedump -- text samples/formulas.xls
$ cargo run -q -p officedump -- html samples/formulas.xls > /tmp/x.html
```

## 11. 加密文档

`FILEPASS`（`0x002F`）出现即表示加密，负载是 `wEncryptionType u16` + 加密头，
所以旧式 RC4 的 `lcb = 54`。整个 `Workbook` 流按 **1024 字节块**加密，但
**每条记录的 4 字节头保持明文**，BOF/FilePass/UsrExcl/FileLock/InterfaceHdr/RRDInfo/RRDHead
的负载和 `BoundSheet8` 的前 4 字节（`lbPlyPos`）也保持明文 —— 否则记录流无法遍历。

```rust
let wb = office_xls::parse_with_password(&bytes, "secret123")?;
```

细节见 [`encryption.md`](encryption.md)。

## 12. BIFF5（Excel 5.0 / 95）

`BOF` 的 `vers` 是 `0x0500` 而不是 `0x0600`，读取器据此切到「无 SST」的分支：

| 差异 | BIFF8（`0x0600`） | BIFF5（`0x0500`） |
|---|---|---|
| 字符串表 | `SST`（0x00FC）+ `LABEL` 存索引 | 没有 SST |
| `LABEL` 载荷 | `row, col, xf, XLUnicodeString(grbit+cch+chars)` | `row, col, xf, cch u16, 代码页字节` |
| `BOUNDSHEET` 名字 | `cch u8, grbit u8, chars` | `cch u8, chars`（无 grbit） |
| 公式 token | 同左 | 少部分 token 宽度不同（本仓库只解析公共子集） |
| `ptgRef` / `ptgArea` 引用编码 | `row u16` + `col u16`（相对标志在 col 高两位） | `row u16`（相对标志在**行字**高两位）+ `col u8` |

`LABEL` 的字符串按 `CODEPAGE` 记录解码（1252 / 936 …），`café` 这种 8-bit 字节
在 CP1252 下就是 `café`。

### 12.1 引用编码：BIFF5 把列压缩成一个字节

这是唯一一处**必须按版本分叉**的 token 宽度，实测自微软自己写的 Excel 95 文件
（`samples/ms/excel95.xls`、`biff5mix.xls`，见 `tools/ms_samples.ps1`）：

| 公式 | BIFF8 编码 | BIFF5 编码 |
|---|---|---|
| `=A2` | `44 01 00 c0 00`（5 B） | `44 01 c0 00`（4 B） |
| `=B1+C1` | `44 00 00 c0 01 44 00 00 c0 02 03` | `44 00 c0 01 44 00 c0 02 03` |
| `=SUM(A1:A3)` | `25 00 00 02 00 00 00 00 19 10 00 00` | `25 00 c0 02 c0 00 00 19 10 00 00` |

BIFF5 的 `row` 字里 `0x4000 = fColRel`、`0x8000 = fRwRel`（与 BIFF8 `col` 字的高两位
含义相同），剩下 14 位是行号（正好 16384 行）；列号只占 1 字节（256 列，BIFF5 的上限）。
所以 `=A2` 的 `01 c0` 是「行 1 + 两个相对标志」，不是行 `0xC001`。

```rust
// crates/office-xls/src/formula.rs
fn read_ref(d: &[u8], i: usize, biff8: bool) -> Option<(u16, u16, u16, usize)> {
    if biff8 {
        let row = read_u16(d, i + 1)?;
        let col = read_u16(d, i + 3)?;
        Some((row, col & 0xFF, col & 0xC000, 5))
    } else {
        let word = read_u16(d, i + 1)?;      // 行 + 相对标志
        let col = *d.get(i + 3)? as u16;     // 列只有一个字节
        Some((word & 0x3FFF, col, word & 0xC000, 4))
    }
}
```

按 BIFF8 去读 BIFF5 的 `44 01 c0 00` 会得到 `$A$49154` —— 不报错，只是全错，
所以 `decompiles_real_biff5_token_arrays` 这个回归测试把两种编码的结果都钉死了。

```rust
// BIFF5 分支的回归测试不依赖任何外部文件：直接喂一条手工拼出来的记录流。
let wb = office_xls::parse_stream(&biff5_stream)?;
assert_eq!(wb.biff_version, 0x0500);
```

`crates/office-xls` 的 `biff5_tests` 模块用 `rec(kind, body)` / `bof(vers, dt)` 两个小助手
拼出 globals + 一张工作表的完整流（`BOUNDSHEET` 的偏移依赖自身长度，先留 0 再回填），
覆盖了「无 SST 的 8-bit 字符串 + NUMBER + 代码页解码」。

真正的 BIFF5 文件由微软 Excel 写出（`samples/ms/excel95.xls`，`SaveAs` 的第二参数 `39`
= `xlExcel9795`）——WPS 会忽略这个参数、照样写 BIFF8，所以只有微软的实现能给出
BIFF5 的真值。

## 13. 图表：Chart Sheet Substream

图表**没有「类型字段」**。MS-XLS 2.2.3.4（Chart Group）规定：类型由**出现了哪条记录**决定，
读取器要做的是「看记录」而不是「读枚举」——这和 `.doc`/`.ppt` 里到处是显式字段的习惯正好相反。

| 类型 | 判据（记录） | 说明 |
|---|---|---|
| 折线 `line` | `Line`（`0x1018`，2 字节） | 出现即折线 |
| 饼图 `pie` | `Pie`（`0x1019`） | 偏移 2 的 `pcDonut` = 0 |
| 圆环 `doughnut` | 同上 | `pcDonut` ≠ 0 |
| 条形 `bar` | `Bar`（`0x1017`） | 偏移 4 的 `fTranspose` = 1（水平） |
| 柱形 `column` | 同上 | `fTranspose` = 0（垂直） |
| 散点 `scatter` | `Scatter`（`0x103A`） | |
| 面积 `area` | `Area`（`0x101A`） | |

**实测证据**（`samples/ms/charts.xls`，用 COM 把 `ChartType` 分别设成
`4`/`51`/`5`/`57`/`-4100`）：

```text
C_Scatter 1017 len=6 00 00 96 00 00 00   + 103A len=14 …
C_Bar     1017 len=6 00 00 96 00 01 00        ← fTranspose = 1
C_Column  1017 len=6 00 00 96 00 00 00        ← fTranspose = 0
C_Pie     1019 len=6 00 00 00 00 00 00        ← pcDonut = 0
C_Line    1018 len=2 00 00
```

注意散点图**同时**带 `Bar` 记录，所以判定要有优先级：
`scatter > line > pie > area > bar/column`。按出现顺序「先到先得」会把散点图误判成柱形图。

### 13.1 文字：标题 / 轴标题 / 系列名

三者都是 `SeriesText`（`0x100D`），payload = `u16 link`、`cch u8`、`grbit u8`、字符
（`grbit` 的 bit0 = UTF-16）。区分靠两个**实测**出来的信号：

| 信号 | 含义 |
|---|---|
| `0x1051` 描述符长度 > 8 | 系列名（长的描述符带系列范围/类型） |
| 出现位置在 `Begin`/`End` 的深度 ≤ 2 | 图表标题 |
| 深度 ≥ 3 | 轴标题（在轴的子块里） |

`0x104F`（文本框：`u16`、`u16`、四个 `i32` 的矩形）在**每一个**文字对象前都会出现，
包括空文本的那些，所以「有 `0x104F` 就是标题」是错的——第一版就是这么把轴标题「月份」
当成图表标题的。深度才是可靠信号：

```text
104F @00454C depth=2 rect=(317, 520, 3574, 3042)   ← 空标题框
104F @004FF8 depth=3 rect=(-16, 0, 52, 39)  → 100D '月份'    ← 轴标题
104F @0054AD depth=3 rect=(-16, -4, 42, 56) → 100D 'Sales'   ← 轴标题
104F @005A02 depth=2 rect=(-6, -36, 239, 61) → 100D 'CHART-TITLE-XLS'
```

### 13.2 图表放在哪里

图表子流是 `BOF` 且 `dt = 0x0020`。两种存在方式：

* **图表工作表**：`BOUNDSHEET` 的 `dt = 2`，偏移直接指向该子流（`sheets` 里会出现
  `kind == Chart`、`cells` 为空的条目）。
* **嵌入图表**：`BOUNDSHEET` 里没有它，子流挂在所属工作表记录流的末尾，
  只能扫描全部记录找 `BOF dt = 0x0020`。`samples/ms/chart.xls` 就是这种。

```rust
for chart in &wb.charts {
    println!("{} {}", chart.kind_name(), chart.summary());
    // line "CHART-TITLE-XLS" series=["Sales"] data=B2:B4 cats=A2:A4 axes=["月份", "Sales"]
}
```

```console
$ officedump info samples/ms/chart.xls | tail -2
charts      1
chart       @15792    line "CHART-TITLE-XLS" series=["Sales"] data=B2:B4 cats=A2:A4 axes=["月份", "Sales"]
```

## 14. 已知坑

1. **SST 计数器 4 字节**（§5），写错不报错，只是全空。
2. CONTINUE 分段时每段开头有 grbit 字节，不能盲目拼接。
3. 工作表在流里的物理顺序 ≠ 标签页顺序，以 BOUNDSHEET 为准。
4. `MULRK` 的 n 不是显式字段，靠 `len` 反推：`n = (len - 6) / 6`（行 2 + 列首 2 + 列尾 2）。
5. BIFF5 的 `LABEL` 用代码页解码，没有 SST；判断 version 后再走不同分支。
6. 加密工作簿（FILEPASS 0x002F）之后的记录全被 XOR/RC4 加密，遇到就直接放弃。
7. 图表/宏表也是 BOUNDSHEET 指向的 BOF，但记录集完全不同（`dt=0x0020` 图表、
   `dt=0x0040` 宏表）。本仓库**照样枚举**它们（`SheetKind::Chart` / `MacroSheet`），
   只是不解单元格：图表子流里没有 `LABELSST`/`RK`，`cells` 为空。
8. `FORMULA` 的 `cce` 在载荷偏移 20、`rgce` 在 22（§8），按 18/20 读会让每个公式变空。
9. `ptgRef` 存绝对行列（§8.1），当相对偏移读会得到整表错位的引用。
10. `ptgAttr` 是 4 字节（§8.1 坑 4），按规范 5 字节读会立刻跑飞。
11. 共享公式（`grbit` bit2）的从属格子只有 `ptgExp`，得先找主格子的 `rgce` 再按偏移改写。
12. 内置格式编号也可能被 `FORMAT` 记录覆盖（WPS 就写了 ifmt 5/6/7/8），先查自定义表。
12. 图表的「类型」不是字段：由**出现了哪条记录**决定，且散点图同时带 `Bar` 记录，
    判定必须按 `scatter > line > pie > area > bar/column` 的优先级，否则散点图会变成柱形图（§13）。
13. 图表标题不能用「前面有没有 `0x104F` 文本框」判定——每个文字对象（含空文本）都有它；
    要用 `Begin`/`End` 的嵌套深度（≤2 是图表标题，≥3 是轴标题），系列名则用 `0x1051` 的长度区分（§13.1）。

## 15. 写：最小 .xls

`office_xls::write_minimal(sheet_name, &[Cell]) -> Vec<u8>` 直接复用 crate 自己的
`Cell`/`CellValue` 类型，因此写出来的文件必须能被自己的读取器原样读回 —— 这是
对 BIFF8 记录布局最直接的一次交叉验证。

### 15.0 公式：把文本编回 `rgce`

`CellValue::Formula { cached, rgce, text }` 里 `text` 非空时，写入器调用
`office_xls::compile::compile(text)` 把它编译成 token 数组；`text` 为空则直接沿用
`rgce`（例如从另一个文件读出来的公式）。编译不出 token 时退化成「只写缓存值」。

```rust
let cells = vec![
    Cell { row: 0, col: 0, xf: 15, value: CellValue::Number(10.0) },
    Cell { row: 0, col: 1, xf: 15, value: CellValue::Formula {
        cached: CachedValue::Number(30.0), rgce: Vec::new(), text: "A1+A2".into(),
    }},
];
let bytes = office_xls::write_minimal("Formulas", &cells);
```

`FORMULA`(0x0006) 的载荷：`row, col, xf, result(f64), grbit u16, chn u32, cce u16, rgce`。
写入器把 `grbit` 置成 `0x0001`（`fAlwaysCalc`），因此 Excel 打开时会重算，
非数值的缓存值（布尔/文本/错误）也就不会被当成结果。

编码表（与读取器共用 `formula.rs` 的约定）：

| 语法 | token | 字节 |
|---|---|---|
| `A1` | `ptgRef` 0x44 | `row u16` + `(col\|flags) u16`，flags：bit14 列相对、bit15 行相对 |
| `A1:B2` | `ptgArea` 0x25 | `r1 r2 (c1\|f1) (c2\|f2)` |
| `1` / `1.5` | `ptgInt` 0x1E / `ptgNum` 0x1F | u16 / f64 |
| `"x"` | `ptgStr` 0x17 | `cch u8, grbit u8, chars` |
| `SUM(..)` | `ptgFuncVar` 0x42 | `cparams u8, iftab u16` |
| `ROUND(..)` | `ptgFunc` 0x41 | `iftab u16` |
| `+ - * / ^ &` | 0x03..0x08 | — |
| `-x` | `ptgUminus` 0x13 | — |

验证：`samples/written-formulas.xls` 被 Excel 打开后 `A1+A2` 显示为公式、算出 30，
`IF(A1>5,"big","small")` 算出 `big`，`ROUND(A3,1)` 算出 1234.6 —— 说明 token 数组
本身是合法的，而不只是缓存值对。

### 15.1 记录清单（少一条 Excel 就报"文件格式无效"）

| 子流 | 记录（按顺序） |
|---|---|
| globals | `BOF`(dt 0x0005) → `CODEPAGE` → `DATEMODE` → `FONT` → `XF`×16 → `STYLE` → `WINDOW1` → `SST` → `BOUNDSHEET` → `EOF` |
| sheet | `BOF`(dt 0x0010) → `DIMENSIONS` → 单元格 → `WINDOW2` → `EOF` |

- **`BOF` 载荷是 16 字节**：`vers, dt, rupBuild, rupYear, bfh u32, verLowestBiff u32`。
  我一开始只写了 14 字节，Excel 直接拒绝。真实值（`hello.xls`）：
  `00 06 05 00 bb 0d cd 07 c1 80 01 00 06 06 00 00`，即 build 0x0DBB、year 0x07CD、
  bfh 0x000180C1、lowest 0x00000606。
- `FONT` 不能省：`XF` 的 `ifnt` 必须指向一条存在的字体记录（Arial 10pt：
  `dyHeight 200`、`icv 0x7FFF`、`bls 400`）。
- `XF` 至少 16 条，且第 0 条的 `flags` 要带 `fStyle`（0x0004）；单元格统一用 `xf = 15`。
- `WINDOW2` 的 `flags` 用 `0x06B6`（显示网格线、显示行列表头等），后面补 16 字节 0。

### 15.2 一个字节序的坑

`BOOLERR` 的载荷是 `row, col, xf, bBoolErr, fError` —— **先值后标志**。我按
"先 fError" 写，读侧（`crates/office-xls/src/lib.rs` 里 `data[6]` 是值、`data[7]` 是
错误标志）读出来就是 `Bool(false)`，测试 `matches!(cells[2].value, CellValue::Bool(true))`
当场失败。这类"两侧约定必须一致"的地方，正是自写自读测试的价值。

### 15.3 验证

```
$ pwsh tools/roundtrip.ps1
excel  sheet=Writer used=A1:A4
  [1] WRITER-XLS-001
  [2] 1234.5
  [3] 42
  [4] TRUE
```

`SST` 里字符串按出现顺序去重（`isst` 索引），`RK` 对整数值用
`((n as i32) << 2) | 0x2` 的紧凑形式，其余用 f64 高 32 位。

## 15.1 逐格数字格式（`FORMAT` + 每个格式一条 `XF`）

`write_with_formats(sheet_name, cells, formats)` 让每个单元格用 `xf` 选一个格式槽：

```rust
let cells = [
    Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(45356.0) },
    Cell { row: 1, col: 0, xf: 1, value: CellValue::Number(0.25) },
];
let bytes = office_xls::write_with_formats("Fmt", &cells, &["yyyy-mm-dd", "0.00%"]);
```

写入器做的事：

1. 每个格式串写一条 `FORMAT`(0x041E)：`ifmt u16`（从 **164** 起，0..=163 留给内置格式）
   + `XLUnicodeString`（`cch u16`、`grbit u8`（bit0 = UTF-16）、字符）。
2. 每个格式再写一条 `XF`，`ifmt` 指向上面那条。
3. 单元格的 XF 索引 = `CELL_XF + 1 + xf`；`xf` 超出 `formats` 长度时退回默认 XF 15（General）。

顺序与标志位是硬要求（详见 §15.2）：**`FORMAT` 必须在 `XF` 之前**，
**单元格 XF 的 `flags` 必须是 `0xFFF1`（fStyle 清掉）**。

真 Excel 读回（`tools/check_xls.ps1`）：`45356` → `2024-03-05`、`0.25` → `25.00%`、
`1234.5` → `1,234.50`、`-42` → `-42.00`。

## 15.2 真实 Excel 曾经打不开：两个真 bug + 一份模板

第一版的最小 `.xls` 被真实 Excel 拒绝（「Office 检测到文件数据有一个问题」），而
**WPS 能打开** —— WPS 的 `Application.Name`/`Version` 会把自己报成
`Microsoft Excel` / `16.0`，只看名字会把 WPS 当成 Excel。判断办法是打印
`$app.Path`：真 Excel 是 `C:\Program Files\Microsoft Office\Root\Office16`，
WPS 是 `...\Kingsoft\WPS Office\...`。`tools/check_xls.ps1` 现在一上来就打印它。

二分办法：把「真 Excel 写的 globals」与「我们写的 sheet 子流」拼起来，重新打包成
CFB 再交给 Excel。

| 组合 | 结果 |
|---|---|
| 真 Excel 的 globals + **我们的 sheet 子流** | ✅ 打开，值正确 |
| **我们的 globals** + 真 Excel 的 sheet 子流 | ❌ 拒绝 |

→ **sheet 子流（`BOF`/`DIMENSIONS`/`LABELSST`/`NUMBER`/`BOOLERR`/`WINDOW2`/`EOF`）完全正确，问题在 globals。**

逐个把我们的记录替换进 Excel 的 globals（每次只换一种），得到三条确定的结论：

1. **单元格 `XF` 的 `flags` 不能置 `fStyle`（bit 2）**。单元格 XF 若声称自己是「样式 XF」，
   Excel 就当它是样式定义、**忽略它的 `ifmt`**，所有数字都显示成「常规」。
   单元格 XF 用 `0xFFF1`（各属性组都适用、只清 fStyle），样式 XF 用 `0xFFF5`。
2. **`FORMAT` 必须排在引用它的 `XF` 之前**。Excel 边读边解析 `ifmt`，XF 指到后面才出现的
   `FORMAT` 时退回「常规」。
3. `STYLE` 的 `flags` 里 `fBuiltin` 是 **bit 0**（写 `0x01`），不是 `0x80`。

即使三处都改对，**手写的 globals 仍被 Excel 拒绝**；而把我们的记录逐条换进 Excel 的
globals 时每一条单独都可接受 —— 说明缺的是**某个我们完全没写的记录**，而
`INTERFACEHDR`/`MMS`/`INTERFACEEND`、`DSF`、`TABID`、`PRECISION`、`BOOKBOOL`、
`USESELFS`、`BUILTINFMTCNT`、`HIDEOBJ` 逐个补进去都没解决。

于是采用与 `.ppt` 相同的办法：**内嵌一份真 Excel 写出的 globals**
（`crates/office-xls/templates/globals.bin`，14698 字节，由
`tools/extract_xls_globals.py` 从 `samples/ms/one.xls` 提取；去掉了 `SST`/`EXTSST`/
`BOUNDSHEET`，因为这三样依赖具体内容，由写入器自己发）。写入器读模板、丢掉模板里的
`FONT`/`FORMAT`/`XF`/`STYLE`/`SST`/`EXTSST`/`BOUNDSHEET`，再写自己的那几样。

验证（`tools/check_xls.ps1`，真 Excel）：

```
written.xls          sheet: Writer    A1 WRITER-XLS-001   A2 1234.5   A3 42
written-formats.xls  sheet: Formats   A1 yyyy-mm-dd  A2 25.00%  A3 1,234.50  A4 -42.00
written-formulas.xls sheet: Formulas  B1 =A1+A2 → 30   B3 =ROUND(A3,1) → 1234.6
                                     B4 =IF(A1>5,"big","small") → big   B5 =SUM(A1:A2)/2 → 15
```

（`written-formats.xls` 的 A1 显示 `########` 只是列宽不够显示日期，格式本身是对的。）

**教训**：把「读得对」当成「写得对」是最容易犯的错；验证写入器必须用真实程序，
而且先确认 COM 连到的到底是哪个程序。


### 15.3 globals 不再是内嵌二进制

`templates/globals.bin` 已经**不再被写入器读取**。`crates/office-xls/src/globals.rs` 里
286 条记录以 Rust 源码形式列出（`const RECORDS: &[(u16, &[u8])]`），`write_globals()`
逐条发出；`.bin` 只留作**测试夹具**，`globals_reproduce_that_workbook_byte_for_byte`
拿它做逐字节比对，防止这份源码悄悄漂移。

删除内嵌模板的过程记录（也是这次踩的三次坑）：

1. 先按记录类型逐组删除、让真 Excel 裁决 —— **一条都删不掉**（见 §15.2 的二分表）。
2. 于是改成「生成」而不是「裁剪」：`tools/gen_globals_rs.py` 从参照文件生成源码。
3. 期间连续三次字段切分失败，根因是**用了一个没验证同步性的遍历器当标尺**：
   简易遍历器在 `globals` 里失步，于是我拿错位的字节去对齐 `STYLE`/`StyleExt` 的字段。
   验证同步只需一行：从 `BOF` 走到 `EOF` 时 `at == 文件长度`（实测 286 条 / 14698 B / 同步）。
   教训与 §14 第 1 条同一个：**先验标尺，再量东西**。

### 15.4 `XF` 载荷的字段解码（把「28 种尾巴」变成 6 个字段）

`XF` 的 20 字节载荷逐字节解码（62 条实测统计）：

| 偏移 | 字段 | 实测取值 |
|---|---|---|
| 0..2 | `ifnt` 字体 | 0/1/2/5/7/8/9/12..14/15..17/20/21 |
| 2..4 | `ifmt` 数字格式 | 0（少数 9） |
| 4..6 | `flags` | `0xFFF5`（样式 XF，`fStyle` 置位）/ `0x0001`（单元格 XF） |
| 6 | `alc` 对齐 | 恒为 `0x10` |
| 7 | `irot`+`indent` | 恒为 `0` |
| 8..12 | `brd` 边框 | 11 种：`00000000` `00f40000` `00b40000` `00d40020/50/60/61` `00f80000` `00941111` `00946666` `009c1111` |
| 12..14 | `fill` 填充 | `0000`，两条例外（`970b`、`bf1f` 主题填充色） |
| 14..18 | 保留 | 恒为 0 |
| 18..20 | 主题/扩展索引 | 18 种（`c020` `9b20` `b720` …），与 `XFEXT` 一一对应 |

即：**62 条 XF 只由 `(ifnt, ifmt, flags, brd, fill, tail)` 六个字段决定**，不需要"抄 28 份尾巴"——
生成器按字段拼即可，`brd`/`fill` 的语义按 MS-XLS 2.4.353 是
`{left:{style,color}, right, top, bottom}` 与 `{icvFore, icvBack}`。

## 16. 表格外观：合并单元格、列宽、行高、冻结窗格

`office_xls::write::write_with_layout(sheet_name, cells, formats, &Layout)` 在写单元格之外
再写四条记录，`Layout` 用链式构造：

```rust
let layout = Layout::default()
    .merge(0, 0, 0, 2)      // A1:C1
    .column(0, 20.0)        // A 列 20 个字符宽
    .row(0, 40.0)           // 第 1 行 40 磅高
    .freeze(1, 1);          // 冻结首行 + 首列
```

记录顺序与 Excel 一致：`BOF`、`DEFCOLWIDTH`、`COLINFO`*、`DIMENSIONS`、`ROW`*、单元格、
`WINDOW2`、`PANE`、`MERGEDCELLS`、`EOF`。逐条实测（`samples/ms/layout.xls`，Excel 2016
用 COM 写：合并 `A1:C1`、列宽 20/5/30、行高 40/22.5、在 `B2` 冻结窗格）：

| 记录 | 载荷 | 实测 |
|---|---|---|
| `DEFCOLWIDTH` 0x0055 | `8` | 默认列宽 8 个字符 |
| `COLINFO` 0x007D | `colFirst, colLast, coldx, ixfe, grbit, reserved` | `00 00 00 00 a4 14 0f 00 02 00 00 00` = A 列、`coldx` 5284、`ixfe` 15、`grbit` 0x0002（用户设定） |
| `ROW` 0x0208 | `rw, colMic, colMac, miyRw, irwMac, reserved, grbit, ixfe` | `00 00 00 00 03 00 20 03 …40 01 0f 00` = 第 1 行、`miyRw` 800 twips（40 磅）、`grbit` 0x0140 |
| `WINDOW2` 0x023E | `grbit, rwTop, colLeft, icvHdr, wScaleSLV, wScaleNormal, reserved` | 不冻结 `b6 06`；冻结 `be 07`（多 `0x0108` = `fFrozen`+`fFrozenNoSplit`），尾部 `reserved` 也从 0 变 2 |
| `PANE` 0x0041 | `xSplit, ySplit, rwTop, colLeft, pnnAct` | `01 00 01 00 01 00 01 00 00 00` = 冻 1 列、1 行 |
| `MERGEDCELLS` 0x00E5 | `cref` + 每段 8 字节 | `01 00 | 00 00 00 00 00 00 02 00` = `A1:C1` |

**列宽的单位是坑**：`coldx` 是 1/256 个字符。Excel 自己写的是 `width * 256 + 164`，但那个 164
是「5 像素」按**工作簿默认字体**的最大数字宽度折算出来的：我们的 `FONT` 记录固定是 Arial 10，
Excel 读回来按 `coldx / 256 - 0.71875` 算，所以生成器用 **184**。实测（`examples/xlslayout.rs`
写、`tools/check_layout.ps1` 用真 Excel 读回）：请求 10/20/50 读回 10.00/20.00/50.00；请求 12.5
读回 12.54（Excel 把宽度量化到整像素，奇数宽度会有几百分之一的偏差）。

行高没这个问题：`miyRw = 磅 * 20`，40 和 22.5 都精确读回。

冻结窗格要两件事：`WINDOW2.grbit` 的 `0x0008`（`fFrozen`）与 `0x0100`（`fFrozenNoSplit`），
加一条 `PANE`（`xSplit` = 冻结列数、`ySplit` = 冻结行数，冻结时这两个字段是**个数**而不是
1/20 磅）。只写 `PANE` 不置位 `WINDOW2` 时 Excel 会当成「拆分窗口」而不是冻结。

读侧同步支持（`Sheet::furniture`，`Furniture { merged, columns, rows, frozen }`），所以往返测试
不需要真 Excel：`write::layout_tests::layout_round_trips_through_the_reader` 与
`lib::tests::reads_sheet_furniture_from_the_sample`（后者读的就是 `samples/ms/layout.xls`，
断言 `coldx` 5284/1444/7844、`miyRw` 800/450、`frozen = Some((1, 1))`）。

真 Excel 复核：`tools/check_layout.ps1 samples/written-layout.xls` 输出
`A1 merge: A1:C1`、`width A/B/C: 20/5/30`、`height 1/3: 40/22.5`、
`freeze panes: True splitRow=1 splitCol=1`。

## 17. 多工作表

`write::write_workbook(&[SheetData])` 把几张表写进同一个 `Workbook` 流：

```rust
use office_xls::write::{Layout, SheetData, write_workbook};

let a = [Cell { row: 0, col: 0, xf: 15, value: CellValue::Text("first".into()) }];
let b = [Cell { row: 0, col: 0, xf: 0, value: CellValue::Number(42.0) }];
let bytes = write_workbook(&[
    SheetData::new("One", &a).with_formats(&["yyyy-mm-dd"]),
    SheetData::new("Two", &b).with_layout(Layout::default().column(0, 20.0)),
]);
```

`write_minimal` / `write_with_formats` / `write_with_layout` 都是它的单表包装，产物逐字节不变
（`sheets_tests::a_single_sheet_workbook_matches_write_minimal` 守着这一点）。

三张表共享、但各自独立的四样东西：

| 东西 | 作用域 | 说明 |
|---|---|---|
| `BOUNDSHEET` | globals 里一条 | `lbPlyPos` 指向该表的子流起点，要等子流拼完才回填 |
| 子流 | 每表一份 | `BOF … EOF`，列宽/行高/合并/冻结都在自己那份里 |
| `SST` | 全工作簿 | 字符串索引是全局的，重复文字只存一次 |
| `XF` / `FORMAT` | 全工作簿 | 格式表全局，但每格用**本表** `formats` 的下标，见下 |

**`xf` 的语义**：`Cell::xf` 是**本表 `formats` 的下标**，不是全局下标 —— `write_workbook` 先把
各表的格式串去重成全局表，再为每张表建一张 `xf → 全局下标` 的映射（`xf_for`）。所以两张表
各自写 `with_formats(&["0.00%"])` 时，它们的 `xf = 0` 都指向自己那条格式；`xf` 超出本表
`formats` 长度时落到默认 `XF`（General）。

真 Excel 复核：`tools/check_sheets.ps1 samples/written-sheets.xls` 输出

```
sheets: 3
  First: A1=WRITER-XLS-SHEETS text=WRITER-XLS-SHEETS fmt=General width=8.54
  Second: A1=second sheet text=second sheet fmt=General width=8.54
  Third: A1=3 text=3 fmt=General width=24
```

（`samples/written-sheets.xls` 的第一张表还带 `yyyy-mm-dd` 与 `0.00%` 两格，
`tools/check_xls.ps1` 读回 `A2 = 2024-03-05`、`A3 = 25.00%`。）

`tools/check_sheets.ps1` 与 `check_xls.ps1` 一样，先确认 `$app.Path` 是
`C:\Program Files\Microsoft Office\Root\Office16`（WPS 会自称 Microsoft Excel），
并且要把路径转成绝对路径再 `Workbooks.Open`（相对路径会报「找不到文件」）。

### 17.1 隐藏工作表

`BOUNDSHEET` 的第 5 个字节是 `hsState`：`0` 可见、`1` 隐藏、`2` 深隐藏（`xlSheetVeryHidden`，
只能在 VBA 里改回来）。写侧 `SheetData::hidden()`，读侧 `Sheet::hidden`：

```rust
let sheets = [
    SheetData::new("Visible", &cells),
    SheetData::new("Hidden", &cells).hidden(),
];
```

`write_workbook` 把 `hidden` 写进 `BOUNDSHEET` 的 `hsState` 字节（`0`/`1`），
其余记录（`SST`、`XF`、子流偏移）都不变 —— 隐藏不影响 `lbPlyPos` 与 `ixti`。

真 Excel 2016 读回 `samples/written-hidden-sheets.xls`（`tools/check_hidden_sheets.ps1`；
`written-hidden.xls` 与 `check_hidden.ps1` 是「隐藏行/列」那个样本，别混）：

```
sheets: 2
  Visible: visible=-1 a1=on the visible sheet
  Hidden: visible=0 a1=on the hidden sheet
```

`Visible` 是 `XlSheetVisibility`：`-1` = `xlSheetVisible`、`0` = `xlSheetHidden`、
`2` = `xlSheetVeryHidden`。隐藏的表照样能读格子（上面 `a1=` 两行都有内容），
只是标签页不显示。

单测：`write::style_tests::a_hidden_sheet_says_so_in_its_boundsheet`（顺带断言
`BOUNDSHEET` 第 5 字节是 `[0, 1]`）、`tests::reads_a_hidden_sheet_from_the_written_sample`。

## 18. 单元格字体（`FONT` / `XF.ifnt` / `PALETTE`）

### 18.1 记录

`FONT`（`0x0031`，18 字节固定头 + 名字）：

| 偏移 | 字段 | 说明 |
|---|---|---|
| 0 | `dyHeight` | 字号 × 20（14 磅 = 280） |
| 2 | `grbit` | bit0 粗体、bit1 斜体、bit2 下划线、bit3 删除线 |
| 4 | `icv` | 颜色索引，`0x7FFF` = 自动（跟随系统文字色） |
| 6 | `bls` | 字重，粗体写 700、常规写 400 |
| 8 | `sss` | 上/下标，我们写 0 |
| 10 | `uls` | 下划线样式，我们写 0 |
| 12 | `bFamily` / `bCharSet` | 2 / 0 |
| 14 | `cch` | 名字长度（字符数） |
| 15 | `fHighByte` | 1 = UTF-16LE 名字 |
| 16 | `rgch` | 名字 |

`XF` 的 `ifnt`（偏移 0）指向这张表。`icv` 小于 8 是内建色，8 起是 `PALETTE`
（`0x0092`，`ccv` + 每项 4 字节）里的下标 —— 写侧把用到的颜色按首次出现顺序排进去，
`icv = 8 + 序号`。

**每项 4 字节的次序是 `R, G, B, 0x00`**，也就是规范里那个小端 u32 `0x00BBGGRR`
展开后的字节顺序。这一条曾被写反（两侧都按 `B, G, R` 写/读，自写自读测试全绿），
结果 `#C00000` 在 Excel 里显示成蓝色 —— 见 §24.1。读侧的其它颜色字段
（`FONT.icv`、`XF` 的 `icv*`、`WINDOW1` 之类）都只是这个表的**下标**，字节序问题只出现在
`PALETTE` 的条目本身。

### 18.2 Excel 会从索引 4 起重排字体表（这是本节的全部难点）

写侧最早按规范把自定义字体接在 5 张基础字体之后，`ifnt` 直接写表内下标。真
Excel 打开后**索引 ≥ 4 的字体全部错位一位**：14 磅的标题显示成 10 磅、斜体显示成
粗体，只有前四个字体是对的。

二分（每份文件只改一个变量，都用 `tools/check_styles.ps1` 读回）：

| 字体表 | `ifnt` | Excel 实际显示 |
|---|---|---|
| 4 个（10/11/12/13 磅） | 0..3 | 10 / 11 / 12 / 13 ✓ |
| 5 个（10..14 磅） | 0..4 | 10 / 11 / 12 / 13 / **10** |
| 7 个（10..16 磅） | 0..6 | 10 / 11 / 12 / 13 / **10** / 14 / 15 |
| 5 个，第 5 个是「斜体 10 磅」 | 0..4 | 索引 4 仍是**正体 10 磅**，索引 5 才是斜体 |

最后一行说明 Excel 不是「替换」第 5 个字体，而是**在索引 4 插进一个默认字体**，
把后面的整体挤后一位。用 Excel 自己另存这份文件，读回来有 26 个字体：我们的
0..3、**插入的 Arial 10（第 5 个）**、我们原来的 4..5，然后是 13 个内建样式字体
（等线 11）—— 也就是说 Excel 打开时就是这么理解的，不是显示层的问题。

排掉的原因（都不影响错位）：5 张基础字体写成 5 个完全相同的副本；删掉 globals 里
的 `0x0892`（StyleExt ×16）与 `0x087C`；把 `0x0892` 引用的 XF 号改成存在的；
把 16 个基础 `XF` 全写成 `fStyle = 1`；写 64 个基础 `XF` 让 `0x0892` 引用的
30/34/38 真的存在。Excel 自己写的 `samples/ms/layout.xls` 里前 5 个字体是 5 个
**完全相同**的「等线 11」，且没有 `0x0293`（`STYLE`）记录 —— 所以「前 5 个必须是
内建样式字体」这条也不成立。

### 18.3 对策：每张自定义字体写两遍

规范读者按 `ifnt` 直取第 `ifnt` 个 `FONT`；Excel 把 ≥ 4 的下标减一。让同一个脸
占**两条相邻记录** `p`、`p+1`，`ifnt` 写 `p + 1`，两种解释就都落在同一张脸上：

```
FONT 0..3   基础脸（默认、粗体、斜体、粗斜体）      ifnt = 0..3
FONT 4, 5   自定义脸 A（同一张脸写两遍）            ifnt = 5
FONT 6, 7   自定义脸 B                              ifnt = 7
```

代价是字体表里有重复记录（Excel 的字体下拉框会多出几条同名项），换来的是「无论
对端是否重排都对」。基础脸因此只剩 4 张（原来的下划线脸改成普通自定义脸）。

### 18.4 API

```rust
use office_xls::{Font, SheetData, XfSpec, write::write_workbook};

let bold = XfSpec::plain().font(Font { bold: true, ..Font::default_face() });
let red  = XfSpec::plain().font(Font { colour: Some((0xC0, 0x00, 0x00)), ..Font::default_face() });
let pct  = XfSpec::format("0.00%").font(Font { bold: true, ..Font::default_face() });
let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&[bold, red, pct])]);
```

`XfSpec` 把「数字格式 + 字体」绑成一条 `XF`，`Cell::xf` 是 `xfs` 的下标（`with_formats`
的老路径仍然可用）。读侧：`Workbook::fonts`、`Workbook::palette`、
`Workbook::font(cell.xf) -> Option<&Font>`。

真 Excel 复核 `tools/check_styles.ps1 samples/written-styles.xls`：

```
app path: C:\Program Files\Microsoft Office\Root\Office16
  A1 text=WRITER-XLS-STYLES bold=True italic=False size=14 colour=#000000 name=Arial
  A2 text=italic 14pt       bold=False italic=True  size=14 colour=#000000 name=Arial
  A3 text=red              bold=False italic=False size=10 colour=#c00000 name=Arial
  A4 text=25.00%           bold=True italic=False size=10 colour=#000000 name=Arial fmt=0.00%
```

## 19. 边框与对齐（`XF` 的 `dg*` / `icv*` / `alc`）

### 19.1 `XF` 的 20 个字节

MS-XLS §3.9.11 的 `Xf` 结构，逐字节（本节所有偏移都对着它核对过）：

| 偏移 | 长度 | 字段 |
|---|---|---|
| 0 | 2 | `ifnt`，`FONT` 下标（§18） |
| 2 | 2 | `ifmt`，数字格式（§15.1） |
| 4 | 2 | `fLocked`/`fHidden`/`fStyle`/`f123Prefix`/`ixfParent(12)` |
| 6 | 1 | `alc`(3) / `fWrap`(1) / `alcV`(3) / `fJustLast`(1) |
| 7 | 1 | `trot`（文字旋转） |
| 8 | 1 | `cIndent`(4) / `fShrinkToFit`(1) / `reserved`(1) / `iReadOrder`(2) |
| 9 | 1 | 未命名（Excel 的样式 XF 写 `0xF4`/`0xB4`/`0xD4`，单元格 XF 写 `0x20`；我们沿用 `0xF4`，Excel 接受） |
| 10 | 2 | `dgLeft`(4) / `dgRight`(4) / `dgTop`(4) / `dgBottom`(4) |
| 12 | 2 | `icvLeft`(7) / `icvRight`(7) / `grbitDiag`(2) |
| 14 | 4 | `icvTop`(7) / `icvBottom`(7) / `icvDiag`(7) / `dgDiag`(4) / `reserved`(1) / `fls`(6) |
| 18 | 2 | `icvFore`(7) / `icvBack`(7) |

要点：

- **四个边的线型在同一个 2 字节里**，顺序是左、右、上、下，每个 4 bit。
- **边框颜色的「自动」是 `0x40`**，不是字体的 `0x7FFF` —— 两者是不同字段的不同约定，
  混用会让 Excel 把边框画成黑色以外的怪色。
- 对角线：`grbitDiag` 的 bit0 = 左上到右下、bit1 = 左下到右上（两个都给就是交叉），
  线型在 `dgDiag`，颜色在 `icvDiag`。
- `alc`：0 常规、1 左、2 居中、3 右、4 填充、5 两端对齐、6 跨列居中、7 分散对齐。
  `alcV`：0 顶、1 居中、2 底、3 两端、4 分散。

线型码（`dg*`，MS-XLS `BorderStyle`）：

| 码 | 样式 | 码 | 样式 |
|---|---|---|---|
| 0 | 无 | 4 | 点线 |
| 1 | 细线 | 5 | 粗线 |
| 2 | 中线 | 6 | 双线 |
| 3 | 虚线 | 7 | 极细线（hair） |

注意 `Hair` 是 **7**（不是 8），而 Excel 的 `Border.Weight` 枚举是另一套
（`xlHairline = 1`、`xlThin = 2`、`xlThick = 4`、`xlDouble = -4119`），两边不要混。

### 19.2 怎么确认的

`samples/ms/borders.xls` 是 Excel 2016 自己写的：A1 四边细线、B2 四边粗线、C3 只有
下边框双线、A5:B5 合并加虚线框、D1 两条对角线。`cargo run -q -p officedump --example
xfdump -- samples/ms/borders.xls` 把每一条 `XF` 解出来，四个单边样本的差异只落在
`dg` 的一个 nibble 上，于是左/右/上/下的顺序、`icv` 的位置、`grbitDiag` 的两位都能
一一对上：

```
xf  16 dg=1/1/1/1   icv=40/40/40/40 diag=0     # A1 细线框
xf  17 dg=5/5/5/5   icv=40/40/40/40 diag=0     # B2 粗线框
xf  18 dg=0/0/0/6   icv=40/40/40/40 diag=0     # C3 下边双线
xf  22 dg=0/0/0/0   icv=40/40/40/40 diag=3     # D1 交叉对角线
```

（`icv=40` 就是「自动」；真彩色时是 `PALETTE` 的下标，从 8 开始。）

### 19.3 API

```rust
use office_xls::write::{write_workbook, SheetData, XfSpec, Layout};
use office_xls::{Align, Border, BorderStyle, BoxBorder, VAlign};

let thin_box = BoxBorder::thin_box();                       // 四边细线
let red = BoxBorder::all(Border::thin().colour((0xFF, 0, 0)));
let underline = BoxBorder { bottom: Border::new(BorderStyle::Double), ..BoxBorder::default() };
let diagonal = BoxBorder {
    diagonal: Border::new(BorderStyle::Thin),
    diagonal_down: true,
    ..BoxBorder::default()
};

let xfs = [
    XfSpec::plain().border(thin_box),
    XfSpec::plain().border(red).align(Align::Centre).valign(VAlign::Centre).wrap(true),
    XfSpec::plain().border(underline).indent(2),
    XfSpec::plain().border(diagonal),
    XfSpec::plain().rotation(45),   // 逆时针 45°，`trot` = 0x2D
    XfSpec::plain().rotation(-45),  // 顺时针 45°，`trot` = 0x87
    XfSpec::plain().stacked(),      // 竖排，`trot` = 0xFF
];
let bytes = write_workbook(&[SheetData::new("S", &cells).with_xfs(&xfs)]);
```

读侧：`Workbook::xfs[xf]` 现在带 `align`、`valign`、`wrap`、`indent`、`rotation`、
`border`（`BoxBorder`，每条边是 `Border { style, colour }`，`colour: None` 表示自动）。
`Align`/`VAlign`/`BorderStyle` 都实现了 `code()`/`from_code()`，未认识的码会退回
「常规/底端对齐/细线」，不会让边框凭空消失。

真 Excel 复核 `tools/check_borders.ps1 samples/written-borders.xls`（每个样式隔一行
放，避免相邻单元格共用一条边导致读数串味）：

```
app path: C:\Program Files\Microsoft Office\Root\Office16
  A1 boxed       h=1 v=-4107 wrap=False indent=0 orientation=-4128 [7=style1/weight2 10=… 8=… 9=…]
  A3 thick       h=1 v=-4107 wrap=False indent=0 orientation=-4128 [7=style1/weight4 10=… 8=… 9=…]
  A5 underline   h=1 v=-4107 wrap=False indent=0 orientation=-4128 [9=style-4119/weight4]
  A7 centred and wrapped text h=-4108 v=-4108 wrap=True indent=0 orientation=-4128 []
  A9 indented    h=1 v=-4107 wrap=False indent=2 orientation=-4128 []
  A11 red edge   h=1 v=-4107 wrap=False indent=0 orientation=-4128 [7..9 colour16711680]
  C1 diagonal    h=1 v=-4107 wrap=False indent=0 orientation=-4128 [5=style1/weight2]
  A13 turned 45  h=1 v=-4107 wrap=False indent=0 orientation=45 []
  A15 turned -45 h=1 v=-4107 wrap=False indent=0 orientation=-45 []
  A17 stacked    h=1 v=-4107 wrap=False indent=0 orientation=-4166 []
```

**相邻单元格共用一条边**：A1 的下边框就是 A2 的上边框，Excel 读 `Borders.Item(8)`
时会报出更粗的那条。所以核对边框一定要把样本行隔开放，否则会以为自己的写入串了行。

### 19.4 对齐字段的实测

`samples/ms/align.xls`（Excel 2016 自己写，A1/A2/A3 = 左/中/右，A5/A6/A7 = 顶/中/底，
A9 = 自动换行 + 缩进 3，A11 = 旋转 45°）里，只有这几条单元格 `XF` 的第 6～8 字节不同：

| 单元格 | 字节 6 | 字节 7 | 字节 8 | 含义 |
|---|---|---|---|---|
| A1 | `0x11` | 0 | 0 | `alc=1` 左 |
| A2 | `0x12` | 0 | 0 | `alc=2` 居中 |
| A3 | `0x13` | 0 | 0 | `alc=3` 右 |
| A5 | `0x00` | 0 | 0 | `alcV=0` 顶端 |
| A6 | `0x10` | 0 | 0 | `alcV=1` 垂直居中 |
| A7 | `0x20` | 0 | 0 | `alcV=2` 底端（Excel 的默认） |
| A9 | `0x19` | 0 | `0x03` | `alcV=1` + `fWrap` + 缩进 3 |
| A11 | `0x10` | `0x2D` | 0 | 旋转 45°（`trot`，度） |

于是「字节 6 = `alc | fWrap<<3 | alcV<<4`」这一条被四个水平值、三个垂直值和一个
换行位同时钉住。注意 Excel 的默认垂直对齐是**底端**（`0x20`），写侧 `VAlign::default()`
也是 `Bottom`，两边一致。

#### 旋转（`trot`）

字节 7 存的是**原始角度字节**，不是有符号度数：`0` 水平、`1..=90` 逆时针、
`91..=180` 顺时针（真实角度 = `180 - trot`）、`255` 竖排。Excel 的
`Range.Orientation` 是另一套常量，两边对照如下（`samples/ms/cells-orient.xls`
由 Excel 2016 自己写，`tools/tmp_o2.ps1` 回读）：

| 想要 | `trot` | 真实角度 | Excel `Orientation` |
|---|---|---|---|
| 水平 | 0 | 0° | -4128 |
| 逆时针 45° | 0x2D | 45° | 45 |
| 顺时针 45° | 0x87 | -45° | -45 |
| 逆时针 90°（自下而上） | 0x5A | 90° | -4171 |
| 顺时针 90°（自上而下） | 0xB4 | -90° | -4170 |
| 竖排 | 0xFF | — | -4166 |

所以 `trot` 与「真实角度」的唯一非线性处是顺时针那半边：字节里存的是
`180 - |角度|`，不是补码。`XfSpec::rotation(degrees)`（`-90..=90`，正数逆时针）
按这条映射生成字节，`XfSpec::stacked()` 写 255；读侧 `Xf.rotation` 是原始字节。

#### 旋转的实测

`samples/written-borders.xls` 的 A13/A15/A17 是 45°/-45°/竖排，Excel 2016 读回
`orientation=45 / -45 / -4166`（`tools/check_borders.ps1` 会打印 `orientation=`），
`crates/officedump/examples/xfdump.rs` 也把 `trot=` 打出来了，两个样本的字节值与上表逐条对得上。

## 20. 单元格填充（`fls` / `icvFore` / `icvBack`）

填充是三个字段拼出来的（都在 `XF` 里，位置见 §19.1）：

- `fls`：6 bit，`XF` 字节 14～17 那个 u32 的**最高 6 位**（bit 26..31），图案类型；
- `icvFore`：字节 18 的低 7 位，图案的颜色（纯色填充时就是填充色本身）；
- `icvBack`：字节 18 的 bit 7..13，图案背后的颜色。

图案码（MS-XLS `FillPattern`）：

| 码 | 图案 | Excel 常量 | 码 | 图案 | Excel 常量 |
|---|---|---|---|---|---|
| 0 | 无 | `xlNone` (-4142) | 9 | 深色网格 | `xlGrid` (9) |
| 1 | 纯色 | `xlSolid` (1) | 10 | 深色斜网格 | `xlTrellis` (10) |
| 2 | 50% 灰 | `xlGray50` (-4125) | 11 | 浅色横条 | `xlLightHorizontal` |
| 3 | 75% 灰 | `xlGray75` (-4124) | 12 | 浅色竖条 | `xlLightVertical` |
| 4 | 25% 灰 | `xlGray25` (-4126) | 13 | 浅色斜条 | `xlLightDown` |
| 5 | 深色横条 | `xlHorizontal` (2) | 14 | 浅色反斜条 | `xlLightUp` |
| 6 | 深色竖条 | `xlVertical` (3) | 15 | 浅色网格 | `xlLightGrid` |
| 7 | 深色斜条 | `xlDown` (4) | 16 | 浅色斜网格 | `xlLightTrellis` |
| 8 | 深色反斜条 | `xlUp` (5) | 17/18 | 12.5% / 6.25% 灰 | `xlGray125` / `xlGray0625` |

**「自动」色有两套值**：字体用 `0x7FFF`，边框和填充用 `0x40`（`icvBack` 还有一个
`0x41`，Excel 自己写默认单元格时就用它）。写侧统一写 `0x40`，读侧 `0x40`/`0x41`
都当「没有颜色」。

### 20.1 内建调色板

Excel 写文件时**通常不带 `PALETTE` 记录**（`samples/ms/fills.xls`、`borders.xls`
都没有），这时 `icv >= 8` 指的是 BIFF 的内建调色板，而不是「查不到」。所以读侧
内置了那张 56 色的表（索引 8..63：黑、白、红、绿、蓝、黄、品红、青，然后 8 个
深色，再往后是 40 个 Office 97 配色），只有工作簿真的带 `PALETTE` 时才以文件里的
为准。漏掉这张表的直接后果是：所有 Excel 自己写的彩色单元格都读成「没有颜色」。

### 20.2 API

```rust
use office_xls::write::{write_workbook, Fill, Pattern, SheetData, XfSpec};

let xfs = [
    XfSpec::plain().fill(Fill::solid((0xFF, 0x00, 0x00))),      // 纯红
    XfSpec::plain().fill(Fill {                                  // 50% 灰
        pattern: Pattern::Gray50,
        fore: Some((0xC0, 0xC0, 0xC0)),
        back: Some((0xFF, 0xFF, 0xFF)),
    }),
    XfSpec::plain().fill(Fill {                                  // 深色网格 + 藏青
        pattern: Pattern::DarkGrid,
        fore: Some((0x00, 0x00, 0x80)),
        back: None,                                             // 自动
    }),
];
let bytes = write_workbook(&[SheetData::new("Fills", &cells).with_xfs(&xfs)]);
```

读侧：`Xf::fill` 是 `Fill { pattern, fore, back }`，颜色是 `Option<(u8,u8,u8)>`，
`None` 就是「自动」。`Pattern` 有 `code()`/`from_code()`，未知码读成 `Pattern::None`
（宁可少画，也不要画错）。

真 Excel 复核 `tools/check_fills.ps1 samples/written-fills.xls`：

```
  A1 solid red      pattern=1     fore=16711680   patternColor=0
  A3 grey 50%       pattern=-4125 fore=16777215   patternColor=12632256
  A5 dark grid      pattern=9     fore=0          patternColor=128
  A7 light trellis  pattern=16    fore=32768      patternColor=16776960
  A9 no fill        pattern=-4142 fore=16777215   patternColor=0
```

`Interior.Color` 是**底色**、`Interior.PatternColor` 是**图案色**：纯色填充时 Excel
把填充色放到底色里（`A1 fore=16711680` 就是红色），图案填充时图案色才走
`PatternColor`（`A5` 的藏青是 `128 = 0x000080`）。读回时看这两个属性就能分辨
`icvFore`/`icvBack` 有没有写反。

## 21. 批注与超链接

批注和超链接都不在单元格记录里，而是同一段工作表子流里的独立记录：批注是
`NOTE`(0x001C)，超链接是 `HLINK`(0x01B8)。样本 `samples/ms/notes-hlink.xls`
由 Excel 2016 自己写出来（`tools/tmp_notes_xls.ps1`）：A1 批注「reviewed by ops」
（作者 ops）、A4 批注两行（作者 qa）、B2 链接到 `https://example.com/page`（显示
「click me」）、B5 是 `mailto:`。

### 21.1 批注：`NOTE` 与 `OBJ`/`TXO`

`NOTE` 记录（`docs/xls.md` 之外，见 MS-XLS §2.4.151）：

```
rw(2) col(2) grbit(2) idObj(2) cchAuthor(2) flags(1) author(XLUnicodeString)
```

批注的**正文**不在 `NOTE` 里，而在一条 `OBJ`(0x005D) 指向的 `TXO`(0x01B6) 里：
`OBJ` 的 `ftCmo` 结构里 `ot == 0x19`（批注），`id` 就是 `NOTE.idObj`。记录顺序是

```
MSODRAWING, OBJ, MSODRAWING, TXO, CONTINUE, CONTINUE     // 一个批注框
...
NOTE, NOTE                                              // 全部批注框之后
HLINK, HLINK
```

所以读侧要两遍：先扫 `OBJ`（只认 `ot == 0x19`）记住 `id`，再扫 `TXO` 取正文，
最后把 `NOTE` 按 `idObj` 配对。`TXO` 的正文在它后面的 `CONTINUE`(0x003C) 里，
而 `CONTINUE` 的**第一个字节是压缩标志**（0x00 = cp1252，0x01 = UTF-16LE），不是
`XLUnicodeString` 的那个 flags 字节——照搬字符串解析会整体错一位。

```rust
for cell_comment in &sheet.comments {
    println!("{}:{} {} — {}", cell_comment.row, cell_comment.col,
             cell_comment.author, cell_comment.text);
}
```

### 21.2 超链接：`HLINK` 的字节布局

一条链接可以是三种东西的任意组合：地址（URL / `mailto:`）、工作表内部的跳转
（`SubAddress`，比如 `Sheet2!A1`）、悬停提示（`ScreenTip`）。三者各有自己的开关位，
所以这一节的字段是**按 `linkOpts` 的位依次出现**的，不是固定布局：

```
ref8         rwFirst(2) rwLast(2) colFirst(2) colLast(2)   // 0 基，可跨格
CLSID        CLSID_Hyperlink = 79EAC9D0-BAF9-11CE-8C82-00AA004BA90B
u32          2                             // 恒为 2，没在别处出现过
u32          linkOpts
  if opts & 0x04:
u32          cchText                       // 含结尾 NUL
text         UTF-16LE + NUL
  if opts & 0x01:
CLSID        CLSID_StdURLMoniker = 79EAC9E0-BAF9-11CE-8C82-00AA004BA90B
u32          byte size of the address + 26
address      UTF-16LE + NUL
tail         26 bytes, identical in every sample
  if opts & 0x08:
u32          cchSubAddress                 // 含结尾 NUL
sub          UTF-16LE + NUL
```

`linkOpts` 的位（实测 `tools/links3.xls` 的七条链接，源码见
`crates/office-xls/src/write.rs::write_hlink`）：

| 位 | 含义 | Excel 实测值 |
|----|------|--------------|
| 0x01 | 有地址（URL / mailto） | 只有地址时 `0x03` |
| 0x02 | 恒与 0x01 同置（「绝对地址」） | 同上 |
| 0x04 | 有显示文字 | 地址 + 文字 `0x17` |
| 0x08 | 有 `SubAddress` | 只跳转时 `0x0c`，地址 + 跳转 `0x1f` |
| 0x10 | 恒与 0x04 同置 | 同上 |

悬停提示不是 `HLINK` 里的字段，而是紧跟在它后面的**独立记录**
`HLinkToolTip`(0x0800)，并且记录体里又写了一遍自己的 id：

```
u16          0x0800                        // 记录体开头重复一次 id
ref8         rwFirst(2) rwLast(2) colFirst(2) colLast(2)
u16          cch                           // 含结尾 NUL
tip          UTF-16LE + NUL
```

它靠 `ref8` 和前面的 `HLINK` 配对，所以读侧要先收 `HLINK` 再按 `ref8` 回填
（`crates/office-xls/src/lib.rs::parse_sheet_extras`）。位置必须**紧跟**在
`HLINK` 之后，挪到别处 Excel 不认。

四个坑：

- `ref8` 是**0 基**行号/列号，和 BIFF 里几乎所有其它行列字段都相反；
- URL 前面那个 u32 不是字符数，而是**字节长度**（地址 2 倍 + 26 字节尾巴）。
  照字符数读会多要一倍，`read_utf16z` 直接返回 `None`，看起来像「记录不存在」；
- CLSID 后面那个恒为 2 的 u32 很容易漏掉：漏掉的话 `linkOpts` 会读成 2，于是
  整条记录被当成「只有地址」……而实际上地址根本不在那儿，读出来的是乱码。
  早期版本就把它写成 `2 | 0x17` 两个字段，读侧也照着读，自写自读一直「正确」；
- `cchText` 含结尾 NUL，所以 `cch = 字符数 + 1`；`read_utf16z` 会 `take_while(!=0)`，
  多给一个字符也不会多读。

写侧：

```rust
use office_xls::write::Link;

let links = [
    // 地址 + 悬停提示
    Link::new(1, 1, "https://example.com/page", "example.com")
        .with_tip("go to example"),
    // 只跳转，不出工作簿
    Link::new(5, 1, "", "jump").to_sheet("A9").with_tip("jump there"),
    // 跨三列两行的链接
    Link::new(7, 1, "https://example.com/x", "span").spanning(3, 2),
];
let bytes = write_workbook(&[SheetData::new("Links", &cells).with_links(&links)]);
```

`Link::new(row, col, url, text)` 是单格外部链接，`to_sheet` 填内部跳转，
`with_tip` 填提示，`spanning` 拉成矩形。`text` 为空时用 `url` 兜底（Excel 显示的
就是地址本身）。`HLINK` 写在单元格记录之后、`EOF` 之前，位置不重要，Excel 按
`ref8` 挂到单元格上。

读侧拿到的是 `Hyperlink { first, last, url, sub_address, tip, text }`，`first`/`last`
是 `(row, col)` 的 0 基对。

真 Excel 复核 `tools/check_links.ps1 samples/written-links.xls`：

```
app path: C:\Program Files\Microsoft Office\Root\Office16
used: $A$1:$B$8
$A$1: text=links below (no link)
$B$2: text=example.com address=https://example.com/page sub= tip=go to example type=0 range=$B$2
$B$4: text=mail us address=mailto:someone@example.com sub= tip= type=0 range=$B$4
$B$6: text=jump address= sub=A9 tip=jump there type=0 range=$B$6
$B$8: text=span address=https://example.com/x sub= tip= type=0 range=$B$8:$D$9
```

`range=$B$8:$D$9` 那行是 `spanning(3, 2)` 的证据：Excel 把整块都算作这条链接。

### 21.3 脚本要「删」注册表键，不是「改」它

`tools/check_*.ps1` 里原来把
`HKCU\Software\Classes\CLSID\{00024500-…}\LocalServer32` 改写成 `EXCEL.EXE`。
在这台机器上**不生效**：WPS 把该键写在 HKCU，改写成 Excel 之后 COM 仍然起 WPS
（`$app.Path` 会如实报出 `...\Kingsoft\WPSOFF~1\...\office6`）。正确做法是**删掉**
这个键，让 HKLM 的机器注册生效，脚本结束时再按原值重建：

```powershell
$old = (Get-ItemProperty -Path $key)."(default)"
Remove-Item -Path $key -Force -ErrorAction SilentlyContinue
...
finally { New-Item -Path $key -Force | Out-Null
          Set-ItemProperty -Path $key -Name "(default)" -Value $old }
```

凡是打印 `app path` 的脚本都该看这一行——WPS 自称 `Application.Name = "Microsoft
Excel"`、`Version = 16.0`，只有 `Path` 骗不了人。

## 22. 数据验证：下拉列表与数值范围

`Dv`（0x01BE）存一条规则，`DVal`（0x01B2）是它的表头。`samples/ms/validation.xls`
由 Excel 2016 写出来（`tools/tmp_validation.ps1`），三条规则分别是固定列表、
1–10 的整数、以及指向 `D1:D3` 的列表。

### 22.1 `Dv` 的字节布局

```
0  flags u32  valType(4) errStyle(3) fStrLookup(1) fAllowBlank(1)
              fSuppressCombo(1) mdImeMode(8) fShowInputMsg(1)
              fShowErrorMsg(1) typOperator(4) reserved(8)
4  PromptTitle  XLUnicodeString
   ErrorTitle   XLUnicodeString
   Prompt       XLUnicodeString
   Error        XLUnicodeString
   formula1     cce(2) + 未使用(2) + rgce(cce)
   formula2     cce(2) + 未使用(2) + rgce(cce)
   sqref        cref(2) + cref × (rwFirst, rwLast, colFirst, colLast)
```

实测（`samples/ms/validation.xls`）：

| 规则 | len | flags | formula1 的 rgce |
|---|---|---|---|
| A1 列表 `red,green,blue` | 106 | `0x000C0183`（valType 3、fStrLookup 1） | `17 10 00 22 72 65 64 00 67 72 65 65 6e 00 62 6c 75 65 22` |
| A3 整数 1–10 | 44 | `0x000C0101`（valType 1、operator 1） | `1e 01 00`、`1e 0a 00`（两条 `ptgInt`） |
| A5 列表 `=D1:D3` | 47 | `0x000C0103`（valType 3、**fStrLookup 0**） | `2d fc ff fe ff 03 c0 03 c0` |

三条细节：

* 列表的 `rgce` 是一条 `ptgStr`，字符串**自带引号**、选项之间用 NUL 分隔
  （`"red\0green\0blue"`，16 个字符）。`fStrLookup` 只在列表是字面量时为 1，
  指向区域时为 0。
* 空的提示/错误文本写成 `01 00 00 00`——`cch = 1`、一个 NUL 字符，不是 `cch = 0`。
* `formula` 后面那两个「未使用」字节里 Excel 留了垃圾（`63 6f`），解析时不能当
  长度用。

`DVal` 长 18 字节，规则条数在偏移 14：

```
00*8 | 00 00 | 01 00 | 00 00 | numDV(2) | 00 00
```

### 22.2 读侧

`Sheet.validations` 是 `Vec<Validation>`：

```rust
pub struct Validation {
    pub first: (u16, u16), pub last: (u16, u16),
    pub kind: ValidationKind,        // Any/Whole/Decimal/List/Date/Time/TextLength/Custom
    pub operator: ValidationOperator, // Between/NotBetween/Equal/…/LessEqual
    pub error_style: ErrorStyle,      // Stop/Warning/Information
    pub allow_blank: bool, pub show_dropdown: bool,
    pub prompt_title: String, pub prompt: String,
    pub error_title: String, pub error: String,
    pub formula1: String, pub formula2: String,
}
```

`cargo run -q -p officedump -- xls` 之类不需要改：数据验证挂在 `Sheet` 上，
`officedump text` 只打格子。要看的用单测
`tests::reads_validations_from_the_sample`。

### 22.3 写侧：公式要写成「相对」形式

`ValidationSpec` 有四个构造器——`list`、`list_from_range`、`whole_between`、
`any`——再加 `prompt()`、`error()`、`error_style()` 三个修饰器：

```rust
let choices = ["red", "green", "blue"];
let rules = [
    ValidationSpec::list((0, 0), (0, 0), &choices)
        .prompt("Colour", "pick one of three")
        .error("Not a colour", "red, green or blue"),
    ValidationSpec::whole_between((2, 0), (2, 0), "1", "10"),
    ValidationSpec::list_from_range((4, 0), (4, 0), "D1:D3"),
];
write_workbook(&[SheetData::new("Validation", &cells).with_validations(&rules)]);
```

**坑**：`Dv` 里的公式是相对**被校验单元格**求值的。直接把 `compile("D1:D3")`
的 `ptgArea`（`25 …`，绝对地址）写进去，Excel 会当成偏移量，读回来变成
`D5:D7`（A5 往下加 4 行）。必须改写成 `N` 形式：

* `ptgRef`（0x24/0x44/0x64）→ `ptgRefN`（+0x08），行、列都存**相对偏移**，
  列字带 `0xC000`（fColRel|fRwRel）。
* `ptgArea`（0x25/0x45/0x65）→ `ptgAreaN`（+0x08），四个字段的顺序是
  `rwFirst, rwLast, colFirst, colLast`，其中 `colFirst` 承载整个区域的相对标志，
  也要或上 `0xC000`。

`write::relative_rgce` 就做这一件事（只处理单条 `ptgRef`/`ptgArea`，其余公式原样
写出）。

### 22.4 验证

```
$ cargo run -q -p officedump --example mkfiles | tail -1
samples/written-validation.xls (10752 bytes)
$ powershell -File tools/check_validation.ps1
app path: C:\Program Files\Microsoft Office\Root\Office16
$A$1: type=3 op=1 f1="red,green,blue" f2= dropdown=True blank=True
    input: [Colour] pick one of three
    error: [Not a colour] red, green or blue style=
$A$3: type=1 op=1 f1=1 f2=10 dropdown=True blank=True
$A$5: type=3 op=1 f1==D1:D3 f2= dropdown=True blank=True
```

`type` 是 Excel 的 `XlDVType`（1 整数、3 列表），`op` 是 `XlFormatConditionOperator`
（1 = between）。单测 `write::tests::validations_round_trip` 覆盖字面量列表与数值区间，
读侧 `tests::reads_validations_from_the_sample` 覆盖区域列表。

## 23. 自动筛选：`_FilterDatabase` 名字 + `AutoFilterInfo`

`AutoFilter` 的箭头不挂在格子上，而是由两处东西共同决定：工作表的
`AutoFilterInfo`（0x009D，只有列数）和 **globals 子流里的一条 `Name`
记录**（0x0018），后者叫 `_FilterDatabase`，它的公式给出真正的区域。
`samples/ms/autofilter.xls` 由 Excel 2016 写出（`tools/tmp_autofilter.ps1`，
A1:C5 开筛选、`kind` 列筛成 `red`）。

### 23.1 记录实测

```
002ca4 0018 len=27   21 00 | 00 | 01 | 0b 00 | 00 00 | 01 00 | 00 00 00 00 | 00 0d | 3b 00 00 00 00 04 00 00 00 02 00
003bd2 009D len=2    03 00
003bd8 009E len=28   01 00 04 00 06 02 30 68 52 ba 03 01 00*14 72 65 64
```

`Name` 逐字段：

| 偏移 | 长度 | 含义 | 实测 |
|---|---|---|---|
| 0 | 2 | `grbit` | `0x0021`（fBuiltin 0x20 + fHidden 0x01） |
| 2 | 1 | `chKey` | 0 |
| 3 | 1 | `cch` | 1（内建名只有一个字符） |
| 4 | 2 | `cce` | 11（`ptgArea3d` 的长度） |
| 6 | 2 | `ixals` | 0 |
| 8 | 2 | `itab` | 1（**1 基**，指向工作表 1） |
| 10 | 4 | 四个 `cch*` | 全 0 |
| 14 | 2 | 名字 | `00 0d` = 非宽字符串 + 内建编号 0x0D（`_FilterDatabase`） |
| 16 | 11 | `rgce` | `3b 00 00 00 00 04 00 00 00 02 00` |

`rgce` 是一条 `ptgArea3d`（0x3B）：`ixti = 0`（本工作簿）、`rwFirst = 0`、
`rwLast = 4`、`colFirst = 0`、`colLast = 2`，即 A1:C5。

**坑**：MS-XLS §2.4.150 把 `rgce` 列在 `name` 之前，实测是**名字在前**——
按规范顺序写出来的字节里 `rgce` 会以 `0x00` 开头（不是合法 token），
Excel 直接报文件损坏。按实测顺序（名字、`rgce`）写才被接受。

`AutoFilterInfo` 只有 2 字节：列数（A1:C5 → 3）。它出现在 `DIMENSIONS` 之后、
`ROW` 之前。

`AutoFilter`（0x009E）每条对应一个**带条件**的列，本例只有 `kind` 列：
`iEntry = 1`（0 基列号）、`grbit = 0x0004`，其后是条件与一个 double 形态的
编码。我们暂时不写它——只给所有列加箭头、不预设条件，Excel 打开后是
「三个字段都未启用」的状态，用户点箭头自己筛。

### 23.2 API

```rust
pub struct AutoFilter { pub first: (u16, u16), pub last: (u16, u16) } // 0 基、含端点

write_workbook(&[SheetData::new("Filtered", &cells)
    .with_filter(AutoFilter { first: (0, 0), last: (3, 2) })]);
```

读侧：`Sheet::filter: Option<AutoFilter>`，从 globals 的 `Name` 记录解析（不是从
`AutoFilterInfo`——那条只有列数）。

### 23.3 验证

```
$ powershell -File tools/check_filter.ps1
app path: C:\Program Files\Microsoft Office\Root\Office16
used: $A$1:$C$4
autofilter mode: True
range: $A$1:$C$4
filters: 3
  field 1: on=False criteria1= operator=
  field 2: on=False criteria1= operator=
  field 3: on=False criteria1= operator=
```

单测：`write::tests::autofilter_round_trips`（写读一致）、
`tests::reads_the_autofilter_range_from_the_sample`（Excel 写的样本 → A1:C5）。

## 24. 一个被自写自读掩盖了两年的字节序错误（`PALETTE`）

### 24.1 症状

`samples/written-styles.xls` 的 A3 单元格本该是红色（`Font { colour: Some((0xC0, 0x00, 0x00)) }`），
真 Excel 打开是**蓝色**。文件里的 `PALETTE` 记录是：

```
92 00 | 06 00 | 01 00 | c0 00 00 00
```

`c0 00 00 00` 按 `00 BB GG RR`（小端 u32）读是 B=0xC0、G=0、R=0，也就是蓝；
正确写法应该是 `c0 00 00 00` 按 `R, G, B, 0x00` 读 —— 同一个字节串，两种解释。
**这一条字节串本身两种解释都能自圆其说**，只能靠真 Excel 裁决。

### 24.2 怎么裁决

让真 Excel 自己写一个 `PALETTE`：`tools/tmp_palette2.ps1` 里改工作簿调色板
（`$wb.Colors(8) = 0x00030201`、`Colors(9) = 0x00060504`，这两个整数是 BGR 打包值，
即 R=1/G=2/B=3 与 R=4/G=5/B=6），另存为 `samples/ms/palette-custom.xls`，再用
`cargo run -q -p officedump --example xlsrecs -- samples/ms/palette-custom.xls 0092` 读：

```
38 00 | 00 00 00 00 | ff ff ff 00 | ff 00 00 00 | 00 ff 00 00 | 00 00 ff 00 | ...
       | 索引 8 黑   | 索引 9 白   | 索引 10      | 索引 11      | 索引 12      |
...    | 01 02 03 00 | 04 05 06 00 | ...
       | 索引 16     | 索引 17     |
```

索引 10 是 `ff 00 00 00`。BIFF 内建调色板里索引 10 = **红**（§20.1 的表），所以这条
记录的字节次序只能是 **R, G, B**。我们自己设的两个颜色也原样落在索引 16/17：
请求 R=1/G=2/B=3，文件里是 `01 02 03` —— **同一个顺序**，没有交换。

### 24.3 为什么测试没抓到

读侧 `lib.rs` 的 `REC_PALETTE` 分支把它当 `(data[o+2], data[o+1], data[o])`（即
B,G,R），写侧 `write_palette` 也按 `b, g, r` 写 —— **两侧同时反**，于是
`a_custom_colour_becomes_a_palette_entry`、`a_solid_fill_round_trips`、
`borders_round_trip` 全部通过，覆盖面看起来很好。自写自读的往返测试只能证明两侧
一致，**证明不了与外部实现一致**；凡是「格式规定了两侧约定」的字段，必须至少有一个
测试钉住**原始字节**（新的 `write::style_tests::the_palette_stores_red_first` 就是干这个：
它直接在文件里搜 `92 00 06 00 01 00 c0 00 00 00`）。

### 24.4 影响面

只有 `PALETTE` 的条目本身受影响。字体颜色、边框颜色、填充颜色在 `FONT.icv` 和
`XF` 的 `icv*` 里都只是**下标**，字节序无关；内建调色板（`DEFAULT_PALETTE`）本来就写成
`(R, G, B)` 元组。修完之后真 Excel 复核：

```
$ powershell -File tools/check_styles.ps1
  A3 text=red bold=False italic=False size=10 colour=#c00000 name=Arial
$ powershell -File tools/check_borders.ps1
  A11 red edge ... [7=style1/weight2/colour255 ...]     # 255 = BGR 0x0000FF = 红
$ powershell -File tools/check_fills.ps1
  A1 solid red pattern=1 fore=255 patternColor=0
```

注意这两个脚本打印的是 Excel 的 BGR 整数，`255` 才是红；`check_styles.ps1` 原来直接
打印 `#{0:x6}` 格式化后的 BGR，于是 `#c00000`（红）看起来像蓝色的十六进制，
**正是它把这次的问题藏在眼皮底下**。脚本现在自己拆成 R/G/B 再打印。

## 25. 打印设置：`SETUP`、四个边距、页眉页脚

工作表怎么打印不是单元格属性，而是一串**工作表级记录**，顺序放在单元格记录之后、
`EOF` 之前。

```rust
let mut print = office_xls::PrintSetup::a4();
print.landscape = true;
print.left_margin = 0.5;    // 英寸，`*MARGIN` 记录就是 f64 英寸
print.right_margin = 0.75;
print.top_margin = 0.25;
print.bottom_margin = 1.5;
print.header = "&CPRINT-HEADER".into();
let sheet = office_xls::write::SheetData::new("Print", &cells).with_print(&print);
```

### 25.1 记录布局（实测）

Excel 2016 自己写的 `samples/ms/print.xls`（`tools/tmp_print.ps1` 造：A4 横向、
四边不同边距、居中页眉页脚）：

```text
0014 HEADER        len=17  0e 00 00 26 43 50 52 49 4e 54 2d 48 45 41 44 45 52
                            cch=14, flags=0, "&CPRINT-HEADER"
0015 FOOTER        len=17  同上，"&CPRINT-FOOTER"
0026 LEFTMARGIN    len=8   00 00 00 00 00 00 e0 3f   = 0.5
0027 RIGHTMARGIN   len=8   00 00 00 00 00 00 e8 3f   = 0.75
0028 TOPMARGIN     len=8   00 00 00 00 00 00 d0 3f   = 0.25
0029 BOTTOMMARGIN  len=8   00 00 00 00 00 00 f8 3f   = 1.5
00A1 SETUP         len=34  09 00 | 64 00 | 01 00 | 01 00 | 01 00 | 00 00 |
                           58 02 | 58 02 | 9a 99 99 99 99 99 c9 3f |
                           33 33 33 33 33 33 d3 3f | 01 00
```

`SETUP` 的 34 字节：`iPaperSize`(2)、`iScale`(2)、`iPageStart`(2)、
`iFitWidth`(2)、`iFitHeight`(2)、`grbit`(2)、`iRes`(2)、`iVRes`(2)、
`numHdr`(f64)、`numFtr`(f64)、`iCopies`(2)。`iPaperSize` 9 是 A4、1 是 Letter。

### 25.2 横向是「清掉」那一位

`grbit` 的 bit 1 看着像 `fLandscape`，实测正好相反。造两份只差方向的样本
（`tools/tmp_orient.ps1` → `samples/ms/orient-{portrait,landscape}.xls`）：

```text
orient-portrait.xls   SETUP grbit = 02 00   (Word 里 Excel 报 Orientation=1)
orient-landscape.xls  SETUP grbit = 00 00   (Excel 报 Orientation=2)
```

所以写入器在**竖排**时写 `0x0002`、横排时写 `0x0000`；照字段名猜会写反，
而写反的文件 Excel 照样能打开，只是方向相反 —— 只能靠读回核对。

### 25.3 页眉页脚是「格式码 + 文字」

`HEADER`/`FOOTER` 的载荷是 `cch`(2) + `flags`(1) + 字符。Excel 的
`PageSetup.CenterHeader` 存成 `&C` + 文字：`&C` 是「居中」的格式码，和
`&L`/`&R`（左/右）同一套。我们写入时按调用方给的原文写，读回时也原样给出，
所以 `&C` 会出现在 `PrintSetup::header` 里。

### 25.4 读侧

```rust
let wb = office_xls::open("samples/ms/print.xls")?;
let print = wb.sheets[0].print.as_ref().unwrap();
assert_eq!(print.paper_size, 9);
assert!(print.landscape);
assert_eq!(print.left_margin, 0.5);
assert_eq!(print.header, "&CPRINT-HEADER");
```

`examples/xlsprint.rs` 打印出来：

```text
samples/ms/print.xls [Sheet1]: paper 9, landscape, margins L0.5 R0.75 T0.25 B1.5 in,
                              header "&CPRINT-HEADER", footer "&CPRINT-FOOTER"
```

### 25.5 验证（`tools/check_print.ps1`）

```text
app: C:\Program Files\Microsoft Office\Root\Office16
sheet: Print
orientation: 2 (1 portrait, 2 landscape)
paper: 9 (9 = A4)
margins pt: L36 R54 T18 B108
header: [PRINT-HEADER]
footer: [PRINT-FOOTER]
```

36/54/18/108 pt 正是 0.5/0.75/0.25/1.5 英寸 × 72。单测
`write::print_tests::print_setup_round_trips` 覆盖往返与「没有设置时就是
`None`」。

### 25.6 打印区域不是记录，是一个内建名字

`PageSetup.PrintArea` 在文件里没有对应的记录：它是一条**内建名字**
`_xlnm.Print_Area`（`NAME` 0x0018，名字字符是 `0x06`），名字的 token 流是一条
`ptgArea3d`。Excel 2016 自己写的 `samples/ms/print.xls`：

```text
002c6a 0018 len=27  20 00 00 01 0b 00 00 00 01 00 00 00 00 00 00 06
                    3b 00 00 00 00 04 00 00 00 02 00
```

拆开：`grbit 0x0020`（内建）、`chKey 0`、`cch 1`、`cce 11`、`ixals 0`、
`itab 1`（工作表 1 基）、四个 `cch*` 全 0、名字 `00 06`、然后是
`ptgArea3d`：`3b`、`ixti 0`、`rwFirst 0`、`rwLast 4`、`colFirst 0`、`colLast 2`。

```rust
let area = office_xls::PrintArea { first: (0, 0), last: (4, 2) };
let sheet = SheetData::new("Print", &cells).with_print_area(area);
```

#### 那条 `ixti 0` 需要一张外部引用表

`ptgArea3d` 的 `ixti` 是「外部引用表里的第几条」。没有那张表，Excel **不报错、
直接丢掉这个名字**：文件能打开、打印设置都在，只有 `PrintArea` 是空的。所以
写入器在写任何内建名字之前先写两条记录（同样是照抄 Excel 的字节）：

```text
002c56 01AE len=4  01 00 01 04          SUPBOOK：ctab 1，0x0401 = 本工作簿
002c5e 0017 len=8  01 00 00 00 00 00 00 00  EXTERNSHEET：一条 XTI，iSupBook 0，表 0..0
```

`01AE` 是 `SUPBOOK`，`0017` 是 `EXTERNSHEET`。加之前 `tools/check_print.ps1`
读回 `print area: []`，加之后是 `print area: [$A$1:$C$5]` —— 两者的 `NAME`
记录逐字节相同，差别只在这两条。

### 25.7 重复标题行/列

`PageSetup.PrintTitleRows` / `PrintTitleColumns` 和打印区域一样是内建名字，
字符 `0x07`（`_xlnm.Print_Titles`）。它用同一条 `ptgArea3d` 表示两个方向，**没
重复的那个方向写成「全部」**——这就是「只重复第 1 行」和「只重复 A 列」的区别：

```text
titles-rows.xls  3b 00 00 00 | 00 00 | 00 00 | 00 00 | ff 00   行 0..0，列 0..255
titles-cols.xls  3b 00 00 00 | 00 00 | ff ff | 00 00 | 00 00   行 0..65535，列 0..0
```

（`tools/tmp_titles.ps1` 造 `samples/ms/titles-{rows,cols}.xls`。）

```rust
let titles = office_xls::PrintTitles { rows: Some((0, 0)), cols: None };
let sheet = SheetData::new("Print", &cells).with_print_titles(titles);
```

读侧把这套约定反过来：行范围 `0..0xFFFF` 视为「没有重复行」，列范围
`0..0x00FF` 视为「没有重复列」。真 Excel 读 `samples/written-print.xls` 得到
`title rows: [$1:$1]  title columns: []`。

## 26. 隐藏行与隐藏列

两处各一个位，藏在已有的记录里 —— 没有新记录类型：

| 记录 | 字段 | 位 | 含义 |
|---|---|---|---|
| `COLINFO` (0x007D) | `grbit`（偏移 6） | `0x0001` | 列被隐藏 |
| `ROW` (0x0208) | `grbit`（偏移 12） | `0x0020` | 行被隐藏（`fDyZero`） |

```rust
let layout = office_xls::write::Layout::default()
    .column(1, 12.0)
    .hide_column(1)
    .hide_row(1);
let bytes = office_xls::write::write_with_layout("Hidden", &cells, &[], &layout);
```

读侧：`Sheet::furniture.hidden_columns` / `hidden_rows`（0 基索引，文件顺序）。
实测对照是 Excel 2016 自己写的 `samples/ms/hidden.xls`（`tools/tmp_hidden.ps1`）：

```text
007D COLINFO  01 00 01 00 a4 0c 0f 00 03 00 00 00   列 B，coldx 3236，grbit 0x0003
0208 ROW      01 00 00 00 00 00 e0 01 00 00 00 00 60 01 0f 00   行 2，480 twips，grbit 0x0160
```

### 26.1 行高必须也是 0

`ROW.grbit` 的 `0x0020` 在规范里叫 `fDyZero`，意思是「行高为零」。只置这一位、
`miyRw` 仍写 15 磅（300 twips）时，**Excel 不认为这一行是隐藏的**
（`tools/check_hidden.ps1` 读回 `row 2 hidden: False`）；把 `miyRw` 写成 0
才生效。有显式行高又要求隐藏时，两位一起写（`0x0140 | 0x0020`），Excel 保留
行高并隐藏。

### 26.2 隐藏的列读回宽度是 0

`check_hidden.ps1` 里 `column B hidden: True`，但 `width B: 0` —— Excel 对隐藏列
一律报 `ColumnWidth = 0`，宽度其实还在 `COLINFO` 里。所以验证隐藏列不能靠宽度。

### 26.3 验证

```text
app: C:\Program Files\Microsoft Office\Root\Office16
sheet: Hidden
column A hidden: False   column B hidden: True   width B: 0
row 1 hidden: False   row 2 hidden: True
```

单测 `write::layout_tests::hidden_rows_and_columns_round_trip`（隐藏列保留宽度、
隐藏行即使没有行高也写出记录）与 `tests::reads_hidden_rows_and_columns_from_the_sample`
（读 Excel 的样本）。

## 27. 工作表保护

两条记录都在工作表子流里，没有新记录类型：

```text
0012 PROTECT   len=2  01 00            1 = 单元格受保护
0013 PASSWORD  len=2  1a cc            口令 "abc" 的哈希（0xCC1A）
```

`PROTECT` 只锁「被标记为锁定」的单元格；未锁定的格子仍然可以编辑。
`PASSWORD` 可以省略（保护但不设口令），Excel 里就是「不设密码」。

```rust
let xfs = [XfSpec::plain(), XfSpec::format("0.00%").unlocked()];
let sheet = SheetData::new("Guard", &cells)
    .with_xfs(&xfs)
    .with_protection("abc");
let bytes = write_workbook(&[sheet]);
```

读侧：`Sheet::protected`、`Sheet::password_hash`。

### 27.1 口令哈希

Excel 的老算法（BIFF8 与 OOXML 的 `protection` 属性同一套）：

```rust
pub fn excel_password_hash(password: &str) -> u16 {
    if password.is_empty() { return 0; }
    let rotate = |hash: u16| ((hash >> 14) & 1) | ((hash << 1) & 0x7FFF);
    let mut hash = 0u16;
    for ch in password.chars().rev() {
        hash = rotate(hash) ^ (ch as u16 & 0x00FF);
    }
    hash = rotate(hash) ^ (password.chars().count() as u16);
    hash ^ 0xCE4B
}
```

旋转是 **15 位**（bit 14 折回 bit 0），不是 16 位 —— 写成 `hash >> 15` 时
"abc" 得不到 `0xCC1A`。实测对照：Excel 2016 用口令 `abc` 保护的
`samples/ms/protected.xls` 写的是 `1a cc`。

### 27.2 锁定位是 flags 的 bit 0

`XF` 的 `flags`（payload 偏移 4）里，Excel 自己的普通单元格写 `0xFFF5`、
样式 XF 写 `0x0001`。用逐位改字节的办法实测（把一份已保护工作簿里那个
单元格的 XF flags 改成下表的每个值，再逐个交给 Excel 打开）：

| flags | Excel 报 `Locked` | 数字格式是否生效 |
|---|---|---|
| `0xFFF1` | True | 是 |
| `0xFFF0` | **False** | 是 |
| `0xFFF5` | True | **否**（`ifmt`/`ifnt` 被忽略） |
| `0x0004` | True | 否 |

⇒ 写入器只拨 **bit 0**（`0xFFF1` 锁定、`0xFFF0` 解锁），bit 2 一律保持为 0。
bit 2 虽然也会让 Excel 认为单元格被锁定，但它同时表示「这条 XF 是样式定义」，
带上它之后数字格式和字体全部退回默认 —— 第一版按 `0xFFF5` 写就踩了这个坑
（`tools/check_styles.ps1` 里 A1 的 `bold=False fmt=通用格式`）。

解锁后的 XF 照样能带数字格式：`samples/written-protected.xls` 的 A2 是
`XfSpec::format("0.00%").unlocked()`，Excel 读回 `Locked=False`、`text=50.00%`。

### 27.3 验证

```text
app: C:\Program Files\Microsoft Office\Root\Office16
sheet: Guard
protected: True   password: [False]
A1 locked: True   A2 locked: False
A2 value: 0.5   A2 format: 0.00%   A2 text: 50.00%
```

单测 `write::style_tests::the_password_hash_matches_excel`、
`write::style_tests::protection_round_trips`、
`tests::reads_protection_from_the_sample`（读 Excel 的 `protected.xls` 得
`password_hash == Some(0xCC1A)`）。

## 28. 文档属性（`SummaryInformation`）

`.xls` 与 `.doc`、`.ppt` 一样，把 `文件 > 属性` 里的元数据放在复合文件的两个属性集
流里（`\x05SummaryInformation` / `\x05DocumentSummaryInformation`），而不是 BIFF 记录。
字节布局与两个坑（结尾 NUL 不止一个、`VT_LPSTR` 与 `VT_LPWSTR` 两种写法）见
`docs/doc.md` §14.17，实现共用 `office-oleps`。

Excel 与 Word 的差别只有一处：Excel 把「工作表数」写进
`DocumentSummaryInformation` 的 `pid 8`（Word 那里是字符数），我们暂时不写这个字段。

```rust
use office_xls::write::{write_workbook_with, SheetData};

let summary = office_oleps::Summary {
    title: "Sales ledger".into(),
    author: "Jamie Yates".into(),
    revision: "3".into(),
    application: "some-office".into(),
    ..office_oleps::Summary::new()
};
let doc_summary = office_oleps::DocSummary {
    company: "Example Ltd".into(),
    manager: "Robin Fox".into(),
    ..office_oleps::DocSummary::default()
};
let bytes = write_workbook_with(&[SheetData::new("Ledger", &cells)],
                                Some(&summary), Some(&doc_summary));
```

读侧是 `Workbook::summary` / `Workbook::doc_summary`（加密工作簿也读得到：属性集在
容器里，从不加密）。

验证方法与 `.doc` 相同：真 Excel 打开后另存（`tools/resave_xls.ps1`，`SaveAs` 的
格式号 `56` = `xlExcel8`），再读回来比对：

```text
$ cargo run -q -p officedump --example meta -- samples/written-xls-metadata.xls
    title="Sales ledger" revision="3" application="some-office"
  doc summary: manager="Robin Fox" company="Example Ltd"

$ powershell -File tools/resave_xls.ps1
app path: C:\Program Files\Microsoft Office\Root\Office16
opened sheets=1 cells=XLS-META-001

$ cargo run -q -p officedump --example meta -- samples/written-xls-metadata.resaved.xls
    title="Sales ledger" revision="3" application="some-office"
  doc summary: manager="Robin Fox" company="Example Ltd"
```

标题、作者、修订号、应用程序、公司、经理全部原样保留；Excel 只补了自己维护的最后
作者与两个时间戳。

## 29. 条件格式（`CondFmt` + `CF` + `DXFN`）

一张表上的条件格式是两条记录：`CondFmt`（0x01B0）说「哪些格子」，`CF`（0x01B1）
说「什么条件、画成什么样」。一个范围可以挂多条规则（`CondFmt.ccf`），所以
`CondFmt` 后面紧跟 `ccf` 条 `CF`。

### 29.1 两条记录的字节

`CondFmt` 22 字节：

| 偏移 | 长度 | 字段 |
| --- | --- | --- |
| 0 | 2 | `ccf`，这个范围上的规则条数 |
| 2 | 2 | `fToughRecalc:1 \| nID:15`（Excel 写 2、3、5……） |
| 4 | 8 | `refBound`：`rwFirst, rwLast, colFirst, colLast`，各 2 字节 |
| 12 | 2 | `cref`，`sqref` 里的范围个数 |
| 14 | 8 × `cref` | `sqref` 的范围，布局同 `refBound` |

`CF` 的开头固定 6 字节，后面是 `DXFN`，最后才是两个公式：

| 偏移 | 长度 | 字段 |
| --- | --- | --- |
| 0 | 1 | `ct`：1 = 单元格值比较，2 = 公式 |
| 1 | 1 | `cp`：1 介于、2 不介于、3 等于、4 不等于、5 大于、6 小于、7 ≥、8 ≤ |
| 2 | 2 | `cce1`，第一个公式的字节数（0 = 没有） |
| 4 | 2 | `cce2`，第二个公式的字节数 |
| 6 | 变长 | `DXFN`，要画成什么样 |
| … | `cce1` | 第一个公式 |
| … | `cce2` | 第二个公式 |

两条规矩，都是踩出来的：

- **公式规则的 `cp` 是 0**，不是 1。Excel 自己的文件里 `ct=2` 的规则 `cp=0`。
- **「介于」必须给两个边界**。只给一个时 Excel 不会读，而是直接拒绝打开整份
  文件（`Workbooks.Open` 抛「无法获取 Workbooks 类的 Open 属性」）。

公式本身和 `.xls` 别处一样是 RPN 词法单元。写出去的引用必须是**相对于范围左上角**
的 `ptgRefN`/`ptgAreaN`：

```text
B1:B6 上写 "A1>30" → 4C 00 00 FF C0 1E 1E 00 0D
                     ptgRefNV, 行偏移 0, 列偏移 -1, ptgInt 30, ptgGT
```

`FF` 是列偏移 `-1` 的低字节 —— `ptgRefN` 的列是**有符号的 8 位**，按无符号读会
把 `A1` 读成 `IV1`（第一版就是这样，读回来公式变成 `IV1>30`）。

### 29.2 `DXFN`：48 位标志 + 六个可选块

`DXFN` 以一个 **6 字节（48 位）**小端标志开头，每个属性一位「忽略」标志，置位表示
「这条规则没改这一项」。六个可选块按固定顺序跟在后面，只有对应的属性位为 0 才出现：

| 位 | 含义 |
| --- | --- |
| 0–20 | 21 个属性的忽略位（对齐、换行、缩进、锁定、隐藏、四边框、对角线、图样、前景/背景色、数字格式……） |
| 21–24 | `unused1` + `reserved1` |
| 25 | `ibitAtrNum` → 跟 4 字节 `DXFNum` |
| 26 | `ibitAtrFnt` → 跟 118 字节 `DXFFntD` |
| 27 | `ibitAtrAlc` → 跟 8 字节 `DXFAlc` |
| 28 | `ibitAtrBdr` → 跟 8 字节 `DXFBdr` |
| 29 | `ibitAtrPat` → 跟 4 字节 `DXFPat` |
| 30 | `ibitAtrProt` → 跟 2 字节 `DXFProt` |
| 31 | `iReadingOrderNinch` |
| 32 | `fIfmtUser` |
| 33 | `unused2` |
| 34 | `fNewBorder` |
| 35–46 | `reserved2` |
| 47 | `fZeroInited` |

三个实际写出的常量（Excel 2016 的样本实测，多置的忽略位没有副作用）：

```text
只有字体   FF FF 3F 84 02 80
只有填充   FF FF 3B A0 02 80
只有边框   FF C3 3F 90 02 80
字体+填充  FF FF 3B A4 02 80      （前两者按位或）
```

`DXFFntD` 118 字节，名字为空时：`cchFont`(1) = 0、**63 字节 `unused1`**、`stxp`(16)、
`icvFore`(4)、`reserved`(4)、`tsNinch`(4)、`fSssNinch`(4)、`fUlsNinch`(4)、
`fBlsNinch`(4)、`unused2`(4)、`ich`(4)、`cch`(4)、`iFnt`(2)。

`stxp` 里是字号 `twpHeight`、`ts`（bit1 斜体、bit7 删除线）、`bls`（700 粗、400 常规）、
`sss`、`uls`（1 单下划线）、`bFamily`、`bCharSet`。

注意 **`unused1` 那 63 字节 Excel 写的是未初始化内存** —— 在 `cfv-bold.xls` 里能读出
`[Content_Types].xml` 的片段。读的时候整段跳过，写的时候写零。

`DXFPat` 4 字节是打包的：

```text
fls = (v >> 10) & 0x3F
icvForeground = (v >> 16) & 0x7F
icvBackground = (v >> 23) & 0x7F
```

**「纯填充色」的 `fls` 是 0、颜色放在 `icvBackground`** —— 不是单元格 XF 里的
「`fls = 1` + 前景色」。这一点照抄 XF 会画出全黑的格子。

`DXFBdr` 8 字节：四个边的样式各 4 位，颜色各 7 位，中间夹两个对角线标志位：

```text
dgLeft:4 dgRight:4 dgTop:4 dgBottom:4
icvLeft:7 icvRight:7 bitDiagDown:1 bitDiagUp:1
icvTop:7 icvBottom:7 icvDiag:7 dgDiag:4 unused:7
```

### 29.3 读与写

```rust
use office_xls::write::{
    BoxBorder, ConditionOperator, ConditionalSpec, Dxf, SheetData, write_workbook,
};

let rules = [
    // 大于 40 的格子：加粗 + 黄底。
    ConditionalSpec::compare(
        (0, 0),
        (5, 0),
        ConditionOperator::Greater,
        "40",
        Dxf::default().bold().background((255, 255, 0)),
    ),
    // 公式为真：红字。
    ConditionalSpec::formula((0, 1), (5, 1), "A1>30", Dxf::default().colour((255, 0, 0))),
    // 介于 1 和 50：细线框。
    ConditionalSpec::between(
        (7, 0),
        (7, 2),
        "1",
        "50",
        Dxf::default().border(BoxBorder::thin_box()),
    ),
];
let sheet = SheetData::new("Conditions", &cells).with_conditional(&rules);
let bytes = write_workbook(&[sheet]);
```

真 Excel 打开后每条规则都在，显示效果也对：

```text
$ powershell -File tools/check_cf.ps1
app path: C:\Program Files\Microsoft Office\Root\Office16
formatConditions=3
cell A1: type=1 operator=5 formula1=[=40] fill=65535 bold=True
cell B1: type=1 operator= formula1=[=A1>30] fill=0 bold=
A5 displayed: interior=65535 bold=True colour=0
B5 displayed: interior=16777215 bold=False colour=255
```

`Interior.Color` 读到的是底色，**要看 `DisplayFormat`** 才是条件格式生效后的样子：
A5 是 50（> 40）所以黄底加粗，B5 是 50（> 30）所以红字。

读回来：

```text
$ cargo run -q -p officedump --example cfread -- samples/ms/condfmt.xls
sheet conditional=3
  range (0,0)..(5,0) rules=1
    CellValue Greater f1=[40] bold=Some(true) italic=Some(false) fill=Some(Fill { pattern: Solid, fore: Some((255, 255, 0)), back: None })
  range (0,1)..(5,1) rules=1
    Formula Between f1=[A1>30] f2=[] bold=None italic=Some(false) colour=Some((255, 0, 0))
  range (7,0)..(7,2) rules=1
    CellValue Between f1=[1] f2=[50] border=true
```

`Dxf` 的每个字段都是 `Option`：`None` 表示「文件没改这一项」，和「明确设成不加粗」
是两回事 —— 读 `tsNinch`/`fBlsNinch` 这些忽略位就是为了区分它们。

### 29.4 不写条件格式的情况

只设数字格式或只设对齐的条件格式，Excel 2010 以后**不会**在 `.xls` 里留下
`CondFmt`/`CF` —— 保存后那两条记录直接消失（要保存得用 `CondFmt12` 的 XML 扩展）。
所以本库只写字体、填充、边框这三类。

单测：`write::tests::conditional_formats_round_trip`、
`write::tests::a_workbook_without_conditions_has_no_condfmt_records`、
`lib::tests::reads_conditional_formats_from_the_sample`、
`lib::tests::reads_a_border_only_condition_from_the_sample`。

## 30. 分组（大纲级别）：`ROW` / `COLINFO` 里的三位

Excel 的「组合」（`数据 → 组合`）没有单独的记录 —— 级别就写在行、列自己的
`ROW` / `COLINFO` 里。位的位置两家不同，照抄一个到另一个会得到一个合法的、
但什么也不显示的文件：

| 记录 | 级别 | 折叠 | 隐藏 |
| --- | --- | --- | --- |
| `ROW.grbit` | 位 0–2 | `0x0010` | `0x0020` |
| `COLINFO.grbit` | 位 8–10 | `0x1000` | `0x0001` |

`ROW.grbit` 的位 8（`0x0100`）Excel 每一行都会置上。少了它，**级别会被整个忽略**
—— 文件不报错，Excel 打开后所有行都是「未分组」。第一版就是这样：字节全对，
Excel 就是不理。

折叠组时 Excel 做两件事：把组里的行置上隐藏位（`0x0020`），再在**组下面那一行**
置折叠位（`0x0010`）。汇总行自己**不在组里**，级别是 0：

```text
$ cargo run -q -p officedump --example rowdump -- samples/ms/grouped.xls
ROW rw=0 grbit=0x0100 miyRw=283     ← 级别 0
ROW rw=1 grbit=0x0121 miyRw=283     ← 级别 1 + 隐藏
ROW rw=2 grbit=0x0122 miyRw=283     ← 级别 2 + 隐藏
ROW rw=3 grbit=0x0122 miyRw=283     ← 级别 2 + 隐藏
ROW rw=4 grbit=0x0110 miyRw=283     ← 汇总行：级别 0 + 折叠
COLINFO 1-2 grbit=0x0100 coldx=2340 ← 级别 1，整段一次写
```

注意 `COLINFO` 可以是**一段列**（`colFirst`–`colLast`），而 `ROW` 只能一行一条。
读取时要把这一段展开，否则 `B:C` 只会读出一列。

### 30.1 写分组

```rust
use office_xls::write::{Layout, SheetData, write_with_layout};

let layout = Layout::default()
    .group_rows(1, 3, 1)      // 第 2–4 行，一级
    .group_rows(2, 3, 2)      // 第 3–4 行，二级（可以嵌套）
    .collapse_rows(1, 3)      // 把这一组折叠起来：隐藏这三行，第 5 行标记折叠
    .group_columns(1, 2, 1);  // B:C 一级
let bytes = write_with_layout("Grouped", &cells, &[], &layout);
```

`group_rows` / `group_columns` 取闭区间、级别 1–7；`collapse_rows` /
`collapse_columns` 负责隐藏与汇总行标记；只想标记而不隐藏，用
`collapse_row(row)` / `collapse_column(col)`。

真 Excel 读回来与它自己存的样本逐行相同（`OutlineLevel` 是「级别 + 1」，
未分组的行列读作 1）：

```text
$ powershell -File tools/check_group.ps1
app path: C:\Program Files\Microsoft Office\Root\Office16
row 1: level=1 hidden=False
row 2: level=2 hidden=True
row 3: level=3 hidden=True
row 4: level=3 hidden=True
row 5: level=1 hidden=False
col 1: level=1 hidden=False
col 2: level=2 hidden=False
col 3: level=2 hidden=False
col 4: level=1 hidden=False
```

读侧在 `Sheet::furniture` 上：

```rust
let f = &workbook.sheets[0].furniture;
assert_eq!(f.outlined_rows, vec![(1, 1, false), (2, 2, false), (3, 2, false), (4, 0, true)]);
assert_eq!(f.hidden_rows, vec![1, 2, 3]);
```

顺带修了一个读侧的错：`COLINFO` 的 `grbit` 在偏移 **8**（6 是 `ixfe`）。原来读 6，
只要某个列默认 `xf` 的最低位是 1，那一列就被当成「隐藏」—— 写出的文件自己也踩中，
只是隐藏位恰好也是 1 才没露馅。

单测：`write::layout_tests::outline_levels_round_trip`、
`lib::tests::reads_the_outline_of_the_sample`（读 `samples/ms/grouped.xls`）。

## 31. 工作表视图：网格线、行列标题、分级符号、缩放

这些都是「窗口」的事，全部在 `WINDOW2`（记录号 **`0x023E`**，不是 `0x0023`）里：

| 位 | 含义 |
| --- | --- |
| `0x0002` | 显示网格线 |
| `0x0004` | 显示行号与列标 |
| `0x0008` | 冻结窗格 |
| `0x0080` | 显示分级符号（就是 §30 组合出来的 `+`/`-`） |
| `0x0100` | 冻结时不再切分 |

一张空白表的 `grbit` 是 `0x06B6` —— 三个「显示」位都是**默认开着**的，所以关掉
某个视图元素等于把它对应的位**清掉**：

```text
$ cargo run -q -p officedump --example streamhex -- samples/ms/view-plain.xls | grep 023e
023e  18  b6 06 00 00 00 00 40 00 00 00 00 00 00 00 00 00 00 00
$ ... samples/ms/view-nogrid.xls   → b4 06   （网格线）
$ ... samples/ms/view-nohead.xls   → b2 06   （行列标题）
$ ... samples/ms/view-nooutline.xls→ 36 06   （分级符号）
```

缩放不在 `grbit` 里：`WINDOW2` 的偏移 **12**（`wScaleNormal`）放百分比，同时在
工作表里再写一条 `Scl`（`0x00A0`，`num` / `den` 两个 u16，125% 写 `05 00 04 00`）。
两处都要写 —— Excel 自己两处都写，只写 `Scl` 时窗口仍是 100%。

```rust
use office_xls::write::{Layout, write_with_layout};

let layout = Layout::default()
    .gridlines(false)
    .headings(false)
    .outline_symbols(false)
    .zoom(125);
```

真 Excel 读回：

```text
$ powershell -File tools/check_view.ps1
app path: C:\Program Files\Microsoft Office\Root\Office16
gridlines=False headings=False outline=False zoom=125
```

读侧挂在 `Sheet::furniture` 上（没写这两条的旧文件读回默认值 开/开/开/100）：

```rust
let f = &workbook.sheets[0].furniture;
assert!(!f.gridlines && !f.headings && !f.outline_symbols);
assert_eq!(f.zoom, 125);
```

单测：`write::layout_tests::the_sheet_view_round_trips`、
`lib::tests::reads_the_sheet_view_of_the_sample`（读 `samples/ms/view-nogrid.xls`）。

## 32. 批注（`NOTE` + `OBJ` + `TXO` + Escher 的批注框）

单元格批注藏在三个互不相邻的地方：`NOTE` 记录把单元格和对象号绑起来，
`TXO` 加两条 `CONTINUE` 存文字，真正画出来的那个框在 `MSODRAWING` 的
Escher 树里。写侧 `SheetData::with_comments(&[CommentSpec])`，读侧
`Sheet::comments`。

```rust
use office_xls::write::{write_workbook, Cell, CellValue, CommentSpec, SheetData};

let cells = [
    Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("remark target".into()) },
    Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("second target".into()) },
];
let notes = [
    CommentSpec::new(0, 0, "first remark").author("bob"),
    CommentSpec::new(1, 0, "second remark\nline two").author("amy"),
];
let sheet = SheetData::new("Notes", &cells).with_comments(&notes);
std::fs::write("notes.xls", write_workbook(&[sheet])).unwrap();
```

### 32.1 记录顺序

工作表子流里，批注全部排在单元格之后、`WINDOW2` 之前：

```text
00EC  MSODRAWING     整棵绘图的前半（DgContainer + 根 sp + 第一个框）
005D  OBJ            第一个框的对象头
00EC  MSODRAWING     第一个框的 F00D（空 ClientTextbox）
01B6  TXO            文字块的坐标与长度
003C  CONTINUE       文字（首字节 0x00 表示单字节，0x01 表示 UTF-16）
003C  CONTINUE       字体 run 串
00EC  MSODRAWING     第二个框
005D  OBJ
00EC  MSODRAWING     F00D
01B6  TXO
003C  CONTINUE
003C  CONTINUE
001C  NOTE           所有批注的绑定，排在最后
001C  NOTE
```

`NOTE` 15 字节（作者 `bob`）：`rw 00 00 | col 00 00 | grbit 00 00 | idObj 01 00 |
cchAuthor 03 00 | 00 | 62 6f 62 | 00`。`idObj` 必须等于对应 `OBJ` 里的 `id`，
两者对不上 Excel 直接判文件损坏。

### 32.2 那个必须照抄的「F00D 拆出去」

**这是整件事唯一的难点。** Excel 的容器长度把每个框算成 **158 字节**
（含结尾 8 字节的 `F00D`），但装它的 `MSODRAWING` 记录只写 **150 字节**
—— 那 8 字节的 `F00D` 被单独写成一条 `MSODRAWING`，紧跟在框的 `OBJ`
后面。于是：

```text
F002 len 388 = 16 (F008) + 8 (F003 头) + 364
F003 len 364 = 48 (根 sp) + 158 + 158
F004 len 150 = 142 字节的实际内容 + 8（拆出去的 F00D）
```

框记录里实际只放了 142 字节，长度字段却写 150。**只按实际字节数写长度，
Excel 一律报「文件内容有一些问题」**；把 `F00D` 补回框里（长度也自洽）
同样被拒 —— 必须一模一样地「长度多算 8、字节少写 8、F00D 独立成记录」。

Escher 树的形状（两个批注）：

```text
F002 DgContainer
  F008 (FDG: shapes=3, spidMax=0x402)
  F003 SpgrContainer
    F004 根 sp   (F009 16 字节零 + F00A spid 0x400, flags 5)
    F004 框 #1   (F00A spid 0x401 flags 0x0A00 + F00B 84 字节属性 + F010 锚点 + F011)
    F004 框 #2   (F00A spid 0x402 flags 0x0A00 + F00B + F010 + F011)
```

`F010` 锚点 18 字节，九个 `u16`：`flags=3`、`colL=col+1`、`dxL=120`、
`rwT=row`、`dyT=16`、`colR=col+2`、`dxR=952`、`rwB=row+4`、`dyB=101`。
`F00B` 的 84 字节属性表照抄 Excel：前 8 字节 `80 00 ?? ?? ?? ?? 8B 00`，中间那四个
字节在 Excel 自己的文件里逐形状不同（随机 id），写常量也被接受。

工作簿级的 `MSODRAWINGGROUP`（`00EB`，在 globals 里、`SST` 之前）只有**一个簇**：

```text
F000
  F006 FDGG: spidMax=0x400+shapes, 2, shapes, 1, 1, shapes
  F00B (18 字节组属性)
  F11E (16 字节, ver 0 **inst 4**)
```

`F11E` 的 instance 必须是 4，写成 0 会被拒。`cSpidCur` 恒为 2（Excel 的固定值）。

### 32.3 `TXO` 与字体 run

`TXO` 18 字节：`grbit 0x0212 | rot 0 | 6 字节零 | cchText | cbRuns | 4 字节零`。
文字用单字节还是 UTF-16 由 `CONTINUE` 的首字节决定（`0x00` / `0x01`），
非 ASCII 文本自动转成 UTF-16。

字体 run 每条 8 字节：`ich (2) | ifnt (2) | 4 字节未初始化`。
**`ifnt` 写的是真实 `FONT` 记录号**：`samples/ms/comment-boxes.xls`（Excel 自己
写的四条无样式批注）的 run 表是 `(0, 22) (cch, 23)`——第 22/23 条 `FONT` 正是
批注框自带的那两个面子（宋体 9 磅、等线 9 磅），真正的垃圾在后面那 4 个未初始
化字节里（`0x7FFD`、`0x40`……逐形状不同）。Excel 会在 `cch` 处补一条「回到原
面孔」的收尾 run，它不覆盖任何字符。

> **踩过的坑**：早先把未初始化字段当成了 `ifnt`，以为无样式批注写的是
> `(0, 0x7FFD)`（「用框自己的字体」），写入器照抄——**Excel 直接判整份文件
> 损坏**，而 `samples/written-notes.xls` 的 churn 被「提交前 checkout 掉」的
> 规矩挡在了门外，§32.4 的验证又跑的是旧样本，回归一直没人发现。
> 教训：`0x7FFD` 只能出现在未初始化字节里；`ifnt` 一律写真实记录号，读侧则把
> `ich >= cch` 的收尾 run 跳过。

`ifnt` 从 **1** 开始数 `FONT` 记录（和单元格的 `ifnt` 从 0 开始不同），
这一点用 Excel 自己写的文件对过：`tools/boldnote.xls`
（`Characters(1,5).Font.Size = 14`、`Characters(7,4).Font.Bold = $true`）的 run 表是
`(0, 0x17) (5, 0x16) (6, 0x18) (10, 0x16) (15, 0x17)`，第 22 条 `FONT` 正好是
`h=180 opts=0001 icv=81 [宋体]`——即 `ifnt = 记录序号`。

### 32.4 真 Excel 读回

```text
$ powershell -File tools/check_note_xls.ps1 -Path samples/written-notes.xls
app path: C:\Program Files\Microsoft Office\Root\Office16
comment @ A1: author=[bob] text=[first remark] shape=93.42857x53.57143
comment @ A2: author=[amy] text=[second remark|line two] shape=93.42857x53.57143
comments=2 shapes=2
```

（`text` 里的 `|` 是脚本把换行符换掉的显示。）

读侧：

```rust
let sheet = &workbook.sheets[0];
assert_eq!(sheet.comments[0].author, "bob");
assert_eq!(sheet.comments[0].text, "first remark");
```

单测：`write::tests::{comments_round_trip, a_sheet_without_comments_has_no_note_records}`、
`lib::tests::reads_comments_from_the_excel_sample`（读 `samples/ms/xlsnote.xls`）。

### 32.5 写带样式的批注

`CommentSpec::styled(&runs)` 收一串 `(ich, Font)`，`ich` 是批注文字里的字符
下标（UTF-16 计数），每个 run 的字体按 `ifnt` 写成 1 起的 `FONT` 记录号：

```rust
let bold = Font { bold: true, size: 14.0, name: "Arial".into(), ..Font::default_face() };
let red = Font { size: 12.0, colour: Some((0xFF, 0, 0)), colour_index: 10, ..bold.clone() };
let runs = [(0u16, bold), (6, red), (17, Font::default_face())];
let notes = [CommentSpec::new(0, 2, "plain BOLD red tail").author("me").styled(&runs)];
let xls = write_workbook(&[SheetData::new("Notes", &cells).with_comments(&notes)]);
```

两个坑：

1. **批注的字体也要进 `FONT` 表**。run 只是指名，写字时必须先把这些面子推进
   工作簿的 `fonts`，否则 `ifnt` 指到的是别人的面（`write_workbook_with` 里
   `label_ifmts` 那段之后就做了这件事）。
2. **`ifnt` 是 1 起的记录号，不是 `BASE_FONTS + FONT_PAIR * i + 1` 那套
   单元格偏移**。按单元格那套写，Excel 会把整条批注画成默认字体——这正是
   第一版的症状（19 个字符全是 `size=10 bold=False`）。

真 Excel 读回（`tools/check_note_style.ps1`，逐字符）：

```text
$ powershell -File tools/check_note_style.ps1
comment @ A1 author=[bob] len=19
  ch1 'p' bold=True italic=False size=14 colour=#000000 name=Arial
  ...
  ch7 'B' bold=True italic=False size=12 colour=#0000ff name=Arial
  ...
  ch18 'i' bold=True italic=False size=10 colour=#000000 name=Arial
```

（`#0000ff` 是 COM 的 BGR 打包值，实际是红色。）

单测：`write::a_note_keeps_the_font_of_each_run`、
集成 `crates/officedump/tests/formats.rs::xls_comment_styles_read_and_write`
（读 `samples/written-note-style.xls`）。

### 32.6 批注框的位置与大小

批注框的几何全在它 `SpContainer` 的 `F010` 锚点里（18 字节，九个 `u16`）：
`flags=3 | colL dxL | rowT dyT | colR dxR | rowB dyB`。四个角各是
「哪一列/行 + 格内偏移」，实测（`tools/tmp_cmt.ps1` 造默认/移动/缩放/both 四份、
`tools/tmp_cmt2.ps1` 把 B 列加宽到 150 磅再对拍）：

* **横向偏移的单位是列宽的 1/1024**。默认框 `dxL=120`：COM 读回 `Left = 1×54.86 +
  120/1024×54.86 = 61.29` 磅，与 `Shape.Left` 分毫不差；把 B 列加宽后偏移跟着新列宽
  走，绝对单位（twips、1/256 列）的假设全部对不上。
* **纵向偏移的单位是行高的 1/256**。`dyT=16` → `Top = 16/256×行高`，四份样本同解。
* 新鲜批注的默认框 Excel 写的是 `colL=col+1, dxL=120, rowT=row, dyT=16,
  colR=col+2, dxR=952, rowB=row+4, dyB=101`——约 1.8 列宽、4.4 行高。

写侧 `CommentSpec::anchored(from, to)` 收两个 `(行, 列)` 角，角落**正好落在单元格
边上**（偏移写 0）；不给就是上面那个 Excel 默认框，字节不变：

```rust
let notes = [
    CommentSpec::new(1, 1, "default box").author("me"),
    CommentSpec::new(1, 1, "wide box elsewhere").anchored((0, 3), (6, 8)),
    CommentSpec::new(1, 1, "tall box").anchored((9, 0), (14, 2)),
];
```

读侧 `Comment::at` / `Comment::to` 给出框的两个角所在的 `(行, 列)`（格内偏移舍去，
与图片框 `Picture::at/to` 同一口径）。配对靠顺序：每条批注的 `MSODRAWING` 块（含
`F00A` instance `0x0CA` 的框）紧跟它的 `OBJ`，`OBJ` 的 `ot=0x19` + id 就是 `NOTE`
用的那个 id——锚点先挂起，见到 `OBJ` 再认领。

真 Excel 2016 读回 `samples/written-note-box.xls`（`tools/check_note_box.ps1`；
`col=51.43` 磅、`row=12.43` 磅）：

```text
B2: left=108.86 top=13.29 w=93.43  h=53.57  text=[default box]
D1: left=154.29 top=0     w=257.14 h=74.57  text=[wide box elsewhere]
A10: left=0     top=111.86 w=102.86 h=62.14  text=[tall box]
```

`D1` 的 `left=154.29 = 3×51.43`、`w=257.14 = 5×51.43`——角落精确落在格线上。

单测：`write::a_comment_box_can_be_anchored`（两种锚定 + 默认框往返）、
`lib::tests::reads_the_comment_boxes_excel_anchored`（读
`samples/ms/comment-boxes.xls`，四个框的角逐一核对）。

## 33. 图表：按记录布局算出来

图表不是「几条记录」能拼出来的：Excel 2016 写一份折线图会在子流里放近九千
字节，其中一大半是带 XML 的 2007 扩展记录（`0x08A4`/`0x08A5`/`0x08A6` …）。
这些记录 Excel 并不需要（剥掉后类型、标题、系列名、数据照样读得回来，文件
小 80%），所以写入器不留任何 donor 快照：`chart_substream()` 直接按 kind 拼
出子流，每一段的字节是 `write.rs` 里的 `CHART_*` 常量数组。

### 33.1 布局是实测出来的

早先的版本把 Excel 写出的子流剪成 `crates/office-xls/templates/chart-*.bin`，
再在模板上改引用和文字。模板文件已经删掉了，但**记录布局仍然来自 donor 的实测**：
`tools/` 里的一次性脚本用 COM 造 donor（sheet `Data`、A1 `Month`、B1 `Sales`、
A2:B7 六行数据、一张嵌入图表），`officedump` 的 `xlsrecs` example 把子流逐条
导出（kind、长度、字节），常量就照这份清单抄。要重建 donor 可以用
`AddChart2`/`ChartType` 造同名文件。

子流的骨架每种图都相同（只有个别记录分 kind）：

| 段 | 记录 |
| --- | --- |
| 头 | `0x0809`(`BOF dt=0x0020`) `0x0014` `0x0015` `0x0083` `0x0084` `0x0026` `0x0027` `0x0028` `0x0029` `0x00A1` `0x0033` `0x0012` `0x00EC` |
| 图表区 | `0x1001` `0x1002` `0x1033` `0x00A0` `0x1064` `0x1032` `0x1033` `0x1007` `0x100A` `0x1034` |
| 系列 | `0x1003` … `0x1051`(值) `0x1051`(类别) `0x1051`(结束) `0x1006` `0x1033` `0x105F` `0x1007` `0x100A` `0x100B` [`0x1066`] `0x1009` [`0x100C`] `0x1034` `0x1045` |
| 两根轴 | `0x1044` `0x1024` `0x1025` `0x1033` `0x104F` `0x1026` `0x1051` `0x1034` ×2，`0x1046` `0x1041` `0x1033` `0x104F` `0x101D` … |
| 图例 | `0x1015` `0x1033` `0x104F` `0x1025` `0x1033` …（只有 `.legend()`） |
| 绘图区/标题 | `0x1025` `0x1033` `0x104F` `0x1026` `0x1051` `0x100D` … `0x1027` |
| 缓存 | `0x0200` `0x1065`×3 `0x000A`（自带数据时是真的 `DataFormat` 组） |

`0x1007` 是「线/文字格式」，`0x100A` 是「填充 + 字体」，两者成对出现；`0x1066`
是系列的属性包（`FOPT`），折线图不带它。折线图和雷达图的「系列默认」是另一组
值（`CHART_TEXT_HEAD_LINE`/`CHART_FONT_LINE`/`CHART_AXES_INFO_LINE`）：填上
别的面板那组，Excel 会把折线图读成 `xlLineMarkers`（`type=65` 而不是 `4`）。

### 33.2 写侧填哪几处

布局是死的，变的是这几处：

| 记录 | 位置 | 写成 |
| --- | --- | --- |
| `0x1003`（`Chart`） | `body[0]` | `0x03` 带类别缓存、`0x01` 只有值 |
| `0x1003` | `body[4..6]` / `body[6..8]` | 类别数 / 点数 |
| `0x1051`（`body[0] == 0x01`） | 尾部 `Ref8U` | 值范围 |
| `0x1051`（`body[0] == 0x02`） | 尾部 `Ref8U` | 类别范围；没有类别时是 8 字节占位 |
| `0x1051`（`body[0] == 0x00`，8 字节） | 整条 | 标签的 `ifmt`（`chart_format_link`）；无格式时是 `00 01 00 00 00 00 00 00` |
| `0x100D`（`SeriesText`） | 第 1 条 / 第 2 条 | 系列名 / 图表标题 |
| `0x1001`/`0x1002` | 刻度字段 | `.axis(min, max, major)`，同时清掉「自动」位 |
| `0x0200` + 缓存 | 整组 | `.inline_values(...)` 时换成真的 `DataFormat` 组 |

`Ref8U` 的字段序是 `rwFirst, rwLast, colFirst, colLast`（0 基），和 `.xls`
里别处的 `Ref8U` 一致；文本是 `00 00 | cch | 01 | UTF-16`。

### 33.3 工作表这半边

Excel 的图表工作表**没有自己的 `WINDOW2` 与 `EOF`**：`Obj` 之后直接就是图表的
`BOF dt=0x0020`，图表子流里那个 `EOF` 兼作两条子流的收尾。往中间插
`0x023E`+`0x000A` 会让 Excel 报「Office 检测到文件内容有一些问题」。
`Obj` 的 `ftCmo.id` 从 1 开始，一张图表一个。

### 33.4 两个不在图表记录里的前提

这两条不在子流里、但少一条 Excel 就不收（或收下后显示错）：

1. **`FONT` 表要够长。** 图表的记录里带着字体索引，我们的
   表只有四个基础字体，索引越界时 Excel 直接判文件损坏。有图表时把 `FONT`
   补齐到 `CHART_FONT_SLOTS`（24）条，多出来的用第一张脸复制。
2. **`SUPBOOK` + `EXTERNSHEET` 要有。** 系列的点通过 `ixti` 解析到工作表；
   没有这张表，文件能打开、图表也在，但**每个点都是 0**（真 Excel 实测：
   `values=[0,0,0,0,0,0]`）。这和打印区域的 `ptgArea3d` 是同一张表。

### 33.5 用法

```rust
use office_xls::write::{ChartKind, ChartSpec, SheetData, write_workbook};

let charts = [ChartSpec::new(ChartKind::Line, (1, 6, 1, 1), (8, 0))
    .title("WRITER-CHART")
    .series("Sales")];
let sheet = SheetData::new("Data", &cells).with_charts(&charts);
let bytes = write_workbook(&[sheet]);
```

`ChartSpec::new(kind, values, at)`：`values` 是 `(rwFirst, rwLast, colFirst,
colLast)`，`at` 是图表框左上角所在的 `(行, 列)`；`.span(cols, rows)` 改大小
（默认 8 列 × 16 行），`.categories(first, last, col)` 给类别轴。

### 33.6 真 Excel 读回

```text
$ powershell -File tools/check_chart.ps1 -Path samples/written-chart.xls
app path: C:\Program Files\Microsoft Office\Root\Office16
sheets=1 chartsheets=0
chartobjects=1
chart 1: type=4 hastitle=True
  title=[WRITER-CHART]
  series=1
  series 1: name=[Sales] values=[10,20,30,40,50,60] cats=[Jan,Feb,Mar,Apr,May,Jun]
```

`cats=` 是 `SeriesCollection().XValues`：第一块图表用 `ChartSpec::categories`
把类别指到 `A2:A7`，第二块没给，Excel 就自己编 1…6（见 §33.9）。

八种类型都验过：`type=4`（折线）、`51`（柱形）、`57`（条形）、`5`（饼）、`1`
（面积）、`-4120`（圆环）、`-4169`（散点）、`81`（雷达），标题、系列名、数值
全部正确。再按「八种图 × 无图例 / 图例 / 标签 / 图例+标签」扫了 32 份（各一张
图、六个点）：类型全部对得上，`HasLegend` 与 `ShowValue` 跟着 `.legend()` /
`.labels()` 开关，带 `.label_format("0.0%")` 的标签读回 `0.0%`，文件都能正常
打开（没有「检测到文件中的问题」）。

### 33.7 一张工作表放多张图表

Excel 不会把所有框塞进同一条 `MSODRAWING`。它的排法是：

```text
00EC(192)   group + 第一个框，但 F002/F003 的长度按「所有框」声明
005D        Obj 1
0809 dt=20  图表 1 的子流 … EOF
00EC(112)   第二个框（单独一条记录）
005D        Obj 2
0809 dt=20  图表 2 的子流 … EOF
023E … 000A 工作表的收尾（WINDOW2、SELECTION、EOF），只在最后出现一次
```

关键在于第一条容器**声明**的长度（`F002 = 24 + 48 + 112×n`）比它实际带的
字节多：多出来的部分就是后面的框。写成一个容器时 Excel 不报错，但只画第一
张图；把每个框都塞进第一个容器、长度又不留余量，则直接判文件损坏。

还有一处容易踩：图表子流的 `EOF` **之后**还跟着工作表的收尾记录
（`WINDOW2`/`SELECTION`/`EOF`）。一张图时它正好收尾，两张图时它会把第二
个框和图表挡在外面，所以要按 `EOF` 把子流切成两段：前段属于图表，后段等所
有图表写完再补一次。

真 Excel 读回两张（折线 + 柱形，同一份数据）：

```text
chartobjects=2
chart 1: type=4 hastitle=True
  title=[WRITER-CHART]
  series 1: name=[Sales] values=[10,20,30,40,50,60] cats=[Jan,Feb,Mar,Apr,May,Jun]
chart 2: type=51 hastitle=True
  title=[WRITER-SECOND]
  series 1: name=[Sales] values=[10,20,30,40,50,60] cats=[1,2,3,4,5,6]
```

### 33.8 读侧怎么区分标题和系列名

`0x100D`（`SeriesText`）既可能是图表标题、轴标题，也可能是系列名。原先按
「前一条 `0x1051` 的长度 > 8 就是系列名」判断，这在 Excel 样本上成立、在我
们自己写出的文件上却反了（系列名 8 字节）——于是 `WRITER-CHART` 读成了
`Sales`。

可用的判据是**文本框**：标题与轴标题是绘图对象，前面有一条 `0x104F`；系列
名没有。所以「`100D` 之前最近一条 `104F`」就是标题/轴标题，否则是系列名；
标题再按 `Begin`/`End` 深度与轴标题分开。

单测：`write::style_tests::{a_chart_brings_a_drawing_group_a_frame_and_its_substream,
two_charts_get_two_frames_and_two_substreams, a_workbook_without_a_chart_has_no_drawing_group}`、
`lib::tests::reads_two_charts_from_the_written_sample`。

### 33.9 读侧的数据引用

图表指向单元格区域的记录也是 `0x1051`（和 `SeriesText` 的描述符同一个编号），
靠首字节分身份：

| `body[0]` | 长度 | 含义 |
|---|---|---|
| `0x01` | 19 | 数值区域 |
| `0x02` | 19 | 类别区域 |
| `0x00` | 8 | 系列名描述符（没有区域） |
| `0x02` | **8** | 「类别就是 1、2、3…」，同样没有区域 |

前 3 个字节之后是 10 字节的头，**末尾 8 字节是 `Ref8U`**，字段顺序是
`rwFirst, rwLast, colFirst, colLast`（都 0 基）——注意行在列**前**，写成
`rw, col, rw, col` 会把 `B2:B7` 读成 `G2:B2`（这次就踩了）。

所以「长度 > 8」是判断有没有区域的前提：8 字节那条是「自动编号」，别拿它的
尾 8 字节当 `Ref8U`。

```rust
let chart = &wb.charts[0];
assert_eq!(chart.values.unwrap().a1(), "B2:B7");       // 数值
assert_eq!(chart.categories.unwrap().a1(), "A2:A7");   // 类别
```

真 Excel 的样本 `samples/ms/chart.xls` 读出来是 `data=B2:B4 cats=A2:A4`，与
工作表里的数据逐格对得上；我们自己写出的文件给类别时是 `cats=A2:A7`，不给时
`categories == None`（Excel 里显示 1…6）。

单测：`lib::tests::reads_a_chart_cell_links_from_the_excel_sample`、
`write::style_tests::a_chart_round_trips_its_cell_ranges`。

### 33.10 图例与数据标签

读侧的「有没有」是两个布尔（`Chart.legend` / `Chart.data_labels`）——同一 donor
出两张只差 `HasLegend` / `SeriesCollection(1).HasDataLabels` 的图，记录集合
相减只剩两条：

| 记录 | 出现条件 |
|---|---|
| `0x1015` `Legend` | `HasLegend = $true` |
| `0x100C` `DataLabels` | 系列带数据标签 |

#### 图例位置：文件里没有这个字段

`Legend.Position` 是 COM 的枚举（`xlTop`/`xlLeft`…，读回来还有 `-4161` 这种
「自定义」值），但**图表子流里没有任何一处单独存位置**。位置是**几何**推出来
的：`Legend`（`0x1015`）的 20 字节以文本对象的框 `x, y, dx, dy` 开头（单位是
图区宽高的 1/4000），`ChartArea` 的框在 `0x1041`（`u16` 标志 + 同样四个数，
`dx/dy` 是相对自身 `x/y` 的**宽高**）。**按图例框落在图区框的哪一边切**就是
预设位置：

```rust
Chart::legend_pos  // Option<LegendPos>，LegendPos::{Bottom,Corner,Top,Right,Left}
LegendPos::classify(area, legend)  // [x, y, dx, dy] 各 4 个 i32
```

规则：整块在图区顶边之上时，框的中点在图区中点右侧判 `Corner`、否则判 `Top`；
整块在图区底边之下判 `Bottom`；`x` 从图区左边之外起判 `Left`（压进图区也算，
图例比图区还宽时常见）；`x` 从图区右边之外起判 `Right`；其余落在图区内部的
（只有「顶置但框压到绘图区」会发生）按 `y` 判 `Top`/`Right`。

坐标空间是 **`0..4000` 的归一化值，不是十分之一磅**：IDA 里写 `0x1015` 的
`sub_1407BF250` 算的是 `MulDiv(x_dev - origin, 4000, width_dev)`，`y` 方向用
`height_dev` 各归一一次——所以同一个物理尺寸在横竖两个轴上的数值不同。
写入器按 `4000 ≈ 10 × 400pt` 换算（`dx = 磅 × 10`），对默认宽度的图表对象误差
不到 2%；贴边的三侧按 `4000 - dx - 33` / `33` 落位，实测 Excel 画到
`x = 362.0`（它自己算 `363.1`）。

这条判据在 `samples/ms/chart-legends.xls`（Excel 用
`$ch.Legend.Position = -4107 / 2 / -4160 / -4131 / -4152` 建的五张图 + 一张默认
图）上 6/6 命中，判出来的名字就是图标题里的 `LEG-<position>`；`samples/ms/charts.xls`
的五张图、我们自己写出的文件也都是 `Right`。

另一个「像是位置」的字段是 `0x089D`（60 字节的 `FrtHeaderOld`）里的
`ordinal`：Excel 2016 给 `Corner`/`Top`/`Right`/`Left` 分别写 2/4/6/8，而
`Bottom` 写 0——**和无关记录里的 0 撞车**，所以它只能当兜底：只有当图例记录在、
图区框不在时才用它，否则一律 `Right`（写入器只在 `legend_at()` 显式指定时才写这一条）。
README 以前写的「不读图例位置」到此为止。

写侧画图例：`ChartSpec::legend()`。图例块不能只插一条 `0x1015`：

```
1015 | 1033 | 104F | 1025 | 1033 | 104F | 1026 | 1051(8) | 1034 | 1032 00 00 02 00
```

它的收尾 `1034` 与绘图区（`1033` 开、`1034` 收）交错，只插一条 `0x1015` 时
Excel 接受、`HasLegend` 也回 `True`，但一个条目也没有（空框）。所以有图例时
整块写出（`0x1015` 矩形、`0x104F` 框、`0x1025` 内框、收尾 `0x1034`、`0x1032`、
`0x089D`）；矩形和框按位置算（`chart_legend()`），默认右边、饼图与圆环图在
角落，`ChartSpec::legend_at()` 可以换（见下）。

带图例时**文本对象仍是两条**，顺序不变：系列名（无文本框）在前、图表标题
（有 `104F` 文本框）在后——图例里的条目文字直接取系列名，不是第三条 `100D`。
所以写入器「第 1 条系列名、第 2 条标题」的换文本规则不用改。

真 Excel 2016 读回 `samples/written-chart.xls` 第二张图：
`haslegend=True legendentries=1 axis=[0..70/10]`，与 Excel 自己写的 donor
（`count=1`）一致；`LegendEntry.Name` 在两边都读回空串（Excel 不在那里求值），
所以条目名是借系列名文本验证的。

**图例位置能写：五个位置都画得对，但只有上、下两个预设被 Excel 认账**。
`ChartSpec::legend_at(LegendPos::Top)` 之后，写入器把框摆到预设位置，并补一条
`0x089D`（第 16 字节的 ordinal：下 0、角 2、上 4、右 6、左 8）。真 Excel 2016
读回五张柱形图（各一个位置）：

| 位置 | 读回 `Legend.Position` | `Legend.Left/Top` |
|---|---|---|
| 上 | `-4160`（`xlTop`） | `182.4 / 22.5` |
| 下 | `-4107`（`xlBottom`） | `182.4 / 172.7` |
| 右 | `-4161`（自定义） | `362.0 / 83.4` |
| 左 | `-4161`（自定义） | `-0.1 / 83.4` |
| 角 | `-4161`（自定义） | `362.0 / 2.4` |

上、下两个预设 Excel 只看几何就认：框必须是那种**零宽**矩形
（`x, ay-107, 0, 124`）配一条 6 单位高的框线（`x-3, ay-107, 0, 6`），高度差几个
单位、宽度不是零都不认。右、左、角只能把框**摆对**——Excel 原样按我们的框画，
`Legend.Left/Top` 就落在图区右侧/左侧/上角——但 `Position` 仍回 `-4161`。

这三个为什么读不回预设，这一轮查清了：**Excel 每次打开都会重算布局，然后拿
文件里的缓存跟它自己算的逐字节比对，容差是 0**；相等才报预设，差一个单位就
回自定义。实测（都在 Excel 2016 自己的 `written-chart.xls` 存档上做，它读回
`-4152`，矩形 `3593, 2040, 377, 313`、框 `3593, 2041, 38, 15`、`0x089D` 的 u12
`0x098A`）：

| 只改一处 | 读回 |
|---|---|
| 矩形平移 53 单位（5.3 点，`3593→3540`），框同步 | `-4161` |
| 只动框（`3593→3613`），矩形不动 | `-4161` |
| 只动框的 `dy`（`2041→2051`），矩形不动 | `-4161` |
| 矩形高度 `313→320`，框不动 | `-4161` |
| `0x1002` 图表框 `412.29×199.25` → 我们常量里的 `320.57×200.57` | `-4161` |
| `0x089D` 的 u12 `0x098A→0x1234`，ordinal 仍是 6 | `-4161` |
| `0x089D` 的 ordinal `6→4`，矩形仍是最初那套 | `-4160`（且 Excel 把图例搬到顶部 `183.9/22.5`） |

最后一行是关键：**位置本身由 ordinal 说了算**，Excel 会照着它重新摆；但「报不报
预设」看的是整份缓存对不对。u12 也不是常量：一条 `Sales` 的图写 `0x098A`，三系列
那张写 `0x0B32`——它是对整份布局算出来的校验和（见下面 CrtLayout12 那段）。

那族 FRT 缓存（`0x0852`/`0x0853`/`0x089E`/`0x08A5`/`0x08A7`/`0x089C`）反而
**不是**必需的：在 Excel 那份文件里把它们分批删光，读回仍是 `-4152`。所以以前的
「要补 globals 的 `FONT`/`FORMAT`/`XF` 才能写位置」这个判断不成立——globals 只
影响那族记录能不能被接受，而位置判据根本不在那里。

反过来也验证了同一件事：把 Excel 那族记录（`0x0850`/`0x0852`/`0x0853`/`0x0856`/
`0x0867`/`0x088B`/`0x089C`/两条 `0x089D`/`0x089E`/`0x08A5`/`0x08A7`）原样抄进我们
的子流、矩形/框/校验和全换成 Excel 的，读回还是 `-4161`——我们其余那些布局记录
（`0x1007`/`0x1021`/`0x1025`/`0x1026`/`0x1041`…）是 donor 的常量，跟 Excel 算出来的
对不上，一比对就露。

结论：要让右、左、角也读回预设，等于把 Excel 的图表布局算法照抄一遍（图表对象
在单元格上吸附后的真实尺寸、字体量出来的文字宽高、标题/坐标轴/图例的扣减顺序，
全都得逐单位复现）。这不是本库能做的事，别的写入器（POI、LibreOffice）写出来的
文件在这里同样回自定义。我们能做到、也做到了的是：**位置画对、大小按内容算对、
上/下两个预设连读回都对**，并且 Excel 打开后按我们摆的框原样画，不会把图例挪走。

**而且这份缓存跟机器的显示缩放走**。同一份文件、同一张图，让 Excel 在两种 DPI
下各存一次（`__COMPAT_LAYER` 兼容层 `~ DPIUNAWARE` 强制 96 dpi，正常启动是
168 dpi）：

| 存盘时的 DPI | `0x089D` 的 `dwCheckSum` | 四个 `Xnum` |
|---|---|---|
| 168（175% 缩放） | `0x08B6` | `0.8948, 0.4397, 0.9917, 0.5280` |
| 96（兼容层） | `0x094F` | `0.9203, 0.4694, 0.9756, 0.5196` |

所以校验和不是文件的属性，是「这台机器上 Excel 这次算出来的布局」的属性：
换台机器、换个缩放、甚至同一份文件重开一次，图表对象的实际尺寸只要有半个单位
的出入，缓成就对不上，读回就掉回 `-4161`。实测连 Excel 自己存的那份都会如此
（96 dpi 存的文件再开，`-4161`）。这就是为什么写入器故意不写「正确的」校验和：
写对了 Excel 反而会从「不核对」变成「严格核对」，连上、下两个预设一起丢掉。

那这条 `0x089D` 到底存了什么？规范里有：它是 MS-XLS 的 **CrtLayout12**，
字段是这样的（我们那 60 字节一条不差）：

```text
frtHeader  12 字节   rt 0x089D + 标志 + 8 字节保留
dwCheckSum  4 字节   我们一直当成「布局编号」的 u12
            2 字节   autolayouttype << 1（0 下 / 1 右上角 / 2 上 / 3 右 / 4 左）
            2+2+2+2  四个模式（Excel 写 2，意思是「用旁边那个值」）
           8+8+8+8  四个 Xnum：图例框左上与右下的**像素比例**
            2 字节   保留
```

于是 u12 不是编号，是**校验和**：Pos 的 `x1`、`y1`，图例的像素宽高，加
`fAutoPosX`/`fAutoPosY`/`fAutoSize` 三个位，逐个异或。规范说校验和对不上，
「这条记录里的布局信息必须忽略」——正好是全自定义那条路。按这个式子用
Pos 的 `(3593, 2041)` 和图例 `378×313` 反过来算，得到的正是 Excel 写的
`0x098A`，所以校验和本身不是障碍。

障碍是那四个 Xnum。在 Excel 自己存出来、读回 `-4152` 的那张图上一次改一处：

| 改哪 | 读回 |
|---|---|
| 四个模式全写成 0 | `-4152`（模式不影响） |
| 四个比例全写成 `0.5` | `-4161` |
| 只把 `dy` 比例 `0.528 → 0.6` | `-4161` |
| 比例换成我们那套框的 `rect/4000`（`0.9015, 0.435, 1.0, 0.5248`） | `-4161` |
| 比例换成另一张图的布局 | `-4161` |
| 位置位 `6 → 4`（上），比例不动 | `-4161`（也不认） |

比例是 Excel 按自己的字体度量算出来的**像素级**布局（`0.8948` 这样的值），
换算法（`rect/4000`）差在小数点后第三位就不认。也就是说：校验和对上以后，
Excel 才会开始认真比对那四个比例，而比例只有它自己算得出来——图例框的宽度是
按文字量出来的，我们只能估到点。

实验里还看到一件相反的事：把校验和按我们的几何算对、模式写 2、比例写
`rect/4000` 之后，**连上、下两个位置也掉回 `-4161`**（原来是 `-4160`/`-4107`）。
这正好印证上面那条机制：写入器现在故意**不**写正确的校验和，让 Excel 整条忽略
`0x089D`、退回按几何判顶/底；一旦把校验和写对，Excel 就开始比比例，而比例我们
给不出它算的那一份，于是一个预设都不剩。所以写入器保持原样：右、左、角的框照
摆、大小按内容算，读回仍是自定义；上、下能读回预设。

下面这些是更早一轮的实验记录，留着当证据（结论已被上面取代）：

图例框的大小也必须自己算：`0x104F` 的 `dx/dy` 是**点**（`0x1015` 的矩形是
1/10 点），写成 donor 的 `6, 3` Excel 就画成 6×3 点的小方块、字全挤成一团。
`chart_legend_size()` 按「30 + 2×最长条目字符数」宽、「6 + 11×条目数」高估，
和 Excel 自己给一条 `Sales` 算出的 38.3×16.2 点对得上（我们 39.9×17.6）。

下面是当初查「为什么写不出来」留下的实验记录，结论已被上面取代，但仍是证据：
位置由 `0x089D` 这组扩展记录和图例框**一起**决定，单改其中一样都不算数（改记录
不改框能挪动位置，改框不改记录也能挪动位置，但只在 Excel 自己写的那份文件里成立）。

* 把 Excel 自己写出的一份 `legendpos=2` 工作簿里 `0x089D` 的第 16 字节
  （`ordinal`）改成 6，`Legend.Position` 就地变成 `-4152`（right）；改成 8 变成
  `-4131`（left）。
* 反过来，把这份 Excel 文件里的 `0x089D`/`0x089E`/`0x08A7`/`0x0852`/`0x0853`
  （连同 `0x0850`/`0x0856`/`0x089C`/`0x08A4`/`0x08A5`/`0x08A6`，共 11 种）整族
  删掉，它就和我们的输出一样读回 `-4161`。

我们写出来的图之所以是 `-4161`，就因为这些记录压根没写
（当年从 donor 切图例段时把它们扔掉了）。但把 Excel 那份完整的图表子流
整块换进我们的文件**仍然报「Office 检测到文件中的问题」**，甚至补上 Excel 的
globals 表也一样（见下）——子流并不自洽：里面的 `0x1051` 指针、`0x100D` 文字、
`Obj` 编号全都指向 donor 那张表的格子和绘图，搬过来就悬空。

这一节后面又做了一轮定位实验，结论是「位置」写不出来，而且比上面那句更硬：

* 光是改图例框没用。把我们的图例框换成 donor 里「顶部」那个矩形（`2003, 684, 0, 124`），
  甚至同时补一条 `0x089D`（ordinal=4，正文和 donor 顶部那张图逐字节相同），
  读回来还是 `-4161`（自定义）；不补 `0x089D` 也是 `-4161`。反过来在 donor 文件里
  只改图例框、不动 `0x089D`，`Legend.Position` 会跟着框变（把右边那张图的框换成顶部
  那张的框，读回 `-4160` 顶部）。所以框和记录只是「一起对」才算数，单改一样都不够。
* 只补一条 `0x089D` 反而更糟：文件能打开，但那张图的图例**整块消失**
  （`haslegend=False`、坐标轴退回 `0..1.2/0.2`）——Excel 静默地把图表内容判废。
* 把 donor 那张顶部图的**整个图例段**（从 `0x1014` 到 `0x0200`，含
  `0x0852`/`0x08A4`/`0x08A5`/`0x089D`/`0x089E`/`0x0853`/`0x08A7` 全套）原样搬进来，
  Excel 直接报「Office 检测到文件中的问题」。这些记录里的字体/格式编号指着 donor
  globals 里的 `FONT`/`FORMAT`/`XF`（Excel 写 26/12/57 条，我们只有 24/0/16），
  编号越界就被判坏文件。
* 顺带把一个坑记下来：往 globals 里插记录会挪动 sheet `BOF`，所有
  `0x0085 BOUNDSHEET` 的 `lbPlyPos` 必须跟着加同一个位移，忘了就得到「坏文件」，
  很容易被误读成「globals 不兼容」。

顺带测到一条负面结论：把 Excel 自己写的右图例矩形（`3593, 2040, 378, 313` +
框 `3593, 2041, 38, 15`）原样抄进我们的文件，读回仍是 `-4161`——坐标对没用，
缺的是整份缓存的自洽。

#### 数据标签的数字格式（`0x1051` 的 8 字节形式）

`SeriesCollection(1).Points(1).DataLabel.NumberFormat = "0.0%"` 之后，图表子流里
只多出一处：一条 8 字节的 `0x1051`（就是「指向单元格」那条记录的另一副面孔）：

```text
无格式: 00 01 00 00 00 00 00 00
有格式: 00 01 01 00 b0 00 00 00     // 字节 2 = 1「标签有数字格式」，字节 4..6 = ifmt
```

`ifmt` 指向 globals 里的 `FORMAT` 记录（同一文件里 `0x041E` = `b0 00 04 00 "0.0%"`，
即自定义格式 176）。读侧因此能给出 `Chart.label_format`：

```text
tools/dl-fmt.xls:   line "LABELS" series=["Sales"] data=B2:B7 legend labels labels=0.0%
tools/dl-plain.xls: line "LABELS" series=["Sales"] data=B2:B7 legend labels
```

**只有自定义格式才写得出来**：把格式改成内建的 `0.00`（ifmt 2）后 Excel 一条记录
也不加（标签直接沿用系列的数字格式），所以 `label_format` 仍是 `None` —— 别把
`None` 当成「标签没有格式」。写侧同理只接受自定义格式串
（`ChartSpec::label_format`），因为内建格式在文件里根本没地方落脚。

#### 写侧：标签块和它的格式

数据标签的块是「`0x100C` + 一条 8 字节 `0x1051`」，分在**两处**：
`0x100C` 长在系列内部（收尾 `0x1034` 之前），那条 `0x1051` 落在末尾标题块的
`0x1027` 之后。两处都是常量，`ChartSpec::labels()` 各写一段：

```rust
ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (6, 0))
    .title("WRITER-LABELS")
    .series("Sales")
    .labels()
```

`0x100C` 必须在系列收尾的 `0x1034` **之前**（Excel 的顺序是
`1009, 100C, 1034, 1045`）；写在后面 Excel 读得下文件，但回 `labels=False`。

**数字格式要两条记录**：`label_format()` 把格式串加进工作簿的 `FORMAT` 表
（`ifmt = 164 + 序号`，与单元格数字格式同一张表），再把图表里**每一条** 8 字节
`0x1051` 槽写成 `00 01 01 00 <ifmt> ...`（`chart_format_link`）。只改系列里
那一条不够，Excel 仍回 `numfmt=[General]`——这是从 donor 记录里数出来的：带
标签的图有五个这种槽（系列、两处轴默认文本、标题文本、末尾标签块），Excel 全
写了同一个 `ifmt`。

真 Excel 2016 读回 `samples/written-chart-labels.xls`：

```text
chart 1: type=51 hastitle=True haslegend=False … title=[WRITER-LABELS]
  series 1: … labels=True numfmt=[General]
chart 2: type=57 hastitle=True haslegend=True … title=[WRITER-LABEL-FORMAT]
  series 1: … labels=True numfmt=[0.0%]
```

**造 donor 的坑**：`ChartObjects().Add()` 建出来的图 **默认带图例**
（`HasLegend = True`），脚本里若只在需要时写 `HasLegend = $true`，两份 donor 会
一模一样（两份 donor 切出来的子流也逐字节相同）。要显式
`$ch.HasLegend = $legend`。

单测：`chart::tests::legend_and_data_labels_are_presence_flags`、
`chart::tests::the_legend_position_is_where_its_frame_sits_in_the_chart_area`、
`chart::tests::a_legend_record_alone_reads_as_the_right_position`、
`chart::tests::a_data_label_number_format_is_a_chart_link_flag`、
`write::style_tests::a_chart_can_draw_a_legend`、
`write::style_tests::a_chart_can_print_its_data_labels`、
`write::style_tests::a_label_format_becomes_a_format_record`、
`tests::reads_labels_and_their_format_from_the_written_sample`。

### 33.11 坐标轴刻度：五个数加五个自动位

值轴的刻度是 `ValueAxis`（`0x101F`，42 字节）：**五个 `f64` 后跟两个字节
的标志字**，标志字的低五位**置位表示该数「自动」**：

| 偏移 | 内容 |
|---|---|
| `0..8` | 最小值（`MinimumScale`） |
| `8..16` | 最大值（`MaximumScale`） |
| `16..24` | 主要刻度（`MajorUnit`） |
| `24..32` | 次要刻度（`MinorUnit`） |
| `32..40` | 另一轴的交点（`CrossesAt`） |
| `40..42` | 标志：bit0 最小值、bit1 最大值、bit2 主要刻度、bit3 次要刻度、bit4 交点自动；bit8 恒 1 |

因此全自动的轴是「五个人零 + 标志 `0x011f`」，把最小值/最大值/主要刻度钉成
7 / 123 / 11 时标志变 `0x0118`（次要刻度与交点仍自动），前 24 字节就是那三个
`f64`。实测（`$ch.Axes(2).MinimumScale = 7` 等）：

```
0000  00 00 00 00 00 00 1c 40  00 00 00 00 00 c0 5e 40
0010  00 00 00 00 00 00 26 40  00 00 …（后两个 f64 与标志 18 01）
```

读侧 `Chart.value_axis: Option<AxisScale>`（`None` = 没有值轴，饼图/圆环图），
`AxisScale{min, max, major, minor}` 每个字段 `None` 表示自动，`describe()` 给
`7..123/11` 或 `auto`。写侧 `ChartSpec::axis(min, max, major)` 打这三个 `f64`
并把标志字的低三位清零（次要刻度、交点保持自动）。

真 Excel 2016 读回 `samples/written-chart.xls`：第一张图 `axis=[0..100/20]`
（钉的），第二张 `axis=[0..70/10]`（Excel 自己算的，与写下的一致）。

单测：`chart::tests::value_axis_reads_the_five_numbers_and_their_automatic_bits`、
`write::style_tests::a_chart_can_pin_its_value_axis`。

### 33.12 散点图：两条数据引用，X 在 `id = 2`

散点图的图表组记录是 `ScatterChart`：**Excel 2016 写 `0x101B`**，更老的写法是
`0x103A`（微软样本 `samples/ms/charts.xls` 的第一张图就是后者）。两种都要认，
而且必须在 `0x1017` 之前判——散点图同样带一条 `0x1017`（`fTranspose = 0`），
先判 `0x1017` 会把它读成柱形图。读侧最初只认 `0x103A`，于是 Excel 2016 写的
散点图读回来是 `other`。

散点图与其它类型的区别在数据引用：**一个系列有两条 `0x1051`**，

| `body[0]` | 含义 | 实测（X = `A2:A7`，Y = `B2:B7`） |
|---|---|---|
| `1` | **Y 值**（`Values`） | `01 00 06 00 01 00 01 00` = 行 1..6、列 1..1 |
| `2` | **X 值**（`XValues`） | `01 00 06 00 00 00 00 00` = 行 1..6、列 0..0 |

这与「`id = 1` 是值、`id = 2` 是类别」的既有规则一致，所以写侧不用为散点图加
分支：`ChartSpec::categories(...)` 指向 X 那一列即可。

记录布局上散点图和别的图也不同：两根轴的内框是负偏移（`cb ff ff ff a7 ff
ff ff`，别的图是 `cf`/`b0`），图表区、标题、绘图区的框也不一样，所以它另有一
组常量：`CHART_RECT_SCATTER`、`CHART_AREA_FRAME_SCATTER`、
`CHART_TITLE_FRAME_SCATTER`、`CHART_PLOT_FRAME_SCATTER`、
`CHART_TITLE_FRAME_2_SCATTER`、`CHART_AXES_INFO_SCATTER`、`CHART_FONT_B_SCATTER`，
以及带图例时的 `CHART_LEGEND_INNER_SCATTER`（矩形和框改由 `chart_legend()` 按
面积算，散点图只换内框）。拿别的图的框填进去 Excel
照样能开，但轴内框会多出正偏移，`0x1024` 的第二个字也从 `03` 回落到 `02`。

**图表子流的 `EOF` 之后还有工作表的收尾记录**（`WINDOW2`、`SELECTION`、`EOF`）：
带图表的工作表自己不写 `WINDOW2`/`EOF`（§33.3），所以 `chart_substream` 把这段
单独交回，等所有图表写完再补一次。少了它 Excel 报「无法读取文件」——第一版
在 `EOF` 处停手就踩的这个坑。

真 Excel 2016 读回 `samples/written-scatter.xls`：

```
chart 1: type=-4169 hastitle=True haslegend=False axis=[0..70/10]
  title=[WRITER-SCATTER]  series 1: name=[Sales] values=[10,20,30,40,50,60] cats=[1,2,3,4,5,6]
chart 2: type=-4169 hastitle=True haslegend=True  legendentries=1
  title=[WRITER-SCATTER-LEGEND]  series 1: name=[Sales] values=[…] cats=[…]
```

（`-4169` 是 `xlXYScatter`。）

单测：`chart::tests::a_scatter_group_is_not_a_line_group`、
`write::style_tests::a_scatter_chart_plots_x_against_y`、
`tests::reads_a_scatter_chart_from_the_written_sample`。

### 33.13 雷达图：`0x103E`

雷达图的图表组记录是 `RadarChart`（`0x103E`，4 字节），`xlRadar` 写出来就这一条
——没有 `0x1018`，也没有散点图那种 `0x1017` 伴生记录。数据引用与折线图相同
（`id = 1` 值、`id = 2` 类别），所以写侧不用为它加分支；它和折线图共用
`CHART_*_LINE` 那组系列默认值（§33.1），只是雷达图带 `0x1066`、折线图不带。

真 Excel 2016 读回 `samples/written-radar.xls`（`81` 是 `xlRadarMarkers`，
Excel 给雷达图的默认值）：

```
chart 1: type=81 hastitle=True haslegend=False axis=[0..60/10]
  title=[WRITER-RADAR]  series 1: name=[Sales] values=[10,20,30,40,50,60] cats=[M2,M3,M4,M5,M6,M7]
chart 2: type=81 hastitle=True haslegend=True legendentries=1
```

单测：`chart::tests::a_radar_group_is_its_own_kind`、
`write::style_tests::a_radar_chart_round_trips`、
`tests::reads_a_radar_chart_from_the_written_sample`。

### 33.14 图表自带数：`SIIndex` 切出来的三块缓存

§33.9 的引用是「指向单元格」。Excel 也允许系列**不带区域、自己带数**——
`Series.Values = Array(5,15,25,35)` 就是这么存的。这时 `0x1051` 只剩 8 字节
（标志字节 `0x01`），真正的数在**图表子流的末尾**追加的一组记录里：

```
0x0200 DataFormat     14 B  Dimensions：rwMic=0, rwMac=点数, colMic=0, colMac=1
0x1065 SIIndex         2 B  0x0002  ← 接下来是类别
0x0204 CachedLabel    每个类别一条
0x1065 SIIndex         2 B  0x0001  ← 接下来是数值
0x0203 CachedValue    每个点一条
0x1065 SIIndex         2 B  0x0003  ← 结束标记
```

两种值记录的体都是 `point u16 | series u16 | 2 字节 0 | …`：数值的尾巴是
`f64`，类别的尾巴是 `cch u16 + 标志字节 + 字符`，**字符恒为 UTF-16LE**（标志
字节 `0x01`），ASCII 也一样——写 CP1252 会让 Excel 读出乱码。第二个字是
**系列序号**，单系列时是 0（老写法把这两个字节一起留在 0 里，正好等价）。

#### 关键：系列记录的第一个字节得说「类别也缓存了」

`0x1003`（`Series`）的 `body[0]` 是一个三值的类型标签：

| `body[0]` | 含义 | Excel 表现 |
|---|---|---|
| `0x01` | 只有数值是缓存的 | 把 `CachedLabel` 的字符当 `f64` 读 |
| `0x03` | 数值和类别都缓存 | 正常 |
| `0x02` | —— | 报「文件有问题」，打不开 |

写成 `0x01` 时 Excel 读出的类别是
`[3.1869E+231, 5.869E+250, 1.1293E+217, 1.7247E+212]`——这四个数正是
`"alpha"` 的字节被当双精度解释（`05 00 01 61 00 6c 00 70` = `0x70006c0061010005`）。
把同一个文件的 `0x1003` 首字节从 `1` 改成 `3`，类别立刻变成
`alpha, beta, gamma, delta`。常量里的 `0x1003` 是 `0x01`，所以自带的数一旦
带类别，写侧必须把首字节改掉。

同理，`0x1051` 的标志字节要说这个槽**有没有**缓存：`0x01` = 有，`0x00` = 空槽
（Excel 没设类别时写的就是 `0x00`，此时系列记录也只写 `0x01`）。

写侧用法（工作表不需要任何数据单元格）：

```rust
ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (2, 0))
    .inline(&[5.0, 15.0, 25.0, 35.0])
    .inline_categories(&["alpha", "beta", "gamma", "delta"])
    .series("Inline")
    .legend()
```

真 Excel 2016 读回 `samples/written-chart-inline.xls`（表里只有一个文本单元格
`no cells needed`）：

```
chart 1: type=51 hastitle=True haslegend=True legendpos=-4161 axis=[0..40/5]
  title=[WRITER-INLINE]
  series 1: name=[Inline] values=[5,15,25,35] cats=[alpha,beta,gamma,delta]
chart 2: type=5  title=[WRITER-INLINE-PIE]
  series 1: name=[Shares] values=[10,20,30] cats=[Rent,Food,Fun]
```

读侧 `Chart.inline_values: Vec<f64>` / `Chart.inline_categories: Vec<String>`，
和 `values`/`categories`（区域）互斥：认区域的文件这两处为空，自带的数则
`values == None`。

#### 多条系列：缓存是一张按行铺开的表，系列各有自己的 `0x1003`

一条系列以上时，缓存组里**不再是一条记录一个点，而是一行一条系列**：

```
0x0200 DataFormat   rwMac = 点数, colMac = 1（不是系列数）
0x1065(2)           类别；每行「点 0 系列 0、点 0 系列 1、点 1 系列 0…」
0x1065(1)           数值，同样的行序
0x1065(3)
```

每个系列都重写一遍自己的类别字符（内容相同，`series` 字不同），所以读侧只
取 `series == 0` 的那份当类别列表，免得列表变成 `alpha,alpha,beta,beta…`。

系列记录那块则是**一条系列一整组 `0x1003`**：`0x1003` + `0x1033 Begin` +
四条 `0x1051` + `0x100D SeriesText`（系列名）+ `0x1006` + … + `0x1045` +
`0x1034 End`。`0x1003` 的首字节、`0x1004/0x1005` 的「有缓存」标志、`0x1051`
的槽位都要照抄第一组的做法，否则 Excel 又回到「把标签当 f64 读」。

写侧：

```rust
ChartSpec::new(ChartKind::Column, (1, 3, 1, 1), (2, 0))
    .inline(&[5.0, 15.0])                         // 第一条
    .inline_categories(&["alpha", "beta"])        // 三条共用
    .inline_series("Second", &[10.0, 20.0])       // 再加一条
    .series("First")
```

真 Excel 2016 读回 `samples/written-chart-series.xls`（三条自带数的系列）：

```
chart 1: type=51 hastitle=True haslegend=True legendpos=-4161 axis=[0..45/5]
  title=[WRITER-SERIES]  series=3
  series 1: name=[First]  values=[5,15,25,35]  cats=[alpha,beta,gamma,delta]
  series 2: name=[Second] values=[10,20,30,40] cats=[alpha,beta,gamma,delta]
  series 3: name=[Third]  values=[7,17,27,37]  cats=[alpha,beta,gamma,delta]
```

读侧多一个 `Chart.inline_series: Vec<Vec<f64>>`（按系列分组；`inline_values`
仍是第一条的扁平列表，保持老接口不变）。

样本与单测：`samples/ms/chart-array.xls` 是 Excel 自己写自带数的 donor
（`tools/array-chart.ps1` 生成，脚本里给单元格赋值必须
`$ws.Cells.Item($r,$c).Value2 = [double]$v`，直接赋整数会抛
`InvalidCastException`）；单测
`chart::tests::the_literal_data_group_carries_the_numbers_themselves`、
`chart::tests::the_literal_data_group_keeps_the_series_apart`、
`write::style_tests::a_chart_can_carry_its_own_numbers`、
`write::style_tests::a_chart_can_carry_several_literal_series`、
`tests::microsoft_charts_can_cache_their_own_numbers`、
`tests::charts_carry_several_literal_series`。

## 34. 图片：图在绘图组里，表上只有框

`.xls` 的图片和 `.ppt` 不一样，**没有自己的流**：图像字节存在 `Workbook` 流的
`MSODRAWINGGROUP`（`0x00EB`）里，工作表那半边只有「框」。一个带一张 16×16
PNG 的工作簿，Excel 2016 自己写出来是这样：

```
Workbook 流
  0x00EB MSODRAWINGGROUP len=715
    F000                        (DggContainer)
      F006                      (DggInfo: 24 字节计数器)
      F001 inst=1               (BStoreContainer: 一个 BLIP 一 条)
        F007 inst=6             (FBSE: 36 字节头 + F01E)
          F01E inst=0x6E0       (BLIP: UID16 + 0xFF + 548 字节 PNG)
      F00B inst=3               (DggInfo 的属性)
      F11E inst=4               (形状 id 映射)
  0x00EC MSODRAWING len=204     (工作表的绘图)
    F002                        (DgContainer)
      F008 = [02 00 00 00 | 01 04 00 00]   (shapes=2, spidMax=0x401)
      F003                      (SpgrContainer)
        F004                    (组形状: F009 + F00A spid=0x400)
        F004                    (图片: F00A inst=75 + F00B + F010 + F011)
  0x005D OBJ len=38             (ot=8「图片」)
```

### 34.1 `F007` 的 36 字节头

```
btWin32 btMacOS | rgbUid[16] | tag u16 | size u32 | cRef u32 | foDelay u32 | 4 字节 0
```

`btWin32`/`btMacOS` 同时是 `F007` 的 instance（PNG 6、JPEG 5、BMP 7）；
`tag` 恒 `0xFF 0x00`；`size` 是**整条 BLIP 记录**的长度（`8 + 17 + 图像`），
不是图像本身的长度；`cRef` 是引用它的框的个数。

BLIP 记录（`F01E` PNG / `F01D` JPEG / `F01F` BMP）的 body 又是
`rgbUid[16] + 0xFF + 图像字节`——**同一个 UID 写两遍**（头里一次、BLIP 里
一次），少一次 Excel 就报「文件有问题」。

### 34.2 图片框的判据

| 记录 | 内容 |
|---|---|
| `F00A` inst=**75** | `spid` + flags `0x0A00`（`msoPicture`） |
| `F00B` | 属性表，含 `pib`（opid `0x4104` = `fBid|0x0104`），值是图在 `F001` 里的**1 基序号** |
| `F010` | 九个 `u16`：`flags(2) \| colL dxL \| rowT dyT \| colR dxR \| rowB dyB` |
| `F011` | 长度 0，工作表自己的形状才有（图表框没有） |

`F00B` 的属性表**不是定长对**：opid 的 `0x8000` 位（`FCOMPLEX`）置位时值占
6 字节（长度 + 保留），否则 4 字节；按 4 步进会错位，`pib` 读成 0。

### 34.3 一张工作表只有一个 `DgContainer`

批注框、图片框、图表框**必须共用一个 `F002`**：`F008` 的 `shapes` 数是全部
形状加一（组形状），`F003` 声明的长度覆盖所有框，第一条 `MSODRAWING` 只带组
形状和第一个框，其余每个框各占一条 `MSODRAWING`。给图片单开一个 `F002` 时
Excel 报 `0x800706BE`（远程过程调用失败）——实测过，两种混排（图片+批注、
图片+图表）都是这个原因。

对象 id（`OBJ` 的 `body[6..8]`）在整张表内必须唯一：批注从 1 开始，图片接着
排，图表再接着。

### 34.4 用法

```rust
let png = std::fs::read("samples/pixel.png")?;
let pictures = [office_xls::write::PictureSpec::new(&png, (2, 1), (3, 2))];
let sheet = SheetData::new("Picture", &cells).with_pictures(&pictures);
```

`at` 是框左上角所在的 `(行, 列)`（0 基），`span` 是跨多少列、多少行。
`span = (0, 0)` 就是「钉在一个格子里」。

读侧 `office_xls::picture::pictures(&stream)` 按**框**返回 `Picture`：同一张图
被两个框引用时出两条，没被任何框引用的图排在末尾（`at`/`to` 为 `None`）；
`at`/`to` 是 `(行, 列)`，`to` 是右下角**所在**的格子（含端点）。

`officedump media` 把 `.xls` 的图片抽出来存成 `image1.png` 这样的文件。

### 34.5 真 Excel 读回

`samples/written-picture.xls`（`tools/check_picture.ps1`）：

```
app path: C:\Program Files\Microsoft Office\Root\Office16
shapes=1 comments=0
shape 图片 2 type=13 tl=$B$3 br=$E$5
```

`type=13` 是 `msoPicture`；`$B$3`..`$E$5` 正是 `at=(2,1)`、`span=(3,2)`。
`officedump media` 抽回来的 PNG 与 `samples/pixel.png` 逐字节相同。

单测：`write::style_tests::a_picture_round_trips_through_the_drawing_group`、
`two_pictures_get_two_frames_and_two_objects`、
`a_picture_and_a_chart_share_one_container`、
`a_picture_next_to_a_comment_keeps_both`。

## 35. 定义名称：一个 `NAME` 记录，三种完全不同的东西

Excel 的「名称管理器」里一个名字可以是区域（`=Data!$A$1:$B$3`）、常量（`=0.07`）、
也可以是公式（`=Rate*2`、`=COUNTA(Data!$A$1:$A$3)`）。三者在文件里长得一模一样，
都是 `NAME`（`0x0018`）记录，区别只在最后的 token 流里。

### 35.1 记录布局

```
grbit        u16   bit0 fHidden，bit1 fFunc，bit2 fOB，bit5 fBuiltin
chKey        u8    键盘快捷键
cch          u8    名字长度（字符数）
cce          u16   token 流长度
ixals        u16   保留
itab         u16   0 = 工作簿级，1.. = 第几张表（Excel 显示成 `Sheet1!Name`）
cchCustMenu  u8 ┐
cchDescription u8 │ 四个「描述串」长度，我们一律 0
cchHelptopic u8 │
cchStatustext u8 ┘
<名字>              `ShortXLUnicodeString`
<rgce>              cce 字节的 token 流
```

**`ShortXLUnicodeString` 是这里唯一的坑：第 14 字节是宽度标志，字符从第 15 字节起，
没有第二个长度字节。** 之前按「第 14 字节起算，靠字节形状猜宽窄」读，每个名字都少
第一个字符：Excel 写的 `MyRange` 读成 `\0MyRang`，`samples/ms/print.xls` 的
`Print_Area` 读成 `\0`。内置名（`cch == 1`）恰好因为 `0x06`/`0x07`/`0x0D` 只有一字节
而「碰巧对」，所以打印区域一直是好的、自定义名字一直是坏的。

同样偏移也害了 `parse_builtin_area`：它拿 `data[15]`（真正的标志字节）当字符比较。

### 35.2 token 流就是普通公式

| 名字内容 | rgce |
| --- | --- |
| `Data!$A$1:$B$3` | `3B 0000 0000 0200 0000 0100` — `ptgArea3d`：`ixti`、`rwFirst`、`rwLast`、`grbitFirst`、`grbitLast` |
| `Data!$C$3` | `3A 0100 0200 0200` — `ptgRef3d`：`ixti`、`rw`、`grbit` |
| `0.07` | `1F EC 51 B8 1E 85 EB B1 3F` — `ptgNum` |
| `Rate*2` | `23 01000000 1E 0200 05` — `ptgName`（1 起的名字序号）+ `ptgInt 2` + `ptgMul` |
| `COUNTA(Data!$A$1:$A$3)` | `ptgFuncVar` 包着 `ptgArea3d` |

`ixti` 索引的是 `EXTERNSHEET`（`0x0017`）表，而 `EXTERNSHEET` 的一项就是
`(iSupBook, itabFirst, itabLast)`。写名字之前必须先把它铺好：一张表一项，
`iSupBook` 0（就是本工作簿）、`itabFirst == itabLast == 工作表序号`。

**注意 `ptgArea3d` 的 id 是 `0x3B` 而不是 `0x9B`**：`0x9B` 是「加上了 class 位」的
形式（`0x80 | (0x1B)`），文件里两种都可能出现，`formula.rs` 读的时候统一按
`id = if b < 0x20 { b } else { 0x80 | (b & 0x1F) }` 归一。

### 35.3 读：`Workbook::defined_names`

```rust
use office_xls::parse;
let wb = parse(&std::fs::read("samples/written-names.xls")?)?;
for n in &wb.defined_names {
    println!("{} = {} (hidden: {})", n.name, n.formula, n.hidden);
}
// MyRange = Data!$A$1:$B$3 (hidden: false)
// Rate = 0.07 (hidden: false)
// Other = Rates!$A$1:$A$2 (hidden: false)
// HiddenOne = Data!$C$3 (hidden: true)
// Dbl = Rate*2 (hidden: false)
```

`DefinedName { name, builtin, hidden, formula, rgce }`：`builtin` 是内置名的序号
（`0x06` = `Print_Area`，`0x07` = `Print_Titles`，`0x0D` = `_FilterDatabase`），
`formula` 已经反编译成文本（`formula.rs` 用同一套 `EXTERNSHEET` 解析），
`rgce` 是原始 token 流，供需要原样再写的调用方使用。

`Workbook::names`（`Vec<String>`）保留，内容就是 `defined_names` 的名字，
因为 `ptgName` 是按 1 起的序号索引它的。

### 35.4 写：`SheetData::with_defined_names`

```rust
use office_xls::{write::{write_workbook, DefinedNameSpec, SheetData}, Cell, CellValue};

let names = [
    DefinedNameSpec::new("MyRange", "Data!$A$1:$B$3"),
    DefinedNameSpec::new("Rate", "0.07"),
    DefinedNameSpec::new("Other", "Rates!$A$1:$A$2"),
    DefinedNameSpec::new("HiddenOne", "Data!$C$3").hidden(),
    DefinedNameSpec::new("Dbl", "Rate*2"),
];
let sheets = [
    SheetData { defined_names: &names, ..SheetData::new("Data", &data) },
    SheetData::new("Rates", &rates),
];
let xls = write_workbook(&sheets);
```

写入时：

- `EXTERNSHEET` 一项一张表（有图表或名字或打印区域时都写），这样 `ixti` 可以是任意一张表；
- `itab` 一律写 0（工作簿级），写非 0 的话 Excel 的名字框会显示 `Data!MyRange`；
- 名字先编号再编译，所以 `=Rate*2` 能解析成 `ptgName 1`；
- 编译失败（比如函数表里没有的函数）时退化成 `ptgStr`——名字还在，Excel 里不会 `#NAME?`，
  只是它成了字符串常量。

### 35.5 真 Excel 读回

`samples/written-names.xls`（`tools/check_names.ps1 samples/written-names.xls`）：

```
names=5 sheets=2
  name=[Dbl] refers=[=Rate*2] visible=True
  name=[HiddenOne] refers=[=Data!$C$3] visible=False
  name=[MyRange] refers=[=Data!$A$1:$B$3] visible=True
  name=[Other] refers=[=Rates!$A$1:$A$2] visible=True
  name=[Rate] refers=[=0.07] visible=True
sheet [Data] A1..A3=[0,1,2]
sheet [Rates] A1..A3=[10,20,]
```

`Dbl` 里的 `Rate` 是指向另一个名字的引用，Excel 展开成 `=Rate*2` 说明 `ptgName`
的序号是对的；`HiddenOne` 的 `visible=False` 说明 `fHidden` 位也对。

单测：`write::style_tests::defined_names_land_in_the_name_table`、
`tests::reads_the_autofilter_range_from_the_sample`（内置名偏移回归）、
集成测 `crates/officedump/tests/formats.rs::xls_defined_names_read_and_write`。

## 36. 富文本：一个 `SST` 字符串里几种字体

到 §36 之前，`SST` 里的字符串一律两样东西都不带：`SegReader::string()` 读完字符就
`take(c_run * 4)` 把格式段扔掉，`sst_string()` 也只写「标志 0x01 + UTF-16」。结果是
Excel 里一个单元格里既有粗体又有大字号时，读出来只是一串纯文本，写出去的也永远只有
一种字体。

### 36.1 记录形状：`XLUnicodeRichExtendedString`

字符串后面挂着两个可选的尾巴，`grbit` 的两个位各管一个：

| 位 | 名字 | 后面跟什么 |
|----|------|-----------|
| `0x01` | `fHighByte` | 字符是 UTF-16LE（我们一直写这个） |
| `0x04` | `fExtSt` | `cbExtRst u32` + 拼音块 |
| `0x08` | `fRichSt` | `cRun u16` + `cRun` 个 `(ich u16, ifnt u16)` |

`ich` 是这条字体从第几个字符开始算（前一段的字符沿用上一个字体，第一段的 `ich`
就是 0），`ifnt` 是工作簿 `FONT` 表的序号。`cRun` 不是「字体个数」而是「变化点
个数」：`"plain BOLD tail"` 只有 `(6, 粗体)`、`(10, 默认)` 两段也完全合法，Excel
自己写的是三段（它把 `"tail"` 后面那一格也单列出来）。

读侧：

```rust
let wb = office_xls::parse(&bytes)?;
for cell in &wb.sheets[0].cells {
    if let Some(runs) = &cell.runs {
        // (起始字符, 那一截的 Font)
        let (ich, font) = &runs[0];
        println!("{} 从第 {ich} 个字符起是 {} {}pt", cell.value.text(), font.name, font.size);
    }
}
// 不落进任何单元格的字符串（图例、批注引用……）也能看到原始段：
let raw = &wb.sst_runs; // Vec<Vec<(u16 ich, u16 ifnt)>>
```

`Cell.runs` 的字体已经按 `ifnt` 解析成 [`Font`]（粗体、斜体、字号、颜色都在里面）；
`Workbook::sst_runs` 留的是原始 `(ich, ifnt)`，下标与 `Workbook::sst` 一一对应。

写侧把同样的东西塞进 `Cell::runs`：

```rust
use office_xls::{Cell, CellValue, Font};
use office_xls::write::{SheetData, write_workbook};

let plain = Font::default_face();
let bold = Font { bold: true, ..plain.clone() };
let big = Font { size: 18.0, colour: Some((0xFF, 0x00, 0x00)), ..plain.clone() };
let cells = [
    Cell { row: 0, col: 0, xf: 0, value: CellValue::Text("plain BOLD".into()),
           runs: Some(vec![(6, bold), (10, plain.clone())]) },
    Cell { row: 1, col: 0, xf: 0, value: CellValue::Text("big red".into()),
           runs: Some(vec![(0, big), (3, plain.clone())]) },
];
let bytes = write_workbook(&[SheetData::new("Rich", &cells)]);
```

### 36.2 两条踩过的坑

**（一）富文本的字体永远单独占一个 `FONT` 位置。** 普通单元格的 `XF` 可以复用四个
基础字形（Arial 10 常规 / 粗 / 常规 / 粗，序号 0..3），富文本的段不行：段里写的
`ifnt` 走 `BASE_FONTS + FONT_PAIR * i + 1`，也就是 5、7、9…… 因为 Excel **对
0..3 号字体上的颜色视而不见**——同一个红色字体，挂在 4 号上写出来是黑的，挂到 8 号
上就是红的（`tools/check_rich.ps1` 逐字符打印 `colour=`，一眼就能看出来）。多几
条重复的 `FONT` 记录换一个能用的颜色，值得。

**（二）颜色先查默认调色板。** `FONT.icv` 是一个调色板下标，而 Excel 解析它时先查
56 色的默认表。写侧因此把 `colour_index()` 做成两步：默认表里有（红 10、绿 17、
白 9……）就写默认下标，默认表里没有的颜色才加一条 `PALETTE` 并从 8 号开始。

这条「落到 `PALETTE`」的路其实**不通**，§36.4 是实测记录：默认表里没有的颜色
（`#123456`、`#C00000`）在真 Excel 里永远是黑的，段上的字号、粗体、斜体却照常生效。
所以 `PALETTE` 现在只用来把工作簿写「诚实」——颜色本身能不能显示，取决于它是否在
默认表里。

> 注意 `PALETTE` 记录本身只有一个「从 8 号起」的语义（§19）。不要为了避免歧义
> 把 56 色默认表整段写进 `PALETTE`：Excel 会把它们当成 8..63 号重定义，
> `Workbook::palette` 随即从 1 条变成 57 条，填充色和边框色也一起跟着错位。

### 36.3 真 Excel 读回

`samples/written-rich.xls`（`tools/check_rich.ps1 samples/written-rich.xls`，逐字符
打印 `Characters(i,1).Font`）：

```
sheet [Rich] used=A1:A3
cell A1 [plain BOLD tail] len=15 fonts=2
   ch1 'p' bold=False italic=False size=10 colour=black(brgb=0)
   ch7 'B' bold=True  italic=False size=10 colour=black(brgb=0)
   ch11 ' ' bold=False italic=False size=10 colour=black(brgb=0)
cell A2 [big red] len=7 fonts=2
   ch1 'b' bold=False italic=False size=18 colour=#ff0000
   ch4 ' ' bold=False italic=False size=18 colour=#ff0000
   ch5 'r' bold=False italic=False size=10 colour=black(brgb=0)
cell A3 [odd colour] len=10 fonts=2
   ch1 'o' bold=False italic=True size=14 colour=black(brgb=0)
   ch6 'o' bold=False italic=True size=14 colour=black(brgb=0)
   ch7 'l' bold=False italic=False size=10 colour=black(brgb=0)
   ch10 'r' bold=False italic=False size=10 colour=black(brgb=0)
```

`#ff0000` 是默认表的第 10 条，逐字符读回来就是红的；A3 的 `#123456` 默认表里没有，
颜色丢成黑色——但 14pt 斜体照样到达了每一个字符。

### 36.4 没能做到的事：默认表之外的颜色（`PALETTE` / XFEXT）

结论先说：**在 `.xls` 里，不落在 56 色默认表上的颜色，我们写不出去。** 这不是
`PALETTE` 的字节序或位置问题，是 Excel 的行为，逐条实测：

| 试验 | 结果 |
|------|------|
| `PALETTE` 第 8 条写 `#123456`，`FONT.icv=8` | 黑色；`Workbook.Colors(8)` 仍是 Excel 自己的 `#FFFF00` |
| 同上，再把 `PALETTE` 第 8 条改成别的颜色 | 仍然黑色、`Colors` 仍然不变（记录整条被忽略） |
| `PALETTE` 截短到 `ccv=1`（只声明 8 号） | 没区别 |
| 往文件里插一条/十八条 `PALETTE`（改 `lbPlyPos` 后仍然能打开） | 没区别 |
| 让真 Excel 自己写 `Colors(8)` 并另存（`tools/tmp_pal8.ps1`） | 它写出 `ccv=56` 的 `PALETTE`，第 8 条确实是我们的颜色；再把这条记录里的字节改掉重开，Excel 仍然用旧颜色——**记录本身被缓存/忽略** |
| 真 Excel 自己用 `Characters(1,3).Font.Color = 0x563412` 上色（`tools/xl-cust.xls`） | 上色成功，但文件里**没有 `PALETTE` 记录**：颜色写在每个 `XF` 的 `0x087D`（XFEXT）记录里 |

`0x087D` 的形状（`tools/xl-cust.xls`，45 字节版）：

```
+00  7d 08 00 00                     记录自身的 ver/instance
+04  00 00 00 00 00 00 00 00 00 00   10 个零字节
+0e  3e 00                           这个 XFEXT 属于哪个 XF（ixfe）
+10  00 00
+12  02 00 0d 00 14 00               「下面一组是字体颜色」的属性块
+18  02 00 00 00                     run 数
+1c  12 34 56 ff                     R G B + ff —— 颜色就在这儿
+20  2e 30 30 5c 29 5f 20 2a 0e 00 05 00 02
```

我们把这段从 Excel 自己的文件里整段复制、按 ixfe 逐个写进我们的工作簿（`0x087C`
之后、`0x0293`/`0x0892` 之前，一个 XF 一条，并把 `BOUNDSHEET.lbPlyPos` 全部加上
插入长度）**文件能打开，颜色仍然不生效**；少写几条、或只改颜色字节，Excel 直接
拒绝打开（`Office 检测到文件数据有一个问题`）。所以 XFEXT 不是「加一条记录」就能
用起来的东西，它和 XF 的其余属性块必须整体自洽——这条线目前判定为**不做**。

要不要保留 `PALETTE` 的写入？保留：`Workbook::palette` 读回来至少是文件自己声明的
颜色，而且默认表里的颜色（红/绿/蓝……）走的仍是正常的 `FONT.icv`，不受影响。

单测：`write::style_tests::rich_runs_land_in_the_shared_string`（写出去再读回来，
比对 `sst_runs` 的 `ich` 与 `Cell.runs` 的字体）；集成测
`crates/officedump/tests/formats.rs::xls_rich_text_runs`（`samples/ms/rich.xls` 是
Excel 自己写的三段字符串，`samples/written-rich.xls` 是我们写的）。

## 37. 工作表标签颜色：`SHEETLAYOUT` 里一个 `Color`

标签颜色是这个格式里少见的「一次就成」的功能：一条 40 字节的 `SHEETLAYOUT`
（`0x0862`，即 `SheetExt`）记录，颜色写在记录里，不经过 `PALETTE`，所以
`#123456` 这种默认表装不下的颜色也能用——正好和第 36 节里 `FONT.icv` 的死路
相反。

### 37.1 记录形状

真 Excel 给工作表染色的文件（`tools/tabcolor.xls`，用
`tools/tmp_tab.ps1` 存出来的）里，工作表子流结尾是：

```
… 023E WINDOW2   088B   001D   00EF   0862 SHEETLAYOUT   0867 FEATHEADR   000A EOF
```

`0x0862` 的记录体长 40 字节：

```
+00  62 08 00 00     rt = 0x0862 + grbit（FrtHeader）
+04  00 00 00 00     保留
+08  00 00 00 00
+0c  28 00 00 00     cb —— 「下面可选块有 40 字节」
+10  38 00 00 00     icvPlain（7 位）
+14  b8 00 00 00     icvPlain12 + fCondFmtCalc + fNotPublished
+18  02 00 00 00     CFColor 的「组」字节
+1c  12 34 56 ff     R G B + alpha —— 颜色就在这儿
+20  00 00 00 00 00 00 00 00
```

`+28..+31` 那个 16 字节 `Color` 结构和 `XF`、`DXF` 用的是同一种写法（一个组字节
＋ RGB ＋ `ff`），**不是调色板下标**：这也是为什么它不受第 36 节「Excel 只认自己
的 56 色表」的限制。

`+10`/`+14` 那对 dword 在真 Excel 的文件里每个工作表都不同（`17 00 00 00 | 97 00
00 00`、`0c … | 8c …`、`3b … | bb …`），看上去是一对「图案/填充」下标；我们固定
写 `38`/`b8`，Excel 一样接受。

`0x0867`（`FEATHEADR`，23 字节的 `67 08 …` 全零尾巴）和 `0x088B`/`0x001D`/`0x00EF`
是 Excel 自己每次都写的一组「表单特性」记录，实测**不需要**：只要单独一条
`0x0862`，标签颜色就生效（见 37.3）。

### 37.2 写与读

写入端 `write.rs`：

```rust
SheetData::new("Odd", &cells).with_tab_colour((0x12, 0x34, 0x56))
```

`with_tab_colour` 只是把 `tab_colour: Option<(u8, u8, u8)>` 放进 `SheetData`；
`sheet_substream` 在 `REC_EOF` 之前调 `write_sheet_layout(&mut out, colour)`，后者
拼出上面那 40 字节。不染色就一条不写，文件里也就没有 `0x0862`。

读取端 `lib.rs`：`REC_SHEETLAYOUT = 0x0862`，`parse_sheet_extras` 里若记录体够 32
字节且 `+24` 的组字节非零，就把 `+28..+31` 记成 `Sheet::tab_colour`。`officedump
info` 现在每个工作表都打一行 `tab #rrggbb`（或 `tab none`）。

### 37.3 真 Excel 验证

`tools/check_tab.ps1 -Path <file>` 用 COM 读 `$ws.Tab.Color`，输出
`tab <名字> -> #rrggbb` 或 `no colour`。对 `samples/written-tabs.xls`：

```
tab Plain -> no colour
tab Red -> #0000ff
tab Odd -> #563412
```

（COM 的 `Tab.Color` 是 BGR 打包的 `int`：我们的 `#FF0000` 报成 `#0000ff`，
`#123456` 报成 `#563412`，这正是它一路都按 BGR 传的表现。）三次都和我们写进去的
颜色一致，第三种还是默认 56 色表里根本没有的颜色。

踩过的两个坑：

- **去掉 `0x0867` 不影响**，但**去掉整条 `0x0862` 之外别动工作表子流的其它记录**；
  直接把 `0x0862` 插到我们自己的工作表子流里（`EOF` 之前）就行，`BOUNDSHEET.lbPlyPos`
  在插入点之前的不用改，之后的要加插入长度。
- 早期试验里我先把 `+1c` 的 `02 00 00 00` 清零，Excel 打开后五张表全部变成
  `#000000`——颜色字节本身没错，是那个组字节被当成「没有颜色」的标记。

单测：`write::tab_tests::a_tab_colour_round_trips_through_the_reader`（三种情况：
不染色 / 默认表颜色 / 默认表里没有的颜色）和
`write::tab_tests::the_tab_colour_is_not_a_palette_index`（把记录体逐字节钉住，
尤其 `+18` 的组字节和 `+1c` 的 RGB＋`ff`）；集成测
`crates/officedump/tests/formats.rs::xls_tab_colours_read_and_write`
（`samples/written-tabs.xls`）。
