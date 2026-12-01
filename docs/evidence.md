# 逆向证据：规范说不清的地方，去二进制里找

`docs/cfb.md` / `doc.md` / `xls.md` / `ppt.md` 里凡标注「实测」的结论，来源有三类：

1. **文件字节**：用 `tools/cfb_list.py` 把真实文件的字节 dump 出来（最可靠，可复现）；
2. **静态扫描**：`tools/scan_consts.py` 在 Office 二进制里找常量/字符串；
3. **反汇编**：`tools/disasm.py`（capstone）按虚拟地址反汇编；Ghidra（`ghlab`）用来做
   跨函数的调用关系与反编译。

本文记录第 2、3 类证据，以及它们如何修正了规范/第三方实现里的说法。

## 0. 先搞清楚代码在哪

一个容易踩的坑：**`POWERPNT.EXE` 不是 PowerPoint 的引擎**。

```console
$ uv run --no-project python tools/scan_consts.py "POWERPNT.EXE" 0xE391C05F
C:/Program Files/Microsoft Office/root/Office16/POWERPNT.EXE: 1878624 bytes, 8 sections
  .text    va 0x00001001 raw 0x000400 size 0x001c00   <- 只有 7 KB 代码
  .rdata   va 0x00003001 raw 0x002000 size 0x001400
  ...
  .rsrc    va 0x00009001 raw 0x003e00 size 0x1c1c00   <- 1.8 MB 资源
constant 0xe391c05f (bytes 5f c0 91 e3)
  total 0
```

1.8 MB 的 exe 里 96% 是资源，常量一个都找不到——它只是个启动壳。真正的引擎在
**`root\vfs\ProgramFilesCommonX64\Microsoft Shared\OFFICE16\MSO.DLL`**（38.7 MB，
`.text` 段 0x19E6600 = 27 MB）。同目录下还有 `MSORES.DLL`（81 MB，资源）。

| 应用 | 启动壳 | 真正的格式代码 |
|---|---|---|
| PowerPoint | `root\Office16\POWERPNT.EXE`（1.8 MB） | `vfs\...\OFFICE16\MSO.DLL`（38 MB） |
| Word | `root\Office16\WINWORD.EXE`（1.6 MB） | `root\Office16\wwlib.dll`（54 MB） |
| Excel | `root\Office16\EXCEL.EXE`（69 MB，未拆分） | 同左；另有 `excelcnv.exe`（49 MB，格式转换器） |

**教训**：先看 `.text` 段大小，再决定把哪个文件丢给 Ghidra。把 1.8 MB 的壳丢进去
分析，只会得到一堆 `WinMain` 和资源。

## 1. CurrentUserAtom 的校验（MSO.DLL @ 0x3ADC5D）

`docs/ppt.md` §5 说「headerToken 在偏移 12，offsetToCurrentEdit 在偏移 16」，
而不少第三方实现（按 MS-PPT 2.3.2 的字面理解）用 +8/+12。用 MSO.DLL 定案：

```console
$ uv run --with capstone python tools/disasm.py MSO.DLL 0x3adc80 120
```

```asm
0x003adc80  lea     r8d, [rbx + 0x14]              ; 请求读 20 字节
0x003adc84  lea     rdx, [rbp + 7]                 ; 缓冲区 = rbp+7
0x003adc8b  mov     rax, qword ptr [rax + 0x18]    ; vtable+0x18 = IStream::Read
0x003adc8f  call    qword ptr [rip + 0x16ad844]
0x003adc95  test    eax, eax
0x003adc9d  cmp     dword ptr [rbp - 9], 0x14      ; 实际读到的字节数 == 20
0x003adca7  mov     eax, 0xff6
0x003adcac  cmp     word ptr [rbp + 9], ax        ; 缓冲区 +0x02 = recType == 0x0FF6
0x003adcb6  cmp     dword ptr [rbp + 0x13], 0xf3d1c4df   ; 缓冲区 +0x0C = headerToken（旧）
0x003adcbf  mov     al, 1
0x003adcc3  cmp     dword ptr [rbp + 0x13], 0xe391c05f   ; 缓冲区 +0x0C = headerToken（新）
0x003adcd3  mov     eax, dword ptr [rbp + 0x17]           ; 缓冲区 +0x10 = offsetToCurrentEdit
0x003adce4  mov     rdx, qword ptr [rbp - 1]
0x003adcee  call    qword ptr [rip + 0x16ad7e5]    ; vtable+0x28 = IStream::Seek
0x003adcff  mov     r8d, 0x28                      ; 再读 40 字节
0x003add05  lea     rdx, [rbp + 0x1f]              ; 缓冲区 = rbp+0x1F
0x003add20  mov     eax, 0xff5
0x003add25  cmp     word ptr [rbp + 0x21], ax      ; 缓冲区 +0x02 = recType == 0x0FF5
0x003add2b  cmp     dword ptr [rbp + 0x23], 0x20   ; recLen == 32（新版 UserEditAtom）
0x003add31  cmp     dword ptr [rbp + 0x43], ebx    ; payload+0x1C != 0
0x003add36  mov     bl, 1
0x003add5e  ret
```

缓冲区基址是 `rbp+7`，所以：

| 汇编里的偏移 | 相对缓冲区 | 含义 |
|---|---|---|
| `[rbp+9]` | +0x02 | recType（0x0FF6） |
| `[rbp+0x13]` | +0x0C | **headerToken** |
| `[rbp+0x17]` | +0x10 | **offsetToCurrentEdit** |
| `[rbp+0x21]` | +0x02 | recType（0x0FF5） |
| `[rbp+0x23]` | +0x04 | recLen |
| `[rbp+0x43]` | +0x24 | payload+0x1C（新版 UserEditAtom 的附加字段） |

结论（三条，全部进 `docs/ppt.md`）：

1. `headerToken` 在**偏移 12**、`offsetToCurrentEdit` 在**偏移 16** —— 与本仓库
   `crates/office-ppt/src/lib.rs` 的实现一致；按 +8/+12 读会读到 `size` 字段
   （0x14）和 token，然后把 0xE391C05F 当成偏移去 seek，必然失败。
2. **合法 token 有两个**：`0xE391C05F`（PPT 97+）与 `0xF3D1C4DF`（更早的版本）。
   只认一个会让老文件被判为"不是 PPT"。
3. 校验要求「先读 20 字节的 CurrentUserAtom 头，再按 offsetToCurrentEdit 读 40 字节
   的 UserEditAtom，并检查 recType == 0x0FF5」——这正是 `docs/ppt.md` §5 的解析顺序。

`recLen == 0x20` 那条分支：只有新版（32 字节）UserEditAtom 才继续，且 payload+0x1C
非零才返回 true。这看起来是「文档是否加密/需要密码」的判定（新版 UserEditAtom 在
`lastView` 之后多了 `encryptSessionPersistIdRef`），不是我们需要的路径，但说明
**UserEditAtom 有 28 字节和 32 字节两种长度**，解析时要按 recLen 分支。

## 2. 记录类型常量表（MSO.DLL @ 0x3EA5C5）

一个 `switch` 把内部枚举（0x2710 起）映射成 PPT 记录类型：

```asm
0x003ea5ca  add     edx, 0xffffd8f0          ; edx -= 0x2710
0x003ea5d4  cmp     edx, 0x22                ; 35 个 case
0x003ea5e8  mov     edx, [r8 + rax*4 + 0x3ea724]   ; 跳转表 @ 0x3EA725
0x003ea5f5  mov     eax, 0x412
0x003ea5fe  mov     byte ptr [rbp + 0x1a], 1
...
0x003ea61e  mov     eax, 0x3e8               ; Document
0x003ea62c  mov     eax, 0x3ed
0x003ea633  mov     eax, 0x3ee               ; Slide
0x003ea63a  mov     eax, 0x3ef               ; SlideAtom
0x003ea64f  mov     eax, 0x3f2               ; Environment
0x003ea66b  mov     eax, 0x3f8               ; MainMaster
0x003ea6dd  mov     eax, 0x40b               ; PPDrawingGroup
0x003ea6e7  mov     eax, 0x40c               ; PPDrawing
0x003ea6f1  mov     eax, 0x414
0x003ea719  mov     eax, 0x418
```

这条 switch 出现的常量集合：
`0x3E8 0x3EC 0x3ED 0x3EE 0x3EF 0x3F0 0x3F1 0x3F2 0x3F4 0x3F5 0x3F6 0x3F8 0x3FB 0x3FC
0x3FE 0x3FF 0x401 0x402 0x403 0x404 0x405 0x406 0x407 0x408 0x409 0x40A 0x40B 0x40C
0x412 0x414 0x415 0x416 0x417 0x418`
—— 与 `docs/ppt.md` §2 用到的 `0x3E8 Document`、`0x3EE Slide`、`0x3EF SlideAtom`、
`0x3F8 MainMaster`、`0x40B PPDrawingGroup`、`0x40C PPDrawing` 完全对上。

`0x3F3 SlidePersistAtom`、`0x3EA EOF`、`0x0FF0 SlideListWithText`、`0x1772
PersistDirectoryAtom` 不在这个 switch 里（它们由别的分发器处理），所以又单独扫了常量：

```console
$ uv run --no-project python tools/scan_consts.py MSO.DLL 0x1772
constant 0x00001772 (bytes 72 17 00 00)
  @0x1d6eb5c .rdata+0x387f5c (va 0x1d6ff5d)  ctx 34 17 00 00 52 17 00 00 72 17 00 00 b4 17 00 00 b6 17 00 00
  total 3
```

`0x1D6FF5D` 处是一张**升序的 u32 记录类型表**：`0x1734 0x1752 0x1772 0x17B4 0x17B6`。
0x1772 落在里面，说明它确实是 PPT 解析器认识的记录类型，而不是我们猜的偏移。

## 3. Word 的流名（wwlib.dll @ 0x236CC40，UTF-16）

`docs/doc.md` 说表流叫 `0Table` / `1Table`。wwlib.dll 里这两个名字是**紧挨着**的
UTF-16 字符串：

```console
$ uv run --no-project python - <<'EOF'
data = open(r"...\wwlib.dll", "rb").read()
i = data.find("1Table".encode("utf-16-le"))
print(hex(i), data[i-24:i+64])
EOF
0x236cc40 b'M\x00a\x00c\x00r\x00o\x00s\x00...\x001\x00T\x00a\x00b\x00l\x00e\x00\x00\x000\x00T\x00a\x00b\x00l\x00e\x00\x00\x00FinalDocSize...'
```

即 `"Macros"` `"1Table"` `"0Table"` `"WordDocument"`（`0x236CD08`）在同一张字符串表里，
和 `"FinalDocSize"`、`"Intermed..."` 等内部流名并列。这解释了为什么 `fWhichTblStm`
只有 1 个 bit：两个名字在实现里就是相邻的两个常量。

**扫描坑**：ASCII 版本的 `"1Table"` 在 wwlib.dll 里命中 **0** 次；ASCII 版 `"0Table"`
的 5 次命中全是 `UseWord2010TableStyleRules`、`dopidUseWord2010TableStyleRules` 之类
的**子串误报**。只扫 ASCII 会得出"Word 不用 1Table"的错误结论。

## 4. Excel：BIFF8 的命名（EXCEL.EXE @ 0x33B3C68）

`EXCEL.EXE` 的 .rdata 里有一组 UTF-16 剪贴板格式名：

```
"Value"  "BIFF8"  "RTF"  "SYLK"  "Bitmap"
```

`excelcnv.exe` 里同样有 `"BIFF8"`（@0x24B5448）。这是"BIFF8 就是 Excel 97 二进制格式"
的直接旁证。Excel 的记录 id（0x0809 BOF、0x00FC SST、0x00FD LABELSST…）没有像 PPT 那样
集中在少数几个常量里，本轮没有做逐条反编译——`docs/xls.md` 的结论全部来自真实文件
字节（WPS 样本 + Microsoft 的 SOLVSAMP.XLS），可复现性更强。

## 5. Word：流名选择与 fcClx/lcbClx（wwlib.dll）

### 一个函数返回四种流名：wwlib.dll `0x180403DDC`

```asm
0x180403DDC  sub  rsp, 0x28
0x180403DE0  cmp  ecx, 6            ; ecx = 流编号
0x180403DE3  jg   0x180403E60
0x180403DED  test ecx, ecx
0x180403DEF  je   0x180403E4E      ; 0 → "WordDocument"
0x180403DF1  sub  r8d, 1
0x180403DF5  je   0x180403E45      ; 1 → "Data"
0x180403DFB  je   0x180403E27      ; 2 → 0Table / 1Table
0x180403E01  je   0x180403E27      ; 3 → 0Table / 1Table
...
0x180403E27  cmp  ecx, 3
0x180403E2A  lea  rax, [rip + 0x1F6A41F]   ; → 0x18236E250  "0Table"
0x180403E31  lea  rcx, [rip + 0x1F6A408]   ; → 0x18236E240  "1Table"
0x180403E38  sete r9b                       ; r9b = (which == 3)
0x180403E3C  cmp  r9d, edx                  ; edx = fWhichTblStm（调用方传入）
0x180403E3F  cmovne rax, rcx
0x180403E43  jmp  0x180403EB8
0x180403E45  lea  rax, [rip + 0x1F68A24]   ; → 0x18236C870  "Data"
0x180403E4E  lea  rax, [rip + 0x1F6A4B3]   ; → 0x18236E308  "WordDocument"
```

结论（可直接对上文档）：

- 四个流名在同一个 helper 里：`WordDocument` / `Data` / `0Table` / `1Table`；
- **表流的选择是一个布尔入参**（`edx`），不是这个函数自己去读 FIB；
- `which == 2` 与 `which == 3` 是同一分支，靠 `sete`（which==3）与 `edx` 异或出结果——
  也就是「0Table / 1Table」这一对，由 `fWhichTblStm` 决定。

### fcClx / lcbClx 就是 FIB 的 `+0x1A2` / `+0x1A6`：wwlib.dll `0x180416132`

```asm
0x18041612B  movzx r14d, word ptr [r15 + 6]
0x180416130  mov   edx, ebx
0x180416132  mov   r8d, dword ptr [r13 + 0x1A2]    ; fcClx
0x180416139  mov   ecx, esi
0x18041613B  shr   r14d, 5
0x18041613F  mov   r12, rax
0x180416142  and   r14d, 1
0x180416146  mov   dword ptr [rbp - 0x50], r14d
0x18041614A  call  0x18046A70C
0x18041614F  mov   eax, dword ptr [r13 + 0x1A6]    ; lcbClx
```

`r13` 是 FIB 基址，`+0x1A2` 取 fcClx、紧接着 `+0x1A6` 取 lcbClx——**两个字段相邻**，
正好是 `fibRgFcLcb97` 的第 33 对（`0x9A + 33*8 = 0x1A2`）。这条证据支持了
`docs/doc.md` §2 的做法：按固定索引取，不看 `cbRgFcLcb`。

### FIB 的写入口：wwlib.dll `0x1805E79D8`

```asm
0x1805E79D8  mov word ptr [rbx + 0x144], 0x147    ; nFib = 0x147（Word 2007+）
0x1805E79E1  mov word ptr [rbx + 0x238], 0xA5EC   ; wIdent
```

`0xA5EC` 在 `.text` 里以立即数出现 57 次（其中多数是 `0x0000A5EC` 的 dword 写入），
用 `tools/scan_consts.py` 或直接扫 `EC A5` 就能定位；这是找 FIB 代码最快的入口。

### 方法：不依赖 Ghidra 的三步

1. 在 `.text` 里扫立即数/字符串的字节形态（`EC A5`、UTF-16 字符串）；
2. 把命中处的 VA 换算成文件偏移，用 `tools/disasm.py` 从一个已知指令边界往后反汇编；
3. 需要找引用时，扫 `E8 rel32`（call）和 `48 8D /r rel32`（RIP 相对 lea），
   用 `va + 指令长度 + rel == 目标 VA` 判定。

`tools/disasm.py` 之前只支持 PE32（ImageBase 按 32 位读），对 64 位的 wwlib.dll 会
算错基址、报 "va not in any section"；已按 Optional Header 的 magic（`0x10B` / `0x20B`）
分支修好。

## 6. 规范 vs 实测对照表

| 项目 | 规范说法 | 实测 / 二进制证据 | 影响 |
|---|---|---|---|
| CurrentUserAtom.headerToken 偏移 | 字面理解易读成 +8 | **+12**（MSO.DLL 0x3ADCB6） | 读错→seek 到 0xE391C05F |
| 合法 headerToken | 0xE391C05F | 0xE391C05F **和** 0xF3D1C4DF | 老文件被判非法 |
| UserEditAtom 长度 | 28 | 28 或 **32**（新版多 4 字节） | 越界读/漏字段 |
| PersistDirectoryAtom 的 count | 条目数 - 1 | **就是条目数**（hello 4/4、notes 7/7、encrypted 4/4） | 少读一个 persistId |
| .doc 的 cbRgFcLcb | 0x005D (93) | WPS 写 164、Microsoft 写 183 | 按它算长度会错位 |
| .doc 表流名 | 0Table / 1Table | wwlib.dll 里两个 UTF-16 字符串相邻 | — |
| .xls SST 计数器 | 4 字节 ×2 | 4 字节 ×2（本仓库第一版按 2 字节读，全空） | 文本全部丢失 |
| .xls 纯 ASCII 字符串 | 8-bit（grbit=0） | WPS 也写 UTF-16（grbit=1） | 只按规范解码会乱码 |
| .ppt 标题页文本类型 | 0 (Title) / 1 (Body) | WPS 写 6 (CenterTitle) / 5 (CenterBody) | 标题被判成"其它" |
| .xls ptgAttr 长度 | grbit u16 + data u16（5 B） | 真实文件是 **4 B**：grbit u8 + data u16 | 读到下一个 token 中间，公式错乱 |
| .xls ptgRef 语义 | 相对偏移 | **绝对行列 + 相对标志位** | 引用整表错位 |
| .doc CHPX/PAPX 叠加 | 文档未明说 | 条目之间**不累加**，每段从空属性集开始 | 后面所有段落继承前一段的粗体 |
| .doc 段落格式位置 | PAPX 的 grpprl | WPS 写进样式表（PAPX 为空） | 读不到居中/缩进 |
| .ppt pib 属性号 | 0x0104 | 写作 **0x4104**（带 fBid 位） | 永远找不到图片 |
| .ppt BLIP 记录类型 | PNG = 0xF01D | WPS 写 0xF01E（TIFF 的编号）但内容是 PNG | 按类型判断会解错格式 |
| .doc 脚注文本 | 只在 ccpFtn 区间 | WPS 又复制一份进 ccpText 区间 | 主文档里多出脚注文字 |
| .doc 样式表 STSHI | 首字段是 `cstd` | 两个真实文件都在最前面多一个 `cbStshi`（1118 / 1062）；`STD` 数组从 `2 + cbStshi` 起才恰好走完 `lcb` | 第一步就走进别人的数据，样式名全是乱码 |
| .doc PAPX `bOffset == 0` | 文档未明说 | 表示「同上一条」，不是「无格式」 | 第 2 段之后的样式/缩进全部丢失 |
| .xls BIFF5 `ptgRef` | 与 BIFF8 同构 | **行字带相对标志 + 列只有 1 字节**：`=A2` 是 `44 01 c0 00`，按 BIFF8 读成 `$A$49154` | BIFF5 公式全部错位 |
| .xls BIFF5 `FILEPASS` | 6 字节（类型 + 密钥 + 校验） | **4 字节**：`key u16` + `verifier u16`，没有类型字段 | 解不了 Excel 95 的 XOR 文件 |

## 6.1 StyleTextPropAtom：靠"正好走到末尾"定边界

`StyleTextPropAtom`（`0x0FA1`）的 payload 是 `rgTextPFRun` 紧跟 `rgTextCFRun`，
两段都没有元素个数，也没有长度前缀（MS-PPT 2.9.35）。所以"PF 段在哪结束"这件事
在文件里根本没有标记，只能枚举 PF 段的每个可能边界、试解 CF 段，要求**CF 段正好
走到 payload 末尾**。

`samples/你好.ppt` 是微软 PowerPoint 2016 写的（`SummaryInformation` 里写着
`Microsoft Office PowerPoint`），它把这件事钉死了：标题那一段 26 字节，
`03 00 00 00 | 00 00 | 00 08 00 00 | 01 00 | 03 00 00 00 | 00 00 06 00 | 3c 00 | ff 00 00 fe`
解出「3 字符、居中、60 磅、红色」，副标题 20 字节解出「6 字符、24 磅」，两者都
恰好用完 payload。同一个文件里主母版的 `TextMasterStyleAtom`（`0x0FA3`）也印证了
掩码位（标题级 `0x000A000E` → 10 磅 + 灰色 `89 89 89 fe`）。

实测与规范的两处出入：

| 项 | 规范 | 实测 |
| --- | --- | --- |
| 两段数组的边界 | 各自的 count 之和等于字符数，可据此切分 | `hello.ppt` 的 PF 段 count 是 1，而字符数是 2（段末回车没算进去）；只能靠"CF 段走到末尾"定位 |
| 空文本框 | 未说明 | 空正文框也带 `0x0FA1`，若实现成"格式化上一个文本记录"就会覆盖前一个形状（`pptfmt.ppt` 第 2 页标题被 24 磅盖掉） |

## 7. 复现命令汇总

```console
## 8. 加密：明文边界由「读取器还要看什么」决定

三份加密样本（`samples/encrypted.*`，密码 `secret123`）是逐字节验证的：
先用 `msoffcrypto` 确认密码正确（monkeypatch `DocumentRC4.verifypw` 打印 salt/verifier），
再用本仓库实现解密，比对明文结构是否自洽。结论不是「整条流加密」，而是：

| 格式 | 保持明文的区域 | 实测依据 |
|---|---|---|
| .doc | `WordDocument[0..0x44)`（FIB 头）、表流头 52 字节 | `0Table` 前 4 字节 `01 00 01 00` = vMajor/vMinor，其后才是高熵数据 |
| .xls | **每条记录的 4 字节头** + BOF/FilePass/UsrExcl/FileLock/InterfaceHdr/RRDInfo/RRDHead 负载 + `BoundSheet8` 前 4 字节 | 未解密时仍能逐条走完整个记录流并找到 `FILEPASS@20` |
| .ppt | 持久目录、`UserEditAtom`、`Current User`、`CryptSession10Container` 自身 | 未解密时能读出 4 个持久对象偏移，第 4 个指向 `0x2F14` |

三个被真实文件纠正的点：

1. **旧式 RC4 头是 52 字节，不是 62 字节**：`encrypted.doc` 的 `0Table` = `01 00 01 00` +
   salt(16) + verifier(16) + verifierHash(16)，没有 `EncryptionHeader`，也没有
   `verifierHashSize` 字段（MS-OFFCRYPTO 2.3.6.1 的描述对应的是另一种写出方式）。
2. **`UserEditAtom.encryptSessionPersistIdRef` 在 payload[28..32]**，不是 [26..30]：
   `encrypted.ppt` 的 `UserEditAtom` recLen = `0x20`，`[24..26]` lastView=1、`[26..28]` unused=0、
   `[28..32]` = 4。按 [26..30] 读得到 `0x00040000`，持久目录里查不到，于是静默退化成「未加密」。
3. **持久目录 count 字段 = 条目数**，不是「条目数 - 1」：`encrypted.ppt` 的
   `01 00 40 00` → persistId 1、高 12 位 4，payload 20 字节正好 4 个偏移
   （0 / 0x587 / 0xA633 / 0xAD8D）。三个文件交叉验证：`hello.ppt` 4/20 字节、
   `notes.ppt` 7/32 字节（7 个对象：Document、MainMaster、Slide×2、Notes×2、NotesMaster）、
   `encrypted.ppt` 4/20 字节。全部满足 `payload = 4 + n*4`，即 count 就是 n。

`encrypted.ppt` 的解密结果（块号 = persistId，块大小按密钥位数取整）：

```text
persist 1 @0      → 0f 00 e8 03 7f 05 00 00   Document  (0x03E8, len 0x57F)
persist 2 @0x587  → 0f 00 f8 03 a4 a0 00 00   MainMaster(0x03F8, len 0xA0A4)
persist 3 @0xA633 → 0f 00 ee 03 52 07 00 00   Slide     (0x03EE, len 0x752)
persist 4 @0xAD8D → CryptSession10Container (0x2F14, len 198, 不加密)
```

顺带一个反证：`Current User` 里的 `headerToken` 在 WPS 写的加密文件里仍是
`0xE391C05F`（明文），而 MS-OFFCRYPTO 说加密后应改成 `0xF3D1C4DF`。所以读取器必须
两个 token 都接受 —— 这与 MSO.DLL `0x3ADC5D` 那个校验函数里连着比较两个常量的行为一致。

# 常量 / 字符串
$ uv run --no-project python tools/scan_consts.py MSO.DLL 0xE391C05F 0x1772 --str=WordDocument

# 反汇编（capstone）
$ uv run --with capstone python tools/disasm.py MSO.DLL 0x3adc80 120
$ uv run --with capstone python tools/disasm.py MSO.DLL --back 0x3adcc6 300

# Word：流名选择 / fcClx / FIB 写入口（wwlib.dll 是 PE32+，脚本已支持）
$ uv run --with capstone python tools/disasm.py wwlib.dll 0x180403ddc 200
$ uv run --with capstone python tools/disasm.py wwlib.dll 0x180416123 30
$ uv run --with capstone python tools/disasm.py wwlib.dll 0x1805e79d0 30

# Ghidra（headless，MCP/CLI）
$ GHIDRA_INSTALL_DIR=C:/ghidra_12.2_PUBLIC ~/re/.venv/Scripts/ghlab.exe status
$ GHIDRA_INSTALL_DIR=C:/ghidra_12.2_PUBLIC ~/re/.venv/Scripts/ghlab.exe decompile wwlib.dll 0x...
```

Ghidra 工程里已导入的二进制（`C:\Users\admin\re\proj\ghlab`）：`POWERPNT.EXE`（壳，
无格式代码）、`wwlib.dll`（54 MB，Word 引擎）。分析 54 MB 的 DLL 需要较长时间，
本文的 PPT 证据先用 capstone 静态反汇编拿到，结论与 Ghidra 反编译一致时可互相印证。

## 9. 拿到「微软写的」真值：HKCU 覆盖 HKLM

本文一半以上的结论来自「同一个格式，微软写一遍、WPS 写一遍，然后对拍」。
但在这台机器上 `New-Object -ComObject Word.Application` 永远启动 `wps.exe`，
原因不是代码写错了，而是注册表里同一个 CLSID 注册了两份：

```
HKLM\SOFTWARE\Classes\CLSID\{000209FF-…}\LocalServer32 = …\Office16\WINWORD.EXE /Automation
HKCU\Software\Classes\CLSID\{000209FF-…}\LocalServer32 = …\Kingsoft\…\office6\wps.exe /Automation
```

`HKCU\Software\Classes` 与 `HKLM\SOFTWARE\Classes` 是合并视图，**HKCU 逐值优先**，
所以 ProgID → CLSID → `LocalServer32` 一路走到 WPS。`{00024500-…}`（Excel）和
`{91493441-…}`（PowerPoint）同理，分别是 `et.exe` / `wpp.exe`。

只需临时改写 HKCU 那一个默认值（`TypeLib`、`ProgID` 等仍从 HKLM 读），就能让 COM
落到微软 Office；`tools/ms_samples.ps1` 把三个值备份到内存、生成样本、`finally` 还原，
不留下持久修改。这一步换来了三件以前拿不到的东西：

| 产物 | 以前为什么拿不到 | 换来了什么结论 |
|---|---|---|
| `samples/ms/excel95.xls`（`SaveAs(…, 39)`） | WPS 忽略 `xlExcel9795`，照样写 BIFF8 | 真 BIFF5 `0x0500`；`ptgRef` 的行字带相对标志、列只有 1 字节（§6 表末两行） |
| `samples/ms/xor.xls`（Excel 95 + 修改密码） | WPS 写 RC4 | 真 XOR：`FILEPASS` 只有 **4 字节**，`f2 db 28 96` = `key 0xDBF2` + `verifier 0x9628` |
| `samples/ms/locked.doc`（Word + 打开密码） | WPS 写的是 v1.1 的 52 字节头 | 微软写 **RC4 CryptoAPI 128 位**（`algId 0x6801`、CSP 名带 `\0` 结尾），CryptoAPI 密钥派生得到独立验证 |

另外 `samples/ms/formatted.ppt` 证明微软的实现也会把**空文本框**配上
`StyleTextPropAtom`，这正是「必须用 `pending` 记住刚压入的那一段」这个修复的来源。

## 10. 微软写的 .doc 暴露的两个「约定差异」

同一个字段在 WPS 与微软的实现里可能有不同的约定，只测一种写入器永远发现不了。
`samples/ms/formatted.doc`（Word 2016 写出：无 `WpsCustomData`、有 `\x01CompObj`）一次性暴露了两处：

### 10.1 压缩片段的 `fc` 没有折半

CLX 里的 PCD 是 `fc = 0x40001000`（`bit30` = `fCompressed`），而 CHPX/PAPX 页里的
`rgfc` 从 **2048** 开始。WPS 写的是 `fc = 0x800`——已经折半。

```text
WPS  samples/formatted.doc   PCD.fc = 0x00000800  → 字节偏移 2048   (已折半)
MS   samples/ms/formatted.doc PCD.fc = 0x40001000 → 字节偏移 2048   (需 /2)
```

按 `fc & 0x3FFFFFFF` 直接比较的后果：`char_runs` 有 53 条、`para_runs` 有 37 条，
但 `paragraphs_rich()` 每段 `spans == 0`、`in_table == None`——**格式与表格全部静默丢失**。

### 10.2 `ToggleOperand 0x81` = 取反，不是关

同一文件的 CHPX 页（`pn = 5`，`crun = 53`，`rgfc[0] = 2048`）里，加粗段落的 sprm 是 `35 08 81`：

```text
[0] fc 2048..2049  cb 29  16 68 3b4b3a00 | 30 4a 2900 | 35 08 81 | 42 2a 06 | 43 4a 2400 | 6f 28 01 | 70 68 ff000000
[1] fc 2049..2066  cb 31  15 68 … | 16 68 … | 35 08 81 | 42 2a 06 | 43 4a 2400 | 6f 28 01 | 70 68 ff000000
[2] fc 2066..2087  cb 21  15 68 … | 16 68 … | 36 08 81 | 3e 2a 01 | 6f 28 01
```

Word 自己（COM 读取）确认：第 1 段 `bold = -1, size = 18, color = 255`，第 2 段 `italic = -1`。
所以 `0x81` 必须解释成「相对默认值取反」→ 默认关，取反即开；`0x80` 是「保持原状」。
把它读成「关」的后果是所有加粗/斜体全部消失，而字号、颜色仍然正确——这种
「只丢一半属性」的现象正是最容易被误判成「解析没对齐」的地方。

| 约定 | WPS | 微软 | 读错的后果 |
|---|---|---|---|
| 压缩片段 `fc` | 已折半（`0x800`） | 未折半（`0x40001000`） | 格式/表格全丢，且不报错 |
| `ToggleOperand` | 用 `0`/`1` | 用 `0x81`（取反） | 粗体/斜体全丢，字号颜色还在 |

## 10.1 切除实验：Word 到底强制要求哪几对 FIB 指针

读规范看不出"哪些字段可以不写"。做法是拿 `samples/hello.doc`，逐对把 FIB 的
`fc/lcb` 清零（其余字节不动），用自己的 CFB 写入器重打包，再让 Word 打开：

| 清掉的对 | 索引 | 结果 |
|---|---|---|
| `PlcfBteChpx` + `PlcfBtePapx` | 12, 13 | COM `Documents.Open` 90 秒无返回（挂死） |
| 只清 `PlcfBteChpx` | 12 | 挂死 |
| 只清 `PlcfBtePapx` | 13 | 挂死 |
| `StshfOrig` + `Stshf` | 0, 1 | 明确报错"文档打开失败。" |
| `PlcfSed` | 6 | 明确报错"文档打开失败。" |

对照组：同样的重打包方式、不清任何字段 → Word 正常读出 `paras=5 chars=82`。

结论：**格式页（CHPX/PAPX FKP）不是可选项**。这也解释了从零写 `.doc` 时的现象 ——
只写 FIB + CLX 会挂死，补上两页 FKP 之后 Word 立刻能打开（`docs/doc.md` §14）。

另一个必须用真应用才能发现的问题在容器层：目录项的兄弟链必须按
（名字长度，大写名）排序，否则 Word/WPS 挂死而 Excel 无感（`docs/cfb.md` §8）。

## 10.2 页眉故事：CLX 末 CP 必须比 `ccp*` 之和多 1

症状是最容易误判的那种：带尾注（或批注）的 `.doc` 在 Word 里正文、脚注、尾注
全部正常，**页眉页脚却完全不显示**；`Documents.Open` 不报错、不挂死，
`tools/check_header.ps1` 只给出 `section 1 header: []`。最初归因为「尾注故事和
页眉故事抢同一个 CP」，顺着这个方向把 `ccpHdd`、`PlcfHdd`、SED、DOP、FIB flags
逐个改了一圈，没有一个能改变症状 —— 那些都不是病因。

真正的判据来自 `StoryRanges`：把 Word 造出来的故事全枚举出来
（`tools/check_stories.ps1`），坏文件只有 7 个故事，缺的正好是
`wdHeaderFooterPrimary`（7/9）：

```text
samples/written-notes-header.doc  stories=7   type 1,2,3,12,13,15,16
samples/ms/header-note.doc        stories=9   type 1,2,3,7,9,12,13,15,16
```

也就是说 Word 根本没去构页眉故事 —— 问题在「哪些 CP 属于文件」这一层，而不在
页眉故事的内容里。把 `samples/ms` 下所有 Word 文件的 CLX 末 CP 与 `sum(ccp*)`
对账，规律立刻出来：

| 文件（Word 2016 写） | `sum(ccp*)` | 末 piece CP |
|---|---|---|
| 纯文字（`bookmarks.doc`、`lists.doc`…） | n | n |
| `endnote2.doc` | 65 | 66 |
| `header.doc` | 95 | 96 |
| `header-note.doc` | 171 | 172 |
| `comments.doc` | 97 | 98 |

带任何子故事（脚注/页眉/批注/尾注）时，末 piece 总是多盖一个字符，而那个字符在
流里真实存在（最后一段故事末尾多一个 `\r`）。反向验证：拿 Word 自己的
`header-note.doc`，只把末 CP 172 改成 171（其余字节不动），它的页眉也立刻消失；
再把我们自己的文件改成 172 并在流末尾补一个 `\r`，页眉页脚马上就回来。

排除项（都做过、都无效）：FIB flags `0x1204` ↔ `0x52F0`、四条 piece 合并成
Word 那样一条压缩 piece、`SED.fn` 46 ↔ 0、清空 DOP 那几对 `fclcb`、去掉尾注
故事开头的 `\x02`。

修法：末尾故事（批注、尾注）写两个 `\r`，一个计入 `ccpAtn`/`ccpEdn`、另一个
不计入；页眉故事自带两个字符余量，不需要额外补。`cargo test -p office-doc --lib`
的 `the_piece_table_covers_one_uncounted_character_per_compound_document` 把这个
不变式钉住，真 Word 复核见 `docs/doc.md` §14.7。

## 10.3 段落样式的第一块 `UPX` 以 `istd` 开头

症状很安静：`officedump styles` 能列全样式名，WPS 样例的 `正文` 也带着
`[justify=3 size=10.5pt]`，但只要是我们自己写出去的样式，属性永远是空的。
`StyleSpec::new("My Head").para(ParaProps { justify: Some(3), .. })` 写完再读回来
是 `name=Some("My Head") justify=None`。

把 `grupe` 逐字节拆开就一目了然（`cbUPX` 在左、`grpprl` 在右）：

```text
我们    06 00 | 0f 00 | 03 24 03 00 | 00 00        cbUPX 6, istd 15, sprmPJc 3
Word    13 00 | 01 00 | 05 24 01 06 24 01 ...      cbUPX 19, istd 1, 两个 sprm
WPS     0b 00 | 00 00 | 61 24 03 03 24 03 31 24 00 cbUPX 11, istd 0, 三个 sprm
```

三者的第一块都以**该样式自己的 `istd`** 开头，而且这两个字节计入 `cbUPX`
（MS-DOC 2.9.272 `STD.grupe`：`stk` 为 1、`cupx` 为 2 时第一块前有 `istd`）。
解析器原来把它当 sprm 读，整块就往前错一对字节：`0f 00` 被读成 sprm `0x000F`
（`spra` 0，操作数 1 字节）吃掉 `03`，接着 `24 03` 成了 `sprmPJc`、操作数是补位
的 `00`，于是对齐恒为 0、字号同理丢掉。判据「块必须能被 sprm 恰好走完」
（`fmt::style_upx`）反而让错位的那一块也「凑巧走完」，所以错误一直没被发现。

修法：解析器在「第一块、`stk == 1`、`cupx >= 1`、且开头两字节恰好等于该条 `istd`」
时跳过这两个字节，其余情况照旧。钉住的单测是
`lib::tests::a_paragraph_styles_first_upx_opens_with_its_istd`（跳过）与
`lib::tests::a_first_upx_without_an_istd_prefix_keeps_its_first_sprm`（不跳过），
写入器的回归在 `write::tests::styles_land_in_the_sheet_with_their_properties`
（写成 `justify: Some(1)`、`size_half_points: Some(28)` 再读回来）。修复后
`officedump styles samples/ms/styles.doc` 从只有名字变成 `标题 6 [bold]`、
`标题 [justify=1 size=28pt]` 等一条条带属性。

## 10.4 Excel：图例位置不是一个字段，而是几何

`Legend.Position` 在 COM 上是枚举，但图表子流里**没有对应的位置字段**。做法是
让 Excel 自己写六张图（`$ch.Legend.Position = -4107 / 2 / -4160 / -4131 /
-4152` 加一张默认图）存成 `samples/ms/chart-legends.xls`，再逐个 dif 图表子流：

| 图 | `0x1015` 的框 `x, y, dx, dy` | `0x1041` 图区框 | COM 读回 |
|---|---|---|---|
| 默认 | 3883, 1945, 82, 69 | 340, 149, 3385, 3335 | `-4152` right |
| corner | 3883, 684, 82, 62 | 340, 853, 3385, 2569 | `2` corner |
| bottom | 2003, 3813, 0, 124 | 340, 791, 3555, 2507 | `-4107` bottom |
| top | 2003, 684, 0, 124 | 340, 1040, 3555, 2507 | `-4160` top |
| left | 29, 2284, 82, 62 | 504, 791, 3391, 2756 | `-4131` left |
| right | 3883, 2284, 82, 62 | 340, 791, 3385, 2756 | `-4152` right |

即「图例框在图区框的哪一边」就是位置。`Chart::legend_pos` 用
`LegendPos::classify(area, legend)` 判，六张全中。

两条被否掉的路（都试过）：

* 只改 `Legend` 的框 → COM 读回 `-4161`（既不是预设也不是原值），说明 Excel
  不认这一处；只有把 `0x1041`/`0x1025`/`0x1015`/`0x104F` 加
  `0x089D`/`0x089E`/`0x08A7` 整组框一起换，预设位置才会生效。
* `0x089D`（`FrtHeaderOld`，60 字节）里的 `ordinal` 确实按预设编码
  （Corner 2 / Top 4 / Right 6 / Left 8 / Bottom 0），但 `Bottom` 的 0 与无关
  记录撞车，且只改它 Excel 也不认 —— 只能当「没有图区框」时的兜底。

### 10.4.1 再挖一层：写不出来的不是几何，是 globals

上表那六张图所在的两个文件互相对挖，结论反过来了：**框是影子，`0x089D`
才是开关，而 `0x089D` 只有和 Excel 的 globals 一起才被承认**。

正向（Excel 自己的文件，改一个字节）：`tools/leg-2.xls` 里把 `0x089D` 的第
16 字节 `ordinal` 从 2 改成 6 → `Legend.Position` 就地变 `-4152`（right）；
改成 8 → `-4131`（left）。框一个字节没动。

反向（Excel 自己的文件，删记录）：把 `0x0850`/`0x0852`/`0x0853`/`0x0856`/
`0x089C`/`0x089D`/`0x089E`/`0x08A4`/`0x08A5`/`0x08A6`/`0x08A7` 这 11 种整族删掉，
Excel 读它就是 `-4161` —— 和我们的输出一模一样。`crates/officedump/examples/
mklegendtpl.rs` 的 `DROP` 表扔的正是这 11 种。

整块换（最彻底的一次尝试）：用 `crates/officedump/examples/legtpl.rs` 照常写一个
带图例的 xls，再把 Excel 那份 3046 字节、151 条记录的完整图表子流（`0x089D`
在内，尾部 `0x023E/0x088B/0x001D/0x00EF/0x0867` 也在内）装成
`chart-column-legend.bin`。写出来的子流和 donor 逐字节相同（只差 tab 名、标题
文字和 `0x1003`/`0x1051` 里的行列格子），**Excel 还是报「Office 检测到文件中的
问题」**。

根子在 globals（`/c/tmp/hybrid.py` 按第一张工作表的 BOF 切开比对：我们 8340 字节
126 条，Excel 13768 字节 261 条）：Excel 的 `0x089x` 记录里的字体/格式编号指向
`0x0031 FONT`（26 条，我们 24）、`0x041E FORMAT`（12 条，我们没有）和
`0x00E0 XF`（57 条，我们 16），编号对不上就整份文件判坏。这和坐标轴标题写不
进去（§33.11 之前那节）是同一个病。

四条路全部否掉：只改框 / 只改 `ordinal` / 只补一条 `0x089D`（Excel 直接拒开）/ 
整块换子流。要做只能先把 globals 的 `FONT`/`FORMAT`/`XF` 照 Excel 重做。

## 10.5 `.doc` 域的类型码：手抄的表错了四个常用域

`PlcffldMom` 里每个开始标记的高字节是 [MS-DOC] §2.9.90 `flt`。写入器原来
手抄了一张二十来行的表，其中四个常用域的数字是错的 —— 而错的类型码不会让 Word
报错，只是把域**当成另一个域**：

| 指令 | 正确 `flt` | 旧表 | 旧值其实是 |
| --- | --- | --- | --- |
| `IF` | 7 | 8 | `INDEX` |
| `STYLEREF` | 10 | 90 | `LISTNUM` |
| `INCLUDETEXT` | 68 | 79 | `AUTOTEXT` |
| `AUTONUMOUT` | 52 | 56 | `LINK` |
| `AUTONUMLGL` | 53 | 55 | `IMPORT` |

彻底的办法是不再手抄：`tools/tmp_fieldtypes.ps1` 让 Word 自己
`Documents.Add()` 后对 1..96 号 `wdField*` 逐个 `Fields.Add`，再读回新域的
`Code.Text` 与 `Field.Type`，于是拿到「Word 写的指令 ↔ Word 报的类型码」的真值表
（84 条可插入，其余号 Word 报「参数无效」）。它和[MS-DOC] 的 `flt` 表逐条一致，
也与公开的 `WdFieldType` 枚举一致，所以错的是我们那张手抄表，不是规范。

有几个码规范表里没有，Word 照样报，于是也收进表里：`XE`=4、`TC`=9、`RD`=11、
`TA`=74、`PRIVATE`=77、`DISPLAYNFC`=86、`CITATION`=96。

验证分两层：单测 `write::tests::field_type_codes_are_what_word_writes` 钉住差异码；
`cargo run --example mkfiles` 生成 `samples/written-fieldtypes.doc`（21 个域各一段），
`tools/check_fieldtypes.ps1` 用真 Word 读回：

```text
fields=21 paragraphs=21
  type=33 code=[PAGE] result=[7]
  type=7 code=[IF 1 = 1 "yes" "no"] result=[yes]
  type=10 code=[STYLEREF "Heading 1"] result=[Heading text]
  type=52 code=[AUTONUMOUT] result=[IV]
  type=0 code=[NOSUCHFIELD x] result=[cached]
```

最后一行是设计意图：没收录的指令写 0，Word 报 `wdFieldEmpty`，但缓存结果照样显示。

## 10.6 Excel：图表自带的数要系列自己承认

`.xls` 的图表可以把数值与类别**直接存在图表子流里**，不指单元格。让 Excel 写
一份这样的 donor（`$s.Values = [object[]](5,15,25,35)`）再 diff 记录，得到的形状
在 `docs/xls.md` §33.14：子流末尾一组 `0x0200`（`Dimensions`）/`0x1065`
（`SIIndex`，2=类别、1=数值、3=结束）/`0x0204`（`CachedLabel`）/`0x0203`
（`CachedValue`）。

写侧按这个形状补齐后，Excel 仍报「文件有问题」，之后又出现更奇怪的症状：
能打开，但类别读成
`[3.1869E+231, 5.869E+250, 1.1293E+217, 1.7247E+212]`。这几个数不是乱码，而是
**类别字符串的字节被当成双精度**：`"alpha"` 的缓存体从 `05 00 01 61 00 6c 00
70` 开始，按 `f64` 读正好是 `0x70006c0061010005`。

根因在 `0x1003`（`Series`）的第一个字节：它是一个三值的类型标签，`0x01` 表示
「只有数值是缓存的」，`0x03` 表示「数值和类别都缓存了」，`0x02` 直接打不开。
模板里是 `0x01`，于是 Excel 把后面的 `CachedLabel` 当数值解析。把同一个文件里
那个字节从 `1` 改成 `3`（`/tmp/p4.py one-col-1-1.xls fixed.xls 0x1003 2`，按
记录序号定位、经 `tools/cfbw.py` 的 `stream_map` 换算成文件偏移），类别立刻
正常 —— 之后写侧才按「有没有类别缓存」去写这个字节（无类别时仍写 `0x01`，
对应 Excel 自己写的 `01 00 01 00 03 00 03 00`）。

验证：真 Excel 2016 读 `samples/written-chart-inline.xls` 得到
`series 1: name=[Inline] values=[5,15,25,35] cats=[alpha,beta,gamma,delta]`，同文件
第二个饼图 `values=[10,20,30] cats=[Rent,Food,Fun]`。

两个弯：

* 模板的 `0x200` `Dimensions` 末字得是 0 —— 写成 `1` 时 Excel 直接判文件无效。
* 类别即使一条都没有，`0x1065` 的「类别开始」标记也必须写；少了它 Excel 把类别
  槽当成「缓存了但为空」，饼图读出 `cats=[,,]` 而不是回退到 1、2、3。

### 10.6.1 多条系列：缓存是表，系列记录要成组复制

单系列的缓存组把每个点写成 `point u16 | 00 00`（第二个字是系列号，单系列恒 0）。
让 Excel 写一份两条数组系列的 donor（`SeriesCollection.NewSeries()` 后再
`$s2.Values = [object[]](10,20,30,40)`）就能看到多系列的真实形状：缓存组
**按行铺开** —— 点 0 的系列 0、点 0 的系列 1、点 1 的系列 0……，每个系列的类别
字符都重写一遍（内容相同，只有系列号不同）。`0x0200` 的 `colMac` 仍是 1，不是
系列数。

写侧的三个坑，都是「看起来对、Excel 却读错」：

* 只改缓存组、不复制系列记录块：Excel 只画得出一条系列，另两条没有任何
  `0x1003`／`0x1051`，等于不存在。系列块必须整组复制（`0x1003` →
  `0x1033 Begin` → 四条 `0x1051` → `0x100D SeriesText` → `0x1006` → … →
  `0x1045` → `0x1034 End`），并且 `0x1003` 首字节、`0x1051` 的「有缓存」标志、
  `0x1004/0x1005` 的两条链接都要换成自带数那一版。
* 复制时用了模板里**第二条** `SeriesText`（图例标题 `LEGEND-COLUMN`）当名字，
  因为系列块里 `SeriesText` 出现两次（系列名在前、图例项在后）：克隆只能替换
  第一处，否则系列名变成图例标题。
* 读侧把每个 `CachedLabel` 都塞进 `inline_categories`：类别列表变成
  `alpha, alpha, beta, beta…`，得按系列号过滤，只留系列 0 的那份。

验证：真 Excel 2016 读 `samples/written-chart-series.xls` 的三条系列，
`values` 分别是 `[5,15,25,35]`／`[10,20,30,40]`／`[7,17,27,37]`，`cats` 三条都是
`alpha,beta,gamma,delta`；读侧 `Chart.inline_series` 三组也对得上。

## 11. PowerPoint 的隐含校验：`TextSpecialInfoAtom` 的字符数

写入器生成的文件一度被 PowerPoint 一律判为「Office 检测到文件有问题」，而我们的读取器能完整读回、`Document`/`PersistDirectory`/`UserEditAtom` 与真文件逐字节一致。定位过程（`docs/ppt.md` §9.3）：用 COM 让 PowerPoint 写出**同样文字**的对照文件 `samples/ms/same.ppt`，再 diff 两者最后一个 `Slide` 的子树 —— 唯一差异是：

| 字段 | PowerPoint | 我们（克隆模板后） |
|---|---|---|
| `TextSpecialInfoAtom` (0x0FAA) 首字 | `0x0000000E` = 14 = 标题字符数 | `0x0000000B` = 11 = 模板文字长度 |
| 正文那条 | `0x0000001B` = 27 | `0x0000000C` = 12 |

即该原子的第一个 u32 是「这段文字覆盖的字符数」，PowerPoint 会与 `TextCharsAtom`/`TextBytesAtom` 的长度对账。MS-PPT 2.9.52 只把它记作 `cch`，没有说明它会被校验 —— 这条属于**实测得到、规范未明示**的约束。修好后 PowerPoint 直接接受，两页文字（含中文）全部正确。

## 12. PowerPoint 的出场动画：一条跟着形状走的原子

读 `docs/ppt.md` §9.29 之前先记住结论：动画不在幻灯片级别，也不在 `F00D`
（`ClientTextbox`）里，而是在形状自己的 `OfficeArtClientData`（`F011`）里套一个
`0x1014` 容器、容器里一条 28 字节的 `0x0FF1`：

```text
F011 ClientData { 0x1014 { 0x0FF1 }, 0x0BC3, 0x041F }
```

三条取证路线，按成本从低到高：

1. **先用 COM 造 donor，再用深度优先 walker 找原子。** 顺序扫描记录会跑偏
   （容器的 `recLen` 里含子记录，按 `ver == 0xF` 递归才对）。PowerPoint 2016 的
   `Shape.AnimationSettings` 仍然可用，写一个幻灯片设一个 `EntryEffect` 就能造出
   对照文件；`samples/ms/animw.ppt` 里只有标题那条形状带原子，正是「动画属于
   形状」的直接证据。
2. **把枚举逐条实测，别按公式推。** COM 的 `EntryEffect = (族 << 8) | 变体`，原子
   是 `(族 - 1, 变体)`——但对不齐：COM `769`（水平百叶窗）→ 原子 `(2, 1)`，
   COM `770`（垂直）→ `(2, 0)`，变体号相反。看完规范再按公式写，百叶窗方向就会
   反。最终实现是一张 33 条的实测表（`ENTRY_EFFECTS`）。
3. **注意两套编号「互换」的一对**：`animAfterEffect` 的 `1` 是「变暗」、`2` 是
   「隐藏」，而 COM `PpAfterEffect` 的 `1` 是隐藏、`2` 是变暗。谁按名字猜谁错，
   实测一次就够（`samples/ms/anim3.ppt`：10 张幻灯片扫 `AfterEffect` 与
   `TextLevelEffect`）。

PowerPoint 自己写的原子还有两个固定值可以直接照抄：`flags = 0x0400`
（只有 `fSynchronous`），`slideCount = 1`。

## 12.1 强调、退出、路径动画：一张按簇记账的图，不是一条原子

`docs/ppt.md` §9.30 的结论是：「进场」以外的三种效果根本不在形状里，而在幻灯片
记录自己的 `ProgTags`（0x1388）里那棵时间节点树上。四条实测线索，按价值排序：

1. **`AnimationInfoAtom` 读不出退出。** 用 COM 给同一个形状加一条
   `AddEffect($b, 10); $eff.Exit = -1`，PowerPoint 读回 `Exit=-1`，可那个形状的
   `F011` 里根本没有 `0x1014`（`F011` 长度 28，只有 `0x0BC3` 与 `0x041F`）。同一次
   会话里加一条动作路径（`AddEffect($b, 24)`），`F011` 里出现的原子与「进场」的
   原子**逐字节相同**。所以差异不在形状里。
2. **找差集，不要找特征。** 让 PowerPoint 分别写出「无动画」「只有退出」「进场+
   强调」「进场+路径」四份一页投影片对照文件（`tools/tmp_diffanim.ps1`），
   比较每张幻灯片的顶层记录：四份文件都是
   `03EF / 040C / 07F0 / 1388 / 041D`，只有 `1388` 里的 `138B` 长度在变
   （105 / 1160 / 1922 / 1937）。`138B` 就是答案。
3. **规范能省掉一半的反编译。** [MS-PPT] 的 RecordType 表按编号直接给出
   `0xF144 ExtTimeNodeContainer`、`0xF127 TimeNodeAtom`、`0xF12D
   TimeEffectBehaviorContainer`、`0xF136 TimeEffectBehaviorAtom`、`0xF12A
   TimeBehaviorContainer`、`0x2AFB VisualShapeAtom` 等名字，配合
   `2.8.17 TimeNodeAtom` 的字段表就能把整棵树读出来 —— 这一节没有用到反编译。
4. **两个「看不见」的校验**，都是 PowerPoint 拒收文件（「Office 检测到文件中的
   问题」）的直接原因：
   - `F144` 的 `recInstance` 必须是 **1**；用通用的容器写函数（`ppt(0xF, 0, …)`）
     写 0，字节结构看着完全正常，PowerPoint 一律拒收。
   - `ParaBuildAtom`（0x2B09）必须是 **`recVer` 1、`recInstance` 0**。写反成
     `ver 0 / instance 1` 时，用 difflib 对比我们的记录树与 donor 只会看到一条
     「`2b09 v1 i0` vs `v0 i1`」，而文件已经打不开了。

### 12.1.1 克隆路径：幻灯片必须待在自己的绘图簇里

同一套字节放进 `write_presentation` 打的文件里，PowerPoint 认得；放进
`write_from_slide_template` 克隆出来的文件里，只有**第一张**幻灯片有效果 ——
后面几张的 `1388` 字节明明在，`TimeLine.MainSequence` 却是空的。复制第一张的
`1388` 过去、或者手工平移 spid 都不管用。

做一份对照：让 PowerPoint 自己把模板填成四张（`tools/tmp_pw2.ps1`），再读文档级
`PPDrawingGroup`（0x040B）：

| | PowerPoint 的四张 | 我们克隆的四张 |
|---|---|---|
| 每张的 `F008` 簇号 | 14 / 15 / 16 / 17 | 13 / 13 / 13 / 13 |
| `FDGG`（0xF006）的簇表 | 每簇一条 `(cid, cspid)` | 只有 13 号一条 |
| `spidMax` | 逐簇增长 14339→17411 | 恒为 13315 |

也就是说 **PowerPoint 为每张幻灯片分配一个独立的 id 簇**，文档级的 id 记账
（`F006`）按簇结账；把多张幻灯片塞进同一个簇时，后面的幻灯片虽然字节完整，
却因为簇里没有它们的 id 记录而被忽略。修复方法：第 2 张起的克隆整体平移
`cluster << 10`（`F008` 的 `recInstance` 与末个 id、每个 `F00A` 的 spid），
再往 `F006` 里补 `(cluster, cspid)`。

最后一个坑在 `F006` 的头部四个 dword：`spidMax`、`cspidCur`、`ids issued`、
`clusters`。补簇时把 `clusters` 加对了还不够 —— **`cspidCur` 不是 id 数，而是
「簇数 + 1」**（`minimal.ppt` 13 个簇写的是 14）。漏改这一项，文件当场被拒收，
症状与「`2B09` 的 ver/instance 写反」一模一样。

最终验证（`tools/check_animations.ps1` 读 `TimeLine.MainSequence`）：三张都设退出的
克隆文件是 `slide 1/2/3 effects=1`；五张里第 1、3、5 张有效果时是
`1 / 0 / 1 / 0 / 1`，第 5 张报 `exit=-1 shape=17411`（簇 17）。

## 13. Ghidra：流名选择函数的反编译

`wwlib.dll` 里那个「按编号返回流名」的辅助函数，反编译结果比反汇编更清楚：

```c
undefined *FUN_180403ddc(int which, uint use0Table, ulonglong a3, undefined8 a4)
{
  if (which < 7) {
    if (which == 6) return &UNK_1824bf7e8;
    a4 = 0;
    if (which == 0) return &UNK_18236e308;          /* "WordDocument" */
    if (which == 1) return &UNK_18236c870;          /* "Data"         */
    if ((which == 2) || (which == 3)) {
      if ((which == 3) == use0Table) return &UNK_18236e250;  /* "0Table" */
      return &UNK_18236e240;                                 /* "1Table" */
    }
    ...
  }
  ...
}
```

两点由此定案：

1. **表流是「按布尔入参」选的**，不是这个函数自己读 FIB 的 `fWhichTblStm`：
   `(which == 3) == use0Table` 决定返回 `0Table` 还是 `1Table`。
2. 编号 → 流名的对应关系：`0 WordDocument`、`1 Data`、`2/3 表流`、`4..11` 是
   其余流（`Macros`、`ObjectPool`、`VBA` 之类，字符串在 `0x1824bf7a8` 附近）。

复现命令（ghlab 守护进程 + 已导入的 `wwlib.dll`）：

```sh
curl -s -X POST http://127.0.0.1:8765/ -H 'Content-Type: application/json' \
  -d '{"cmd":"decompile","binary":"wwlib","target":"0x180403ddc","max_lines":60}'
```

**为什么只有这一条 Ghidra 证据**：`wwlib.dll` 54 MB，Ghidra 的全量分析跑了
80 分钟仍未结束（守护进程随后退出），函数索引里只有 8 个条目，按地址反编译
FIB 读取函数时报 `function not found`。因此本文档里 FIB 偏移（`0x1A2`/`0x1A6`
= `fcClx`/`lcbClx`）的证据来自 `tools/disasm.py` 的**反汇编**（§5），而不是反编译。
结论没有被削弱 —— 反汇编看到的 `mov r8d,[r13+0x1A2]` / `mov eax,[r13+0x1A6]`
已经足够定位字段 —— 但「拿到 C 代码」这一步在这个体量的 DLL 上不划算。
教训：**取证目标越小越好**；`POWERPNT.EXE` 只有 7 KB `.text`（它是个启动器，
真正实现格式的代码在 `MSO.DLL` 里），90 个函数秒级分析完，而 `wwlib.dll` 属于
"要么等一小时，要么换工具"。

## 12.2 备注页的三个占位符：少一个 PowerPoint 不说，只是画不出来

`docs/ppt.md` §9.25.2 的结论：一页备注只能是备注母版的三个占位符，写入器原来
只放一个裸文本框，PowerPoint 照样打开文件，只是缩略图和页码没了。取证靠的是
**同一份文件在两个程序里的形状清单**，而不是规范：

```console
$ powershell -NoProfile -ExecutionPolicy Bypass -File tools/check_notes_page.ps1 samples/ms/notes2.ppt
slide 1 notesShapes=3
  shape 1 name=[幻灯片图像占位符 1] type=14 ph=1  l=54  t=90  w=432 h=243 text=[]
  shape 2 name=[备注占位符 2]     type=14 ph=2  l=54  t=346 w=432 h=284 text=[speaker note for slide 1]
  shape 3 name=[幻灯片编号占位符 3] type=14 ph=13 l=306 t=684 w=234 h=36  text=[1]
```

同一脚本读我们写的 `samples/written-notes.ppt`（改之前）：

```text
slide 1 notesShapes=1
  shape 1 name=[Rectangle 1] type=1 ph= l=346 t=72 w=0 h=414 text=[remember to mention the shape tree]
```

`type=1` 是普通矩形，`ph=` 空 —— 这不是占位符，是文本框。两个可用的旁证：

1. **页码不是我们写的。** 改之前第 1、3 页连「1」「3」都没有，改之后立刻出现，
   而写入器从来没写页码 ⇒ 页码来自母版占位符被实例化。
2. **`notes2.ppt` 里这三个形状就在 `Notes` 对象里，不是母版里。** 逐字节看
   `Notes`（0x03F0）的 `PPDrawing → F002 → F003` 有四个 `F004`：组形状
   （spid 0x4000）+ 三个占位符（0x4002/0x4003/0x4004），`F008` 写 `0400000004400000`
   （4 个 id、spidMax 0x4004）。所以「页上有几个形状」是**文件里写死的**，
   母版只提供尺寸与样式。

**为什么照抄形状可行而手写不行**：三个 `SpContainer` 里有 `F00B`（15 条 FOPT，
含 `0x0301`、`0xC380` 这类我们没解完的属性）、`F011` 里的 `0x0BC3`（名字/序号对）
和 `0xF122`（内嵌模板块）。§9.15 已经证明「克隆真实形状可以、合成树被拒」，
这次直接照抄，只改 spid 与 `F00D`。

复现：`tools/check_notes_page.ps1 <相对路径>` 打印每页每个形状的 `type/ph/位置/文字`；
`tools/check_notes.ps1 <相对路径>` 只读第二个形状的文字与字号。

## 12.3 嵌套表格：Word 不认我们写的，是因为行定义不在 `PAPX` 里

`tools/nest.doc`（Word 2016 造：`Tables.Add($doc.Content,2,2)`，填好外层四格，
再 `Tables.Add($outer.Cell(2,1).Range,2,2)` 填内层四格）是这一节的样本，
已收进 `samples/ms/table-nested.doc`。

**读侧一次就对**：Word 的嵌套表格没有任何容器记录，只是内层段落多带一条
`sprmPItap = 2`（`0x6649`，4 字节）。补上这条 sprm 之后，另外两条规矩是读出来的：

| 规矩 | 证据 |
|---|---|
| 内层单元格用 `\r` 结尾，不用 `\x07` | `doc.text` = `outer-11\u{7}outer-12\u{7}\u{7}in-11\rin-12\r\rin-21\rin-22\r\r\u{7}outer-22…` |
| 内层行尾不带 `sprmPFTtp`，改带 `sprmPFInnerTtp`（`0x244C`） | 内层行尾 PAPX = `16 24 01 | 49 66 02 00 00 00 | 4b 24 01 | 4c 24 01 | 96 02 6c 00 | d6 08 …` |

顺带修掉一个只在「有样式 id 的段落」上发作的读侧 bug：`ParaProps::merge` 里没有
`itap`，于是 `paragraphs_rich` 先用样式打底、再合并直接格式时把它丢了，读出来全是
`None`。这个 bug 的隐蔽之处在于 `doc.para_runs` 里是对的，只有 `paragraphs_rich()`
之后才错——两处都对过才发现。

**写侧试了三次，都拍平**：

| 写出去的东西 | Word 2016 读回 |
|---|---|
| 只把内层段落标 `itap = 2`（单元格仍用 `\x07`） | `Tables.Count = 1`，`Rows.Count = 4`（内外两层的行排在一起） |
| 再加 `\x244B`/`\x244C`，内层单元格改 `\r` | `Tables.Count = 1`，`Rows.Count = 2`，内层文字并进外层单元格（`in-11in-12in-21in-22`） |
| 同上，并让内层表格窄于外层单元格 | 同上，宽度不是原因 |

逐条比对 `PAPX` 之后，差别只剩内层行尾的 `TDefTable`：

```text
Word:  d6 08 | 00 02 00 00 | b0 07 | 61 0f | 17        ← 声明 512 字节，只发 9
ours:  d6 08 | 00 02 00 00 | a0 05 | 40 0b | 00 06 | … ← 完整 70 字节
```

紧跟 Word 那条短记录的是一个 4 字节的 `0x646B`，三行依次 `3c 00 00 00`、
`74 00 00 00`、`ac 00 00 00`（每条差 56）。我们的行尾没有这条。所以内层行的定义
很可能被挪到了别处、`0x646B` 只是个指针——没有第二个样本可以抄指针该指向什么，
写侧就停在这里（API 不提供 `Table::with_nested`），读侧照常。

复现：`cargo run -q --bin officedump -- tables samples/ms/table-nested.doc`；
真 Word 核对用 `tools/check_nested.ps1 <相对路径>`（打印 `Tables.Count`、外层行列数、
每个单元格的 `Tables.Count` 与内层行列数）。

## 10.7 Excel：`NAME` 的名字是一个「标志字节 + 字符」，没有第二个长度

定义名称的 `NAME`（`0x0018`）记录前 14 字节是定长的
（`grbit/chKey/cch/cce/ixals/itab` + 四个描述串长度），从第 14 字节起是一个
`ShortXLUnicodeString`——**第 14 字节是宽度标志，字符从第 15 字节开始**。

我们原来的实现按「第 14 字节起算、靠字节形状猜宽窄」读，于是 Excel 自己写的名字
全被啃掉第一个字符：

```
Excel 写的        我们读出来的
MyRange      →    MyRang
Rate         →    Rat
BigCells     →    BigCell
Print_Area   →                （samples/ms/print.xls）
```

内置名（`_xlnm.Print_Area` 等）的名字只有**一个**字符（`0x06`/`0x07`/`0x0D`），
所以 `data[14]` 恰好是宽度标志、`data[15]` 才是字符——偏移错一位反而「碰巧」读对了。
这就是为什么打印区域一直是对的、自定义名字一直是坏的，而且没人发现：坏的字段
（`Workbook::names`）没有调用方。

修的时候还发现 `parse_builtin_area` 用的是同一个「第 15 字节才是字符」的假设，
它其实是**对的**，但依赖的是 `name_len == 2` 这个巧合；一并改成显式读
`data[14] & 0x01` 判断宽窄。

写侧的两个额外发现（都是被 Excel 读回来的结果逼出来的）：

* `itab` 写工作表序号（1 起）时，Excel 的名字框显示 `Data!MyRange`；写 0 才是
  工作簿级的 `MyRange`。规范只说 `itab` 是「名字所属的表」。
* `EXTERNSHEET` 必须**一张表一项**，否则名字的 `ptgArea3d` 只能指第一张表；
  一项是 `(iSupBook 0, itab, itab)`。之前为了让图表能工作只写了一项，名字跨表就
  指错。

复现：`cargo run -q --bin officedump -- names samples/written-names.xls`；
真 Excel 核对用 `tools/check_names.ps1 samples/written-names.xls`
（打印 `Names.Count` 与每个 `Name`/`RefersTo`/`Visible`）。
