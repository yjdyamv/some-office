# some-office：Office 97-2003 二进制格式的逆向笔记 + Rust 实现

微软没有公开 `.doc` / `.xls` / `.ppt` 的完整二进制格式（只有 [MS-CFB]、[MS-DOC]、[MS-XLS]、
[MS-PPT] 这些"事后公开"的规范，且规范与真实文件经常对不上）。这个仓库做三件事：

1. **逆向**：用本地 Office 安装（WINWORD.EXE / EXCEL.EXE / POWERPNT.EXE / wwlib.dll）
   配合 Ghidra（通过 ghlab MCP）验证格式细节，记录在 `docs/`；
2. **实现**：用 Rust 从零写读取器（不依赖任何第三方 crate，`cargo build` 无网络也能过）；
3. **验证**：用 WPS 生成的样本 + Microsoft 官方模板双向对拍；再把自己写出的文件
   交给真的 Word / Excel 打开（`cargo run --example mkfiles` + `tools/roundtrip.ps1`）。

```
docs/            逆向文档（每个格式一篇，含真实字节、偏移、踩坑记录）
  evidence.md    二进制证据：MSO.DLL / wwlib.dll 反汇编，规范与实测的差异
  cfb.md         Compound File Binary：三种格式共同的容器
  doc.md         .doc：FIB + piece table + CHPX/PAPX 格式 + 文本故事
  xls.md         .xls：BIFF8 记录流 + SST + RK + 公式反编译 + 数字格式
  ppt.md         .ppt：记录树 + persist directory + Escher + 图片
  encryption.md  加密：RC4（旧式 / CryptoAPI）+ XOR 混淆，三种格式的加密边界
crates/
  office-cfb/    容器层：FAT / miniFAT / 目录 / 流
  office-enc/    编码层：CP1252 / UTF-16LE
  office-crypto/ 加密层：MD5 / SHA1 / RC4 / XOR 混淆（零依赖）
  office-blip/   OfficeArt BLIP 提取（.ppt 与 .doc 共用）
  office-oleps/  OLE 属性集：SummaryInformation / DocumentSummaryInformation（三种格式共用）
  office-doc/    .doc 读取器 + 写入器（write.rs：字符/段落格式、格式页、多页）
  office-xls/    .xls 读取器 + 最小写入器（write.rs）
  office-ppt/    .ppt 读取器 + 写入器（write.rs：克隆内嵌模板的形状树并替换文字）
  officedump/    命令行工具（info / text / tree / raw / html / media / stories / styles / --password）
samples/         自造样本（WPS 通过 COM 生成，仍是合法的 .doc/.xls/.ppt）
samples/ms/      微软 Office 自己写的参考样本（见 tools/ms_samples.ps1）
tools/           cfb_list.py（Python 原型）、make_samples*.ps1（WPS 样本生成）
                 ms_samples.ps1（临时改写 HKCU 的 CLSID，让 COM 落到微软 Office）
                 scan_consts.py / disasm.py（静态逆向：常量扫描、反汇编）
                 roundtrip.ps1（把我们自己写的文件交给真 Word/Excel/PowerPoint 打开）
                 extract_ppt_template.py（从微软空白稿提取内嵌模板）
```

## 快速开始

```console
$ cargo test                        # 394 个测试（单元 + 真实文件集成 + 随机往返 + 损坏输入）
$ cargo run -q -p officedump -- info samples/hello.doc
$ cargo run -q -p officedump -- text samples/hello.doc
$ cargo run -q -p officedump -- text samples/hello.xls
$ cargo run -q -p officedump -- text samples/hello.ppt
$ cargo run -q -p officedump -- tree samples/hello.ppt      # 记录树
$ cargo run -q -p officedump -- raw  samples/hello.xls      # 主流前 128 字节

# 新增能力
$ cargo run -q -p officedump -- html samples/formatted.doc  # 字符/段落格式 → HTML
$ cargo run -q -p officedump -- stories samples/stories.doc # 主文档/脚注/页眉分开
$ cargo run -q -p officedump -- text samples/formulas.xls   # 公式反编译 + 数字格式
$ cargo run -q -p officedump -- media samples/image.ppt out # 导出图片（.ppt）
$ cargo run -q -p officedump -- media samples/picture.doc out # 导出图片（.doc）
$ cargo run -q -p officedump -- media samples/written-picture.xls out # 导出图片（.xls）
$ cargo run -q -p officedump -- styles samples/formatted.doc # 样式表：istd → 名字 + 样式级格式
$ cargo run -q -p officedump -- text samples/notes.ppt       # 幻灯片 + 演讲者备注
$ cargo run -q -p officedump -- text samples/longstr.xls     # SST CONTINUE（9000 字符单元格）
$ cargo run -q -p officedump -- info samples/ms/chart.xls    # 图表：类型/标题/轴标题/系列/区域

# 自己写文件，再交给真 Office 打开
$ cargo run -q --example mkfiles    # 从零生成 samples/written.doc / written.xls
$ pwsh tools/roundtrip.ps1          # Word 读出 3 段、Excel 读出 A1:A4

# 加密文件（密码都是 secret123）
$ cargo run -q -p officedump -- info samples/encrypted.doc             # → protected
$ cargo run -q -p officedump -- text samples/encrypted.doc -p secret123
$ cargo run -q -p officedump -- text samples/encrypted.xls -p secret123
$ cargo run -q -p officedump -- text samples/encrypted.ppt -p secret123
```

作为库使用（三个解析器的入参都是**整份文件的字节**，内部自己拆 CFB）：

```rust
use office_cfb::Cfb;

fn read_any(path: &str) -> Result<String, Box<dyn std::error::Error>> {
    let bytes = std::fs::read(path)?;
    let cfb = Cfb::parse(bytes.clone())?;
    if cfb.stream("WordDocument").is_ok() {
        Ok(office_doc::parse(&bytes)?.plain_text())
    } else if cfb.stream("Workbook").is_ok() {
        Ok(office_xls::parse(&bytes)?.plain_text())
    } else {
        let doc = cfb.stream("PowerPoint Document")?;
        let user = cfb.stream("Current User").ok();
        Ok(office_ppt::parse_stream(&doc, user.as_deref())?.plain_text())
    }
}
```

## 三种格式的关键差异（一张表）

| | .doc | .xls | .ppt |
|---|---|---|---|
| 主数据流 | `WordDocument` | `Workbook` | `PowerPoint Document` |
| 辅助流 | `0Table` / `1Table` | — | `Current User` |
| 结构 | 固定 FIB + piece table | 扁平记录流 | 记录树 + persist 目录 |
| 文本定位 | CLX → PlcPcd → fc | SST 字符串池 + isst | Escher 容器里的 TextCharsAtom |
| 文本编码 | UTF-16 或 CP1252（按 piece） | UTF-16 或 8-bit（按 grbit） | UTF-16（TextCharsAtom）或 8-bit |
| 最坑的地方 | fc 的 bit30 与 `/2` | SST 两个计数器是 **4 字节** | 必须走 Current User 才能拿到当前页 |
| 增量保存 | 无（整份重写） | 无 | **有**，所以有 persist 目录 |
| 格式 | CHPX/PAPX 格式页 + sprm | XF + FORMAT 格式串 | Escher 属性表 |
| 公式 | 域代码（`Doc::fields()` 已解析出指令与缓存结果，不求值） | RPN token 流（已反编译） | 无 |
| 图表 | 无此概念 | Chart Sheet Substream（已解析类型/标题） | 无此概念 |
| 图片 | `Data` 流（sprmCPicLocation） | `MSODRAWINGGROUP` 的 BLIP 仓库 | `Pictures` 流 + pib |

## 逆向方法

### 1. 先写 Python 原型，再做 Rust

`tools/cfb_list.py` 是最早的原型：把 CFB 拆开、打印目录、dump 任意流的 hex。
所有"真实字节"都来自它，文档里的 hexdump 可以复现：

```console
$ uv run --no-project python tools/cfb_list.py samples/hello.doc
```

### 2. 样本：两种来源，互相印证

- **WPS 生成**（`tools/make_samples.ps1`）：本机 `Word.Application` 等 ProgID 被 WPS
  劫持（CLSID `000209FF-...` → `wps.exe`），所以 COM 生成的其实是 WPS 写的文件。
  好处是它们足够"脏"（非标准 cbRgFcLcb、ASCII 也用 UTF-16、标题页用居中版式），
  正好用来发现规范之外的写法。
- **Microsoft 官方文件**（不需要生成）：
  `C:\Program Files\Microsoft Office\root\Office16\2052\PROTTPLN.DOC`、`PROTTPLV.DOC`、
  `PROTTPLN.XLS`、`PROTTPLN.PPT`、`...\SAMPLES\SOLVSAMP.XLS`（6 个工作表、159 个字符串、
  含真实公式缓存值）。同一个解析器必须两种都能读，否则就是"只对 WPS 有效"。

### 3. Ghidra：规范说不清的地方去问二进制

规范与实测冲突时（例如 persist 目录的 count 语义、SST 计数器宽度），用 Ghidra 反编译
确认常量与分发逻辑，细节见 [`docs/evidence.md`](evidence.md)。

关键结论：`POWERPNT.EXE` 只是壳（.text 只有 7 KB，整个文件里搜不到 `0xE391C05F`），
真正的 PPT 引擎在 `MSO.DLL`；Word 的引擎是 `wwlib.dll`；Excel 的引擎在 `EXCEL.EXE` +
`excelcnv.exe`。所以逆向要找对模块，否则会在壳里空转。

`tools/scan_consts.py` 和 `tools/disasm.py`（capstone）是不依赖 Ghidra 的兜底手段：
前者按 32 位常量/字符串扫 PE 并给出 VA，后者按 VA 反汇编，用来读 `CurrentUserAtom`
校验函数、记录类型分发表这类小片段。

## 已打通的能力

| 能力 | 状态 |
|---|---|
| 文本（三种格式） | ✅ 含中日韩 UTF-16、CP1252、8-bit piece |
| 公式反编译 | ✅ .xls：18 个公式与 WPS 原文逐字一致，SOLVSAMP.XLS 无截断 |
| 数字格式 / 日期 | ✅ 内置 40+ 格式、自定义 FORMAT、1900/1904 序列号、幽灵闰日 |
| `.xls` 图表 | ✅ 类型（折线/饼/圆环/条形/柱形/散点/雷达/面积，由**出现了哪条记录**判定）、图表标题、轴标题、系列名、数值与类别指向的单元格区域**或自带的数值/类别数组**（`Chart.inline_values` / `Chart.inline_categories`，§33.14）、有没有图例与数据标签、图例位置（`Chart.legend_pos`，由框的几何推出）、值轴的刻度；写入器能画图例（`ChartSpec::legend`，位置可用 `legend_at` 指定）；嵌入图表与图表工作表都能找到 |
| `.xls` BIFF5 | ✅ 真 BIFF5 `0x0500`（微软写的 `samples/ms/excel95.xls`），`ptgRef` 的行字带相对标志、列只有 1 字节 |
| 字符格式 | ✅ .doc CHPX：粗/斜/下划线/删除线/字号/颜色/上下标/字符间距/水平缩放/基线偏移/字距调整/底纹（doc.md §14.21、§14.31） |
| 段落格式 | ✅ .doc PAPX：对齐/缩进/间距/行距（单倍/倍数/固定值）/制表位/底纹/边框/列表级别/分页控制（与下段同页、段中不分页、段前分页）（doc.md §14.20、§14.22、§14.23、§14.29） |
| 样式表 | ✅ .doc STSH：`istd` → 样式名（`正文`/`Normal`/`Table Grid`…），微软与 WPS 文件都通过；写入器写 13 条内建槽（`StdfBase` 高 4 位按 Word 逐条取值，否则 Word 整条丢掉内建样式）+ 用户样式（段落/字符），真 Word 认名字与大纲级别（doc.md §14.19、§14.19.5） |
| 样式级格式 | ✅ .doc `STD.grupe` 的 `UPX` sprm（`正文` 的对齐/字号、`Balloon Text` 的 8pt），与直接格式正确分层 |
| 表格 | ✅ .doc 读：`Doc::tables()` 按单元格标记（`U+0007`）切格、按 `sprmPFTtp` 收行，每格保留段落与字符格式，含列宽（`TDefTable`）、行高（`sprmTDyaRowHeight` 的符号即 HeightRule）与 `TCGRF` 合并位，`officedump tables`；写：`write::Table`（边框/底纹/纵向合并/横向合并/行高），`html` 输出 `<table>`/`<colgroup>`（doc.md §14.25、§14.26.4、§14.26.5）；嵌套表格能读（`TableCell::tables`，按 `sprmPItap` 递归），写侧不支持（§14.32） |
| 文本故事 | ✅ .doc：主文档 / 脚注 / 页眉页脚 / 批注 / 尾注 / 文本框 |
| 页眉页脚 | ✅ .doc 读：`Doc::header_footer` / `first_page_header_footer` / `even_page_header_footer`（`PlcfHdd` 槽位）；写：`Documents::first_page` / `even_pages`（`sprmSFTitlePage` + `DOP.fFacingPages`），Word 已验证（doc.md §14.7、§14.11） |
| 多节文档 | ✅ .doc 读：`Doc::sections`（每节 `PageSetup`）；写：`write_document_sections(&[SectionSpec])`，每节独立纸张与方向，真 Word 读回验证（doc.md §14.13） |
| 页面设置 | ✅ .doc 读：`Doc::page`（`SEPX` 的 sprms，含分栏 `PageSetup::columns`）；写：`Documents::page_setup(PageSetup)`，纸张/边距/横向/分栏（含不等宽）/分节符类型/页边框，真 Word 读回验证（doc.md §14.10、§14.24、§14.27、§14.28） |
| 脚注尾注 | ✅ .doc 读：`Doc::footnote_slots` / `footnote_text_slots` / `endnote_slots` / `endnote_text_slots`（`PlcffndRef`/`PlcffndTxt`，尾注在 FIB 第 46/47 对的 `PlcfendRef`/`PlcfendTxt`）；写：`write_document_with_footnotes` + `Documents::notes` / `.endnotes`（`FOOTNOTE_MARK` 即 `U+0002`，`ENDNOTE_MARK` 即 `U+0005`，落笔时改写成 `U+0002`），脚注可自定义标记（`Documents::note_marks`，读侧 `Doc::footnote_marks()`），真 Word 读回验证（doc.md §14.8、§14.8.1、§14.9） |
| 列表 | ✅ .doc 读：`Doc::lists` / `Doc::list_overrides`，`paragraphs_rich()` 每段的 `fmt::Paragraph::list`（`ListKind`/`level`/模板/起始号）；写：`Documents::lists(&[ListSpec])` + 段落的 `ParaProps { ilfo, ilvl }`（`PlfLst`/`PlfLfo`），真 Word 读回验证（doc.md §14.15） |
| 超链接 | ✅ .doc 读：`Doc::hyperlinks()`（`HYPERLINK` 域）；写：`hyperlink(url, text)`，Word 打开即成可点链接（doc.md §14.14）；.xls 见 `Sheet::hyperlinks` / `SheetData::with_links` |
| `.doc` 域 | ✅ 读：`Doc::fields()` 列全部域（指令 + 缓存结果，含嵌套 `IF { PAGE }`、`TOC`、`SEQ`），`officedump fields`（doc.md §14.14.1）；写：`field(code, cached)` 手写任意域，缓存结果靠 FIB 第 16 对 `PlcffldMom` 才显示（doc.md §14.14.2） |
| 文档属性 | ✅ 三种格式共用 `office-oleps`：写 `Documents::summary(Summary)` / `.doc_summary(DocSummary)`、`write_workbook_with`、`write_presentation_with`，读 `Doc::summary` / `Workbook::summary` / `Presentation::summary`（`SummaryInformation` / `DocumentSummaryInformation` 两条流：标题、作者、关键字、模板、修订号、公司、经理、时间、页数/字数；真 Word / Excel / PowerPoint 另存后全部保留，doc.md §14.17、xls.md §28、ppt.md §9.27） |
| 批注 | ✅ .doc 读：`Doc::comments`（`DocComment { anchor, initials, text }`，`PlcfandRef`/`PlcfandTxt` + `ATRDPre10` + `GrpXstAtnOwners`）；写：`Documents::comments(&[CommentSpec])`，正文用 `COMMENT_MARK`（`U+0006`）标锚点，真 Word 读回验证（doc.md §14.16）；.xls 见 `Sheet::comments`（读）与 `SheetData::with_comments`（写，§32） |
| 演讲者备注 | ✅ .ppt 读：`Notes` 持久对象（`SlideListWithText` instance 2 定序，`SlideAtom.notesIdRef` 配对），文本样式按 `TextMasterStyleAtom` instance 2 继承；写：`SlideSpec::with_notes` 生成 `Notes` 页，页上是备注母版的三个占位符（幻灯片缩略图、备注正文、页码），只有正文那个换成文本框且不带 run 属性，字号/颜色/对齐全部继承母版，真 PowerPoint 读回验证（ppt.md §9.25、§9.25.1、§9.25.2） |
| .ppt 文字格式 | ✅ `StyleTextPropAtom`：粗/斜/下划线/字号/颜色/对齐，`html` 输出内联样式；微软样本与 WPS 样本都对拍通过 |
| .ppt 占位符继承 | ✅ 主母版 `TextMasterStyleAtom`（`recInstance` 定类型、按缩进级别查表），run 未写的属性从母版补（`你好.ppt` 标题 44pt、正文 28/24/20/18 阶梯） |
| 图片 | ✅ 读：.ppt `Pictures` 流、.doc `Data` 流（sprmCPicLocation）、.xls 绘图组（`office_xls::picture`）→ PNG/JPEG/GIF/BMP/TIFF/EMF/WMF 原样导出；写：.doc 内联图片、.ppt 图片形状、.xls 浮动图片（Word/PowerPoint/Excel 已验证） |
| .xls 多工作表 | ✅ 读：`Workbook::sheets`（含 `Sheet::hidden`）；写：`write_workbook(&[SheetData])`，各表共享 SST/XF、各自持有列宽行高与冻结，`SheetData::hidden()` 隐藏标签页，真 Excel 读回验证（xls.md §17、§17.1） |
| .xls 表格外观 | ✅ 读：合并单元格 / 列宽 / 行高 / 冻结窗格（`Sheet::furniture`）；写：`write_with_layout` 生成 `MERGEDCELLS`/`COLINFO`/`ROW`/`PANE`，真 Excel 读回验证（xls.md §16） |
| .xls 字体 | ✅ 读：`Workbook::fonts` / `palette` / `font(xf)`；写：`XfSpec` 绑数字格式与字体，真 Excel 读回验证（xls.md §18） |
| .xls 边框与对齐 | ✅ 读：`Xf` 的 `align`/`valign`/`wrap`/`indent`/`border`/`rotation`（`trot`）；写：`BoxBorder` + `BorderStyle` + `XfSpec::rotation`/`stacked`，真 Excel 读回验证（xls.md §19） |
| .xls 单元格填充 | ✅ 读：`Xf::fill`（`Pattern` + 前景/背景色，含内建 56 色调色板）；写：`Fill::solid` / 图案填充，真 Excel 读回验证（xls.md §20） |
| 目录 | ✅ .doc：`table_of_contents(&[&str])` 生成跨段落的 `TOC` 域（`\o "1-3" \h`），Word 打开后 `Fields.Update()` 即按大纲级别填入条目与页码；`table_of_contents_with(&[TocEntry])` 直接写好缓存条目（每条 `HYPERLINK \l` + 嵌套 `PAGEREF`，右对齐点线制表位），真 Word 打开即显示（doc.md §14.30） |
| 书签 | ✅ `.doc` 读：`Doc::bookmarks`（`Bookmark { name, start, end }`，`SttbfBkmk`/`PlcfBkf`/`PlcfBkl` 三个 FIB 对）；写：`Documents::bookmarks(&[BookmarkSpec])`，位置用「段落下标 + 段内字符下标」，不往正文加字符，真 Word 读回验证；文档内跳转用 `hyperlink_to(bookmark, text)`（doc.md §14.18、§14.18.1） |
| 样式 | ✅ `.doc` 读：`Doc::styles`（`StyleDef { name, para, char }`，下标即 `istd`）；写：`Documents::styles(&[StyleSpec])`（段落样式 `StyleSpec::new`、字符样式 `StyleSpec::character`，run 用 `CharProps::style_id` 加入），调用方样式从 `istd` 15 起，前 15 槽写 Word 的内建样式，真 Word 读回样式名与属性（doc.md §14.19） |
| .xls 批注与超链接 | ✅ 读：`Sheet::comments`（作者 + 正文 + 逐字符字体 `Comment::runs`，正文在 `OBJ`/`TXO` 里；框的位置 `Comment::at`/`to`，xls.md §32.6）与 `Sheet::hyperlinks`；写：`SheetData::with_comments(&[CommentSpec])`（`NOTE`/`OBJ`/`TXO` + Escher 批注框，§32.5 的 `CommentSpec::styled` 可逐字符换字体/字号/粗斜/颜色，`anchored(from, to)` 把框钉到任意单元格范围，§32.6）与 `SheetData::with_links`（`HLINK`，`Link::with_tip` 悬停提示 / `to_sheet` 内部跳转 / `spanning` 跨格），真 Excel 读回验证（xls.md §21、§32） |
| .xls 数据验证 | ✅ 读：`Sheet::validations`（列表/整数区间/区域列表，含提示与错误文本）；写：`SheetData::with_validations`（`Dv` + `DVal`），真 Excel 读回验证（xls.md §22） |
| .xls 自动筛选 | ✅ 读：`Sheet::filter`（从 globals 的 `_FilterDatabase` 名字取区域）；写：`SheetData::with_filter`（`AutoFilterInfo` + `Name`），真 Excel 读回验证（xls.md §23） |
| .xls 工作表视图 | ✅ 写：`Layout::gridlines`/`headings`/`outline_symbols`/`zoom`（`WINDOW2` 的 grbit + 偏移 12，另写 `Scl`）；读：`Sheet::furniture` 的同名字段（xls.md §31） |
| .xls 分组（大纲） | ✅ 写：`Layout::group_rows`/`group_columns`/`collapse_rows`/`collapse_columns`；读：`Sheet::furniture.outlined_rows`/`outlined_columns`，真 Excel 读回 `OutlineLevel` 与隐藏状态（xls.md §30） |
| .xls 图表 | ✅ 写：`SheetData::with_charts(&[ChartSpec])`（折线/柱形/条形/饼/面积/圆环/散点/雷达，`ChartSpec::title`/`series`/`categories`/`span`，子流按记录布局算出来，真 Excel 读回类型/标题/系列名/数值/类别；数据可以来自单元格区域，也可以直接给数值数组：`ChartSpec::inline` / `inline_categories`，工作表里不需要任何数据单元格，§33.14）；读：`Sheet` 的图表子流解析（类型/标题/轴标题/系列名/区域或自带数组）。同一工作表可放多张（xls.md §33） |
| .xls 图片 | ✅ 写：`SheetData::with_pictures(&[PictureSpec])`（图存进 `MSODRAWINGGROUP` 的 BLIP 仓库，工作表只放框，可与批注/图表混排，真 Excel 读回 `Shapes.Count`/位置）；读：`office_xls::picture::pictures`（PNG/JPEG/BMP 原样取出，含所在单元格与跨度），`officedump media` 导出（xls.md §34） |
| .xls 条件格式 | ✅ 读：`Sheet::conditional`（`ConditionalRange` / `CF`+`DXFN` 的字体、填充、边框）；写：`SheetData::with_conditional`、`ConditionalSpec::{compare,between,formula}`、`Dxf`，真 Excel 读回规则并显示黄底加粗/红字/线框（xls.md §29） |
| .xls 富文本 | ✅ 读：`Cell::runs`（`Option<RichText>`，每个 `(起始字符, Font)`，字体已按 `ifnt` 解析）、`Workbook::sst_runs`（未落进单元格的字符串也能看到原始段）；写：`Cell::runs`，段里可以换字体、字号、粗斜体、颜色（默认 56 色表里的颜色逐字符生效；表外颜色只保证字号/粗斜体，见 xls.md §36.4），真 Excel 逐字符读回验证（xls.md §36） |
| .xls 定义名称 | ✅ 读：`Workbook::defined_names`（`DefinedName { name, builtin, hidden, formula, rgce }`，区域/常量/公式三种都反编译成文本，内置名给出 `Print_Area` 这类可读名），`officedump names`；写：`SheetData::with_defined_names(&[DefinedNameSpec])`，`DefinedNameSpec::new(name, "Data!$A$1:$B$3")` / `.hidden()`，跨表引用与 `=Rate*2` 这种指向另一个名字的公式都支持，真 Excel 读回 `Names.Count`/`RefersTo`/`Visible`（xls.md §35） |
| .xls 工作表保护 | ✅ 读：`Sheet::protected` / `password_hash`；写：`SheetData::with_protection`、`XfSpec::unlocked`，真 Excel 读回 `ProtectContents` 与锁定状态（xls.md §27） |
| .xls 隐藏行列 | ✅ 读：`Furniture::hidden_columns` / `hidden_rows`；写：`Layout::hide_column` / `hide_row`，真 Excel 读回验证（xls.md §26） |
| .xls 打印设置 | ✅ 读：`Sheet::print`（`SETUP` + 四个 `*MARGIN` + `HEADER`/`FOOTER`）；写：`SheetData::with_print(PrintSetup)` / `with_print_area` / `with_print_titles`，纸张/方向/边距/页眉页脚/打印区域/重复标题行，真 Excel 读回验证（xls.md §25） |
| .xls 标签颜色 | ✅ 读：`Sheet::tab_colour`（`SHEETLAYOUT` 里的 16 字节 `Color`）；写：`SheetData::with_tab_colour`，任意 RGB 都行（颜色不经调色板），真 Excel 读回验证（xls.md §37） |
| HTML 输出 | ✅ 三种格式都带样式（doc 富文本、xls 表格、ppt 分页） |
| 页序 / 工作表序 | ✅ .ppt 走 persist 目录，.xls 走 BOUNDSHEET |
| 写文件 | ✅ `office_cfb::write`（容器，目录树按规范排序）、`office_doc::write_document` / `write_document_with` / `write_document_with_footnotes`（.doc：粗/斜/下划线/字号/颜色/对齐/缩进 + 格式页 + 多页 + 表格/图片/页眉页脚（含首页与偶数页）/脚注（含自定义标记）/尾注/页面设置（含分栏、不等宽分栏、分节符类型、页边框）/多节/超链接/列表/批注/书签/样式/行距/字符间距/制表位/底纹/边框/表格边框与单元格底纹/纵向合并/横向合并/行高/文档属性，Word 已验证）、`office_xls::write_minimal` / `write_with_layout` / `write_workbook`（.xls：单元格、数字格式、公式、合并单元格、列宽行高、冻结窗格、隐藏行列、工作表保护、多工作表、字体/边框/填充/对齐、超链接、数据验证、条件格式、分组、工作表视图、批注（含逐字符字体）、图片、图表、打印设置、标签颜色、文档属性，Excel 已验证）、`office_ppt::write_presentation`（.ppt：**自包含**，空白演示流由 `plain_stream()` 按记录拼出，支持文字、图片、演讲者备注、幻灯片切换、隐藏幻灯片、自动形状、形状出场动画（含强调/退出/动作路径）、形状单击动作与文本内超链接（ppt.md §9.31）、幻灯片尺寸（`write_presentation_sized`，4:3 / 16:9，ppt.md §9.6.6）与文档属性，PowerPoint 已验证） |
| 加密 | ✅ 旧式 RC4 v1.1 / RC4 CryptoAPI 128 位（三种格式）、XOR 混淆（.xls 逐记录解密；.doc 的 `fObfuscated` 走 `lKey` 校验 + 整体去混淆） |

## 测试策略

三层，缺一不可：

| 层 | 位置 | 证明什么 |
|---|---|---|
| 单元 | 各 crate 的 `mod tests` | 单个解析器的字节级行为（RK 编码、sprm 长度、BLIP magic…） |
| 真实文件集成 | `crates/officedump/tests/formats.rs` | 微软与 WPS 写出的真实文件能读对（`samples/`、`samples/ms/`） |
| 随机往返 | `crates/officedump/tests/roundtrip_props.rs` | 写入器的输出能被自己的读取器还原：CFB 流集合、`.xls` 单元格、公式 `compile`↔`decompile`、`.doc` 格式/表格、`.ppt` 多页文字 |
| 损坏输入 | `crates/officedump/tests/robustness.rs` | 所有样本被截断到 24 个长度、或被随机改 3–22 个字节后，三个读取器都**只返回 `Err`，不 panic**（`catch_unwind` 兜住，失败信息带文件与字节位置） |

随机测试用自带的 xorshift64* 生成数据（无第三方依赖），失败信息里带 seed，
因此可复现。最后一道关是**真实程序**：`tools/roundtrip.ps1` 让 Word、Excel、
PowerPoint 打开写入器产出的文件并回读内容 —— 只有它们能证明字节"合法"而不只是
"自洽"。

证据链见 `docs/evidence.md`（规范与实测的对照表、Ghidra 反编译片段、复现命令）。

## 已知限制

### 模板版权清理（进行中）

库的写入器曾经携带若干从真 Office 文件里剪出的二进制模板（`include_bytes!`）。
下表中的都已改为代码生成、并在真 Office 里验证等效：

| crate | 已清除 | 验证 |
|---|---|---|
| office-doc | `picture-data.bin`（PICF+SpContainer+FBSE+BLIP 全计算，名字/uid 自选） | Word 打开，inline 形状照认（doc.md §14.6） |
| office-xls | `picture-frame.bin`、`picture-obj.bin`、`chart-obj.bin`（ftCmo/属性表自算；孤儿中文名丢弃）、`picture-bstore.bin`、`chart-group.bin`（本就无引用） | Excel 锚点/图表照常 |
| office-xls | `chart-frame.bin`（F00A msoChart + 6 属性 + 自名 complex 尾） | Excel 两图照常 |
| office-xls | 32 份 `chart-*.bin`（八种图 × 无图例/图例/标签/图例+标签）：子流改为按记录布局从零拼（`CHART_*` 常量，`chart_substream()`），不再有 donor 快照 | 八种图 × 无图例/图例/标签/图例+标签 共 32 份在真 Excel 2016 里读回：类型、图例、标签、`0.0%` 格式、标题、系列名、点数全部正确，且都能正常打开（xls.md §33.6、§33.10、§33.12）；同一张矩阵另有内存往返单测 |
| office-ppt | 五个自动形状 + `picture-shape.bin` + 三个备注占位符（`shape_container()`：spt/属性表/锚点/F011/F00D 全计算，donor 中文名 → `"shape"`） | PowerPoint：AutoShapeType/锚点/文本/备注页全部一致 |
| office-ppt | `emphasis-set.bin`/`exit.bin`/`path-move.bin`（0x1388 时间树的行为层，逐记录拼装） | 与 donor 逐字节比对，仅 spid 补丁位不同；产出文件与模板版完全一致（ppt.md §9.30） |
| office-ppt | `templates/minimal.bin`（55401 B 的 `PowerPoint Document` 流：Document 骨架、主母版、一个版式、备注母版）改为 `crates/office-ppt/src/plain.rs` 里按记录树拼出的 `plain_stream()`，只有 `PPDrawing` 那几段绘图数据按字节钉住 | 与旧模板逐字节相同（55401 B），`samples/*.ppt` 一个字节没变，76 个单测照旧通过，真 PowerPoint 2016 打开 `samples/written.ppt` 正常（ppt.md §9.24） |
| office-xls | `globals.bin`（测试专用字节比对基准）移到 `samples/ms/globals-donor.bin`，测试运行时读取 | 测试照常通过 |

### 其他限制

| 限制 | 说明 |
|---|---|
| `.ppt` 写入器的骨架是一份实测流 | `crates/office-ppt/src/plain.rs` 的 `plain_stream()` 逐字节复现了当年内嵌的 55401 B 空白稿流（微软 PowerPoint 写出的 `PowerPoint Document`，`tools/extract_ppt_template.py` 导出、`examples/trimtemplate.rs` 当年裁到四个对象）；记录树是代码，`PPDrawing` 是钉住的字节。见 ppt.md §9.24/§9.25 |
| 写入器的 globals 是一份实测记录表 | `crates/office-xls/src/globals.rs` 里按记录列出真 Excel 写出的 globals（不是模板文件），动态部分（`FONT`/`FORMAT`/`XF`/`SST`/`BOUNDSHEET`）由写入器算，见 xls.md §15.2 |
| 写入器不支持的细节 | `.doc` 的域用 `field()` 手写任意代码，缓存结果能显示（靠 `PlcffldMom`，doc.md §14.14.2）；类型码表（`field_type_code`，[MS-DOC] `flt` 共 90 条，Word 逐条 `Field.Type` 核对，§14.14.2）没收录的指令写 0，Word 报 `wdFieldEmpty` 但结果照显、尾注与脚注都可写自定义标记（`Documents::note_marks` / `endnote_marks`）（表格、图片可以写：`TDefTable` / `sprmCPicLocation`+`Data` 流，都经 Word 验证；嵌套表格只能读，写出去 Word 会把内层拍平，doc.md §14.32）；`.xls` 图表数据来自单元格区域或 `ChartSpec::inline` 直接给的数值数组（§33.14），多条系列各用各的数（`ChartSpec::inline_series`，§33.14「多条系列」），但**一条系列只能用一种**（公式可以写：`compile` 把文本编成 `rgce`；逐格数字格式可以写：`write_with_formats`；三者都经真 Excel 验证）；`.ppt` 的动画有出场效果（`SlideSpec::with_title_animation` / `with_body_animation`，`AnimationInfoAtom` 0x0FF1，33 种 `EntryEffect` 逐条实测，ppt.md §9.29）与强调/退出/动作路径（`with_title_effect` / `with_body_effect`，`EffectKind::{Emphasis, Exit, MotionPath}`，写在 `ProgTags` 0x1388 的时间节点树里，ppt.md §9.30）（切换效果可以写：`SlideSpec::with_transition`，ppt.md §9.26；隐藏幻灯片可以写：`SlideSpec::hidden`，ppt.md §9.26.1；自动形状可以画矩形、椭圆、圆角矩形、三角形与箭头，填充色、轮廓色/粗细/虚线、无线条与无填充都可控，形状里还能写字、能旋转翻转、能带阴影：`SlideSpec::with_auto_shape`，ppt.md §9.28–§9.28.5））；图片尺寸可控（`ClientAnchor` = `top,left,right,bottom`，1/8 pt，见 ppt.md §9.5） |
| XOR 只测了合成流 | ~~已关闭~~：`samples/ms/xor.xls` 是微软 Excel 95 带修改密码保存的真文件（4 字节 `FILEPASS`），往返测试仍保留作无文件回归 |
| `.doc` 的 XOR 混淆没有微软样本 | 密钥派生由真 `.xls` 钉死、边界由自造的 `samples/obfuscated.doc` 验证（§5.2）；Word 2016 已不再写这种保护 |
| 图表只读「是什么」 | .xls 图表能给出类型/标题/轴标题/系列名、数值与类别指向的单元格区域（`Chart.values`/`Chart.categories`，xls.md §33.9）或自带的数值/类别数组（`Chart.inline_values`/`Chart.inline_categories`，§33.14），以及图例与数据标签的**有无**（`Chart.legend`/`Chart.data_labels`）和图例位置（`Chart.legend_pos`，`LegendPos`，由图例框落在图区框的哪一边推出，§33.10）；写侧图例位置可设（`ChartSpec::legend_at`）：上/下两个预设真 Excel 2016 读回 `xlTop`/`xlBottom`，右/左/角画到指定的一边、尺寸按内容算对，我们自己的读侧凭几何照样认得出这三个位置，但 Excel 读回自定义（Excel 打开时重算布局再拿缓存逐字节比对，差一个单位都不认，xls.md §33.10）；标签的数字格式只读自定义的那一种（`Chart.label_format`，内建格式 Excel 不记录，§33.10）；写侧能画图例（`ChartSpec::legend`）、能印数据标签并给标签设数字格式（`ChartSpec::labels` / `label_format`，§33.10） |
| 无公式求值 | 只还原公式文本，不计算（缓存值来自文件） |
| BIFF5 只测了合成流 | ~~已关闭~~：`samples/ms/excel95.xls` 是真正的 BIFF5（`0x0500`），并据此发现 BIFF5 的 `ptgRef` 编码与 BIFF8 不同（§12.1） |

## 参考规范

- [MS-CFB] Compound File Binary File Format
- [MS-DOC] Word (.doc) Binary File Format
- [MS-XLS] Excel Binary File Format (.xls)
- [MS-PPT] PowerPoint (.ppt) Binary File Format
- [MS-ODRAW] Office Drawing (Escher) Binary File Format

规范是"事后文档"，与真实文件有出入的地方在 `docs/` 里都标了「实测」与「坑」。
