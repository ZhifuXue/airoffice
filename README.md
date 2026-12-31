# AirOffice · 轻氧办公（本地离线桌面版 v1.13.4）

> **给办公一口纯净氧气 · 100% 本地离线独立桌面软件（非网页在线版）** — Windows 原生安装包 `.exe` 仅 **3.2 MB**，macOS 原生免置灰 `.zip` / Apple UDIF `.dmg` 仅 **3.6 MB**（M 芯片专版）/ **7.3 MB**（Apple Silicon + Intel 双架构通用版）。双击安装即打开独立原生桌面窗口并**自动接管全部 26 类办公与文档格式的默认打开应用**，保存的 `.docx` / `.xlsx` / `.pptx` / `.pdf` / `.rtf` / `.csv` 经真实第三方引擎验收 **100% 完美兼容 WPS Office、Microsoft Office (2016–365)、LibreOffice 与 Apple iWork（零修复弹窗、零隐形图表、零公式报错、零格式错位）**，**支持真静默升级（先后台多源拉取并校验完安装包，就绪后再弹窗一键秒级重启，100% 保留所有打开记录与草稿且旧包零残留）**，**内置 6 大独立左侧边栏工作台（文字 Word / 独立 MD / 独立 JSON / 表格 Excel / 演示 PPT / PDF）**，同时坚持 **极简清爽的单行工具栏（≤ 48px）与下拉收纳哲学**。

- **🌐 官方下载主页（含实时下载量/用户数统计 & macOS「已损坏」1 秒解禁命令一键复制）**：[https://zhifuxue.github.io/airoffice/](https://zhifuxue.github.io/airoffice/)
- **🐙 GitHub 开源仓库主页（源码 / Releases / Issues）**：[https://github.com/ZhifuXue/airoffice](https://github.com/ZhifuXue/airoffice)
- **☁️ Google 云盘全平台镜像**：[AirOffice 本地离线小安装包云盘目录](https://drive.google.com/drive/folders/1ItGrlF8UL3BMoISY5zOjrxJaKIXGGG5t)

---

## 立即下载本地小安装包（`.exe` & `.zip` / `.dmg`）

| 操作系统 | 安装包文件（点击一键下载） | 体积 | 原生桌面架构与特性 |
| :--- | :--- | :--- | :--- |
| **macOS Apple Silicon 专版 (M1~M4)** | [**AirOffice-Mac-1.13.4-AppleSilicon-arm64.zip**](https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-Mac-1.13.4-AppleSilicon-arm64.zip) / [`.dmg`](https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-Installer-1.13.4-macOS-AppleSilicon-arm64.dmg) | **~3.6 MB** | Apple M 芯片免置灰直装包 + Apple UDIF `.dmg`（后台静默拉包就绪再弹窗重启 + WPS/MS Office 完美兼容） |
| **Windows 10 / 11 (x64)** | [**AirOffice-Setup-1.13.4-Windows-x64.exe**](https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-Setup-1.13.4-Windows-x64.exe) / [绿色便携 `.exe`](https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-Portable-1.13.4-Windows-x64.exe) | **~3.2 MB** | 原生 Win32 独立桌面窗口（免 UAC 注册默认打开 + WebView2 + 后台静默拉包就绪提示重启） |
| **macOS Intel & 全机型通用** | [**AirOffice-Mac-1.13.4-Intel-x64.zip**](https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-Mac-1.13.4-Intel-x64.zip) / [通用 `.dmg`](https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-Installer-1.13.4-macOS-Universal.dmg) | **~3.8 MB / ~7.3 MB** | Intel 专版及 `0xCAFEBABE` Apple Silicon + Intel 双架构 Universal 通用镜像 |
| **Ubuntu / Debian Linux (x64)** | [**AirOffice-1.13.4-Linux-amd64.deb**](https://github.com/ZhifuXue/airoffice/raw/main/releases/AirOffice-1.13.4-Linux-amd64.deb) | **~3.0 MB** | 标准 `.deb` 桌面安装包（含 `postinst` 自动接管 `xdg-mime` 默认关联与桌面启动器） |

### ✨ v1.13.4 真静默升级：后台拉取校验完成，再弹窗提示一键重启
- **下载过程全程静默零打扰**：桌面端检测到新版本后不再立刻弹窗打断写作，而是第一时间在后台静默下载适配当前系统的安装包，并支持多源镜像自动容灾（`github.com/raw` → `raw.githubusercontent.com` → 镜像下载入口）与静默退避重试，同时严格执行 64 位 SHA-256 签名完整性校验。
- **安装包就绪后主动弹窗提示重启**：待安装包在本地完全拉取并校验通过后，弹窗才正式出现（`新版本 vX.Y.Z 已就绪，重启即可升级`）；点击「立即重启升级」直接 0ms 复用已校验安装包执行原子替换并重启，无需等待下载，100% 保留全部打开记录、多页签与草稿，自动删除旧版本与下载安装包零磁盘残留。
- **双模式无感切换 & 缓存防陈旧**：支持点击「稍后（退出时自动升级）」在关闭软件时静默完成替换；若等待期间云端发布了更新构建（不同 SHA-256），后台自动作废旧缓存重新拉取；手动点击「检查更新」时若正在后台拉取，弹窗实时展示拉取进度，关闭后自动切回后台守护并在就绪瞬间提示重启。

### ✨ v1.13.3 WPS Office / Microsoft Office / LibreOffice 零报错全格式保存兼容加固
- **Word (`.docx`) 严格 ECMA-376 互操作升级**：完整生成 `word/theme/theme1.xml`（等线/Calibri 中英文字体方案）、`word/webSettings.xml` 与完备默认样式表（`DefaultParagraphFont` / `TableNormal` / `NoList` / `Hyperlink` / `FootnoteReference` / `FootnoteText`）；彻底修复图片 `<wp:docPr>` 与 `<pic:cNvPr>` 共用重复 ID、空段落被导出为双倍行距 `<w:br/>`、纯表格文档带批注触发孤儿批注警告的问题；双向无损保留页眉/页脚/`{PAGE}`/`{NUMPAGES}`（外部无页脚文档编辑后保存绝不擅自注入页脚）、`<w:keepNext/>` / `<w:keepLines/>` / `<w:pageBreakBefore/>`、固定表格列宽 `<w:tblLayout w:type="fixed"/>` 与行高 `<w:trHeight>`。
- **Excel (`.xlsx`) 零隐形图表、零 `#NAME?`、零修复弹窗**：全量切换为原生去重 `xl/sharedStrings.xml`（`t="s"`）并补齐 `xl/theme/theme1.xml` 与动态数组元数据 `xl/metadata.xml`（`XLDAPR` + `cm="1"`，彻底避免 Excel 365 / WPS 对 `UNIQUE`/`SORT`/`FILTER` 强插 `@` 隐式交集符号）；修复柱状图/折线图/饼图缺色隐形与标题缺失、3 参数 `=SPARKLINE(range,"line","#10B981")` 导出为原生 `<x14:sparklineGroups>` 零 `#NAME?`、45+ 现代函数 `_xlfn.`/`_xlfn._xlws.` 命名空间前缀、行内下拉列表数据验证强制遵守 255 字符上限防 Excel/WPS 修复提示、嵌入图片补齐 `<a:xfrm>`、多行文本自动 `wrapText="1"` 与 18 位身份证号锁定 `@` 文本格式。
- **PowerPoint (`.pptx`) 彻底根除含备注演示文稿修复提示**：只要演示文稿包含演讲者备注，自动生成完整 `ppt/notesMasters/notesMaster1.xml`、关系清单与 `presentation.xml` `<p:notesMasterIdLst>`；彻底清除全部非法的 DrawingML `<a:t xml:space="preserve">` 属性；修复折线图 `<a:ln>` 描边与 `<c:marker>` 数据点、负角度旋转归一化为 `[0, 21600000)`、表格单元格斜体/下划线/字体保留及母版 `p:txStyles` / `p:defaultTextStyle`。
- **全套件图片防红叉 + RTF / PDF / ZIP 底层加固**：保存 `.docx`/`.xlsx`/`.pptx` 前自动将 `WebP` / `SVG` 插图在本地无损转码为 `PNG`（杜绝旧版 Office 与 WPS 显示红叉）；修复 RTF 表格跨单元格/跨段落颜色泄漏（`\plain` 严格隔离）与 `colspan` 合并列宽错位；加固 ZIP 路径规范化与重名去重、XML 1.0 孤立代理对剥离以及 PDF 标准二进制头与 `/CreationDate` / `/ModDate` 元数据；全格式通过 **LibreOffice 24.2（Writer/Calc/Impress）+ `python-docx` + `openpyxl` + `python-pptx` + `pypdf`** 真实第三方引擎双向编辑往返与逐页渲染视觉验收。

### ✨ v1.13.2 安装即默认接管全套办公与文档格式（macOS / Windows / Linux 全平台）
- **默认接管 26 类办公与文档格式（同时绝不劫持浏览器/系统纯文本）**：安装后自动将 `.docx` / `.doc` / `.docm` / `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv` / `.pptx` / `.ppt` / `.pptm` / `.pdf` / `.md` / `.markdown` / `.json` / `.jsonc` / `.jsonl` / `.yaml` / `.yml` / `.xml` / `.sql` / `.toml` / `.rtf` / `.odt` / `.ods` / `.odp` 设为默认由 AirOffice 打开；通用 `.html` / `.txt` / `.log` / `.conf` / `.ini` 等保留为右键「打开方式（Alternate）」，绝不劫持浏览器或系统纯文本编辑器。
- **macOS 原生 LaunchServices 接管**：通过纯 Go `CoreServices` 原生接口（`LSRegisterURL` + `LSSetDefaultRoleHandlerForContentType` + `UTTypeCreatePreferredIdentifierForTag` 动态 UTI 解析）并完善 `Info.plist` `LSHandlerRank = Owner` 与 `UTImportedTypeDeclarations`，无论通过终端一键命令、`Install-macOS.command`、`.dmg` 拖入「应用程序」首次启动还是云端无感升级，均自动生效。
- **Windows 免 UAC 注册 & Linux `xdg-mime` 自动绑定**：Windows 安装向导与便携版首次运行自动写入 `HKCU` ProgID / `Capabilities` / `RegisteredApplications` 与 26 种扩展名默认关联并刷新 Explorer 图标缓存（卸载时干净还原无残留；Windows 11 若个别格式已被系统 `UserChoice` 哈希锁定，可在系统「默认应用 → AirOffice」一键确认）；Linux `.deb` 在 `postinst` 及首次启动自动调用 `xdg-mime` 接管 25 类 MIME。
- **尊重用户后续自定义 + 一键恢复入口**：首次安装接管仅自动执行一次（记录在 `~/.airoffice/file_assoc_state.json`），后续若您手动将某格式改回其他软件绝不会反复覆盖；随时可在 **左上角 `A` 菜单 / 右上角 `⚙` 设置 / macOS 应用菜单 / `⌘K` 命令面板** 点击 **「设为默认办公软件」** 一键重新接管。

### ✨ v1.13.1 全平台系统级「双击 / 打开方式 / 拖到图标」原生文档打开修复
- **彻底修复 macOS Finder 打开报错**：在原生 AppKit `NSApplicationDelegate` 中完整实现 `application:openURLs:`、`application:openFiles:` 与 `application:openFile:` 代理回调，并扩充 `Info.plist` 声明全部 34 种办公/配置格式扩展名与现代 UTI（`LSItemContentTypes`），彻底消除双击或右键「打开方式 → AirOffice」时弹出 `AirOffice cannot open files in the "Office & Markdown Documents" format` 提示的问题。
- **冷启动 / 热运行双路径零竞争 & 跨平台接力**：新增线程安全待打开文件队列（`/api/native-pending-files`）与工作区恢复后置激活逻辑，确保双击 `.md` / `.docx` / `.xlsx` / `.pptx` / `.pdf` / `.json` 等任意文件（含中文括号文件名）直接在前台激活页签中打开并自动绑定磁盘路径支持 `⌘S` 原地保存；Windows / Linux 同步支持单实例 Token 加密接力（`/api/native-handoff-open`），重复双击文档不关闭现有窗口、不丢失未保存草稿。

### ✨ v1.13.0 全角落 Office 深度兼容审查、潜在 Bug 清零与全链路极致性能优化
- **全格式 Office 深度无损兼容补齐**：
  - **传统二进制与宏文档全兼容**：内置纯离线 **OLE2 / CFB 复合文档扇区解析引擎**，支持直接读取 Office 97–2003 传统二进制 `.doc` / `.xls` / `.ppt` 及启用宏的 `.docm` / `.xlsm` / `.pptm`（保存时自动映射为标准 OOXML MIME 类型，零损坏提示）。
  - **Word / Excel / PPT OOXML 双向高保真升级**：`ooxml_common` 新增完整 `theme1.xml` 色彩映射与 `lumMod` / `lumOff` / `tint` / `shade` 精确换算；**AirDoc** 双向保留分栏 `<w:cols>`、首行缩进、段落与下一段同页 `<w:keepNext>`、段前分页、上下标、双删除线、16 色高亮、表格行高与跨页重复表头 `<w:tblHeader>`；**AirSheet** 双向保留多工作表颜色、隐藏行列、精确冻结窗格行列坐标、自动筛选范围、自定义数字格式 `numFmtCode`、超链接与公式；**AirSlide** 双向保留元素旋转角度 `<a:xfrm rot>`、RGBA 透明度 `<a:alpha>`、圆角半径、线条箭头、单元格跨行跨列以及原生 `<c:chart>` 图表数据提取与导出。
  - **PDF / RTF / CSV / ODF 底层引擎加固**：PDF 原生支持 **`/FlateDecode` zlib 流解压**、**`ToUnicode` CMap 字符映射表解析**（彻底终结中文子集字体 PDF 乱码）、**真实物理擦除式脱敏导出**（底层文字流与 PDF→Word 转换同步彻底抹除绝不泄露）与标准 `/Outlines` 书签大纲树写入；RTF 修复有符号 16 位 `\u-NNNN` 汉字转义与嵌套控制组污染；CSV 支持 `;` / `|` 分隔符自适应识别与 RFC 4180 跨行引号字段。
- **全工作台功能补齐与细节打磨（坚守 `≤ 48px` 单行极简顶栏）**：
  - **AirSheet 125+ Excel 函数与结构级公式联动**：补齐 `SUBTOTAL`（支持 `1–11` 与 `101–111` 自动忽略隐藏/筛选行）、`AGGREGATE`、`DATEDIF`、`EDATE`、`EOMONTH`、`WORKDAY`、`NETWORKDAYS`、`WEEKNUM`、`UNIQUE`、`SORT`、`FILTER`、`XLOOKUP`（支持二分与通配符模式）、`REGEXEXTRACT`、`REGEXMATCH`/`REGEXTEST`、`REGEXREPLACE`、`TEXTSPLIT`、`TEXTJOIN`、`IFS`、`SWITCH`、`RANK`、`PERCENTILE`、`QUARTILE`、`NPV`、`IRR`；**插入/删除行列自动精准偏移全表公式引用、合并区域、命名区域与条件格式**；顶部公式栏与单元格编辑器双端支持 `Alt+Enter` 多行输入。
  - **SQL 引擎（前端 & Go 百万行流式双引擎）**：全面支持 `BETWEEN ... AND ...`、`IN (...)`、`NOT IN`、`IS NULL`、`HAVING` 聚合过滤、`[方括号列名]`，以及 `COALESCE` / `IFNULL` / `NULLIF` / `UPPER` / `LOWER` / `TRIM` / `CONCAT` / `SUBSTR` / `REPLACE` / `ROUND` / `ABS` 标量函数。
  - **全工作台多步撤销/重做与交互闭环**：**AirDoc / AirMD / AirJSON** 建立跨模式 60 步自定义 Undo/Redo 栈与无损 DOM `Range` 插入器；**AirSlide** 表格单元格支持原地直接编辑持久化、图表支持双击弹出可视化数据编辑器；**AirPDF** 新增完整工具栏/快捷键 Undo/Redo、旋转页面坐标系拖拽自适应与便签原地编辑持久化；多页签总览下拉新增独立 `MD` / `JSON` 筛选胶囊。
- **全链路极致性能与桌面端安全加固**：
  - **60fps 丝滑交互与百万行吞吐**：AirSheet 基于 `_domCellMap` 实现 `O(Δ)` 增量选区高亮（零全表 `querySelectorAll` 抖动）、`rangeCache` 区域聚合缓存与 `O(N)` 预计算条件格式统计；超大文本流式分块提升至 **16 MB**；工作区自动保存自动剥离冗余 `undoStack`/`redoStack` 并在超出浏览器 5 MB `localStorage` 配额时自动平滑降级至内存级历史快照。
  - **Go 原生桌面内核安全与并发加固**：本地回环服务新增 `withLoopbackSecurity` 中间件（严格校验 `Host` / `Origin` 彻底阻断 DNS Rebinding 与跨站 CSRF）、请求体大小上限保护、原子临时文件覆写（同路径导出 CSV 自动热重建流式行索引）、`BigExcel` / `BigText` 真 LRU（上限 10 会话）+ `activeReaders` 引用计数防并发关闭竞态、UTF-16LE/BE 大文本自动解码，以及云端升级强制 64 位 SHA-256 完整性校验。

### ✨ v1.12.0 六大工作台全套专业功能深度补齐，界面依然极致干净整洁
> **设计哲学**：把全网顶尖软件的“精华 + 全套高频真功能”全部搬进本地 3MB 客户端，但 **绝不堆砌杂乱按钮** — 所有高阶能力统一优雅收纳于单行顶栏的 `插入 ▾` / `工具 ▾` / `数据 ▾` / `视图 ▾` 下拉菜单、`/` 斜杠命令、`⌘K` 全局命令面板与右键上下文菜单中。

- **AirMD 独立工作台（全面对标 Typora / Obsidian / Bear）**：
  - 快捷栏重构为更干净的单行精简布局（`B`/`I`/`</>`/`🔗` + `插入 ▾` + `工具 ▾`），支持 `⌘B` / `⌘I` / `⌘E` / `⌘⇧K` 源码快捷键与智能回车续写列表（`- ` / `- [ ] ` / `1. `）。
  - **纯离线 LaTeX 数学公式渲染**：零 CDN 依赖，直接美观排版行内 `$...$` 与块级 `$$...$$`（分数 `\frac`、根号 `\sqrt`、希腊字母、上下标与积分求和符号）。
  - **Obsidian 双向链接与标签体系**：`[[章节名]]` 渲染为可点击跳转胶囊，`#标签` 渲染为高亮徽章，配套「标签与双向链接索引面板」一键检索定位。
  - **效率工具全家桶**：可视化 Markdown 表格构建器、**一键对齐全部管道表格**、全文标题批量升级/降级（H1↔H2）、自动生成多级目录（TOC）与双向同步滚动开关。
- **AirJSON 独立工作台（全面对标 JSON Crack / Chrome DevTools / Insomnia）**：
  - **四大实时视图秒切换**：`结构树`（新增实时节点过滤器 + 点击任意键名一键复制精确 JSONPath）、`语法高亮`、**JSON Crack 可视化节点关系图**（贝塞尔连线 + 缩放 `-/+/重置` + 点击节点复制路径）与 **可搜索可排序数据表格视图**（支持一键导入 AirSheet 表格编辑）。
  - **双向全格式转换 + JWT 解码**：除导出 YAML / XML / TOML / Excel 外，新增 **YAML → JSON / XML → JSON / TOML → JSON / URL Query → JSON / JWT Token 离线解码 → JSON**。
  - **开发者工程套件**：内置 **JSON Schema 规则校验器**（支持自动生成草案并校验类型/必填/长度/枚举/范围）、**JSON 结构统计仪表盘**（最大深度/键数/对象/数组/null/字节数），以及一键 **扁平化（Flatten）/ 反扁平化（Unflatten）/ 清理 null 与空对象 / 数组去重**。
- **AirDoc 文字工作台（全面对标 MS Word / Notion / Craft）**：
  - **文档版本红线对比（Compare）**：LCS 段落级语义比对原稿与新稿，高亮展示新增与删除段落，并支持一键导入为标准修订追踪标记（`<ins>` / `<del>`）逐条审阅。
  - **邮件合并与模板变量**：一键插入 `{{客户姓名}}` 等可视化模板变量胶囊，自动扫描全文全部变量并批量一键填充生成定制合同/函件。
  - **Notion 现代内容块与智能段落工具**：新增 **折叠详情块（Toggle）**、**2 栏 / 3 栏内容卡片**、**可点击循环切换的状态徽章胶囊（进行中→已完成→待审核→有风险）**（全部同步加入 `/` 斜杠菜单），以及智能段落工具（段落升序/降序、去除重复行、直引号转中文弯引号）。
- **AirSheet 表格工作台（全面对标 MS Excel / Airtable / Google Sheets）**：
  - **Airtable 看板视图（Kanban）& 卡片画廊视图（Gallery）**：一键将任意数据表按状态列分组为多泳道看板，**点击卡片左右推进按钮直接实时回写原单元格状态**；支持切为精美卡片画廊并点击卡片定位回对应行。
  - **Excel 高级分析与公式生态**：新增 **名称管理器（Named Ranges）**（定义 `Sales = E2:E10` 后公式直写 `=SUM(Sales)`）、**单元格内联迷你趋势图 `=SPARKLINE(range,"line"|"bar","#color")`**、**公式引用追踪审计**（蓝框高亮引用来源 Precedents / 绿框高亮从属 Dependents）、**单变量求解器（Goal Seek）**（牛顿割线法自动反向求解目标值）、**描述性统计报告**（计数/均值/中位数/众数/标准差/四分位/IQR，一键导出统计摘要表）、**智能列批量转换（Flash Fill）**（前缀/后缀/提取数字/提取邮箱/大小写/正则捕获）、**冻结至当前单元格** 与 **工作表只读保护锁**。
- **AirSlide 演示工作台（全面对标 Keynote / Figma Slides / Pitch / Gamma）**：
  - **Figma 级画布多选与精排**：支持 `Shift+Click` 多选、`⌘A` 全选、多元素同步拖拽、方向键 `1px`/`10px` 像素微调、`⌘D` 快捷复制、`等宽对齐`/`等高对齐`/`垂直等距分布`。
  - **幻灯片母版与逐击入场动画**：新增 **全局母版设置**（全套页脚文案、自动页码 `02 / 06`、封面隐藏页码与顶部品牌强调饰条）；右侧属性栏支持为任意元素设置 **逐击入场顺序（第 1~3 击）与动画样式（淡入/飞入/缩放）**。
  - **演讲者实时红笔涂鸦 + 新图示 + 2× PNG**：全屏放映新增 **实时红笔标注画板（快捷键 `P`）**；新增 **SWOT 2×2 战略矩阵 / 转化漏斗 / macOS 亮色代码卡片**；支持当前页一键导出 **2× 高清 PNG**。
- **AirPDF 版式工作台（全面对标 PDF Expert / Adobe Acrobat / Apple Preview / UPDF）**：
  - **自由手绘墨水与矢量批注**：支持直接在 PDF 页面上 **自由手绘红笔墨水轨迹**（右侧可一键撤销上一笔）、插入 **矢量矩形标注框** 与 **指示箭头**，以及 **表单快捷填充印记（✓ / ✗ / ● / 今日日期）**。
  - **书签大纲侧边栏与法务工具**：左侧栏升级为 **页面 | 书签** 双视图并支持一键 `+ 书签` 精准跳转；页面菜单新增 **法务贝茨编号（Bates Numbering，如 `LEGAL-0001`）与全局页眉**、**PDF 文档元数据编辑（标题/作者/主题/关键词）**、**PDF 合同文本红线对比**、**一键全部页面旋转 90°**、增强页面提取器（支持 `odd` 奇数页 / `even` 偶数页 / `reverse` 倒序），以及当前页 **2× 高清 PNG 导出**。

### ✨ v1.11.0 独立 Markdown & JSON 左侧边栏工作台 + 全网顶尖办公软件亮点全面落地
- **独立「MD」与「JSON」左侧导航栏专属入口**：左侧主导航正式升级为 **首页 / 文字 / MD / JSON / 表格 / 演示 / PDF**，Markdown 与 JSON/YAML/XML/CONF/SQL 拥有独立高亮色彩与顶栏胶囊标识，点击秒开或秒切对应工作台，拖入 `.md` 文件自动直入 AirMD 分屏体验。
- **AirMD 专属工作台（吸纳 Typora / Obsidian / Notion 精华）**：新增独立 AirMD 快捷栏，原生支持 **Obsidian / GitHub 风格 `[!NOTE]` / `[!TIP]` / `[!IMPORTANT]` / `[!WARNING]` / `[!CAUTION]` 提示卡片**、**YAML Frontmatter 顶部美化属性卡**、**预览区点击复选框实时回写 Markdown 源码**、一键插入常用块（H2/待办/提示卡/表格/代码/公式/Mermaid/YAML 头）、**Typora 聚焦打字机段落淡化模式**、`⌘/` 秒切纯源码、阅读时长统计，以及一键 **复制带样式富文本（直贴公众号/飞书/Notion）** 与 **导出独立精排 HTML 网页**。
- **AirJSON 专属工作台（吸纳 JSON Crack / Chrome DevTools / Insomnia 精华）**：新增 **JSONPath 实时查询引擎**（支持 `$.a[*].b`、递归 `$..key` 与 `[?(@.score>=90)]` 条件过滤并一键复制结果）、**残缺 JSON 智能自动修复**（自动修复注释、单引号、无引号键名、尾逗号及 Python `True/False/None`）、**JSON 语义结构差异对比 Diff 弹窗**（高亮新增/删除/变更路径）、**一键无损转换（JSON → YAML / XML / TOML / Excel 表格 / 转义与日志反转义）**，以及 **一键代码与 Schema 生成器（TypeScript Interface / Go Struct + json tag / Python `@dataclass` / JSON Schema 2020-12）**。
- **AirDoc 文字（吸纳 Notion / Craft / Typora 精华）**：正文输入 `/` 即弹出 **Notion 风格悬浮斜杠快捷命令菜单**（支持上下方向键与关键字过滤，秒插标题/Callout 提示卡/三线表/商业表/待办/代码块/引文/脚注/日期），新增 Callout 提示卡片与专注段落写作模式。
- **AirSheet 表格（吸纳 Airtable / Google Sheets / WPS 精华）**：底部状态栏新增 **可点击选区实时汇总胶囊（计数 / 求和 / 均值 / 最小 / 最大）**，单击任意胶囊即复制对应数值到剪贴板（自动屏蔽 18 位身份证防误求和）；数据菜单新增 **一键清理空白行** 与 **选区一键复制为 Markdown 表格**。
- **AirSlide 演示（吸纳 Keynote / Figma Slides / Pitch / Gamma 精华）**：新增 **Figma / Keynote 风格幻灯片网格总览排序弹窗**（一屏总览/前移/后移/复制/删页/新增空白页）、**幻灯片切换动画（柔光淡入/平滑推入/缩放浮现）**、**Gamma 智能时间轴 / Pitch 三步流程图 / 双栏对比卡** 可编辑智能图示、右侧属性栏 **元素防误拖锁定开关**，以及全面升级的 **Keynote 演讲者控制台（实时计时器 + 演讲备注与下一页预告浮窗 `N` + 黑屏暂停 `B` + 激光笔 `L`）**。
- **AirPDF 版式（吸纳 PDF Expert / Apple Preview / UPDF 精华）**：新增 **护眼阅读模式（UPDF 夜间反色护眼模式、羊皮暖纸模式）** 与 **双页并排摊开视图**、**可视化页面整理网格弹窗**（单页旋转/重排/复制/提取/删除 + **按页码范围 `1-2, 4` 批量提取新 PDF**）、**自动带当前日期商务印章（已审阅 APPROVED / 机密 CONFIDENTIAL / 草稿 DRAFT / 加急 URGENT）**，以及右侧属性栏 **全文可点击批注速览跳转列表**。

### ✨ v1.10.0 全网顶级多页签最佳实践大成（集 Chrome / Arc / Edge / Safari / VS Code / JetBrains / WPS / Obsidian / Figma 精华）
- **8 色可折叠彩色页签分组（Chrome / Edge / Brave 模式）**：右键任意页签即可新建或加入 8 色低饱和高级感分组（钴蓝/翡翠/琥珀/绯红/紫罗兰/青碧/流金/石墨）；点击分组胶囊一键折叠/展开组内全部页签（极大节省多文档空间），支持拖入分组、右键分组批量管理（改名改色/组内新建/整组保存/取消分组/关闭整组），并与页签顺序一同跨重启/跨升级持久化保存。
- **悬停实时内容预览卡片（Chrome / Safari / Edge 模式）**：鼠标悬停任意页签 280ms 即浮现玻璃拟态预览卡，展示完整标题、本地路径、分组色标、保存状态、最近访问时间与快捷键提示（`Alt+1..9`），并实时抽取文档正文摘要（Word/Markdown/JSON/SQL/PDF）或 **4×4 迷你数据预览表（Excel）**。
- **双文档左右分屏对照视图（WPS / VS Code / Obsidian 模式，`Alt+\`）**：点击页签栏分屏按钮或右键「右侧分屏对照打开」，即在右侧展开可自由拖拽宽度（26%～72%）的实时对照画布，完整支持 Word/Markdown/代码/PDF 阅读与复制、Excel 多工作表切换预览、PPT 翻页预览、**左右同步滚动逐段核对**，以及一键 **「⇄ 交换编辑」** 将右侧对照文档瞬切到左侧编辑。
- **顶部水平胶囊 ↔ 左侧垂直页签栏一键切换（Arc / Edge / Firefox 模式，`Alt+V`）**：打开十几个长中文文件名文档（如 `2026年Q4华东大区销售业绩核算表_终稿_v3.xlsx`）时一键切至左侧可拖拽宽度垂直页签栏，100% 完整展示文档全名、分组目录、实时搜索过滤与固定区。
- **MRU 最近使用快速切换器（`⌘E` / `Alt+Q`）& 一秒切回上一页签（`Alt+`）**：内置真实 MRU 访问栈，按下 `⌘E` 默认预选上一个使用页签（`Enter` 秒跳），支持模糊搜索打开中与最近关闭页签；`Alt+\`` 单键在两个高频文档间极速往返。
- **工业级细节打磨与防丢安全护盾**：同名文档自动展示最短父目录/格式消歧后缀（VS Code 模式，如 `2025/` vs `2026/`）；**双击页签原地重命名**；横向溢出自动出现左右滚动箭头（`‹` / `›`）；页签总览面板升级模块筛选胶囊（全部/文字/表格/演示/PDF）、**最近关闭列表指定恢复任意单条**（Figma / Chrome Tab Search 模式）与**一键保存全部未保存页签（`⌘⌥S`）**；右键菜单补齐关闭左侧/右侧/其他/全部、按类型或标题智能排序、复制路径、原生桌面 **「在访达/文件夹中显示」**（Go `/api/native-reveal`），并在批量关闭含未保存改动的页签时主动弹出 4 项安全确认弹窗，彻底告别误关丢稿。

### ✨ v1.9.0 全面对齐 Microsoft Excel & Word 核心高频功能 + 65+ Office/公文字体零损兼容
- **65+ 款 Office / WPS / GB/T 9704 公文字体库 & 任意外部字体零损兼容**：内置字体扩展至 **65 款标准中英文字体**（新增方正小标宋简体、方正仿宋_GBK、方正楷体_GBK、方正黑体_GBK、方正书宋简体、等线 Light、微软雅黑 Light、新宋体、华文新魏/隶书/彩云/琥珀、繁中/日/韩标准字体、Calibri Light、Aptos Display/Narrow/Serif、Garamond、Palatino、Century Gothic、Inter、Cascadia Code、JetBrains Mono 等）；遇到文档中任意未知自定义字体时，智能保留原字体名并自动推断衬线/无衬线/等宽兜底栈，且工具栏下拉框自动动态收录并随光标实时同步显示。
- **AirSheet 表格全面掌握 Microsoft Excel 核心能力**：
  - **115+ Excel 公式引擎（支持跨表引用、整列区域与通配符）**：完整支持 `Sheet2!A1` / `'销售 明细'!B2:B20` 跨工作表引用、`A:C` / `1:5` 整列整行区域、`*`/`?`/`~*` 通配符条件匹配，内置 115+ 函数覆盖查找引用（`VLOOKUP`/`HLOOKUP`/`XLOOKUP`/`INDEX`/`MATCH`/`CHOOSE`/`OFFSET`/`INDIRECT`/`UNIQUE`/`SORT`/`FILTER`）、数学条件统计（`SUMPRODUCT`/`SUMIFS`/`COUNTIFS`/`AVERAGEIFS`/`MAXIFS`/`MINIFS`/`STDEV.S`/`VAR.S`/`MEDIAN`/`LARGE`/`SMALL`/`PERCENTILE`/`RANK`）、文本（`TEXTJOIN`/`TEXT`/`SUBSTITUTE`/`REPLACE`/`FIND`/`SEARCH`/`PROPER`/`REPT`）、日期时间（`DATEDIF`/`EOMONTH`/`EDATE`/`NETWORKDAYS`/`WORKDAY`/`WEEKNUM`/`YEARFRAC`）、逻辑信息（`SWITCH`/`IFS`/`IFERROR`/`IFNA`/`ISNUMBER`/`ISBLANK`/`FORMULATEXT`）及财务函数（`PMT`/`FV`/`PV`/`NPER`/`IPMT`/`PPMT`/`NPV`/`IRR`/`SLN`/`DDB`）。
  - **原生级表格交互体验**：顶部公式栏新增可编辑名称框（支持跳转 `C20`/`A1:D10`/`Sheet2!B5`）、输入 `=` 实时弹出函数自动补全与 `fx` 全函数浏览器；支持右下角**智能填充柄拖拽与双击自动向下填充**（自动偏移相对/绝对引用 `$A$1`/`$A1`/`A$1`，识别等差数列/日期/星期/季度/编号序列）、`Ctrl+D`/`Ctrl+R` 填充、列头/行号边线拖拽调整列宽行高与双击自适应、单元格内直接打字/`F2` 编辑/`Ctrl+方向键` 跳至数据边缘/`Shift+方向键` 扩选/`Ctrl+A` 选数据区/`Ctrl+;` 插今日日期、**格式刷**（单击刷一次/双击锁定连续刷）、内部剪贴板剪切/复制/带公式偏移粘贴。
  - **数据分析与排版**：真·**列头自动筛选（AutoFilter）**下拉勾选与排序弹窗、**条件格式规则**（大于/小于/介于/文本包含/高于均值/重复值高亮）、**数据验证下拉列表**（单元格内联 `▾` 选单 + 数值范围限制）、**单元格批注**（红色角标悬停提示）、**超链接**、**多列自定义排序**、完整边框预设（全框/外框/粗外框/会计双底线/无边框）、垂直对齐/缩进/下划线/删除线/自定义数字格式代码（支持 `mmmm`/`dddd`/`aaaa`/分数/会计零值 `-`）、网格线开关、`Ctrl+~` 显示公式模式，以及单元格/行列头/工作表标签右键菜单（含复制工作表、左右移动与标签颜色）。所有 AutoFilter、数据验证、批注、超链接、富文本共享串、双下划线、文本旋转与当前活动标签全部双向兼容标准 `.xlsx`。
- **AirDoc 文字全面掌握 Microsoft Word 核心能力**：
  - **主工具栏直选排版 + 光标实时同步**：字体、字号与 `A+`/`A-` 步进、格式刷（支持双击锁定）直出单行主工具栏；移动光标或选区时自动同步显示当前位置的字体、字号、段落样式与 `B/I/U/S`/对齐高亮状态。
  - **公文与专业排版体系**：内置一键样式集（含 **GB/T 9704 国标红头标题** 方正小标宋 22pt+红线 与 **国标公文正文** 仿宋三号 16pt+固定值 28 磅行距+国标页边距）、**段落详细设置弹窗**（对齐、左/右缩进、首行/悬挂缩进、段前/段后间距、行距、字间距、段落边框）、**多栏分栏**（单/两/三栏）、纸张规格（A4/Letter/A3/B5）与护眼纸色、**厘米排版标尺**、**段落格式标记 `¶`**、双下划线与小型大写字母。
  - **完整 Word 表格与审阅生态**：新增**自定义行列表格弹窗**；表格上下文悬浮栏升级支持上方/下方插行、左侧/右侧插列、删行/删列/删表、**合并单元格 / 拆分单元格**、单元格底纹色、对齐切换、均分列宽及 4 套风格循环（斑马商业表/学术三线表/深蓝高管表/极简无框表）；全新 **修订追踪模式（Track Changes）**（录入自动包裹红色下划线 `<ins>`、退格删除标记删除线 `<del>`，支持右键单项或一键接受/拒绝全部修订）；新增**自动编号脚注 `[1]`**（点击跳转文末注脚并导出 `word/footnotes.xml`）、**书签锚点**、**特殊符号/数学公式面板**、**自定义防伪水印**（颜色/透明度/角度/字号）、**独立文本框**及上下文右键菜单。同步修复 `<hr>` 分隔线误导出为分页符的历史问题。

### ✨ v1.8.4 彻底根治更新后弹出“127.0.0.1 无法访问”空白页问题
- **修正进程终止顺序（先结束主进程，再清理旧子窗口）**：全面修复 `updater.go`、`instance.go`、`window_darwin.go`、`Install-macOS.command` 与下载页终端脚本中先杀 `AirOfficeAppDelegate` 再杀 `AirOffice` 的顺序问题，彻底杜绝旧版（pre-v1.8.2）在退出竞态窗口中误触发 Chrome `--app=http://127.0.0.1` 兜底而留下一张 `ERR_CONNECTION_REFUSED` 死网页。
- **全平台关闭防兜底锁 + 独立兜底 Profile**：macOS / Windows / Linux 均加入原子关闭标记，退出期间严禁启动任何浏览器兜底；兜底模式采用独立 `--user-data-dir` 隔离进程，避免与已打开的 Chrome/Edge 合并导致进程秒退和本地端口提前关闭。
- **macOS `applicationWillTerminate:` 静默退出升级钩子 + Cocoa 初始化日志**：完善 `⌘Q` / 红点关闭时的退出静默升级触发，显式加载 `/usr/lib/libSystem.B.dylib` 并记录异常日志至 `~/.airoffice/desktop-cocoa.log`。

### ✨ v1.8.3 真正无感升级 + 永久保留打开记录与工作区页签
- **固定本地端口彻底根治“更新/重启清空记录”**：本地内置服务由随机端口升级为固定首选端口池 `127.0.0.1:47318..47327`（仅全占用时自动回退），确保 `WKWebView` / `WebView2` 的 Origin 跨重启与跨版本升级完全稳定，不再丢失 `localStorage` 与 `IndexedDB` 缓存。
- **独立磁盘原子级工作区持久化（`~/.airoffice/workspace_state.json`）**：全部最近打开记录（本地磁盘文件 / 拖入文件 / 模板 / 新建文档）、全部已打开页签与排序、固定（Pin）状态、未保存编辑草稿、当前激活页面与外观主题均通过临时文件 + 原子重命名实时落盘至独立数据目录（位于应用安装包及 `updates/` 之外）；升级与旧包清理绝不触碰用户历史数据，重启后自动静默恢复全部页签与草稿并弹出“已无感升级”确认提示。
- **后台静默预下载 + 退出时免打扰自动升级**：检测到新版本后自动在后台低优先级预下载并校验 SHA-256；用户点击「立即重启升级」时先强制刷盘当前记录再 0ms 复用已校验安装包实现秒级无感切换，也可选择「**退出时自动升级**」，完全不打断当前写作/制表工作，关闭应用时在后台静默完成替换与旧包清理，下次打开直接运行最新版本。

### ✨ v1.8.2 macOS 进程内原生 Cocoa/WKWebView 架构升级（彻底告别 `osascript`）
- **顶部菜单栏原生显示 `AirOffice`**：全面淘汰外部 `/usr/bin/osascript` 子进程托管方案，升级为纯 Go 零 CGO（`purego` + Objective-C Runtime）直接在 `AirOffice.app/Contents/MacOS/AirOffice` 进程内托管 `NSApplication` + `NSWindow` + `WKWebView`。macOS 左上角菜单栏直接原生读取 `Info.plist` 显示加粗 **`AirOffice | 文件 | 编辑 | 窗口 | 帮助`**，彻底消除 `osascript` 名称。
- **程序坞 Dock / `⌘Tab` / 权限归属 100% 统一**：不再出现第二个 `osascript` 脚本图标，Dock 图标、`⌘Tab` 切换器、活动监视器与 macOS 文件权限全部原生归属于 **`AirOffice`**，点击 Dock 图标自动唤回最小化窗口。
- **~1ms 进程内 Finder 对话框 & 原生外链支持**：`NSOpenPanel` / `NSSavePanel` 直接在主 RunLoop 内毫秒级弹出（无需任何子进程管道 IPC）；新增 `WKUIDelegate` 原生支持在系统默认浏览器中打开外链与 HTML `<input type="file">` 文件选择器。

### ✨ v1.8.1 Excel 像素级排版保真 + 零模板泄漏 + 左上角桌面菜单检查更新
- **左上角菜单直达「检查更新…」**：
  - **macOS 原生桌面顶部菜单栏**：在左上角 **`AirOffice`** 与 **`帮助`** 菜单中直接内置「**检查更新…**」「**关于 AirOffice 轻氧办公**」「**首页 / 最近打开 (`⌘0`)**」「**打开 / 保存 / 另存为 / 关闭当前页签**」等标准原生桌面命令，点击即刻触发本地 WebView 更新检查与快捷操作。
  - **跨平台应用左上角品牌下拉菜单**：点击窗口左上角 `A` 品牌徽标即可呼出与原生软件一致的下拉菜单（含当前版本徽章、有更新时红绿圆点提醒、「检查版本更新…」、「首页 · 最近打开」、「打开 / 保存 / 另存为」、「命令面板」及官网/GitHub 直达），macOS / Windows / Linux / 单文件版体验 100% 统一。
- **彻底终结模板状态泄漏（Excel / Word / PDF 全套件大扫除）**：
  - 修复打开任意外部 `.xlsx` / `.csv` 文件时残留默认模板 `dataBarsCol: 3` 导致 D 列凭空冒出绿色进度条的问题；导入新表格时自动清空数据条、热力图色阶、假冻结阴影、旧列宽与滚动位置，并按工作表独立隔离条件格式状态。
  - 同步修复 Word 导入残留默认模板页眉/页边距、PDF 导入残留演示水印/原地编辑/纯净投屏与缩放状态的隐患。
- **Excel / BigSheet 与 MS Excel 像素级表头与布局对齐**：
  - **完整支持隐藏列 / 隐藏行**：OOXML 解析器与 Go 原生 `BigExcelEngine` 全面识别 `<col hidden="1"/>`（含 `width="0" customWidth="1"`）与 `<row hidden="1"/>`，渲染时精准隐藏（并在相邻表头显示经典 Excel 双线提示，方向键自动跳过，合并单元格自动裁剪跨度，导出 `.xlsx` 双向无损回写），同时在「视图」菜单提供「取消隐藏行列」一键开关。
  - **表头加粗、富文本与行高列宽精确校准**：将加粗字重由 `650` 修正为标准 `700`（彻底修复 macOS WebKit 下 Calibri/Arial 不显粗体）；修复 `openpyxl`/`pandas`/Excel-for-Mac 输出 `applyFont="0"` 却显式指定 `fontId > 0` 时丢失加粗/字体的问题；新增 `<si><r><rPr>` 富文本共享串与内联串解析；精确读取 `<sheetFormatPr defaultColWidth/defaultRowHeight>` 并按 1:1 比例校准字体（`pt * 1.18`）、列宽（`w * 8.0 + 10`）与行高（`23px` 默认紧凑行高），彻底消除多行表头误折 3 行与行高虚胖。
  - **工作簿细节全量补齐**：自动激活 `<workbookView activeTab="N"/>` 指定的默认工作表并自动跳过 `state="hidden"/"veryHidden"` 隐藏表；支持 `<sheetView showGridLines="0"/>` 隐藏网格线；公式引擎新增 `IFERROR` / `IFNA` / `SUMIFS` / `COUNTIFS` / `SUBTOTAL`，且任一公式遇 `#...` 错误时智能优先回退显示 Excel 原始缓存值 (`cachedValue`)，绝不误伤原表数据。

### ✨ v1.8.0 全新多文档页签 + 首页历史与返回导航 + Excel/Word/PPT 全格式零损保真 + macOS Finder 秒开
- **全新悬浮胶囊多文档页签栏（Multi-Document Tabs）**：全面重构多文件并开体验，支持一次性批量选择或拖入多个不同格式文件同时独立挂载页签，自动路径去重、拖拽重新排序、右键/按钮固定与取消固定（Pin）、一键创建副本、关闭其他/右侧/全部已保存页签、未保存文档安全确认弹窗、`⌘⇧T / Ctrl+Shift+T` 恢复刚关闭页签、`Alt+1..9` / `Alt+[` / `Alt+]` / `Alt+W` 快捷切换，以及可检索的全页签总览面板。
- **全新「首页」与前进/后退返回导航**：左侧导航与页签栏常驻 **`⌂ 首页`** 入口，顶栏新增 **`←` 返回 / `→` 前进** 历史导航胶囊（支持 `Alt+←` / `Alt+→` 跨首页、各套件与具体文档页签无缝往返）；「最近打开」区块持久记录跨会话打开的文件历史（原生桌面写入 `~/.airoffice/recent_paths.json` 自动恢复磁盘读权，浏览器/单页端写入 IndexedDB `RecentFileStore`），支持 `全部 / 打开中 / 本地文件` 筛选、实时 `打开中` 徽章与 **点击一键直达重开上次文件**。
- **Excel / BigSheet、Word 与 PPT 全格式零损保真**：
  - **Excel / 百万行流式 BigSheet**：彻底修复 Excel 打开丢失样式问题——完整实现 `<cellStyleXfs>` 样式继承、修正 `patternType="solid"` 仅取 `fgColor`（杜绝 `bgColor indexed="64"` 将表头染黑）、自动聚合合并单元格四边外框并在导出时回写边缘单元格、支持行/列级兜底样式、多行文本 `\n` 自动换行与深浅底色文字对比度守护、修复表头冻结与行号粘性层叠遮挡；Go 原生 `BigExcelEngine` 同步升级提取 `styles.xml`、`theme1.xml`、列宽、行高、冻结窗格、合并区与逐单元格样式索引，2 万行以上超大表格同样 100% 保留完整排版与色彩边框。
  - **Word (`.docx`)**：修复 `w:themeFillTint` / `w:themeFillShade` 主题色底纹属性丢失，新增 `<w:style w:type="table">` 表格样式与 `<w:tblStylePr>` 条件行列（首行/末行/斑马纹/首尾列）及 `<w:tblLook>` 完整解析，补齐真实主题字体解析与表格外框向边沿单元格传播。
  - **PowerPoint (`.pptx`)**：新增 `<a:lstStyle>` 与 `<a:defRPr>` 文本级联继承、真实主题字体解析、`ppt/tableStyles.xml` 表格样式与主题强调色兜底，以及 `<a:tcPr>` 单元格四边自定义边框渲染。
- **macOS Finder 打开/另存为 20ms 零转圈秒开**：重构 macOS 原生文件选择架构，彻底淘汰每次点击临时冷启动 `osascript` 子进程带来的漫长转圈延迟——将 `NSOpenPanel`（支持单选/多选）与 `NSSavePanel` 嵌入已常驻运行的主 Cocoa `AirOfficeAppDelegate` RunLoop 中，通过 stdin/stdout 异步 `AO_IPC:` 管道毫秒级通信拉起系统原生 Finder 对话框，实现秒开体验。

### ✨ v1.7.2 全面对齐 Microsoft Office 字体 + 新版本主动弹窗加固 + 官网实时统计与 GitHub 专区
- **字体与 Microsoft Office / WPS 全链对齐**：统一内置 **31 款标准 Office 中英文字体**（等线 `DengXian`、微软雅黑 `Microsoft YaHei`、宋体 `SimSun`、黑体 `SimHei`、楷体 `KaiTi`、仿宋 `FangSong`、公文标准 `FangSong_GB2312` / `KaiTi_GB2312` / 华文中宋 `STZhongsong`、Calibri、Aptos、Times New Roman、Arial、Cambria、Consolas 等）与 **16 档 Word 官方中文号字（初号 42pt ～ 八号 5pt）**；Word（含选区字体与格式刷）、Excel 单元格格式面板、PPT 属性检查器及 CSS 默认排版全部切换至 Office 标准字体栈；OOXML 双向导入/导出严格写入中英分离 `<w:rFonts w:ascii w:hAnsi w:eastAsia w:cs>`、动态 `word/fontTable.xml`、Excel `<charset val="134"/>` 与 PPT `<a:latin>`/`<a:ea>`/`theme1.xml` 东亚等线字体方案，在 Windows/macOS/Linux 跨平台自动等价映射不跑版。
- **检测到新版本主动弹窗提醒（原生桌面 + 单页离线双端覆盖）**：原生桌面端升级为 6 阶段慢网容错轮询（1.8s ～ 26s）+ 网络异常自动复查 + 切回窗口自动复检；单文件离线/网页模式同样接入多镜像云端版本检测，发现新版立即主动弹出精美版本更新提示窗（展示版本号对比与更新日志，支持一键升级/下载、稍后提醒或忽略此版本），手动点击版本号瞬开弹窗不阻塞。
- **官方主页实时下载量、独立用户数与 GitHub 开源直达区**：主页顶部导航、Hero 主视觉与专属 **GitHub 开源社区板块（`ZhifuXue / airoffice`）** 清晰展示仓库、Releases 与 Issues 入口；顶部实时统计栏自动持久记录并展示全网累计下载量（含 macOS / Windows / Linux 分平台明细，点击下载链接或复制一键安装命令即时 +1）、累计独立用户数（UV 去重）与累计访问量，并实时拉取 GitHub Stars / Forks 与最新版本状态。

### ✨ v1.7.1 全格式跨 Office 导出兼容性深度加固（第三方权威引擎 100% 实测通过）
- **Word (`.docx`) & RTF (`.rtf`) 严格 ECMA-376 / RTF 1.9 导出**：完整保留嵌入式图片（`word/media/` + `<wp:inline>`）、行内富文本样式（字号/字体/颜色/底纹/加粗/斜体/删除线/上下标/外部 `<w:hyperlink>`）、合并单元格表格（`<w:tblGrid>` + `<w:gridSpan>` + `<w:vMerge>` + 三线表/网格边框）、横纵向纸张与页边距、页眉页脚（含首页不同 `<w:titlePg/>`）以及全套 `styles.xml`/`numbering.xml`/`settings.xml`/`fontTable.xml`/`docProps`；RTF 升级 `\ansicpg936` + `\uc1` + 有符号 16 位 `\uN` 与 CJK 字体表，在 MS Word、WPS、Apple Pages 与 TextEdit 中零乱码打开。
- **Excel (`.xlsx`) & CSV 零警告原生兼容导出**：新增工作表名称非法字符过滤、首尾单引号剥离与 31 字符大小写不敏感自动去重；独立四边自定义线框（实线/粗线/虚线/双线/颜色）；补齐 `<cellStyles>` Normal 默认样式与 `<dxfs count="0"/>`（`openpyxl` 零警告打开）；严格区分数值/字符串(`t="str"`)/布尔(`t="b"`)/错误(`t="e"`)/未计算公式缓存值；内置合并单元格防重叠护盾，彻底杜绝 Excel 修复弹窗；CSV 标配 UTF-8 BOM + RFC 4180 转义。
- **PowerPoint (`.pptx`) 零修复弹窗 + 原生可编辑组件导出**：完整补齐 `ppt/theme/theme1.xml`、`slideMaster1.xml` 必需的 `<p:clrMap>` 与 `<p:txStyles>`、`slideLayout1.xml.rels` 双向关系链、`presProps`/`viewProps`/`tableStyles`/`docProps`；支持原生渐变背景与图形填充、带箭头连接线（`<p:cxnSp>`）、严格矩形网格合并表格（`gridSpan`/`hMerge`/`rowSpan`/`vMerge` 补齐）、独立原生可编辑柱状/折线/饼图（严格 `<c:strLit>`/`<c:numLit>` 无悬空外部表引用）及真实演讲者备注页（`notesSlideN.xml`）。
- **PDF (`.pdf`) 彻底终结中文 `????` 乱码**：升级 Adobe-GB1 CID Type0 中文字体（`/STSong-Light` + `/UniGB-UCS2-H` UTF-16BE）与 Helvetica 混排，彻底告别 ASCII-only `????` 乱码；桌面/浏览器端导出自动启用 **150 DPI 双层 Canvas 渲染（保留红章、批注便签、涂黑脱敏与水印）+ 不可见可搜索 CJK 文本层（`3 Tr`）+ 自动分页 + UTF-16BE 中文标题元数据**，Adobe Acrobat、macOS 预览、Chrome、Edge 与 WPS 全平台清晰显示且支持 `Ctrl+F` 搜索复制。
- **全局 XML 1.0 控制符净化 & 持续包含 v1.7.0 高保真导入引擎**：所有导出 XML 自动剥离非法控制字符，并完整继承 v1.7.0 全量 MS Office / WPS 高保真 OOXML 导入防乱码引擎、本地 SQL 工作台、百万行流式翻页与云端主动弹窗无感升级。

---

## 一、 为什么叫「AirOffice（轻氧办公）」？

就像轻薄本用 *Air* 重新定义了笨重的传统电脑，**AirOffice（轻氧办公）** 让人一听即懂这是一套纯正的 **本地离线 Office 生产力桌面软件**，同时旗帜鲜明地宣告与“4GB 臃肿体积、几十 GB C 盘后台缓存、满屏 VIP 续费弹窗和 30 年历史包袱的反人类交互”彻底决裂：

| 核心组件 | 对标传统场景 | 原生无缝读写格式 | 一句话体验升级 |
| :--- | :--- | :--- | :--- |
| **AirDoc · 轻氧文字** | Word + Markdown + JSON | `.docx` `.md` `.json` `.jsonc` `.jsonl` `.rtf` `.odt` `.html` `.txt` `.pdf` | 同一画布无缝切换**富文本排版**、**GFM Markdown 分屏预览（含离线 Mermaid）**与 **JSON 智能整理排版**；图不乱飞、表不难调、末尾无幽灵空白页。 |
| **AirSheet · 轻氧表格** | Excel 数据分析 | `.xlsx` `.csv` `.tsv` `.ods` `.json` `.pdf` | 内置 **46 项高频函数**、**18 位身份证与 `123E45` 产品编码防乱码护盾**、一键锁定表头、一键自适应列宽与实时联动图表。 |
| **AirSlide · 轻氧演示** | PowerPoint 演示 | `.pptx` `.odp` `.slides.md` `.deck.html` `.pdf` | 告别“单击添加标题”虚线框与丑模板；内置 **8 套多页高定 Deck**、磁吸对齐、**底层遮挡图层透视树**与激光笔放映。 |
| **AirPDF · 轻氧版式** | Acrobat / WPS PDF | `.pdf` ⇄ `.docx` / `.md` | **100% 本地零付费墙**：支持 **PDF 原地直接改错别字**、会议投屏纯净视图、无损合并拆分、手写电子签名、红章与转 Word。 |

---

## 二、 全网真实用户吐槽大抓取 vs AirOffice 28 项针对性优化实录

我们深度抓取了 Reddit（`r/microsoft`、`r/excel`、`r/powerpoint`、`r/sysadmin`、`r/pdf`）、Microsoft Learn Q&A、Adobe 社区、WPS 官方社区及国内社交平台上吐槽最多、点赞最高的 **28 项真实办公痛点**，并在 AirOffice 中逐一实现了工程级根治：

### （一） 全局架构、性能与商业体验痛点（4 项优化）

1. **【槽点 01】安装包重达 4GB+，后台偷偷吃掉 C 盘几十 GB 空间**
   - *真实吐槽*：MS Office 动辄占 4~8GB；WPS 云缓存与备份长期驻留 C 盘吃掉 20~50GB，杀掉后台进程还会导致打开文档卡顿。
   - **AirOffice 优化**：采用原生 Go 内嵌离线内核 + 原生系统窗口（Win32 WebView2 / macOS Cocoa `WKWebView`）架构，Windows `.exe` 安装包仅 **2.5 MB**、macOS M 芯片 `.dmg` 仅 **6.6 MB**（双架构通用 `.dmg` **14.0 MB**）、Linux `.deb` 仅 **2.4 MB**；**0 后台常驻守护进程**，关闭窗口进程即刻 100% 退出，底部状态栏实时透明显示本地缓存字节数并提供「一键清空缓存」。
2. **【槽点 02】开了会员还弹续费广告、“普通会员+稻壳+超级会员+AI限免”连环套娃，或订阅过期直接锁死只读**
   - *真实吐槽*：免费功能越缩越窄，连关闭看图都要弹广告；订阅制一旦过期直接禁止编辑本地文档。
   - **AirOffice 优化**：**永久零广告 · 零营销弹窗 · 零会员付费墙 · 零强制登录**，断网离线环境下 100% 功能完整可用。
3. **【槽点 03】顶部 Ribbon 密密麻麻堆砌 300+ 小图标挤压画布，找个简单功能像考大学专业课**
   - *真实吐槽*（`r/microsoft` 高赞）：*“你不应该为了用一个写字软件去上培训课！无限功能深埋在黑洞般的菜单里。”*
   - **AirOffice 优化**：采用建筑感极简 **Precision Bar（高频语义精度栏）** + 选中文本悬浮胶囊 + **`⌘K / Ctrl+K` 全局极速命令面板**（输入中文关键词 0.5 秒直达 70+ 功能），内置 *宣纸暖白 / 极简银灰 / 曜石黑金 / 护眼松石* 四套高定低饱和主题。
4. **【槽点 04】自动保存与云同步频繁卡死主线程导致“未响应”丢稿**
   - *真实吐槽*：OneDrive 自动保存或大表保存时经常整个窗口卡死转圈，强杀进程后半天心血清零。
   - **AirOffice 优化**：**非阻塞毫秒级异步本地时光机（Local Vault）**，编辑后 180ms 异步落盘（耗时 < 1ms，绝不阻塞 UI 线程），随时点开左侧「时光机」一键回滚历史快照。

---

### （二） Word 文字排版高频吐槽（8 项优化 -> `AirDoc`）

5. **【槽点 05】文档末尾（尤其表格后面）多出一页死活按 Backspace 删不掉的“幽灵空白页”**
   - *真实吐槽*：写完论文或合同最后一页是个表格，下一页永远挂着一个删不掉的空白段落符，调行距设为 1 磅才勉强藏住。
   - **AirOffice 优化**：顶部内置 **「斩空白页」(`killGhostBlankPages`)** 按钮，一键精准清除文档末尾空段落、冗余连续空行与孤立换行符。
6. **【槽点 06】“插一张图毁掉整篇文档”——改个环绕方式图片直接飞到页眉或重叠失踪**
   - *真实吐槽*：把图片从嵌入型改成环绕型瞬间引发全文文字溃败、行距暴走。
   - **AirOffice 优化**：首创 **确定性防乱跑智能图卡（Smart Figure Container）**，图卡自带悬浮控制条一键切换 `居中 / 左环绕 / 右环绕 / 通栏` 与 `50% / 80% / 100%` 宽度，几何边界严格收敛，绝不破坏上下文。
7. **【槽点 07】自作聪明的“自动编号”乱缩进，敲个回车还莫名其妙擅自改掉我设好的字体**
   - *真实吐槽*（`r/microsoft`）：*“敲回车换个新段落，Word 毫无理由把我的字体全改了！自动多级列表一旦乱号根本调不回来。”*
   - **AirOffice 优化**：提供 **全局字体锁定**（切换字体后回车换行永不跳回默认字体）与 **「纯净可逆多级编号」**（一键为全文 `H1~H3` 生成干净的 `1 / 1.1 / 1.1.1` 章节号，绝不劫持回车键，再点一次无损还原）。
8. **【槽点 08】Word 里的表格极其难用：增删行列要右键翻半天、自适应列宽失效、长网址把表格撑爆**
   - *真实吐槽*（`r/microsoft`）：*“Tables in Word are awful! 点自适应内容根本不生效，贴个网络路径还在页面半中间诡异断行。”*
   - **AirOffice 优化**：点击任意表格即在上方展开 **「智能表格操控条」**（一键 `+下方插行`、`+右侧插列`、`-删当前行`、`一键均分自适应列宽`、`切换学术三线表/斑马纹`），默认开启跨页打印自动重复表头（`table-header-group`）与长路径优雅折行（`overflow-wrap: anywhere`）。
9. **【槽点 09】贴入一张高像素手机照片/截图直接让 Word 卡住几秒甚至连续崩溃**
   - *真实吐槽*（`r/microsoft`）：*“贴一张高清图让 Word 卡死崩溃了两次，逼得我先去画图里缩图。”*
   - **AirOffice 优化**：本地传图内置 **离屏 Canvas 无感智能降采样护盾**，超大图自动无损压缩至最佳印刷分辨率后瞬时置入，零卡顿零崩溃。
10. **【槽点 10】两端对齐时按 `Shift+Enter` 软换行，上一行三个词被硬生生拉宽铺满整页；复制列表最后一项总是丢格式**
    - **AirOffice 优化**：底层排版默认约束 `text-align-last: left` 彻底消灭软换行字距暴走；列表采用标准语义 `<ul>/<ol>` 结构，首尾项样式 100% 一致。
11. **【槽点 11】从网页/微信/邮件粘贴文字带进一堆乱七八糟的背景色和字体，还得先贴进记事本洗格式**
    - **AirOffice 优化**：内置 **「一键净排 + 中英文自动盘古留白」**，一键剥离所有脏内联样式并自动在中英文/数字间补齐优雅呼吸间距；粘贴 Markdown 文本更能自动识别渲染为富文本！
12. **【槽点 12】封面不要页码必须先学“分节符 -> 取消链接到前一节”；改完正文目录页码全错；没有原生 Markdown 预览**
    - **AirOffice 优化**：提供 **单开关「首页无页码」**（免分节符黑魔法）、**实时自动同步目录**（改标题即刻同步大纲与目录框）以及 **原生 GFM Markdown 左右分屏实时编辑预览模式**。

---

### （三） Excel 电子表格高频吐槽（8 项优化 -> `AirSheet`）

13. **【槽点 13】不仅 18 位身份证秒变 `1.10101E+17` 且后三位永久变 `000`，连带字母 `E` 的产品编码（如 `123E45`）也全被毁成科学计数法！**
    - *真实吐槽*（`r/excel` 高赞）：*“把任何中间带 E 的产品编号自动改成科学计数法这个功能，每次都能毁掉我的一整天！”*
    - **AirOffice 优化**：内置 **智能编码精度护盾（Smart ID & SKU Shield）**，自动识别 ≥12 位长数字、18 位身份证号（含 `X`）、前导零编号（`0078`）以及 **`123E45` 型含 E 物料编码**，点亮绿色 `ID` 护盾微标原样零损存储，导出 `.xlsx` 亦强制写入 `inlineStr` 防止其他软件二次破坏；更支持 **「身份证一键解析」** 免公式直接生成生日、年龄与性别列。
14. **【槽点 14】自作聪明的日期劫持：输入 `3-5`（3栋5单元或比分）或 `1/2` 瞬间被强行篡改为 `3月5日`**
    - **AirOffice 优化**：**零劫持输入引擎**，输入 `3-5`、`1/2` 严格保留原始文本字面值，绝不擅自转日期序列号。
15. **【槽点 15】外部复制粘贴默认把别人的丑边框、怪底色全带过来；往合并区域粘纯值还报错“单元格大小必须相同”**
    - *真实吐槽*（`r/excel`）：*“为什么默认要把边框一起粘过来？为什么没有默认纯值粘贴开关？我粘的明明只是数值，凭什么要求区域大小一模一样？！”*
    - **AirOffice 优化**：顶部默认开启 **「纯值粘贴护盾」**，支持多行多列矩阵一键纯净贴入，自动剥离外部脏边框与底色，无视合并限制。
16. **【槽点 16】向下滚动几百行后表头消失分不清哪列是哪列，点传统“冻结窗格”十次有八次冻错行；列窄显示 `###` 要逐列双击**
    - **AirOffice 优化**：提供零心智负担的 **「锁定表头/首列」** 单按钮（精准锁定第 1 行表头与首列维度，绝不冻错位置）与 **「自适应全列宽」**（按中英文视觉宽度一键展开所有列，彻底消灭 `###`）。
17. **【槽点 17】写复杂嵌套公式漏写最后几个右括号 `)` 就弹出刺耳警告音和报错框；相邻公式不一样就满屏绿三角警告**
    - *真实吐槽*（`r/excel`）：*“直接帮我补上或者安静提示不行吗，别弹那个烦死人的刺耳提示音！”*
    - **AirOffice 优化**：公式栏内置 **静默括号自动配平器（`autoBalanceFormulaParens`）**，输入 `=SUM(D2:D6` 回车即自动静默补齐 `)` 并计算，零刺耳弹窗、零绿色小三角骚扰。
18. **【槽点 18】合并单元格后无法排序、无法筛选；撤销栈（`Ctrl+Z`）竟然跨所有打开的表格混在一起误撤别的表**
    - **AirOffice 优化**：提供 **「拆解合并并向下填充」** 一键救星，以及严格绑定当前工作簿的 **独立多步撤销/重做历史栈（`↶ 撤销 / ↷ 重做`）**。
19. **【槽点 19】`VLOOKUP` 不能向左反向查找，首尾多一个肉眼看不见的空格就报 `#N/A`**
    - **AirOffice 优化**：高速公式引擎原生支持 **`XLOOKUP`（支持反向查找与未匹配默认值）** 等 **46 项常用函数**，并配备 **「洗隐藏空格」** 一键清除全表首尾空格与零宽字符。
20. **【槽点 20】引用数据透视表单元格会自动变成冗长易碎的 `=GETPIVOTDATA(...)` 公式**
    - *真实吐槽*（`r/excel`）：*“我最恨点一下透视表单元格就变成 GETPIVOTDATA 把公式全搞砸！”*
    - **AirOffice 优化**：**「一键透视表」** 直接生成干净标准的普通数值工作表，任何公式均可直接用 `C2` 等清爽坐标引用，且右侧配备毫秒级实时联动的柱状/折线/环形矢量图表。

---

### （四） PowerPoint 演示文稿高频吐槽（4 项优化 -> `AirSlide`）

21. **【槽点 21】每次新建幻灯片都有烦了 20 年的“单击此处添加标题 / 副标题”虚线框，每次都要框选删半天**
    - *真实吐槽*（`r/powerpoint` 高赞热帖）：*“这两个默认虚线框折磨了我整整二十年！每次新建都要先删掉它们！”*
    - **AirOffice 优化**：顶栏直接提供 **「+ 纯净空白页」** 按钮（新建演示默认亦为 100% 纯净无占位框画布），同时提供一键可选的封面/三栏洞察/KPI数字/图表版式页。
22. **【槽点 22】线条或小元素一旦被上层卡片/形状盖住，鼠标怎么点都点不中底层元素**
    - *真实吐槽*（`r/powerpoint` #1 痛点）：*“PPT 最让我抓狂的第一名：当一根线后面或前面有形状时，想选中那根线简直难如登天！”*
    - **AirOffice 优化**：右侧检查器常驻 **「图层透视树（Layer Stack Picker）」**，清晰列出当前页每一个图层，哪怕细线被三层卡片完全遮挡，在列表中轻轻一点即可精准选中并支持一键置顶/置底。
23. **【槽点 23】画连接线或分隔线时经常因为吸附到边缘锚点产生 0.3° 诡异歪斜，逼死强迫症**
    - **AirOffice 优化**：内置 **「+ 正交直线」**（100% 绝对 0° 水平正交几何直线）+ 拖拽时的中心/72px 边距**磁吸红线参考导轨** + **「一键瑞士网格智能排版」**（保留顶部眉标层级，自动等距规整全页卡片）。
24. **【槽点 24】自带模板停留在二十年前的土气审美，换套配色要逐页改背景和文字颜色**
    - **AirOffice 优化**：内置 **8 套多页完整高定演示文稿**（曜石黑金路演、北欧亚麻画册、麦肯锡结论先行研报、科技发布会 Keynote、京都建筑作品集、战略年终述职、清雅学术答辩、松石 ESG 报告），支持 **6 套大师配色一键全局换肤** 与 **全屏激光笔剧场放映**。

---

### （五） PDF 阅读与编辑高频吐槽（4 项优化 -> `AirPDF`）

25. **【槽点 25】PDF 里发现一个错别字或日期写错，用 Acrobat 一改字体渲染全崩甚至乱码崩溃**
    - *真实吐槽*（`r/pdf`）：*“我只想改一页上的一个小错字，结果 Acrobat 字体渲染彻底失效破坏了整个工作流！”*
    - **AirOffice 优化**：首创 **「✎ 原地直接改字」** 模式，开启后点击 PDF 页面上的任意标题或段落即可原地无损修改文字并直接重新导出标准 `.pdf`，字体版式稳如泰山。
26. **【槽点 26】在线会议共享屏幕展示 PDF 时，左右两侧冗杂的工具栏挤占一半屏幕，关都关不完**
    - *真实吐槽*（Adobe 社区高赞）：*“开会别人投屏 PDF 时两侧讨厌的边栏不关掉，正文缩得根本看不清！”*
    - **AirOffice 优化**：顶栏提供 **「投屏纯净阅读」** 单开关，一键瞬间收起左右全部侧边栏，100% 屏幕空间纯粹展示文档。
27. **【槽点 27】PDF 转 Word、合并、按页拆分提取全部被锁在 WPS 超级会员或高价 Acrobat 订阅墙后**
    - **AirOffice 优化**：**一键转 Word 编辑（直通 `AirDoc`）**、转存 `.docx` / `.md`、本地多 PDF 无损合并、单页提取拆分、90° 旋转 **100% 永久免费无页数限制**。
28. **【槽点 28】给合同盖章、手写签名、加去防伪水印或涂黑脱敏，不敢传免费在线网站怕商业泄密**
    - **AirOffice 优化**：**100% 纯本地内存零上传处理**，内置手写电子签名画板、企业红章生成器、敏感信息黑条脱敏遮罩与一键防伪水印/去水印开关。

---

## 三、 全平台本地离线原生桌面安装包架构（`.exe` & `.dmg`）

运行 `npm run build:packages`（即 `bash desktop/packaging/build_all.sh`）一键交叉编译并打包全平台本地离线安装包：

- **Windows 原生桌面版（`.exe`）**：
  - `AirOffice-Setup-1.6.0-Windows-x64.exe`（**2.6 MB** LZMA 固实压缩 NSIS 中文安装向导：免 UAC 管理员弹窗秒装、内嵌多尺寸高清 `AirOffice.ico` 与 Windows 11 Per-Monitor V2 4K HiDPI 清单、自动创建桌面与开始菜单快捷方式、配备零残留卸载器）
  - `AirOffice-Portable-1.6.0-Windows-x64.exe`（绿色免安装单文件 `.exe`，双击即开独立原生 Win32 + WebView2 桌面窗口，调用 `comdlg32.dll` 原生本地磁盘打开/保存窗口）
  - `AirOffice-Portable-1.6.0-Windows-arm64.exe`（Windows on ARM 原生单文件版）
- **macOS 原生桌面版（`.zip` / `.dmg`）**：
  - `AirOffice-Mac-1.6.0-AppleSilicon-arm64.zip` / `AirOffice-Installer-1.6.0-macOS-AppleSilicon-arm64.dmg`（Apple M1/M2/M3/M4 专版超轻量安装包）
  - `AirOffice-Mac-1.6.0-Intel-x64.zip` / `AirOffice-Installer-1.6.0-macOS-Intel-x64.dmg`（Intel Mac 专版超轻量安装包）
  - `AirOffice-Mac-1.6.0-Universal.zip` / `AirOffice-Installer-1.6.0-macOS-Universal.dmg`（Apple Silicon `arm64` + Intel `x86_64` 双架构 `0xCAFEBABE` Universal Fat Binary 通用包，含 Retina `AppIcon.icns`、原生 Cocoa `NSWindow` + `WKWebView` 独立窗口）
- **Linux 原生桌面版（`.deb` / `.tar.gz`）**：
  - `AirOffice-1.6.0-Linux-amd64.deb`（Ubuntu/Debian 标准安装包）、`AirOffice-1.6.0-Linux-arm64.deb`、`AirOffice-1.6.0-Linux-x86_64-Portable.tar.gz`

---

## 四、 源码构建与自动化全功能模拟点击回归验证

```bash
# 运行 Node.js 单元测试（SQL 词法/高亮/AST/本地查询、46+ 项公式、18位身份证与123E45护盾、30万行大文本流式索引、全格式往返）
npm run test:unit

# 运行原生 Go 桌面引擎与百万行流式表格/SQL/大文本性能测试
cd desktop && go test -v ./...

# 运行真实 Chrome 190+ 项全功能模拟点击端到端测试（断言 0 异常 & 0 控制台报错）
npm run test:e2e

# 一键交叉编译并打包 Windows (.exe) / macOS (.zip & .dmg) / Linux (.deb) 全套本地离线安装包
npm run build:packages
```

## 开源许可

MIT License © AirOffice Contributors
