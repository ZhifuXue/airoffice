# 轻羽 · Plume Studio

> **轻如鸿羽，零噪成章** — 仅 **~7 MB** 原生瞬启、永久零广告、零会员付费墙、建筑级极简审美的新一代全格式创作工作台。

---

## 为什么诞生「轻羽 Plume Studio」？

传统桌面办公套件正深陷三大顽疾：**极端臃肿**（动辄 4GB 安装包与数十 GB C 盘隐蔽缓存）、**商业干扰**（满屏套娃会员、续费弹窗、连 PDF 转文档或去水印都要开超级会员）以及**反直觉的排版灾难**（插一张图毁掉整篇排版、18 位身份证号秒变 `1.10101E+17` 且末尾清零、合并单元格无法排序）。

**轻羽 Plume Studio** 以原创的极简建筑美学设计系统（4 套精选低饱和主题）与纯自研零依赖二进制编解码引擎，将四大核心生产力场景融为一体：

| 子工坊 | 核心定位 | 原生无缝兼容格式 | 根治的核心历史痛点 |
| :--- | :--- | :--- | :--- |
| **羽文 · Prose** | 富文本与 Markdown 分屏实时双栖写作 | `.docx` `.md` `.rtf` `.odt` `.html` `.txt` `.pdf` | **确定性防乱跑智能图卡**、**一键净排 + 中英文盘古留白**、**免分节符首页隐藏页码**、**实时同步目录**、**学术标准三线表**、**双栏 GFM Markdown 实时预览** |
| **羽表 · Grid** | 46 项高频公式与零失真数据网格 | `.xlsx` `.csv` `.tsv` `.ods` `.json` `.pdf` | **18 位身份证/长单号自动精度护盾**（绝不变 `E+17`）、**一键免公式提取生日/年龄/性别**、**零日期劫持**（`3-5` 不变 3月5日）、**一键拆解合并单元格并自动向下填充**、**实时联动矢量图表与一键透视表** |
| **羽演 · Stage** | 16:9 磁吸对齐与高定视觉演示剧场 | `.pptx` `.odp` `.slides.md` `.deck.html` `.pdf` | **磁吸中心/边距参考线**、**一键瑞士网格智能规整排版**、**6 套大师级配色一键全局换肤**、**全屏激光笔演讲剧场** |
| **羽印 · Folio** | 100% 本地零付费墙全能 PDF 工作台 | `.pdf` ⇄ `.docx` / `.md` | **纯本地零上传隐私保障**、**免费一键转入羽文编辑 / 导出 `.docx` & `.md`**、**无损合并与按页拆分提取**、**手写电子签名板**、**企业红章**、**隐私黑条脱敏**、**一键防伪水印/去水印** |

---

## 内置 25 套高定设计师模板馆（拒绝过时丑模板）

- **羽文 Prose (7 套)**：瑞士极简商业备忘录、硅谷风产品需求规格书 (PRD)、国标学术论文与三线表专版、现代标准红头公文、高定建筑感个人简历、商业技术咨询主合同、Monocle 杂志风深度季刊。
- **羽表 Grid (6 套)**：SaaS 核心营收与 ARR 财务看板、企业花名册（18 位身份证无损护盾版）、敏捷研发季度 OKR 追踪表、高净值资产配置环形图账本、智能进销存安全库存预警表、全渠道投放 ROAS 增长漏斗表。
- **羽演 Stage (8 套多页完整 Deck)**：曜石黑金旗舰融资路演、北欧画册品牌视觉提案、麦肯锡风结论先行咨询研报、科技新品发布会 Keynote、极简战略年度述职、京都留白建筑设计作品集、清雅学术硕博答辩、松石翠影 ESG 碳中和报告。
- **羽印 Folio (4 套多页交互样本)**：双向商业保密协议 NDA（签章就绪）、2027 轻量化办公架构白皮书（3 页）、极简国际商业发票 Invoice、年度卓越工艺荣誉证书。

---

## 全平台原生轻量安装包矩阵

运行 `bash desktop/packaging/build_all.sh` 即可在 `dist/installers/` 一键构建全平台安装包：

1. **Windows 平台**
   - `Plume-Studio-1.0.0-Windows-x64-Setup.exe` — 标准图形化安装向导（含桌面/开始菜单快捷方式与卸载程序）
   - `Plume-Studio-1.0.0-Windows-x64-Portable.exe` / `Windows-arm64-Portable.exe` — 免安装双击即用单文件版
2. **macOS 平台**
   - `Plume-Studio-1.0.0-macOS-AppleSilicon-arm64.dmg` — Apple M 系列芯片原生磁盘映像
   - `Plume-Studio-1.0.0-macOS-Intel-x64.dmg` — Intel Mac 原生磁盘映像
3. **Linux 平台**
   - `Plume-Studio-1.0.0-Linux-amd64.deb` / `Linux-arm64.deb` — Ubuntu / Debian 标准安装包
   - `Plume-Studio-1.0.0-Linux-x86_64-Portable.tar.gz` — 跨发行版免安装便携包
4. **全平台离线应急单文件版 & PWA**
   - `Plume-Studio-1.0.0-Universal-Offline-SingleFile.html` — **零依赖单 HTML 文件**（任意电脑/平板断网双击即可完整运行四大工坊）
   - `Plume-Studio-1.0.0-PWA-Web-Bundle.zip` — 支持离线缓存的 Web / PWA 部署包

---

## 快速开发与全量自动化测试

```bash
# 1. 启动本地极速预览服务 (http://127.0.0.1:4173)
npm run dev

# 2. 运行 46 项公式引擎、身份证护盾与全格式二进制往返单元测试
npm run test:unit

# 3. 运行真实 Chrome 浏览器 60+ 项全功能模拟点击端到端测试（断言 0 报错）
npm run test:e2e

# 4. 一键交叉编译并打包 Windows / macOS / Linux / 离线单文件全套安装包
npm run build:packages
```

详细痛点调研与工程根治对照表请参阅 [`docs/PAIN_POINTS_ANALYSIS.md`](./docs/PAIN_POINTS_ANALYSIS.md)。

## 开源许可

MIT License © Plume Studio Contributors
