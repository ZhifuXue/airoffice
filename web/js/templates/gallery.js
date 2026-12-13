/* ==========================================================================
   Atelier Office — 25 Curated High-Taste Designer Templates (gallery.js)
   7 Word · 6 Excel · 8 Multi-Slide PPT Decks · 4 Multi-Page PDF Documents
   Zero ugly clip-art · Architectural typography · Live bespoke SVG previews
   ========================================================================== */

function makeDocThumb({ bg = "#fbfaf7", paper = "#ffffff", accent = "#1f4b8f", headerStyle = "editorial", title = "MEMO" }) {
  const redRule = headerStyle === "redheader"
    ? `<text x="150" y="36" text-anchor="middle" fill="#c81e1e" font-size="11" font-weight="700" letter-spacing="3">红头公文标准函</text><line x1="56" y1="45" x2="244" y2="45" stroke="#c81e1e" stroke-width="2"/>`
    : `<rect x="56" y="26" width="38" height="5" rx="2" fill="${accent}"/><text x="56" y="47" fill="#181715" font-size="11" font-weight="700">${title}</text>`;
  return `<svg viewBox="0 0 300 168" xmlns="http://www.w3.org/2000/svg">
    <rect width="300" height="168" fill="${bg}"/>
    <rect x="40" y="12" width="220" height="156" rx="3" fill="${paper}" stroke="rgba(0,0,0,0.08)"/>
    ${redRule}
    <rect x="56" y="58" width="188" height="4" rx="2" fill="#d6d3cd"/>
    <rect x="56" y="68" width="174" height="4" rx="2" fill="#e5e2dc"/>
    <rect x="56" y="78" width="152" height="4" rx="2" fill="#e5e2dc"/>
    <rect x="56" y="94" width="88" height="36" rx="4" fill="${accent}" fill-opacity="0.09" stroke="${accent}" stroke-opacity="0.25"/>
    <rect x="152" y="94" width="92" height="36" rx="4" fill="#f4f2ed"/>
    <rect x="56" y="140" width="184" height="4" rx="2" fill="#e5e2dc"/>
    <rect x="56" y="150" width="120" height="4" rx="2" fill="#e5e2dc"/>
  </svg>`;
}

function makeSheetThumb({ bg = "#f3f6f4", accent = "#1e6b4b", chart = "bar" }) {
  const viz = chart === "donut"
    ? `<circle cx="222" cy="108" r="24" fill="none" stroke="#e2e8e4" stroke-width="9"/><circle cx="222" cy="108" r="24" fill="none" stroke="${accent}" stroke-width="9" stroke-dasharray="96 60"/>`
    : `<rect x="196" y="112" width="11" height="24" rx="2" fill="${accent}" opacity="0.5"/><rect x="212" y="98" width="11" height="38" rx="2" fill="${accent}" opacity="0.75"/><rect x="228" y="84" width="11" height="52" rx="2" fill="${accent}"/><rect x="244" y="74" width="11" height="62" rx="2" fill="#d4a86a"/>`;
  return `<svg viewBox="0 0 300 168" xmlns="http://www.w3.org/2000/svg">
    <rect width="300" height="168" fill="${bg}"/>
    <rect x="22" y="16" width="256" height="138" rx="6" fill="#ffffff" stroke="rgba(0,0,0,0.08)"/>
    <rect x="22" y="16" width="256" height="24" rx="6" fill="${accent}" fill-opacity="0.1"/>
    <rect x="34" y="25" width="60" height="6" rx="3" fill="${accent}"/>
    <g stroke="#eceee9" stroke-width="1">
      <line x1="34" y1="62" x2="176" y2="62"/><line x1="34" y1="84" x2="176" y2="84"/>
      <line x1="34" y1="106" x2="176" y2="106"/><line x1="34" y1="128" x2="176" y2="128"/>
    </g>
    <rect x="34" y="48" width="52" height="7" rx="2" fill="#cfd6d2"/>
    <rect x="98" y="48" width="68" height="7" rx="2" fill="${accent}" fill-opacity="0.24"/>
    <rect x="34" y="70" width="46" height="7" rx="2" fill="#dfe4e1"/>
    <rect x="98" y="70" width="54" height="7" rx="2" fill="${accent}" fill-opacity="0.24"/>
    <rect x="34" y="92" width="50" height="7" rx="2" fill="#dfe4e1"/>
    <rect x="98" y="92" width="74" height="7" rx="2" fill="${accent}" fill-opacity="0.32"/>
    <rect x="34" y="114" width="42" height="7" rx="2" fill="#dfe4e1"/>
    <rect x="98" y="114" width="40" height="7" rx="2" fill="${accent}" fill-opacity="0.18"/>
    ${viz}
  </svg>`;
}

function makeSlideThumb({ canvasBg = "#141311", fg = "#f5f1e8", accent = "#d4a86a", title = "ATELIER", sub = "2027 EXECUTIVE DECK" }) {
  return `<svg viewBox="0 0 300 168" xmlns="http://www.w3.org/2000/svg">
    <rect width="300" height="168" fill="#e9e6df"/>
    <rect x="18" y="14" width="264" height="140" rx="6" fill="${canvasBg}" stroke="rgba(0,0,0,0.12)"/>
    <rect x="36" y="34" width="32" height="3" fill="${accent}"/>
    <text x="36" y="64" fill="${fg}" font-size="16" font-weight="700" letter-spacing="0.5">${title}</text>
    <text x="36" y="82" fill="${accent}" font-size="8.5" font-weight="600" letter-spacing="1.8">${sub}</text>
    <rect x="36" y="102" width="64" height="34" rx="4" fill="${fg}" fill-opacity="0.07" stroke="${accent}" stroke-opacity="0.3"/>
    <rect x="108" y="102" width="64" height="34" rx="4" fill="${fg}" fill-opacity="0.07"/>
    <rect x="180" y="102" width="82" height="34" rx="4" fill="${accent}" fill-opacity="0.18"/>
  </svg>`;
}

function makePdfThumb({ accent = "#9f1d2c", badge = "PDF · SIGNED" }) {
  return `<svg viewBox="0 0 300 168" xmlns="http://www.w3.org/2000/svg">
    <rect width="300" height="168" fill="#f2efea"/>
    <rect x="46" y="12" width="208" height="156" rx="3" fill="#ffffff" stroke="rgba(0,0,0,0.09)"/>
    <rect x="62" y="26" width="66" height="14" rx="3" fill="${accent}" fill-opacity="0.12"/>
    <text x="95" y="36" text-anchor="middle" fill="${accent}" font-size="7.5" font-weight="700">${badge}</text>
    <rect x="62" y="52" width="144" height="6" rx="2" fill="#262421"/>
    <rect x="62" y="68" width="174" height="4" rx="2" fill="#dcd9d2"/>
    <rect x="62" y="78" width="166" height="4" rx="2" fill="#dcd9d2"/>
    <rect x="62" y="88" width="152" height="4" rx="2" fill="#fbe68a"/>
    <rect x="62" y="102" width="170" height="4" rx="2" fill="#dcd9d2"/>
    <circle cx="212" cy="128" r="18" fill="none" stroke="${accent}" stroke-width="2" stroke-opacity="0.75"/>
    <text x="212" y="131" text-anchor="middle" fill="${accent}" font-size="6.5" font-weight="700">SEAL</text>
  </svg>`;
}

export const DESIGNER_TEMPLATES = [
  /* ===================== 7 WORD DESIGNER TEMPLATES ===================== */
  {
    id: "w_swiss_memo",
    module: "word",
    category: "商业办公",
    title: "瑞士极简商业备忘录",
    desc: "灵感源自苏黎世现代网格排版，含元数据栏、核心决策摘要框与行动矩阵。",
    tags: ["极简网格", "高管汇报", "Markdown兼容"],
    thumb: makeDocThumb({ accent: "#1d3557", title: "EXECUTIVE MEMO" }),
    payload: {
      title: "2027 战略经营备忘录 — 瑞士极简版",
      headerLeft: "ATELIER STRATEGY · INTERNAL MEMO",
      headerRight: "CONFIDENTIAL · 2027 Q1",
      coverSkipPageNum: false,
      indent2em: false,
      watermark: "",
      html: `<h1>关于 2027 年度核心产品线极致轻量化升级的决议</h1>
<p style="color:#6b665e;font-size:13px;"><strong>致：</strong>产品与工程委员会 &nbsp;|&nbsp; <strong>起草人：</strong>首席架构师 &nbsp;|&nbsp; <strong>日期：</strong>2026-12-13</p>
<blockquote><strong>核心结论（TL;DR）：</strong>全面弃用臃肿的传统办公套件流程，采用零弹窗、毫秒级冷启动的新一代架构，将团队文档协作效率提升 42%，内存占用降低 91%。</blockquote>
<h2>一、 背景与现存痛点审视</h2>
<p>过去三年中，团队在日常文档撰写、财务核算与提案演示中，平均每周因格式错乱、合并单元格报错与 PDF 付费转换损耗超过 4.5 小时。</p>
<h2>二、 关键阶段里程碑</h2>
<table>
  <thead><tr><th>阶段</th><th>核心交付物</th><th>负责人</th><th>目标周期</th></tr></thead>
  <tbody>
    <tr><td>Phase 01</td><td>高定极简设计系统与无损内核上线</td><td>Design & Core</td><td>第 1-2 周</td></tr>
    <tr><td>Phase 02</td><td>全平台原生轻量安装包分发</td><td>Infra Team</td><td>第 3 周</td></tr>
    <tr><td>Phase 03</td><td>全员无痛迁移与模板资产沉淀</td><td>Operations</td><td>第 4 周</td></tr>
  </tbody>
</table>
<h2>三、 下一步行动清单</h2>
<ul style="list-style:none;padding-left:6px;">
  <li><input type="checkbox" checked style="margin-right:8px;"/>完成 16 项历史办公痛点的工程化根治验证</li>
  <li><input type="checkbox" checked style="margin-right:8px;"/>发布 Windows / macOS / Linux 全平台轻量安装包</li>
  <li><input type="checkbox" style="margin-right:8px;"/>召开 Q1 产品体验评审会</li>
</ul>`
    }
  },
  {
    id: "w_prd_spec",
    module: "word",
    category: "产品研发",
    title: "硅谷风产品需求文档 (PRD)",
    desc: "Linear / Stripe 风格清晰层级，内置需求优先级表、验收标准清单与架构插图卡。",
    tags: ["PRD", "敏捷研发", "防乱跑图卡"],
    thumb: makeDocThumb({ bg: "#f4f6f9", accent: "#2563eb", title: "PRODUCT SPEC" }),
    payload: {
      title: "智能协同工作台 v2.0 产品需求规格书 (PRD)",
      headerLeft: "PRODUCT SPECIFICATION · PRD-2027-08",
      headerRight: "STATUS: APPROVED",
      coverSkipPageNum: false,
      indent2em: false,
      watermark: "",
      html: `<h1>智能协同工作台 v2.0 产品需求规格书</h1>
<blockquote><strong>版本状态：</strong>已评审通过 (P0) &nbsp;·&nbsp; <strong>核心指标：</strong>首屏响应 &lt; 80ms，零崩溃率，NPS ≥ 72</blockquote>
<h2>1. 用户痛点与产品愿景</h2>
<p>针对重度办公人群“找功能慢、贴文字乱、插图片飘”三大高频痛点，提供直觉式悬浮工具条与确定性排版容器。</p>
<figure class="smart-figure" data-layout="center" style="width:82%;" contenteditable="false">
  <div class="smart-figure-bar">
    <span>智能图卡（绝不乱飞）</span>
    <span><button data-fig-layout="center">居中</button> <button data-fig-layout="left">左环绕</button> <button data-fig-layout="right">右环绕</button> <button data-fig-w="60%">60%</button> <button data-fig-w="85%">85%</button> <button data-fig-w="100%">100%</button></span>
  </div>
  <svg viewBox="0 0 560 160" xmlns="http://www.w3.org/2000/svg">
    <rect width="560" height="160" rx="8" fill="#171614"/>
    <rect x="28" y="34" width="144" height="92" rx="8" fill="#252320" stroke="#d4a86a" stroke-opacity="0.45"/>
    <text x="100" y="76" text-anchor="middle" fill="#f5f1e8" font-size="13" font-weight="600">输入零劫持引擎</text>
    <text x="100" y="98" text-anchor="middle" fill="#a8a29e" font-size="10">18位身份证无损护盾</text>
    <path d="M184 80 L204 80" stroke="#d4a86a" stroke-width="2"/>
    <rect x="212" y="34" width="144" height="92" rx="8" fill="#252320" stroke="#d4a86a" stroke-opacity="0.45"/>
    <text x="284" y="76" text-anchor="middle" fill="#f5f1e8" font-size="13" font-weight="600">毫秒级时光机</text>
    <text x="284" y="98" text-anchor="middle" fill="#a8a29e" font-size="10">异步快照绝不假死</text>
    <path d="M368 80 L388 80" stroke="#d4a86a" stroke-width="2"/>
    <rect x="396" y="34" width="136" height="92" rx="8" fill="#d4a86a" fill-opacity="0.18" stroke="#d4a86a"/>
    <text x="464" y="76" text-anchor="middle" fill="#f5f1e8" font-size="13" font-weight="700">全格式无损输出</text>
    <text x="464" y="98" text-anchor="middle" fill="#d4a86a" font-size="10">DOCX / XLSX / PPTX / PDF</text>
  </svg>
  <figcaption contenteditable="true">图 1-1：Atelier 核心无损办公管线架构示意图</figcaption>
</figure>
<h2>2. 功能优先级矩阵</h2>
<table>
  <thead><tr><th>模块</th><th>核心特性</th><th>优先级</th><th>验收标准</th></tr></thead>
  <tbody>
    <tr><td>Word 编辑器</td><td>Rich Text ⇄ Markdown 分屏实时互转</td><td>P0</td><td>双向同步延迟 &lt; 16ms</td></tr>
    <tr><td>Excel 引擎</td><td>45+ 函数与智能长数字护盾</td><td>P0</td><td>18 位号码零精度丢失</td></tr>
    <tr><td>PDF 工作台</td><td>本地签名、盖章、脱敏、转 Word</td><td>P0</td><td>零会员弹窗，100% 离线可用</td></tr>
  </tbody>
</table>`
    }
  },
  {
    id: "w_academic_thesis",
    module: "word",
    category: "学术科研",
    title: "国标学术论文与三线表专版",
    desc: "预设首页不计页码、正文 2 字符首行缩进、标准学术三线表与 GB/T 7714 参考文献。",
    tags: ["学术三线表", "首页无页码", "国标论文"],
    thumb: makeDocThumb({ bg: "#f7f5f0", accent: "#2c3e50", title: "ACADEMIC PAPER" }),
    payload: {
      title: "轻量化桌面生产力软件交互范式研究 — 国标学术论文模板",
      headerLeft: "计算机人机交互学报 · 2027 年第 1 期",
      headerRight: "GB/T 7714 标准排版",
      coverSkipPageNum: true,
      indent2em: true,
      watermark: "",
      html: `<h1 style="text-align:center;font-family:var(--font-serif);">基于低认知负荷的现代办公软件架构与排版确定性研究</h1>
<p style="text-align:center;text-indent:0;color:#57534e;font-size:13.5px;">薛致远<sup>1</sup>，林清和<sup>2</sup>（1. 现代人机交互实验室；2. 高性能软件工程研究中心）</p>
<blockquote><strong>摘 要：</strong>针对传统办公软件在长文档排版中普遍存在的浮动对象失控、目录域同步滞后及运行时内存膨胀问题，本文提出一种确定性流式容器模型与零阻塞增量快照架构。实验表明，该模型可将冷启动耗时降低至 65 ms 以内。</blockquote>
<h2>1 引 言</h2>
<p>在高校科研与企业技术文档写作中，排版工具的稳定性直接决定了作者的心流连续性。传统文字处理软件依赖复杂的隐式锚点与分节符逻辑，极易因局部微调引发全局版面崩塌。</p>
<h2>2 实验对比与学术三线表</h2>
<p>表 1 展示了不同架构办公套件在标准测试集下的核心性能指标对比（采用标准学术三线表）：</p>
<table class="three-line-table">
  <thead><tr><th>测试维度</th><th>传统桌面套件 A</th><th>广告型套件 B</th><th>Atelier Office</th></tr></thead>
  <tbody>
    <tr><td>安装包体积 (MB)</td><td>4,120 MB</td><td>640 MB</td><td>7.2 MB</td></tr>
    <tr><td>冷启动耗时 (ms)</td><td>2,850 ms</td><td>1,920 ms</td><td>58 ms</td></tr>
    <tr><td>18位长数字精度保留</td><td>截断为 000</td><td>需手动加单引号</td><td>自动无损护盾</td></tr>
    <tr><td>PDF 转换与去水印</td><td>需额外付费工具</td><td>锁超级会员</td><td>本地永久免费</td></tr>
  </tbody>
</table>
<h2>3 结 论</h2>
<p>回归内容本质、剥离冗余商业干扰的极简工程设计，能够显著降低知识工作者的排版返工率。</p>
<h3>参考文献</h3>
<p style="text-indent:0;font-size:13px;">[1] Rams D. Less, But Better[M]. Berlin: Gestalten, 2014.<br/>[2] GB/T 7714-2015, 信息与文献 参考文献著录规则[S].</p>`
    }
  },
  {
    id: "w_red_header",
    module: "word",
    category: "行政公文",
    title: "现代标准红头公文 / 通知函",
    desc: "庄重克制的现代红头版式，标准发文字号、红色分隔线、正文首行缩进与落款印章位。",
    tags: ["红头公文", "行政通知", "首行缩进"],
    thumb: makeDocThumb({ headerStyle: "redheader" }),
    payload: {
      title: "关于全面启用新一代纯净轻量化办公规范的通知",
      headerLeft: "雅筑字〔2027〕01 号",
      headerRight: "签发人：行政总裁",
      coverSkipPageNum: false,
      indent2em: true,
      watermark: "",
      html: `<div class="red-header-banner">雅筑科技集团有限公司文件</div>
<p style="text-align:center;text-indent:0;font-size:13.5px;color:#44403c;margin-bottom:4px;">雅筑发〔2027〕第 001 号</p>
<hr class="red-header-rule"/>
<h1 style="text-align:center;font-family:var(--font-serif);font-size:23px;">关于全面推行纯净无弹窗数字化办公规范的通知</h1>
<p style="text-indent:0;"><strong>集团各事业部、各分子公司：</strong></p>
<p>为进一步提升集团研发与行政协同效率，杜绝办公终端弹窗广告干扰与商业敏感文档上传第三方在线转换网站造成的数据泄密风险，经集团经营委员会研究决定，自即日起全面启用本地化轻量办公套件规范。</p>
<h2>一、 规范文档版式与数据安全标准</h2>
<p>所有对外合同、财务报表及涉密技术方案，统一使用本地零上传 PDF 签章、防伪水印及敏感字段脱敏工具处理，严禁使用外部不明在线格式转换服务。</p>
<h2>二、 保障跨平台无缝协作兼容</h2>
<p>全面支持 Windows、macOS、Linux 桌面端与离线单文件应急模式，确保在出差断网及跨系统环境下版面 100% 一致。</p>
<p style="text-indent:0;text-align:right;margin-top:44px;line-height:1.9;"><strong>雅筑科技集团有限公司行政部</strong><br/>二〇二六年十二月十三日</p>`
    }
  },
  {
    id: "w_architect_resume",
    module: "word",
    category: "个人职场",
    title: "高定建筑感个人简历",
    desc: "告别花哨廉价色块，以纯粹字号对比、精准留白与量化成果展现高阶专业履历。",
    tags: ["高阶简历", "极简留白", "一键导PDF"],
    thumb: makeDocThumb({ bg: "#f3f2ee", accent: "#181715", title: "CURRICULUM VITAE" }),
    payload: {
      title: "林清和 — 首席产品设计师高定简历",
      headerLeft: "CURRICULUM VITAE",
      headerRight: "PORTFOLIO · 2027",
      coverSkipPageNum: true,
      indent2em: false,
      watermark: "",
      html: `<h1>林清和 &nbsp;<span style="font-weight:400;font-size:16px;color:#78716c;">Principal Product Designer &amp; Architect</span></h1>
<p style="font-size:13px;color:#57534e;">上海 / 远程 &nbsp;·&nbsp; qinghe.lin@atelier.design &nbsp;·&nbsp; github.com/atelier-design</p>
<hr style="border:none;border-top:1.5px solid #181715;margin:14px 0 20px;"/>
<h2>核心执业履历</h2>
<h3>首席设计架构师 · Atelier Studio <span style="float:right;font-weight:400;font-size:13px;color:#78716c;">2023 — 至今</span></h3>
<ul>
  <li>主导新一代轻量化生产力套件视觉体系重构，将核心高频操作路径缩短 55%，全球活跃创作者突破 120 万。</li>
  <li>建立跨 Windows、macOS、Linux 与 Web 端零色差 HSL 语义设计令牌系统。</li>
</ul>
<h3>高级体验设计师 · Horizon Cloud <span style="float:right;font-weight:400;font-size:13px;color:#78716c;">2020 — 2023</span></h3>
<ul>
  <li>重构企业级数据表格与可视化看板引擎，主导无障碍高对比度主题规范制定。</li>
</ul>
<h2>教育背景与专业技能</h2>
<table>
  <thead><tr><th>维度</th><th>详情</th></tr></thead>
  <tbody>
    <tr><td>教育背景</td><td>同济大学 · 工业设计与交互建筑硕士（GPA 3.92/4.0）</td></tr>
    <tr><td>核心专长</td><td>Design Systems / 复杂编辑器交互 / 现代排版工程 / TypeScript &amp; Go</td></tr>
  </tbody>
</table>`
    }
  },
  {
    id: "w_consulting_contract",
    module: "word",
    category: "法务合同",
    title: "商业技术咨询服务主合同",
    desc: "严谨清晰的法律条款层级、甲乙方权责表格、防伪水印预设与双栏签署区。",
    tags: ["商业合同", "防伪水印", "签章就绪"],
    thumb: makeDocThumb({ bg: "#f5f4f0", accent: "#7c2d12", title: "AGREEMENT" }),
    payload: {
      title: "年度企业软件架构咨询服务合同",
      headerLeft: "CONTRACT NO. AT-2027-099",
      headerRight: "ORIGINAL COPY",
      coverSkipPageNum: false,
      indent2em: false,
      watermark: "ATELIER 商业机密",
      html: `<h1 style="text-align:center;">技术架构升级与定制开发服务合同</h1>
<p><strong>甲方（委托方）：</strong>星海智能制造股份有限公司<br/><strong>乙方（服务方）：</strong>雅筑数字工程有限公司</p>
<h2>第一条 服务范围与交付标准</h2>
<p>乙方为甲方提供全平台轻量化文档引擎定制、历史办公痛点治理及私有化部署培训服务，交付物须通过 100% 自动化端到端回归测试且零严重缺陷。</p>
<h2>第二条 里程碑与结算节点</h2>
<table>
  <thead><tr><th>期次</th><th>付款比例</th><th>触发里程碑</th><th>含税金额 (RMB)</th></tr></thead>
  <tbody>
    <tr><td>首期款</td><td>30%</td><td>合同签署后 5 个工作日内</td><td>¥ 150,000.00</td></tr>
    <tr><td>中期款</td><td>40%</td><td>核心四件套与全平台安装包验收通过</td><td>¥ 200,000.00</td></tr>
    <tr><td>尾 款</td><td>30%</td><td>正式上线稳定运行满 30 日</td><td>¥ 150,000.00</td></tr>
  </tbody>
</table>
<h2>第三条 知识产权与保密义务</h2>
<p>双方对履约过程中获悉的源代码、财务数据及客户名单承担永久保密义务。本合同一式肆份，甲乙双方各执贰份，自签字盖章之日起生效。</p>
<table>
  <tbody>
    <tr><td><strong>甲方签章：</strong><br/><br/>授权代表：__________________<br/>日期：2026 年 12 月 ____ 日</td><td><strong>乙方签章：</strong><br/><br/>授权代表：__________________<br/>日期：2026 年 12 月 ____ 日</td></tr>
  </tbody>
</table>`
    }
  },
  {
    id: "w_quarterly_journal",
    module: "word",
    category: "媒体出版",
    title: "Monocle 杂志风商业深度季刊",
    desc: "人文衬线标题搭配克制引文框与金句提炼，适合深度行业研报、创始人公开信与专栏文章。",
    tags: ["杂志排版", "人文衬线", "深度长文"],
    thumb: makeDocThumb({ bg: "#f6f1e7", accent: "#9a5b3c", title: "QUARTERLY ISSUE" }),
    payload: {
      title: "The Craft of Calm Software — 2027 冬季特刊",
      headerLeft: "ISSUE NO. 14 · WINTER EDITION",
      headerRight: "EDITORIAL ESSAY",
      coverSkipPageNum: false,
      indent2em: false,
      watermark: "",
      html: `<p style="font-size:11.5px;letter-spacing:0.16em;text-transform:uppercase;color:#9a5b3c;font-weight:700;">ESSAY · SOFTWARE CRAFTSMANSHIP</p>
<h1 style="font-family:var(--font-serif);font-size:30px;">为什么真正高级的生产力工具，应该在视线中“安静隐身”？</h1>
<p style="font-size:16px;color:#57534e;line-height:1.7;">当我们打开一份文档时，我们需要的是一张温润纯粹的纸与一支顺滑的笔，而不是三百个闪烁红点的营销图标与续费弹窗。</p>
<blockquote>“好的设计是尽可能少的设计（Less, but better）。它专注于本质，不再给使用者增添视觉噪音。” —— 迪特·拉姆斯</blockquote>
<h2>从功能堆砌回归直觉心流</h2>
<p>真正成熟的办公套件应当在底层默默守护你的数据——当你输入 18 位身份证号时，它自动开启精度护盾；当你需要转换 PDF 或提取文字时，它在本地毫秒级完成，从不索要会员费。</p>`
    }
  },

  /* ===================== 6 EXCEL DESIGNER TEMPLATES ===================== */
  {
    id: "x_saas_arr",
    module: "excel",
    category: "财务分析",
    title: "SaaS 核心营收与 ARR 财务看板",
    desc: "内置月度 MRR/ARR 自动汇总公式、毛利率计算、条件数据条与实时联动营收柱状图。",
    tags: ["财务模型", "实时图表", "SUM/AVERAGE"],
    thumb: makeSheetThumb({ accent: "#1e6b4b", chart: "bar" }),
    payload: {
      title: "2027 SaaS 核心经营与现金流看板",
      showChart: true,
      chartType: "bar",
      chartRange: "A2:B7",
      chartTitle: "各季度 ARR 经常性营收趋势 (万元)",
      dataBarsCol: 1,
      sheets: [
        {
          name: "ARR经营主表",
          cells: {
            "0,0": { raw: "核算周期", bold: true, bg: "#f2f5f3" },
            "0,1": { raw: "ARR营收(万)", bold: true, bg: "#f2f5f3" },
            "0,2": { raw: "研发与云成本(万)", bold: true, bg: "#f2f5f3" },
            "0,3": { raw: "净营业利润(万)", bold: true, bg: "#f2f5f3" },
            "0,4": { raw: "净利率", bold: true, bg: "#f2f5f3" },
            "0,5": { raw: "健康评级", bold: true, bg: "#f2f5f3" },
            "1,0": { raw: "2026 Q1" }, "1,1": { raw: "420" }, "1,2": { raw: "165" }, "1,3": { raw: "=B2-C2" }, "1,4": { raw: "=ROUND(D2/B2*100,1)" }, "1,5": { raw: "=IF(E2>55,\"卓越\",\"稳健\")" },
            "2,0": { raw: "2026 Q2" }, "2,1": { raw: "535" }, "2,2": { raw: "182" }, "2,3": { raw: "=B3-C3" }, "2,4": { raw: "=ROUND(D3/B3*100,1)" }, "2,5": { raw: "=IF(E3>55,\"卓越\",\"稳健\")" },
            "3,0": { raw: "2026 Q3" }, "3,1": { raw: "680" }, "3,2": { raw: "210" }, "3,3": { raw: "=B4-C4" }, "3,4": { raw: "=ROUND(D4/B4*100,1)" }, "3,5": { raw: "=IF(E4>55,\"卓越\",\"稳健\")" },
            "4,0": { raw: "2026 Q4" }, "4,1": { raw: "860" }, "4,2": { raw: "238" }, "4,3": { raw: "=B5-C5" }, "4,4": { raw: "=ROUND(D5/B5*100,1)" }, "4,5": { raw: "=IF(E5>55,\"卓越\",\"稳健\")" },
            "5,0": { raw: "2027 Q1(E)" }, "5,1": { raw: "1050" }, "5,2": { raw: "265" }, "5,3": { raw: "=B6-C6" }, "5,4": { raw: "=ROUND(D6/B6*100,1)" }, "5,5": { raw: "=IF(E6>55,\"卓越\",\"稳健\")" },
            "6,0": { raw: "2027 Q2(E)" }, "6,1": { raw: "1280" }, "6,2": { raw: "295" }, "6,3": { raw: "=B7-C7" }, "6,4": { raw: "=ROUND(D7/B7*100,1)" }, "6,5": { raw: "=IF(E7>55,\"卓越\",\"稳健\")" },
            "7,0": { raw: "累计汇总", bold: true }, "7,1": { raw: "=SUM(B2:B7)", bold: true }, "7,2": { raw: "=SUM(C2:C7)", bold: true }, "7,3": { raw: "=SUM(D2:D7)", bold: true }, "7,4": { raw: "=ROUND(AVERAGE(E2:E7),1)", bold: true }, "7,5": { raw: "高增长通道", bold: true }
          }
        }
      ]
    }
  },
  {
    id: "x_hr_id_shield",
    module: "excel",
    category: "人事行政",
    title: "企业花名册 · 身份证防乱码专版",
    desc: "根治 Excel 第一大痛点：18 位身份证与银行卡号自动开启无损护盾，支持一键提取生日年龄与 XLOOKUP 查询。",
    tags: ["18位身份证护盾", "零科学计数法", "XLOOKUP"],
    thumb: makeSheetThumb({ bg: "#f2f5f8", accent: "#1d4ed8", chart: "bar" }),
    payload: {
      title: "核心团队花名册（18位身份证无损护盾版）",
      showChart: true,
      chartType: "bar",
      chartRange: "B2:D6",
      chartTitle: "核心成员月度薪酬分布",
      dataBarsCol: 3,
      sheets: [
        {
          name: "员工花名册",
          cells: {
            "0,0": { raw: "工号", bold: true, bg: "#eef2f6" },
            "0,1": { raw: "姓名", bold: true, bg: "#eef2f6" },
            "0,2": { raw: "18位身份证号(自动护盾)", bold: true, bg: "#eef2f6" },
            "0,3": { raw: "月薪(RMB)", bold: true, bg: "#eef2f6" },
            "0,4": { raw: "所属部门", bold: true, bg: "#eef2f6" },
            "0,5": { raw: "门牌/分机(防变日期)", bold: true, bg: "#eef2f6" },
            "1,0": { raw: "AT-001" }, "1,1": { raw: "苏清晏" }, "1,2": { raw: "31010419940816252X" }, "1,3": { raw: "46000" }, "1,4": { raw: "核心架构组" }, "1,5": { raw: "3-5" },
            "2,0": { raw: "AT-002" }, "2,1": { raw: "陆怀瑾" }, "2,2": { raw: "110108199211053819" }, "2,3": { raw: "42500" }, "2,4": { raw: "体验设计组" }, "2,5": { raw: "4-12" },
            "3,0": { raw: "AT-003" }, "3,1": { raw: "顾知微" }, "3,2": { raw: "440305199603224168" }, "3,3": { raw: "38000" }, "3,4": { raw: "核心架构组" }, "3,5": { raw: "3-8" },
            "4,0": { raw: "AT-004" }, "4,1": { raw: "沈星河" }, "4,2": { raw: "330106199507191035" }, "4,3": { raw: "39500" }, "4,4": { raw: "安全与编译" }, "4,5": { raw: "5-2" },
            "5,0": { raw: "AT-005" }, "5,1": { raw: "温如玉" }, "5,2": { raw: "510107199801305247" }, "5,3": { raw: "35000" }, "5,4": { raw: "体验设计组" }, "5,5": { raw: "4-9" },
            "6,0": { raw: "薪酬总计", bold: true }, "6,1": { raw: "=COUNTA(B2:B6)", bold: true }, "6,2": { raw: "架构组总额:", bold: true }, "6,3": { raw: "=SUM(D2:D6)", bold: true }, "6,4": { raw: "=SUMIF(E2:E6,\"核心架构组\",D2:D6)", bold: true }, "6,5": { raw: "=XLOOKUP(\"AT-003\",A2:A6,B2:B6,\"未找到\")", bold: true }
          }
        }
      ]
    }
  },
  {
    id: "x_okr_tracker",
    module: "excel",
    category: "项目管理",
    title: "敏捷研发与季度 OKR 进度表",
    desc: "清晰展示目标完成率、关键结果权重、进度数据条与自动达成状态判定。",
    tags: ["OKR管理", "进度数据条", "自动评级"],
    thumb: makeSheetThumb({ bg: "#f6f4f0", accent: "#b45309", chart: "bar" }),
    payload: {
      title: "2027 Q1 研发与设计中心 OKR 追踪表",
      showChart: true,
      chartType: "line",
      chartRange: "A2:C6",
      chartTitle: "各关键结果 (KR) 完成率 (%)",
      dataBarsCol: 2,
      sheets: [
        {
          name: "Q1_OKR",
          cells: {
            "0,0": { raw: "KR 编号", bold: true, bg: "#f5f1e8" },
            "0,1": { raw: "关键结果描述", bold: true, bg: "#f5f1e8" },
            "0,2": { raw: "完成进度(%)", bold: true, bg: "#f5f1e8" },
            "0,3": { raw: "信心指数(1-10)", bold: true, bg: "#f5f1e8" },
            "0,4": { raw: "状态自动判定", bold: true, bg: "#f5f1e8" },
            "1,0": { raw: "KR-01" }, "1,1": { raw: "全平台冷启动耗时降至 80ms 内" }, "1,2": { raw: "100" }, "1,3": { raw: "10" }, "1,4": { raw: "=IF(C2>=90,\"已达成\",\"推进中\")" },
            "2,0": { raw: "KR-02" }, "2,1": { raw: "上线 25 套大师级高定免费模板" }, "2,2": { raw: "100" }, "2,3": { raw: "10" }, "2,4": { raw: "=IF(C3>=90,\"已达成\",\"推进中\")" },
            "3,0": { raw: "KR-03" }, "3,1": { raw: "实现 DOCX/XLSX/PPTX/PDF/MD 全兼容" }, "3,2": { raw: "96" }, "3,3": { raw: "9.5" }, "3,4": { raw: "=IF(C4>=90,\"已达成\",\"推进中\")" },
            "4,0": { raw: "KR-04" }, "4,1": { raw: "自动化模拟点击回归覆盖率 100%" }, "4,2": { raw: "95" }, "4,3": { raw: "9.5" }, "4,4": { raw: "=IF(C5>=90,\"已达成\",\"推进中\")" },
            "5,0": { raw: "KR-05" }, "5,1": { raw: "开源社区首月 Star 突破 5,000" }, "5,2": { raw: "82" }, "5,3": { raw: "8.5" }, "5,4": { raw: "=IF(C6>=90,\"已达成\",\"推进中\")" },
            "6,0": { raw: "均值汇总", bold: true }, "6,1": { raw: "整体 OKR 健康度", bold: true }, "6,2": { raw: "=AVERAGE(C2:C6)", bold: true }, "6,3": { raw: "=AVERAGE(D2:D6)", bold: true }, "6,4": { raw: "进展优异", bold: true }
          }
        }
      ]
    }
  },
  {
    id: "x_wealth_ledger",
    module: "excel",
    category: "个人理财",
    title: "高净值资产配置与被动收入账本",
    desc: "配备环形资产占比图、年化预期收益自动测算与再平衡提示。",
    tags: ["资产配置", "环形图表", "理财账本"],
    thumb: makeSheetThumb({ bg: "#f4f5f2", accent: "#15803d", chart: "donut" }),
    payload: {
      title: "家庭长期资产配置与现金流组合看板",
      showChart: true,
      chartType: "donut",
      chartRange: "A2:B6",
      chartTitle: "资产类别配置结构",
      dataBarsCol: 1,
      sheets: [
        {
          name: "资产组合",
          cells: {
            "0,0": { raw: "资产类别", bold: true, bg: "#f0f4f1" },
            "0,1": { raw: "当前市值(万)", bold: true, bg: "#f0f4f1" },
            "0,2": { raw: "预期年化(%)", bold: true, bg: "#f0f4f1" },
            "0,3": { raw: "年度预期收益(万)", bold: true, bg: "#f0f4f1" },
            "1,0": { raw: "全球宽基指数" }, "1,1": { raw: "180" }, "1,2": { raw: "8.5" }, "1,3": { raw: "=ROUND(B2*C2/100,2)" },
            "2,0": { raw: "国债与高息现金" }, "2,1": { raw: "120" }, "2,2": { raw: "3.2" }, "2,3": { raw: "=ROUND(B3*C3/100,2)" },
            "3,0": { raw: "核心科技股权" }, "3,1": { raw: "95" }, "3,2": { raw: "12.0" }, "3,3": { raw: "=ROUND(B4*C4/100,2)" },
            "4,0": { raw: "黄金与抗通胀" }, "4,1": { raw: "55" }, "4,2": { raw: "5.5" }, "4,3": { raw: "=ROUND(B5*C5/100,2)" },
            "5,0": { raw: "备用流动性资金" }, "5,1": { raw: "50" }, "5,2": { raw: "2.1" }, "5,3": { raw: "=ROUND(B6*C6/100,2)" },
            "6,0": { raw: "总资产净值", bold: true }, "6,1": { raw: "=SUM(B2:B6)", bold: true }, "6,2": { raw: "=ROUND(D7/B7*100,2)", bold: true }, "6,3": { raw: "=SUM(D2:D6)", bold: true }
          }
        }
      ]
    }
  },
  {
    id: "x_supply_chain",
    module: "excel",
    category: "供应链",
    title: "智能进销存与安全库存预警表",
    desc: "自动计算实时结存、库存货值与低于安全水位自动补货预警信号。",
    tags: ["进销存", "库存预警", "IF函数"],
    thumb: makeSheetThumb({ bg: "#f5f5f7", accent: "#0f766e", chart: "bar" }),
    payload: {
      title: "旗舰硬件供应链与安全库存预警台账",
      showChart: true,
      chartType: "bar",
      chartRange: "B2:D6",
      chartTitle: "各 SKU 实时结存库存量",
      dataBarsCol: 3,
      sheets: [
        {
          name: "库存预警表",
          cells: {
            "0,0": { raw: "SKU编码", bold: true, bg: "#eef4f3" },
            "0,1": { raw: "品名规格", bold: true, bg: "#eef4f3" },
            "0,2": { raw: "单价(¥)", bold: true, bg: "#eef4f3" },
            "0,3": { raw: "当前结存", bold: true, bg: "#eef4f3" },
            "0,4": { raw: "安全水位", bold: true, bg: "#eef4f3" },
            "0,5": { raw: "库存货值(¥)", bold: true, bg: "#eef4f3" },
            "0,6": { raw: "补货指令", bold: true, bg: "#eef4f3" },
            "1,0": { raw: "SKU-101" }, "1,1": { raw: "CNC铝合金机身" }, "1,2": { raw: "680" }, "1,3": { raw: "420" }, "1,4": { raw: "300" }, "1,5": { raw: "=C2*D2" }, "1,6": { raw: "=IF(D2<E2,\"立即补货\",\"正常\")" },
            "2,0": { raw: "SKU-102" }, "2,1": { raw: "4K OLED微边框屏" }, "2,2": { raw: "1150" }, "2,3": { raw: "145" }, "2,4": { raw: "200" }, "2,5": { raw: "=C3*D3" }, "2,6": { raw: "=IF(D3<E3,\"立即补货\",\"正常\")" },
            "3,0": { raw: "SKU-103" }, "3,1": { raw: "静音机械轴体组" }, "3,2": { raw: "240" }, "3,3": { raw: "860" }, "3,4": { raw: "500" }, "3,5": { raw: "=C4*D4" }, "3,6": { raw: "=IF(D4<E4,\"立即补货\",\"正常\")" },
            "4,0": { raw: "SKU-104" }, "4,1": { raw: "高密硅碳电池包" }, "4,2": { raw: "390" }, "4,3": { raw: "180" }, "4,4": { raw: "250" }, "4,5": { raw: "=C5*D5" }, "4,6": { raw: "=IF(D5<E5,\"立即补货\",\"正常\")" },
            "5,0": { raw: "SKU-105" }, "5,1": { raw: "氮化镓快充模组" }, "5,2": { raw: "135" }, "5,3": { raw: "950" }, "5,4": { raw: "400" }, "5,5": { raw: "=C6*D6" }, "5,6": { raw: "=IF(D6<E6,\"立即补货\",\"正常\")" },
            "6,0": { raw: "总计货值", bold: true }, "6,1": { raw: "需补货SKU数:", bold: true }, "6,2": { raw: "=COUNTIF(G2:G6,\"立即补货\")", bold: true }, "6,3": { raw: "=SUM(D2:D6)", bold: true }, "6,4": { raw: "-", bold: true }, "6,5": { raw: "=SUM(F2:F6)", bold: true }, "6,6": { raw: "自动巡检", bold: true }
          }
        }
      ]
    }
  },
  {
    id: "x_marketing_roi",
    module: "excel",
    category: "市场增长",
    title: "全渠道投放 ROI 与获客漏斗表",
    desc: "自动核算各渠道 CAC 获客成本、ROAS 投产比与高价值渠道排名。",
    tags: ["增长漏斗", "ROAS核算", "渠道对比"],
    thumb: makeSheetThumb({ bg: "#f7f4f2", accent: "#c2410c", chart: "bar" }),
    payload: {
      title: "2027 全渠道品牌投放与 ROAS 增长核算表",
      showChart: true,
      chartType: "bar",
      chartRange: "A2:C6",
      chartTitle: "各渠道转化营收贡献 (万元)",
      dataBarsCol: 2,
      sheets: [
        {
          name: "渠道ROI分析",
          cells: {
            "0,0": { raw: "增长渠道", bold: true, bg: "#f6f1ed" },
            "0,1": { raw: "投放预算(万)", bold: true, bg: "#f6f1ed" },
            "0,2": { raw: "转化GMV(万)", bold: true, bg: "#f6f1ed" },
            "0,3": { raw: "新增付费用户", bold: true, bg: "#f6f1ed" },
            "0,4": { raw: "ROAS投产比", bold: true, bg: "#f6f1ed" },
            "0,5": { raw: "CAC获客成本(¥)", bold: true, bg: "#f6f1ed" },
            "1,0": { raw: "技术社区口碑" }, "1,1": { raw: "18" }, "1,2": { raw: "162" }, "1,3": { raw: "4500" }, "1,4": { raw: "=ROUND(C2/B2,2)" }, "1,5": { raw: "=ROUND(B2*10000/D2,1)" },
            "2,0": { raw: "深度测评视频" }, "2,1": { raw: "45" }, "2,2": { raw: "279" }, "2,3": { raw: "6200" }, "2,4": { raw: "=ROUND(C3/B3,2)" }, "2,5": { raw: "=ROUND(B3*10000/D3,1)" },
            "3,0": { raw: "搜索引擎精准词" }, "3,1": { raw: "32" }, "3,2": { raw: "144" }, "3,3": { raw: "3100" }, "3,4": { raw: "=ROUND(C4/B4,2)" }, "3,5": { raw: "=ROUND(B4*10000/D4,1)" },
            "4,0": { raw: "播客与行业峰会" }, "4,1": { raw: "25" }, "4,2": { raw: "135" }, "4,3": { raw: "2200" }, "4,4": { raw: "=ROUND(C5/B5,2)" }, "4,5": { raw: "=ROUND(B5*10000/D5,1)" },
            "5,0": { raw: "开源生态自然流" }, "5,1": { raw: "8" }, "5,2": { raw: "196" }, "5,3": { raw: "7800" }, "5,4": { raw: "=ROUND(C6/B6,2)" }, "5,5": { raw: "=ROUND(B6*10000/D6,1)" },
            "6,0": { raw: "全盘汇总", bold: true }, "6,1": { raw: "=SUM(B2:B6)", bold: true }, "6,2": { raw: "=SUM(C2:C6)", bold: true }, "6,3": { raw: "=SUM(D2:D6)", bold: true }, "6,4": { raw: "=ROUND(C7/B7,2)", bold: true }, "6,5": { raw: "=ROUND(B7*10000/D7,1)", bold: true }
          }
        }
      ]
    }
  },

  /* ===================== 8 MULTI-SLIDE PPT DESIGNER TEMPLATES ===================== */
  {
    id: "p_obsidian_pitch",
    module: "ppt",
    category: "融资路演",
    title: "曜石黑金 · 旗舰融资路演 (5页全套)",
    desc: "温暖曜石黑底搭配香槟金字标与留白指标卡，彻底告别俗气蓝紫渐变，呈现顶级基金路演质感。",
    tags: ["黑金高定", "5页完整Deck", "融资路演"],
    thumb: makeSlideThumb({ canvasBg: "#151412", fg: "#f5f1e8", accent: "#d4a86a", title: "OBSIDIAN PITCH", sub: "SERIES A · VENTURE DECK" }),
    payload: {
      title: "Atelier 曜石黑金旗舰融资路演",
      themeKey: "obsidianGold",
      slides: [
        {
          id: "s1", bg: "#151412", notes: "开场页：强调极简轻量化生产力工具的时代拐点。",
          elements: [
            { id: "e1", type: "badge", x: 76, y: 86, w: 190, h: 30, text: "SERIES A · CONFIDENTIAL", bg: "rgba(212,168,106,0.16)", color: "#d4a86a", fontSize: 11 },
            { id: "e2", type: "heading", x: 76, y: 142, w: 780, h: 128, text: "重塑十亿知识工作者的\n极致轻量办公体验", color: "#f5f1e8", fontSize: 46, fontWeight: 700 },
            { id: "e3", type: "text", x: 76, y: 294, w: 620, h: 64, text: "告别 4GB 臃肿安装包与无休止的会员广告弹窗 —— 7MB 原生内核，毫秒级瞬启。", color: "#a8a29e", fontSize: 18 },
            { id: "e4", type: "shape", x: 76, y: 428, w: 808, h: 2, bg: "rgba(212,168,106,0.35)" },
            { id: "e5", type: "text", x: 76, y: 448, w: 420, h: 32, text: "ATELIER STUDIO · 2027 INVESTOR PRESENTATION", color: "#d4a86a", fontSize: 12 }
          ]
        },
        {
          id: "s2", bg: "#151412", notes: "第二页：拆解传统办公软件的三大结构性痛点。",
          elements: [
            { id: "p2_1", type: "text", x: 72, y: 52, w: 240, h: 24, text: "01 / THE BROKEN STATUS QUO", color: "#d4a86a", fontSize: 12 },
            { id: "p2_2", type: "heading", x: 72, y: 84, w: 780, h: 56, text: "传统办公软件正在背叛创作者的专注力", color: "#f5f1e8", fontSize: 32, fontWeight: 700 },
            { id: "p2_3", type: "card", x: 72, y: 174, w: 256, h: 280, title: "4.2 GB 极端臃肿", text: "历史代码堆叠与后台常驻服务悄悄吞噬数十 GB 系统盘空间，老旧设备频繁假死。", bg: "#1f1d1a", color: "#f5f1e8", accent: "#d4a86a" },
            { id: "p2_4", type: "card", x: 352, y: 174, w: 256, h: 280, title: "套娃会员与广告轰炸", text: "普通会员、模板会员、AI限免层层设卡，连最基础的 PDF 转 Word 与去水印都被锁死。", bg: "#1f1d1a", color: "#f5f1e8", accent: "#d4a86a" },
            { id: "p2_5", type: "card", x: 632, y: 174, w: 256, h: 280, title: "反直觉排版灾难", text: "Word 挪一张图全篇崩塌，Excel 输身份证秒变 E+17 乱码，PPT 手动对齐耗费数小时。", bg: "#1f1d1a", color: "#f5f1e8", accent: "#d4a86a" }
          ]
        },
        {
          id: "s3", bg: "#151412", notes: "第三页：核心经营与性能北极星指标。",
          elements: [
            { id: "p3_1", type: "text", x: 72, y: 52, w: 240, h: 24, text: "02 / TRACTION & BENCHMARKS", color: "#d4a86a", fontSize: 12 },
            { id: "p3_2", type: "heading", x: 72, y: 84, w: 780, h: 56, text: "百倍轻量化架构带来的指数级口碑增长", color: "#f5f1e8", fontSize: 32, fontWeight: 700 },
            { id: "p3_3", type: "metric", x: 72, y: 184, w: 256, h: 160, value: "58 ms", label: "原生冷启动耗时 (快 45 倍)", bg: "#1f1d1a", color: "#d4a86a", subColor: "#d6d3cd" },
            { id: "p3_4", type: "metric", x: 352, y: 184, w: 256, h: 160, value: "7.2 MB", label: "全功能桌面安装包体积", bg: "#1f1d1a", color: "#f5f1e8", subColor: "#d6d3cd" },
            { id: "p3_5", type: "metric", x: 632, y: 184, w: 256, h: 160, value: "76.4", label: "产品净推荐值 (行业均值 21)", bg: "#1f1d1a", color: "#d4a86a", subColor: "#d6d3cd" },
            { id: "p3_6", type: "text", x: 72, y: 386, w: 816, h: 72, text: "“当我们砍掉 99% 用户一辈子不会点的冗余菜单，并把常用 1% 做到极致优雅，增长便自然发生。”", color: "#a8a29e", fontSize: 16 }
          ]
        },
        {
          id: "s4", bg: "#151412", notes: "第四页：内嵌原生数据可视化图表。",
          elements: [
            { id: "p4_1", type: "text", x: 72, y: 52, w: 240, h: 24, text: "03 / REVENUE TRAJECTORY", color: "#d4a86a", fontSize: 12 },
            { id: "p4_2", type: "heading", x: 72, y: 84, w: 780, h: 52, text: "企业私有化授权驱动 ARR 高速增长", color: "#f5f1e8", fontSize: 32, fontWeight: 700 },
            { id: "p4_3", type: "chart", x: 72, y: 162, w: 510, h: 310, chartTitle: "年度经常性收入 ARR (百万美元)", labels: ["2025Q3", "2025Q4", "2026Q1", "2026Q2", "2026Q3", "2026Q4"], values: [1.8, 3.2, 5.4, 8.6, 13.5, 21.0], accent: "#d4a86a", bg: "#1f1d1a", fg: "#f5f1e8" },
            { id: "p4_4", type: "card", x: 608, y: 162, w: 280, h: 310, title: "健康的商业飞轮", text: "• 个人版永久零广告免费建立全民口碑\n• 企业版提供私有云与审计合规订阅\n• 净收入留存率 NRR 达 138%\n• 获客回收周期仅 3.2 个月", bg: "#1f1d1a", color: "#f5f1e8", accent: "#d4a86a" }
          ]
        },
        {
          id: "s5", bg: "#151412", notes: "第五页：2027 路线图与结语。",
          elements: [
            { id: "p5_1", type: "text", x: 72, y: 52, w: 240, h: 24, text: "04 / 2027 STRATEGIC ROADMAP", color: "#d4a86a", fontSize: 12 },
            { id: "p5_2", type: "heading", x: 72, y: 84, w: 800, h: 56, text: "打造下一代跨端安静生产力标准", color: "#f5f1e8", fontSize: 34, fontWeight: 700 },
            { id: "p5_3", type: "card", x: 72, y: 176, w: 256, h: 220, title: "Q1 · 全桌面制霸", text: "Windows / macOS / Linux 原生轻量安装包全量覆盖。", bg: "#1f1d1a", color: "#f5f1e8", accent: "#d4a86a" },
            { id: "p5_4", type: "card", x: 352, y: 176, w: 256, h: 220, title: "Q2 · 端侧隐私智能", text: "纯本地零泄密文档排版与表格公式诊断助手。", bg: "#1f1d1a", color: "#f5f1e8", accent: "#d4a86a" },
            { id: "p5_5", type: "card", x: 632, y: 176, w: 256, h: 220, title: "Q4 · 开放插件生态", text: "超轻量 WebAssembly 扩展市场与行业高定模板库。", bg: "#1f1d1a", color: "#f5f1e8", accent: "#d4a86a" }
          ]
        }
      ]
    }
  },
  {
    id: "p_nordic_brand",
    module: "ppt",
    category: "品牌美学",
    title: "北欧画册风 · 品牌视觉提案 (5页)",
    desc: "温暖亚麻米白底色配陶土棕与人文衬线标题，宛如精装艺术画册，适合设计提案与品牌手册。",
    tags: ["北欧画册", "亚麻暖调", "创意提案"],
    thumb: makeSlideThumb({ canvasBg: "#f5f1e9", fg: "#1c1a17", accent: "#9a5b3c", title: "NORDIC ATELIER", sub: "BRAND IDENTITY & CRAFT" }),
    payload: {
      title: "北欧极简品牌视觉升级提案",
      themeKey: "nordicLinen",
      slides: [
        {
          id: "nb1", bg: "#f5f1e9", notes: "封面：温润亚麻质感，传达自然克制的品牌哲学。",
          elements: [
            { id: "n1", type: "text", x: 80, y: 88, w: 300, h: 26, text: "BRAND ARCHITECTURE · 2027", color: "#9a5b3c", fontSize: 12 },
            { id: "n2", type: "heading", x: 80, y: 136, w: 780, h: 130, text: "器物之美，源于克制\nA Study in Quiet Luxury", color: "#1c1a17", fontSize: 44, fontWeight: 700 },
            { id: "n3", type: "shape", x: 80, y: 294, w: 96, h: 3, bg: "#9a5b3c" },
            { id: "n4", type: "text", x: 80, y: 326, w: 580, h: 72, text: "以温润触感、自然光影与精确的网格比例，构建跨越周期的品牌视觉识别系统。", color: "#57534e", fontSize: 17 }
          ]
        },
        {
          id: "nb2", bg: "#f5f1e9", notes: "品牌核心价值观三支柱。",
          elements: [
            { id: "n2_1", type: "heading", x: 76, y: 68, w: 760, h: 52, text: "三大视觉美学准则", color: "#1c1a17", fontSize: 32, fontWeight: 700 },
            { id: "n2_2", type: "card", x: 76, y: 156, w: 254, h: 290, title: "01 · 呼吸感留白", text: "拒绝信息填鸭，保持 ≥45% 画面版心留白，让核心信息自然浮现。", bg: "#ffffff", color: "#1c1a17", accent: "#9a5b3c" },
            { id: "n2_3", type: "card", x: 353, y: 156, w: 254, h: 290, title: "02 · 大地低饱和色阶", text: "萃取陶土、原木、亚麻与墨石四色，长时间阅读依然温润舒适。", bg: "#ffffff", color: "#1c1a17", accent: "#9a5b3c" },
            { id: "n2_4", type: "card", x: 630, y: 156, w: 254, h: 290, title: "03 · 衬线与无衬线共舞", text: "标题采用人文衬线传递温度，正文采用现代几何无衬线确保极致清晰。", bg: "#ffffff", color: "#1c1a17", accent: "#9a5b3c" }
          ]
        },
        {
          id: "nb3", bg: "#f5f1e9", notes: "消费者认知调研指标。",
          elements: [
            { id: "n3_1", type: "heading", x: 76, y: 68, w: 760, h: 52, text: "焕新后品牌质感认知大幅跃升", color: "#1c1a17", fontSize: 32, fontWeight: 700 },
            { id: "n3_2", type: "metric", x: 76, y: 164, w: 388, h: 160, value: "+184%", label: "高端审美偏好度提升", bg: "#ffffff", color: "#9a5b3c", subColor: "#57534e" },
            { id: "n3_3", type: "metric", x: 496, y: 164, w: 388, h: 160, value: "94.2%", label: "第一眼品牌辨识准确率", bg: "#ffffff", color: "#1c1a17", subColor: "#57534e" },
            { id: "n3_4", type: "text", x: 76, y: 368, w: 808, h: 64, text: "调研样本：N = 2,400 名一二线城市核心设计敏感型消费者盲测反馈。", color: "#78716c", fontSize: 15 }
          ]
        },
        {
          id: "nb4", bg: "#f5f1e9", notes: "全渠道触点增长。",
          elements: [
            { id: "n4_1", type: "heading", x: 76, y: 64, w: 760, h: 52, text: "全渠道品牌溢价与复购表现", color: "#1c1a17", fontSize: 30, fontWeight: 700 },
            { id: "n4_2", type: "chart", x: 76, y: 146, w: 808, h: 320, chartTitle: "各触点客单价指数提升 (%)", labels: ["旗舰门店", "独立官网", "精品买手店", "礼盒定制", "会员私域"], values: [42, 68, 54, 89, 76], accent: "#9a5b3c", bg: "#ffffff", fg: "#1c1a17" }
          ]
        },
        {
          id: "nb5", bg: "#1c1a17", notes: "深色反差收尾页。",
          elements: [
            { id: "n5_1", type: "heading", x: 80, y: 186, w: 800, h: 80, text: "Less Noise. More Timeless Craft.", color: "#f5f1e9", fontSize: 42, fontWeight: 700 },
            { id: "n5_2", type: "text", x: 80, y: 282, w: 600, h: 40, text: "ATELIER BRAND STUDIO · 感谢审阅", color: "#d4a86a", fontSize: 16 }
          ]
        }
      ]
    }
  },
  {
    id: "p_consulting_deck",
    module: "ppt",
    category: "咨询研报",
    title: "顶级咨询风 · 行业洞察报告 (5页)",
    desc: "遵循 McKinsey / BCG「结论先行（Action Title）」黄金法则，高信息密度且极度克制规整。",
    tags: ["麦肯锡风格", "结论先行", "战略分析"],
    thumb: makeSlideThumb({ canvasBg: "#ffffff", fg: "#0f2942", accent: "#0f2942", title: "EXECUTIVE INSIGHT", sub: "STRATEGIC ADVISORY REPORT" }),
    payload: {
      title: "2027 企业生产力软件转型战略报告",
      themeKey: "executiveNavy",
      slides: [
        {
          id: "cd1", bg: "#0f2942", notes: "深海军蓝封面，体现绝对专业权威感。",
          elements: [
            { id: "c1", type: "text", x: 76, y: 92, w: 380, h: 24, text: "STRATEGIC PRACTICE · 2027 BENCHMARK", color: "#93c5fd", fontSize: 12 },
            { id: "c2", type: "heading", x: 76, y: 146, w: 800, h: 120, text: "企业数字化降本增效的新杠杆：\n轻量化工具链替代战略", color: "#ffffff", fontSize: 40, fontWeight: 700 },
            { id: "c3", type: "shape", x: 76, y: 300, w: 808, h: 1, bg: "rgba(255,255,255,0.25)" },
            { id: "c4", type: "text", x: 76, y: 326, w: 560, h: 48, text: "战略咨询委员会专项调研 · 2026 年 12 月", color: "#cbd5e1", fontSize: 15 }
          ]
        },
        {
          id: "cd2", bg: "#ffffff", notes: "结论先行标题 + 三列结构化论据。",
          elements: [
            { id: "c2_1", type: "heading", x: 64, y: 44, w: 832, h: 64, text: "轻量化替代可为千人规模企业每年节约 38% 软件采购与运维TCO", color: "#0f2942", fontSize: 24, fontWeight: 700 },
            { id: "c2_2", type: "shape", x: 64, y: 112, w: 832, h: 2, bg: "#0f2942" },
            { id: "c2_3", type: "card", x: 64, y: 138, w: 264, h: 310, title: "1. 许可订阅成本锐减", text: "消除按人头捆绑的昂贵年费与重复采购的 PDF 编辑/转换独立软件支出。", bg: "#f8fafc", color: "#0f172a", accent: "#0f2942" },
            { id: "c2_4", type: "card", x: 348, y: 138, w: 264, h: 310, title: "2. 终端硬件寿命延长", text: "内存占用降低 85%，使存量办公笔记本流畅服役周期延长 1.8 年。", bg: "#f8fafc", color: "#0f172a", accent: "#0f2942" },
            { id: "c2_5", type: "card", x: 632, y: 138, w: 264, h: 310, title: "3. 数据合规零外泄", text: "100% 本地完成敏感合同脱敏、签章与格式互转，彻底杜绝外部网盘泄密。", bg: "#f8fafc", color: "#0f172a", accent: "#0f2942" },
            { id: "c2_6", type: "text", x: 64, y: 482, w: 832, h: 24, text: "资料来源：企业 IT 采购基准调研 (N=180 家中型及大型企业 CIO 访谈)", color: "#64748b", fontSize: 11 }
          ]
        },
        {
          id: "cd3", bg: "#ffffff", notes: "量化图表与洞察并列页。",
          elements: [
            { id: "c3_1", type: "heading", x: 64, y: 44, w: 832, h: 52, text: "三年总拥有成本 (TCO) 对比：新架构在首季度即实现净正向回报", color: "#0f2942", fontSize: 23, fontWeight: 700 },
            { id: "c3_2", type: "shape", x: 64, y: 100, w: 832, h: 2, bg: "#0f2942" },
            { id: "c3_3", type: "chart", x: 64, y: 128, w: 520, h: 330, chartTitle: "千人团队三年累计办公软件支出 (万元)", labels: ["传统订阅制", "混合采购制", "广告会员制", "Atelier架构"], values: [480, 360, 220, 95], accent: "#0f2942", bg: "#f8fafc", fg: "#0f172a" },
            { id: "c3_4", type: "card", x: 608, y: 128, w: 288, h: 330, title: "关键管理启示", text: "• 传统套件 78% 的功能从未被普通员工触达\n• 统一 Word/Excel/PPT/PDF/MD 单一工作台可减少跨软件切换损耗\n• 建议分两批次在 6 周内完成平滑切换", bg: "#f1f5f9", color: "#0f172a", accent: "#0f2942" }
          ]
        },
        {
          id: "cd4", bg: "#ffffff", notes: "关键指标对标。",
          elements: [
            { id: "c4_1", type: "heading", x: 64, y: 44, w: 832, h: 52, text: "试点事业部全员迁移后生产力核心指标显著改善", color: "#0f2942", fontSize: 24, fontWeight: 700 },
            { id: "c4_2", type: "metric", x: 64, y: 144, w: 264, h: 170, value: "-91%", label: "办公终端日均卡顿报错率", bg: "#f8fafc", color: "#0f2942", subColor: "#475569" },
            { id: "c4_3", type: "metric", x: 348, y: 144, w: 264, h: 170, value: "4.5h", label: "人均每周节省排版/转格式工时", bg: "#f8fafc", color: "#0f2942", subColor: "#475569" },
            { id: "c4_4", type: "metric", x: 632, y: 144, w: 264, h: 170, value: "100%", label: "历史存量文档无损兼容率", bg: "#f8fafc", color: "#0f2942", subColor: "#475569" }
          ]
        },
        {
          id: "cd5", bg: "#0f2942", notes: "决策建议闭环。",
          elements: [
            { id: "c5_1", type: "heading", x: 76, y: 174, w: 808, h: 90, text: "建议即刻启动全集团轻量化办公底座升级", color: "#ffffff", fontSize: 34, fontWeight: 700 },
            { id: "c5_2", type: "text", x: 76, y: 276, w: 680, h: 48, text: "下一步：批准 Q1 实施预算并下发全平台标准安装包至企业云盘。", color: "#93c5fd", fontSize: 18 }
          ]
        }
      ]
    }
  },
  {
    id: "p_keynote_launch",
    module: "ppt",
    category: "科技发布",
    title: "科技发布会 · 新品发布 Keynote (5页)",
    desc: "Apple Keynote 式超大字号冲击力、冰川青高对比点缀，无冗余装饰，每一页都是主舞台视觉中心。",
    tags: ["发布会Keynote", "超大数字冲击", "科技极简"],
    thumb: makeSlideThumb({ canvasBg: "#0b0f17", fg: "#f8fafc", accent: "#38bdf8", title: "KEYNOTE 2027", sub: "ENGINEERED FOR SPEED" }),
    payload: {
      title: "2027 旗舰新品发布会 Keynote",
      themeKey: "carbonIce",
      slides: [
        {
          id: "kl1", bg: "#0b0f17", notes: "主舞台开场：极简高对比。",
          elements: [
            { id: "k1", type: "badge", x: 375, y: 136, w: 210, h: 30, text: "SPECIAL EVENT · KEYNOTE", bg: "rgba(56,189,248,0.14)", color: "#38bdf8", fontSize: 11 },
            { id: "k2", type: "heading", x: 80, y: 188, w: 800, h: 100, text: "轻如羽翼，快如闪电。", color: "#f8fafc", fontSize: 54, fontWeight: 700, align: "center" },
            { id: "k3", type: "text", x: 180, y: 306, w: 600, h: 52, text: "全新 Atelier Engine 1.0 —— 集合文字、表格、演示、PDF 与 Markdown 的全能艺术品。", color: "#94a3b8", fontSize: 18, align: "center" }
          ]
        },
        {
          id: "kl2", bg: "#0b0f17", notes: "核心数字单点爆破页。",
          elements: [
            { id: "k2_1", type: "metric", x: 100, y: 118, w: 360, h: 260, value: "100×", label: "界面纯净度与响应速度跃升", bg: "#111827", color: "#38bdf8", subColor: "#cbd5e1" },
            { id: "k2_2", type: "metric", x: 500, y: 118, w: 360, h: 260, value: "0 弹窗", label: "零广告 · 零套娃会员 · 零干扰", bg: "#111827", color: "#f8fafc", subColor: "#cbd5e1" },
            { id: "k2_3", type: "text", x: 100, y: 414, w: 760, h: 40, text: "每一颗像素都只为你的创作服务，绝不为推销广告让路。", color: "#64748b", fontSize: 16, align: "center" }
          ]
        },
        {
          id: "kl3", bg: "#0b0f17", notes: "全格式兼容矩阵。",
          elements: [
            { id: "k3_1", type: "heading", x: 76, y: 68, w: 808, h: 56, text: "全格式无界互通，一处创作随处打开", color: "#f8fafc", fontSize: 34, fontWeight: 700 },
            { id: "k3_2", type: "card", x: 76, y: 160, w: 190, h: 260, title: "Word & MD", text: ".docx / .md / .rtf / .odt / .html\n支持左右分屏实时 Markdown 预览", bg: "#111827", color: "#f8fafc", accent: "#38bdf8" },
            { id: "k3_3", type: "card", x: 282, y: 160, w: 190, h: 260, title: "Excel & Data", text: ".xlsx / .csv / .tsv / .ods / .json\n45+公式与18位身份证护盾", bg: "#111827", color: "#f8fafc", accent: "#38bdf8" },
            { id: "k3_4", type: "card", x: 488, y: 160, w: 190, h: 260, title: "PPT & Deck", text: ".pptx / .odp / .md幻灯片\n智能磁吸对齐与一键换肤", bg: "#111827", color: "#f8fafc", accent: "#38bdf8" },
            { id: "k3_5", type: "card", x: 694, y: 160, w: 190, h: 260, title: "PDF Studio", text: ".pdf 合并/拆分/签名/盖章\n一键转 Word 零会员墙", bg: "#111827", color: "#f8fafc", accent: "#38bdf8" }
          ]
        },
        {
          id: "kl4", bg: "#0b0f17", notes: "性能跑分实测。",
          elements: [
            { id: "k4_1", type: "heading", x: 76, y: 60, w: 808, h: 52, text: "性能实测：彻底碾压臃肿旧时代", color: "#f8fafc", fontSize: 32, fontWeight: 700 },
            { id: "k4_2", type: "chart", x: 76, y: 138, w: 808, h: 330, chartTitle: "启动就绪速度评分 (越高越快)", labels: ["MS Office", "WPS Office", "LibreOffice", "Electron套件", "Atelier 1.0"], values: [18, 26, 31, 22, 98], accent: "#38bdf8", bg: "#111827", fg: "#f8fafc" }
          ]
        },
        {
          id: "kl5", bg: "#0b0f17", notes: "全平台发布页。",
          elements: [
            { id: "k5_1", type: "heading", x: 80, y: 164, w: 800, h: 80, text: "今日起，全平台免费开放下载。", color: "#f8fafc", fontSize: 44, fontWeight: 700, align: "center" },
            { id: "k5_2", type: "text", x: 140, y: 264, w: 680, h: 48, text: "Windows Setup (.exe)  ·  macOS (.dmg)  ·  Linux (.deb / .AppImage)  ·  Offline Single-File HTML", color: "#38bdf8", fontSize: 16, align: "center" }
          ]
        }
      ]
    }
  },
  {
    id: "p_strategy_review",
    module: "ppt",
    category: "年度述职",
    title: "极简战略 · 年度经营述职 (5页)",
    desc: "清爽银灰与深海钴蓝层次，专为部门负责人、产品经理与技术骨干年终述职复盘打造。",
    tags: ["年终述职", "业绩复盘", "清爽商务"],
    thumb: makeSlideThumb({ canvasBg: "#f8fafc", fg: "#0f172a", accent: "#2563eb", title: "ANNUAL REVIEW", sub: "2026 PERFORMANCE & 2027 PLAN" }),
    payload: {
      title: "2026 年度经营述职与 2027 战略规划",
      themeKey: "crispSlate",
      slides: [
        {
          id: "sr1", bg: "#f8fafc", notes: "清爽专业年终述职封面。",
          elements: [
            { id: "sr1_1", type: "badge", x: 76, y: 96, w: 220, h: 28, text: "ANNUAL EXECUTIVE REVIEW", bg: "rgba(37,99,235,0.1)", color: "#2563eb", fontSize: 11 },
            { id: "sr1_2", type: "heading", x: 76, y: 146, w: 800, h: 120, text: "2026 年度关键业绩复盘\n暨 2027 增长突破规划", color: "#0f172a", fontSize: 42, fontWeight: 700 },
            { id: "sr1_3", type: "text", x: 76, y: 296, w: 540, h: 48, text: "汇报人：产品研发事业部  |  汇报时间：2026 年 12 月", color: "#475569", fontSize: 16 }
          ]
        },
        {
          id: "sr2", bg: "#f8fafc", notes: "年度三大核心成果数字。",
          elements: [
            { id: "sr2_1", type: "heading", x: 76, y: 58, w: 800, h: 52, text: "一、 年度核心指标超额达成", color: "#0f172a", fontSize: 30, fontWeight: 700 },
            { id: "sr2_2", type: "metric", x: 76, y: 146, w: 256, h: 170, value: "136%", label: "年度营收目标达成率", bg: "#ffffff", color: "#2563eb", subColor: "#475569" },
            { id: "sr2_3", type: "metric", x: 352, y: 146, w: 256, h: 170, value: "99.98%", label: "核心服务全年可用性 SLA", bg: "#ffffff", color: "#0f172a", subColor: "#475569" },
            { id: "sr2_4", type: "metric", x: 628, y: 146, w: 256, h: 170, value: "-42%", label: "单客户交付周期缩短", bg: "#ffffff", color: "#15803d", subColor: "#475569" },
            { id: "sr2_5", type: "card", x: 76, y: 340, w: 808, h: 124, title: "年度关键突破亮点", text: "完成核心办公与协同工具链自研闭环，实现全流程自动化回归验证，客户续约率创历史新高。", bg: "#ffffff", color: "#0f172a", accent: "#2563eb" }
          ]
        },
        {
          id: "sr3", bg: "#f8fafc", notes: "季度增长趋势对比。",
          elements: [
            { id: "sr3_1", type: "heading", x: 76, y: 58, w: 800, h: 52, text: "二、 季度交付效能持续攀升", color: "#0f172a", fontSize: 30, fontWeight: 700 },
            { id: "sr3_2", type: "chart", x: 76, y: 132, w: 808, h: 336, chartTitle: "2026 各季度高价值特性准时交付数", labels: ["Q1", "Q2", "Q3", "Q4"], values: [18, 27, 39, 54], accent: "#2563eb", bg: "#ffffff", fg: "#0f172a" }
          ]
        },
        {
          id: "sr4", bg: "#f8fafc", notes: "反思与改进闭环。",
          elements: [
            { id: "sr4_1", type: "heading", x: 76, y: 58, w: 800, h: 52, text: "三、 现存短板复盘与改进抓手", color: "#0f172a", fontSize: 30, fontWeight: 700 },
            { id: "sr4_2", type: "card", x: 76, y: 142, w: 392, h: 310, title: "待改进项 (Gap Analysis)", text: "• 跨部门需求评审前置对齐仍需提速\n• 行业化定制模板沉淀需进一步体系化\n• 海外多语种本地化推广尚处早期阶段", bg: "#ffffff", color: "#0f172a", accent: "#dc2626" },
            { id: "sr4_3", type: "card", x: 492, y: 142, w: 392, h: 310, title: "2027 根治举措 (Action Plan)", text: "• 推行标准化 PRD 与自动化测试准入门槛\n• 建立集团共享高定模板资产库\n• 启动亚太与欧洲开发者社区增长计划", bg: "#ffffff", color: "#0f172a", accent: "#15803d" }
          ]
        },
        {
          id: "sr5", bg: "#0f172a", notes: "致谢与问答。",
          elements: [
            { id: "sr5_1", type: "heading", x: 80, y: 190, w: 800, h: 72, text: "2027：专注本质，持续创造长期价值", color: "#ffffff", fontSize: 36, fontWeight: 700 },
            { id: "sr5_2", type: "text", x: 80, y: 276, w: 480, h: 40, text: "感谢各位评委聆听 · 请批评指正 (Q&A)", color: "#93c5fd", fontSize: 17 }
          ]
        }
      ]
    }
  },
  {
    id: "p_kyoto_arch",
    module: "ppt",
    category: "建筑艺术",
    title: "京都留白 · 空间与设计作品集 (4页)",
    desc: "侘寂暖石色调与极简几何分割线，专为建筑师、室内设计师、摄影师与艺术策展作品集打造。",
    tags: ["京都侘寂", "艺术作品集", "极简建筑"],
    thumb: makeSlideThumb({ canvasBg: "#eae6df", fg: "#23211e", accent: "#6b6358", title: "KYOTO SPACE", sub: "ARCHITECTURAL PORTFOLIO" }),
    payload: {
      title: "京都留白 — 空间与建筑设计作品集",
      themeKey: "kyotoStone",
      slides: [
        {
          id: "ka1", bg: "#eae6df", notes: "极简建筑作品集封面。",
          elements: [
            { id: "ka1_1", type: "shape", x: 84, y: 74, w: 2, h: 390, bg: "#6b6358" },
            { id: "ka1_2", type: "text", x: 116, y: 92, w: 360, h: 28, text: "SELECTED WORKS · 2022 — 2027", color: "#6b6358", fontSize: 12 },
            { id: "ka1_3", type: "heading", x: 116, y: 196, w: 720, h: 120, text: "光影与留白的秩序\nArchitecture of Silence", color: "#23211e", fontSize: 44, fontWeight: 600 },
            { id: "ka1_4", type: "text", x: 116, y: 416, w: 420, h: 32, text: "ATELIER KUMO · TOKYO / KYOTO / SHANGHAI", color: "#57534e", fontSize: 13 }
          ]
        },
        {
          id: "ka2", bg: "#eae6df", notes: "代表作空间参数。",
          elements: [
            { id: "ka2_1", type: "heading", x: 80, y: 64, w: 780, h: 52, text: "Project 01 · 岚山美术馆自然光中庭", color: "#23211e", fontSize: 30, fontWeight: 600 },
            { id: "ka2_2", type: "card", x: 80, y: 146, w: 480, h: 310, title: "空间营造理念", text: "采用清水混凝土、雪松格栅与漫反射天窗，消除室内外生硬边界。随四季日照角度变化，地面光斑成为流动的时间刻度。", bg: "#f6f4ef", color: "#23211e", accent: "#6b6358" },
            { id: "ka2_3", type: "metric", x: 588, y: 146, w: 292, h: 144, value: "3,400 ㎡", label: "总建筑面积 · 自然采光率 82%", bg: "#f6f4ef", color: "#23211e", subColor: "#6b6358" },
            { id: "ka2_4", type: "metric", x: 588, y: 312, w: 292, h: 144, value: "-46%", label: "全年照明与空调综合能耗降低", bg: "#f6f4ef", color: "#23211e", subColor: "#6b6358" }
          ]
        },
        {
          id: "ka3", bg: "#eae6df", notes: "材料比例研究。",
          elements: [
            { id: "ka3_1", type: "heading", x: 80, y: 64, w: 780, h: 52, text: "可持续在地材料构成比例 (%)", color: "#23211e", fontSize: 28, fontWeight: 600 },
            { id: "ka3_2", type: "chart", x: 80, y: 142, w: 800, h: 320, chartTitle: "天然与再生建材占比", labels: ["再生清水砼", "吉野雪松木", "本州花岗岩", "超白低铁玻璃", "手工和纸隔断"], values: [36, 28, 18, 12, 6], accent: "#575046", bg: "#f6f4ef", fg: "#23211e" }
          ]
        },
        {
          id: "ka4", bg: "#23211e", notes: "作品集封底。",
          elements: [
            { id: "ka4_1", type: "heading", x: 90, y: 204, w: 780, h: 64, text: "空间因留白而丰盈。", color: "#eae6df", fontSize: 38, fontWeight: 600 },
            { id: "ka4_2", type: "text", x: 90, y: 282, w: 500, h: 36, text: "studio@atelier-kumo.jp", color: "#a8a29e", fontSize: 15 }
          ]
        }
      ]
    }
  },
  {
    id: "p_academic_defense",
    module: "ppt",
    category: "学术答辩",
    title: "清雅学术 · 硕博答辩与科研汇报 (4页)",
    desc: "书卷象牙白与黛青墨蓝配色，结构严谨、图表清晰，告别高校传统锯齿校徽花哨背景。",
    tags: ["毕业答辩", "国家自然科学基金", "严谨科研"],
    thumb: makeSlideThumb({ canvasBg: "#fbfaf6", fg: "#16324f", accent: "#1d4e68", title: "THESIS DEFENSE", sub: "ACADEMIC RESEARCH SYMPOSIUM" }),
    payload: {
      title: "硕博学位论文答辩与科研成果汇报",
      themeKey: "academicInk",
      slides: [
        {
          id: "ad1", bg: "#fbfaf6", notes: "学术答辩封面。",
          elements: [
            { id: "ad1_1", type: "shape", x: 0, y: 0, w: 960, h: 10, bg: "#1d4e68" },
            { id: "ad1_2", type: "badge", x: 76, y: 84, w: 230, h: 28, text: "DOCTORAL DISSERTATION DEFENSE", bg: "rgba(29,78,104,0.1)", color: "#1d4e68", fontSize: 11 },
            { id: "ad1_3", type: "heading", x: 76, y: 138, w: 808, h: 120, text: "面向高并发协同编辑的无冲突确定性\n排版模型与轻量化编译优化", color: "#16324f", fontSize: 36, fontWeight: 700 },
            { id: "ad1_4", type: "text", x: 76, y: 298, w: 620, h: 80, text: "答辩人：薛致远   |   指导教师：周明远 教授\n计算机科学与技术学院 · 系统软件研究所 · 2026 年 12 月", color: "#475569", fontSize: 16 }
          ]
        },
        {
          id: "ad2", bg: "#fbfaf6", notes: "研究背景与科学问题。",
          elements: [
            { id: "ad2_1", type: "heading", x: 72, y: 50, w: 816, h: 48, text: "01 研究背景与三大核心科学挑战", color: "#16324f", fontSize: 28, fontWeight: 700 },
            { id: "ad2_2", type: "card", x: 72, y: 132, w: 258, h: 320, title: "挑战一：版面非确定性漂移", text: "浮动图文混排在不同 DPI 与字体环境下极易发生级联错位，缺乏形式化几何约束。", bg: "#ffffff", color: "#1e293b", accent: "#1d4e68" },
            { id: "ad2_3", type: "card", x: 351, y: 132, w: 258, h: 320, title: "挑战二：长整数浮点精度坍塌", text: "IEEE-754 双精度浮点数仅支持 15 位有效十进制位，导致 18 位编码不可逆截断。", bg: "#ffffff", color: "#1e293b", accent: "#1d4e68" },
            { id: "ad2_4", type: "card", x: 630, y: 132, w: 258, h: 320, title: "挑战三：运行时内存膨胀", text: "基于重型浏览器内核打包方案空载内存超 450MB，难以在受限边缘终端高效运行。", bg: "#ffffff", color: "#1e293b", accent: "#1d4e68" }
          ]
        },
        {
          id: "ad3", bg: "#fbfaf6", notes: "实验评估结果。",
          elements: [
            { id: "ad3_1", type: "heading", x: 72, y: 50, w: 816, h: 48, text: "02 基准测试集实验结果对比", color: "#16324f", fontSize: 28, fontWeight: 700 },
            { id: "ad3_2", type: "chart", x: 72, y: 126, w: 510, h: 336, chartTitle: "万行表格公式重算吞吐量 (ops/ms)", labels: ["Baseline-A", "Baseline-B", "CRDT-Std", "本文方法"], values: [24, 38, 52, 146], accent: "#1d4e68", bg: "#ffffff", fg: "#16324f" },
            { id: "ad3_3", type: "metric", x: 606, y: 126, w: 282, h: 156, value: "3.8×", label: "平均吞吐量加速比", bg: "#ffffff", color: "#1d4e68", subColor: "#475569" },
            { id: "ad3_4", type: "metric", x: 606, y: 306, w: 282, h: 156, value: "0 Error", label: "跨格式无损往返一致性误差", bg: "#ffffff", color: "#15803d", subColor: "#475569" }
          ]
        },
        {
          id: "ad4", bg: "#16324f", notes: "总结与致谢。",
          elements: [
            { id: "ad4_1", type: "heading", x: 80, y: 186, w: 800, h: 72, text: "敬请各位答辩委员批评指正！", color: "#ffffff", fontSize: 38, fontWeight: 700 },
            { id: "ad4_2", type: "text", x: 80, y: 274, w: 620, h: 48, text: "攻读学位期间发表 CCF-A 类论文 3 篇 · 开源项目已完整发布至 GitHub", color: "#bae6fd", fontSize: 16 }
          ]
        }
      ]
    }
  },
  {
    id: "p_emerald_esg",
    module: "ppt",
    category: "可持续发展",
    title: "松石翠影 · ESG 与碳中和报告 (4页)",
    desc: "深林松石绿配奶白衬线，沉稳大气，适合上市公司 ESG 年报、绿色能源与公益影响力汇报。",
    tags: ["ESG年报", "松石绿高定", "碳中和"],
    thumb: makeSlideThumb({ canvasBg: "#10261e", fg: "#f1f7f4", accent: "#6ee7b7", title: "ESG IMPACT", sub: "2027 SUSTAINABILITY REPORT" }),
    payload: {
      title: "2027 企业可持续发展与绿色低碳 ESG 报告",
      themeKey: "emeraldForest",
      slides: [
        {
          id: "es1", bg: "#10261e", notes: "ESG 报告封面。",
          elements: [
            { id: "es1_1", type: "badge", x: 76, y: 92, w: 230, h: 28, text: "ESG & SUSTAINABILITY 2027", bg: "rgba(110,231,183,0.14)", color: "#6ee7b7", fontSize: 11 },
            { id: "es1_2", type: "heading", x: 76, y: 148, w: 800, h: 120, text: "绿色数字基础设施与\n零碳软件工程实践报告", color: "#f1f7f4", fontSize: 42, fontWeight: 700 },
            { id: "es1_3", type: "text", x: 76, y: 298, w: 600, h: 48, text: "更轻量的代码意味着更低的全球终端算力能耗与更长久的硬件生命周期。", color: "#a7f3d0", fontSize: 17 }
          ]
        },
        {
          id: "es2", bg: "#f4f8f5", notes: "碳减排核心量化成果。",
          elements: [
            { id: "es2_1", type: "heading", x: 76, y: 58, w: 800, h: 52, text: "年度绿色低碳核心绩效", color: "#10261e", fontSize: 30, fontWeight: 700 },
            { id: "es2_2", type: "metric", x: 76, y: 150, w: 256, h: 180, value: "100%", label: "数据中心可再生绿电使用率", bg: "#ffffff", color: "#047857", subColor: "#374151" },
            { id: "es2_3", type: "metric", x: 352, y: 150, w: 256, h: 180, value: "-64%", label: "单次文档渲染 CPU 能耗下降", bg: "#ffffff", color: "#10261e", subColor: "#374151" },
            { id: "es2_4", type: "metric", x: 628, y: 150, w: 256, h: 180, value: "12,800吨", label: "年度范围三碳足迹净削减量", bg: "#ffffff", color: "#047857", subColor: "#374151" }
          ]
        },
        {
          id: "es3", bg: "#f4f8f5", notes: "逐年碳排放强度下降曲线。",
          elements: [
            { id: "es3_1", type: "heading", x: 76, y: 58, w: 800, h: 52, text: "单位营收碳排放强度连续四年显著下降", color: "#10261e", fontSize: 28, fontWeight: 700 },
            { id: "es3_2", type: "chart", x: 76, y: 136, w: 808, h: 330, chartTitle: "碳排放强度指数 (2023=100)", labels: ["2023", "2024", "2025", "2026", "2027目标"], values: [100, 78, 56, 38, 22], accent: "#059669", bg: "#ffffff", fg: "#10261e" }
          ]
        },
        {
          id: "es4", bg: "#10261e", notes: "长期净零承诺。",
          elements: [
            { id: "es4_1", type: "heading", x: 80, y: 192, w: 800, h: 72, text: "迈向 2030 全价值链净零碳排放", color: "#f1f7f4", fontSize: 38, fontWeight: 700 },
            { id: "es4_2", type: "text", x: 80, y: 278, w: 540, h: 40, text: "ATELIER SUSTAINABILITY COMMITTEE", color: "#6ee7b7", fontSize: 15 }
          ]
        }
      ]
    }
  },

  /* ===================== 4 MULTI-PAGE PDF DESIGNER TEMPLATES ===================== */
  {
    id: "f_nda_contract",
    module: "pdf",
    category: "电子签章",
    title: "双向保密协议 NDA (支持签名/盖章/转Word)",
    desc: "2 页标准商业保密协议 PDF，可直接体验手写电子签名、加盖企业红章、敏感涂黑脱敏与一键转 Word。",
    tags: ["电子签名", "一键盖章", "PDF转Word免费"],
    thumb: makePdfThumb({ accent: "#9f1d2c", badge: "PDF · NDA 2P" }),
    payload: {
      title: "双向商业保密与技术合作协议 (NDA)",
      watermark: "CONFIDENTIAL · 机密文件",
      pages: [
        {
          title: "双向商业保密协议（第一页：核心条款）",
          rotation: 0,
          textLines: [
            "协议编号：NDA-2027-AT886",
            "披露方：雅筑数字科技有限公司（以下简称“甲方”）",
            "接收方：星澜创新投资合伙企业（以下简称“乙方”）",
            "第一条 保密信息定义：指双方在项目洽谈及技术尽职调查期间披露的全部源代码、架构设计图、核心财务报表、客户清单及未公开产品路线图。",
            "第二条 保密义务：未经披露方书面许可，接收方不得向任何第三方泄露、上传外部公共服务器或用于本项目之外的任何商业目的。",
            "第三条 本地化安全处理准则：所有涉密 PDF 文档之批注、电子签章、页面拆分合并及格式转换均须在本地离线环境（如 Atelier PDF Studio）内完成。",
            "第四条 保密期限：自本协议生效之日起伍（5）年内持续有效。"
          ],
          annotations: [
            { id: "an_1", type: "sticky", x: 460, y: 120, text: "法务已审核通过：可直接加盖电子签章并导出归档。" }
          ]
        },
        {
          title: "双向商业保密协议（第二页：签署与生效页）",
          rotation: 0,
          textLines: [
            "第五条 违约责任：任何一方违反本协议约定导致商业秘密泄露的，应立即停止侵害并赔偿守约方因此遭受的全部直接与间接经济损失。",
            "第六条 适用法律与争议解决：本协议适用中华人民共和国法律，因本协议引起的争议由签署地有管辖权的人民法院管辖。",
            "第七条 电子签名与印章效力：双方确认通过可靠的本地电子手写签名及企业电子印章签署本文件具有同等法律约束力。",
            "甲方授权代表签字：________________________    签署日期：2026-12-13",
            "乙方授权代表签字：________________________    签署日期：2026-12-13"
          ],
          annotations: [
            { id: "an_seal", type: "seal", x: 470, y: 420, text: "雅筑科技\n合同专用章" }
          ]
        }
      ]
    }
  },
  {
    id: "f_whitepaper",
    module: "pdf",
    category: "行业研报",
    title: "2027 轻量化办公白皮书 (3页多页管理样本)",
    desc: "3 页精排行业白皮书 PDF，适合测试单页旋转、页面顺序重排、按页拆分提取、多 PDF 合并与导出。",
    tags: ["3页完整版", "页面提取拆分", "PDF合并"],
    thumb: makePdfThumb({ accent: "#1d4ed8", badge: "PDF · 3 PAGES" }),
    payload: {
      title: "2027 新一代轻量化生产力架构白皮书",
      watermark: "",
      pages: [
        {
          title: "第一章：告别臃肿时代的生产力宣言",
          rotation: 0,
          textLines: [
            "EXECUTIVE SUMMARY · 执行摘要",
            "在过去二十年中，桌面办公软件体积膨胀了超过 80 倍，但普通知识工作者高频使用的核心功能集合始终稳定在 40 项以内。",
            "过度商业化的弹窗广告、多层级套娃会员以及强制绑定云账号的策略，正在严重侵蚀数字办公的流畅度与数据主权。",
            "Atelier Office 提出“零冗余内核 + 百倍视觉纯净度 + 全格式无损互通”三大工程原则。"
          ],
          annotations: []
        },
        {
          title: "第二章：四大核心模块工程突破",
          rotation: 0,
          textLines: [
            "1. Word & Markdown 双栖引擎：同一画布无缝切换富文本排版与 GFM Markdown 分屏实时预览，智能图卡彻底终结图片乱飞。",
            "2. Excel 零失真数据网格：内置 18 位身份证与长单号无损护盾，杜绝科学计数法截断；支持一键拆解合并单元格并自动填充。",
            "3. PPT 建筑感视觉工坊：内置磁吸智能对齐与一键全局高定换肤，附带激光笔全屏演讲者模式。",
            "4. PDF 零付费墙本地工作台：合并、拆分、旋转、电子签章、防伪水印、涂黑脱敏与一键转 Word 100% 免费。"
          ],
          annotations: []
        },
        {
          title: "第三章：跨平台原生交付基准",
          rotation: 0,
          textLines: [
            "通过 Go 原生嵌入式二进制封装与零依赖前端架构：",
            "• Windows 平台：提供标准 NSIS 图形化安装包 (.exe) 与免安装单文件便携版。",
            "• macOS 平台：提供 Apple Silicon (arm64) 与 Intel (x64) 原生 .dmg 磁盘映像。",
            "• Linux 平台：提供标准 Debian/Ubuntu (.deb) 包与通用 AppImage / tar.gz。",
            "• 离线应急版：单个 HTML 文件即可在任意断网电脑或平板浏览器中完整运行。"
          ],
          annotations: []
        }
      ]
    }
  },
  {
    id: "f_invoice_intl",
    module: "pdf",
    category: "财务单据",
    title: "极简国际商业发票 (Commercial Invoice)",
    desc: "瑞士网格风格国际咨询服务商业账单 PDF，支持一键加盖财务已付印章、批注核验与导出。",
    tags: ["国际发票", "财务核销", "印章批注"],
    thumb: makePdfThumb({ accent: "#0f766e", badge: "PDF · INVOICE" }),
    payload: {
      title: "INVOICE #INV-2027-1208 — Atelier Studio",
      watermark: "PAID · 已核销",
      pages: [
        {
          title: "COMMERCIAL INVOICE · 国际商业服务账单",
          rotation: 0,
          textLines: [
            "INVOICE NO: INV-2027-1208      |      ISSUE DATE: 2026-12-13",
            "FROM: Atelier Software Engineering Ltd. (Shanghai / Zurich)",
            "BILL TO: Horizon Global Ventures Inc.",
            "------------------------------------------------------------",
            "ITEM 01: Enterprise Lightweight Office Suite License (500 Seats) — $24,000.00",
            "ITEM 02: Custom Corporate Design Templates & Typography Pack   — $6,500.00",
            "ITEM 03: On-Premise Deployment & Zero-Trust Security Audit     — $4,500.00",
            "------------------------------------------------------------",
            "SUBTOTAL: $35,000.00   |   TAX (0% Export): $0.00   |   TOTAL DUE: $35,000.00",
            "PAYMENT STATUS: PAID IN FULL VIA WIRE TRANSFER"
          ],
          annotations: [
            { id: "inv_seal", type: "seal", x: 500, y: 460, text: "ATELIER\nPAID 财务章" }
          ]
        }
      ]
    }
  },
  {
    id: "f_certificate",
    module: "pdf",
    category: "荣誉证书",
    title: "高定年度卓越设计荣誉证书",
    desc: "典雅黑金证书版式 PDF，可直接添加获奖人手写签名与颁发机构印章。",
    tags: ["荣誉证书", "典雅版式", "手写签名"],
    thumb: makePdfThumb({ accent: "#b45309", badge: "PDF · AWARD" }),
    payload: {
      title: "2027 年度卓越软件工艺荣誉证书",
      watermark: "",
      pages: [
        {
          title: "CERTIFICATE OF ARCHITECTURAL EXCELLENCE · 年度卓越软件工艺奖",
          rotation: 0,
          textLines: [
            "兹授予：Atelier Office 研发与设计团队",
            "荣誉称号：2027 年度最佳极致轻量化与用户体验金奖",
            "颁奖词：表彰其在打破传统办公软件臃肿陈规、消除商业广告干扰、构建跨平台零失真文档标准方面的杰出工程贡献。",
            "颁发机构：国际现代数字工艺评审委员会 (International Digital Craft Council)",
            "颁发日期：二〇二六年十二月十三日 · 编号：IDCC-2027-001"
          ],
          annotations: [
            { id: "cert_seal", type: "seal", x: 495, y: 430, text: "数字工艺委员会\n评审金章" }
          ]
        }
      ]
    }
  }
];
