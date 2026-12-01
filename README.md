# ppt-template-skill (v2.1)

> **机构 / 高校专属 PPT 真母版模板自动生成引擎（Agent Skill + 确定性 Python 渲染流水线）**

输入任意高校、科研院所、政府单位或企业名称（或直接提供本地校徽与风景照），自动完成 **极省 Token 三段式合规采图 → 4 级和谐色彩收敛（60-30-10 + WCAG）→ 校徽/书法校名无框去背与智能变色 → 底层 `theme1.xml` 与真母版（Slide Layouts）注入 → SVG 咨询级矢量图示编译 → OOXML 动效 → 人机通用 Brand/Style/Layout 双生态模板包导出 → 6 项自动化质检闭环**，一键交付高颜值、100% 可编辑的专属 `.pptx` 模板。

---

## 视觉效果展示（原创虚拟名校「星辰大学 · Starlight University」实测）

> 仓库内置完整的原创零版权示例素材 [examples/starlight_university/](./examples/starlight_university/)（含原创学院派圆形校徽 + 6 张校园建筑大片 + 可直接运行的 JSON 配置）。

### 1. 只输一个名字 → 自动配校徽、官方色与校园大片，一键出真母版 PPT
![PPT Template Skill Workflow](docs/hero_workflow.png)

### 2. 5 大并列视觉风格一键切换（同一校徽自动智能镂空变色）
![5 Styles Comparison](docs/styles_comparison.png)

### 3. 核心高光内页特写（电影三联画 / KPI 大片 / 原生可编辑 SVG 图示 / `Ctrl+M` 原生正文母版）
![Core Slide Highlights](docs/highlights_pages.png)

<details>
<summary>点击展开：查看 23 页标准风 & 14 页电影风全套缩略图总览墙</summary>

| 学术咨询风（23 页） | 电影深海藏青风（14 页） |
| :---: | :---: |
| ![Academic Wall](docs/showcase_academic.png) | ![Cinematic Navy Wall](docs/showcase_cinematic_navy.png) |

| 电影宣纸亮白风（14 页） | 深空暗黑风（23 页） | 庄重政务风（23 页） | 自然清新风（23 页） |
| :---: | :---: | :---: | :---: |
| ![Cinematic Ivory](docs/showcase_cinematic_ivory.png) | ![Tech Dark](docs/showcase_tech_dark.png) | ![Formal Gov](docs/showcase_formal_gov.png) | ![Eco Fresh](docs/showcase_eco_fresh.png) |

</details>

---

## 核心特性（v2.1）

1. **5 大并列视觉风格 + 6 套电影色彩基调**
   - `academic`（象牙白学术杂志风，23 页全功能真母版）
   - `tech_dark`（深空暗黑发布会风，23 页全功能真母版）
   - `formal_gov`（庄重政务红金双细线风，23 页全功能真母版）
   - `eco_fresh`（自然清新画册风，23 页全功能真母版）
   - `cinematic`（**电影级全出血画册风**，14 页大片构图 + 原生电影正文母版；按 `Ctrl+M` 新建自动套用对应主题正文页；内置 6 种基调 `cinematic_tone`：`auto` 随主色 / `obsidian` 曜石黑 / `navy` 深海蓝 / `forest` 幽林绿 / `crimson` 暗绛红 / `ivory` 宣纸亮白）
2. **真·原生幻灯片母版（Slide Layouts）**
   - 直接写入 ECMA-376 OpenXML 底层 `<p:bg>` 与 `<a:lstStyle>`（1–9 级列表全覆盖），将背景图、机构微标、极细标尺线与开放联想的灵魂文化底纹（`motif` / `custom_motif_path`）锁死在母版层，PowerPoint / WPS 中点「新建幻灯片」直接可用，绝不误拖背景。
3. **SVG → 原生可编辑 PowerPoint 矢量图示编译引擎（`svg_to_pptx.py`）**
   - 内置 `templates/svg_diagrams/` 咨询级矢量原型库（漏斗转化、里程碑甘特图、四层技术架构图、因果鱼骨图、三阶段战略路线图、四维环图），编译时自动将 `{{primary}}` / `{{secondary}}` / `{{accent}}` 替换为机构色板，输出 100% 原生可编辑形状与文本框。往目录放入新 `.svg` 即可零代码扩展至 30–50 页。
4. **出厂自带发布会级动态感（`pptx_motion.py`）**
   - 默认预设克制的 **Morph 平滑切换**（带 `<mc:AlternateContent>` 自动降级 `fade` 兼容旧版 PowerPoint/WPS），支持通过 `motion.animate_elements: true` 可选开启正文元素错峰淡入动画。
5. **人机通用双生态资产（`brand_pack_exporter.py`）**
   - 一次运行同时产出给**人类**直接编辑的真母版 `.pptx`，以及给 **AI 写稿 Agent（如 `ppt-master`）** 开箱即用的自包含 `<name>_brand_pack/` 规范包：内含 **0 页纯净空母版 `clean_master.pptx`**（零删页风险）、去背透明品牌资产 `assets/`、`brand.json`、`style.json`（含 `svg_palette` 与内容安全区）、`layouts.json`（含 `semantic_layout_map` 速查表）及 `AGENT_PROMPT.md`（含防暗黑隐身字与完稿动效/QA 闭环指南）。
6. **国内免 VPN 极省 Token 采图 + 全景缩略图墙 + 6 项质检门禁**
   - `fetch_assets.py`：国内直连免 VPN 批量抓图 + 20 个水印图库域名黑名单 + 非本部实体黑名单 + MD5 去重 + **1 张带编号联系表（`contact_sheet.png`）** + 本地缓存复用 + 1 轮熔断机制，节省 80%+ 搜图 Token。
   - `thumbnail_wall.py`：每次生成自动拼出 `4×N` 全景缩略图总览墙 PNG。
   - `qa_checker.py`：6 项硬性自动化质检（像素采样 WCAG 对比度、防色彩振动撞色、安全区边界、母版完整性与背景去重、**元素碰撞/文本框重叠检测**、**OpenXML XSD 完整性校验**）。

---

## 核心架构

```text
用户指令 (学校/单位名 或 本地素材 + 风格/场景/主题)
        │
        ▼
┌──────────────────────────────────────────────────────────┐
│  Agent Skill (SKILL.md)                                  │
│  ├── 三段式采图：本地缓存 → fetch_assets.py (1张联系表) → 熔断兜底 │
│  └── 机构 VI / 校训 / 开放联想灵魂文化底纹 → theme_config.json  │
└───────────────────────────┬──────────────────────────────┘
                            │ 符合 schemas/theme_config.schema.json
                            ▼
┌──────────────────────────────────────────────────────────┐
│  确定性 Python 渲染引擎 (scripts/)                        │
│  ├── color_engine.py        (4级配色 + 60-30-10 + WCAG)  │
│  ├── image_processor.py     (去背裁剪 + 建筑右移羽化 + 底纹) │
│  ├── layouts/               (11套真母版 + 23页标准 / 14页电影)│
│  ├── svg_to_pptx.py         (SVG 原型库 → 原生可编辑矢量) │
│  ├── pptx_motion.py         (Morph/Fade 转场 + 错峰淡入)  │
│  ├── brand_pack_exporter.py (Brand/Style/Layout AI模板包) │
│  ├── thumbnail_wall.py      (4×N 全景缩略图总览墙 PNG)    │
│  └── qa_checker.py          (6项硬性自动化质检门禁)        │
└───────────────────────────┬──────────────────────────────┘
                            │
                            ▼
     专属 .pptx 真母版  +  *_brand_pack/  +  *_overview.png
```

---

## 目录结构

```text
ppt-template-skill/
├── SKILL.md                          # Agent Skill 核心视觉铁律与 5 步标准 SOP
├── README.md                         # 项目文档、快速开始、开源协议与免责声明
├── LICENSE                           # MIT 开源协议
├── requirements.txt                  # Python 依赖清单（纯 Python + Pillow，零重型依赖）
├── schemas/
│   └── theme_config.schema.json      # Skill 与渲染引擎间的 JSON Schema 契约
├── templates/
│   └── svg_diagrams/                 # 咨询级 SVG 矢量图示原型库（支持无限扩展）
│       ├── 01_funnel.svg             # 5 层漏斗转化模型
│       ├── 02_gantt.svg              # 多阶段里程碑甘特图
│       ├── 03_architecture.svg       # 四层系统技术架构图
│       ├── 04_fishbone.svg           # 因果分析鱼骨图
│       ├── 05_roadmap.svg            # 三阶段战略路线图
│       └── 06_donut_rings.svg        # 四维核心指标环图
├── assets/
│   └── skeletons/                    # 可选自定义空白母版骨架目录（不含第三方标识）
├── scripts/
│   ├── ppt_builder.py                # 渲染总编排引擎（含 theme1.xml 底层注入）
│   ├── color_engine.py               # 4 级配色解析、和谐白名单与 WCAG 对比度收敛
│   ├── image_processor.py            # 泛洪去背裁剪、建筑重心右移羽化与文化底纹生成
│   ├── fetch_assets.py               # 国内免 VPN 批量抓图、黑名单去重、联系表与本地缓存
│   ├── svg_to_pptx.py                # SVG 占位符换色与原生 PowerPoint 矢量编译引擎
│   ├── pptx_motion.py                # OOXML Morph/Fade 翻页转场与错峰入场动画
│   ├── brand_pack_exporter.py        # Brand/Style/Layout 双生态规范包导出器
│   ├── thumbnail_wall.py             # 4×N 全景缩略图总览墙生成器
│   ├── qa_checker.py                 # 6 项硬性自动化 QA 质检门禁
│   ├── ooxml_effects.py              # OOXML 弥散阴影、渐变、半透明填充与圆角辅助
│   ├── preview_render.py             # 可选 LibreOffice + PyMuPDF 逐页高清转图
│   └── layouts/                      # 模块化页面与真母版引擎
│       ├── master_layouts.py         # 标准 11 套原生母版 + 电影风原生正文母版注入
│       ├── cinematic_deck.py         # 14 页 6 基调电影全出血画册风引擎（含唯一图池）
│       ├── opening_closing.py        # 封面、目录、多风景章节过渡页、金句与致谢封底
│       ├── content_slides.py         # 三栏、四宫格、左文右图画廊、团队/成果展示
│       ├── diagram_slides.py         # SWOT、流程图、时间轴、金字塔、发散、三线表、KPI图表
│       ├── primitives.py             # 通用渲染上下文、双联名 Logo 页眉与极简模块容器
│       ├── scenarios.py              # 4 套场景话术（通用/答辩/述职/基金立项）
│       └── skins.py                  # 4 套标准风格皮肤令牌
└── tests/
    ├── test_pipeline.py              # 零版权虚构机构端到端自动化测试
    └── mock_data/
        └── starlight_univ.json       # 标准 v2.1 示例配置文件
```

---

## 快速开始

```bash
# 1. 创建并激活虚拟环境
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1

# 2. 安装依赖
pip install -r requirements.txt

# 3. 运行端到端全量测试（生成 23 页咨询级模板 + BrandPack + 4×N 缩略图墙）
python tests/test_pipeline.py

# 4. 运行 6 项自动化质检门禁
python scripts/qa_checker.py --pptx output/starlight_university_template.pptx

# 5. （可选）使用国内免 VPN 批量采图并生成 1 张联系表
python scripts/fetch_assets.py --query "现代大学图书馆 校园建筑 风景" --out workspace/demo/photos --count 8

# 6. 一键复现仓库内置「星辰大学」完整示例（学术 23 页 / 电影藏青 14 页）
python scripts/ppt_builder.py --config examples/starlight_university/config_academic.json
python scripts/ppt_builder.py --config examples/starlight_university/config_cinematic_navy.json
```

---

## 版本演进（Changelog）

- **v0.1–v0.4**：搭建 `color_engine` / `image_processor` / `ppt_builder` 基础渲染链路与模块化逻辑图示。
- **v1.0**：引入 11 套 ECMA-376 原生 `Slide Layouts` 真母版、4 套风格皮肤 + 4 套汇报场景、开放联想灵魂文化底纹、双联名 Logo + 校训支持、以及 5 大并列风格中的 `cinematic`（6 种色彩基调 + 14 页画册 + 原生电影正文母版 + 全局图片零重复分配器）。
- **v2.0**：新增 `svg_to_pptx.py` 与 6 套咨询级 SVG 矢量原型库（23 页可扩展）、`pptx_motion.py`（Morph/Fade 转场与错峰动画）、`brand_pack_exporter.py`（Brand/Style/Layout 人机双生态规范包）、`thumbnail_wall.py`（4×N 全景缩略图墙）以及 `qa_checker.py` 碰撞与 OpenXML 完整性门禁。
- **v2.1**：新增国内免 VPN 友好型 `fetch_assets.py`（水印/非本部双黑名单、1 张联系表省 80%+ Token、本地缓存与 1 轮熔断兜底）。

---

## 开源协议与免责声明（License & Disclaimer）

- **开源协议**：本项目代码与内置 SVG 矢量原型库采用 **[MIT License](./LICENSE)** 开源，可自由使用、修改与二次分发。
- **纯工具定位**：本仓库**不内置、不存储、不分发**任何真实高校、政府机关或企业的校徽、商标及受版权保护的图片素材（`workspace/` 与 `output/` 已在 `.gitignore` 中严格排除）。
- **素材与 VI 合规**：用户在使用 `fetch_assets.py` 或本地导入校徽、Logo 及实景图片时，请确保遵守对应机构的视觉形象（VI）规范及图片版权协议（本工具已内置商业水印图库域名黑名单，仍建议优先使用用户自有素材、机构官方公开素材或 CC/开放许可图源，并仅用于学习、学术答辩或已获授权的汇报场景）。
- **字体合规**：底层 `theme1.xml` 与母版默认采用免费开源可商用字体 **`Noto Sans SC`（思源黑体）**。

---

## 致谢与灵感来源（Acknowledgements）

本项目为独立编写的开源代码，在架构设计、OOXML 视觉与动效、SVG 矢量编译、双生态解耦与排版规范上受到以下优秀开源项目的启发，特此致谢：

- **ppt-master** — 启发了 SVG → 原生可编辑 PPTX 矢量编译、OOXML 翻页转场动效、Brand/Style/Layout 人机双生态模板规范、全景缩略图总览墙及元素碰撞质检思路
- [GongRzhe/Office-PowerPoint-MCP-Server](https://github.com/GongRzhe/Office-PowerPoint-MCP-Server) — 启发了底层 OOXML 柔和阴影（`a:outerShdw`）、线性渐变（`a:gradFill`）与半透明材质的视觉增强方案
- [likaku/Mck-ppt-design-skill](https://github.com/likaku/Mck-ppt-design-skill) — 启发了麦肯锡咨询风行动标题（Action Title）、克制留白与结构化卡片排版体系
- [billLiao/PPT-Design-Skill](https://github.com/billLiao/PPT-Design-Skill) — 启发了杂志风 / 瑞士网格（Swiss Grid）字号阶梯与设计令牌思路
- [Ameyanagi/easypptx](https://github.com/Ameyanagi/easypptx) — 启发了网格化卡片与对称布局规范
- [KeMezz/brand-pptx](https://github.com/KeMezz/brand-pptx) — 启发了 `theme.json` 数据契约与安全修改底层 OOXML 的工程思路
- [op7418/guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill) — 启发了基于品牌/校徽主色进行明度与彩度安全收敛的配色策略
- [topbat/ai-ppt-generator](https://github.com/topbat/ai-ppt-generator) — 启发了内页 Logo 与页脚安全保护区的排版理念
- [scanny/python-pptx](https://github.com/scanny/python-pptx) — 强大的 Python PowerPoint 文档构建底层库
