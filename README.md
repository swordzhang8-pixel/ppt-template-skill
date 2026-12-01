# ppt-template-skill

> **机构/高校专属 PPT 母版模板自动生成 Skill（Agent Skill + 确定性 Python 引擎）**

输入任意学校或单位名称（或提供本地校徽与校园/单位风景照），自动完成**机构性质与官方 VI 调研 → 主题色提取与明度/彩度收敛 → 建筑风景图 16:9 裁切与防花眼蒙版美化 → 底层 OOXML 主题色与母版注入**，一键输出真正可复用的 `.pptx` 母版模板。

---

## 核心架构

本项目采用 **「大脑与双手解耦」** 的混合架构，通过统一的 `theme_config.json` 契约衔接：

```text
用户指令 (学校/单位名 或 本地素材)
        │
        ▼
┌──────────────────────────────────────────┐
│  Agent Skill (SKILL.md)                  │  ← 负责调研、搜图(开放图源)、视觉挑图、验收闭环
└──────────────────┬───────────────────────┘
                   │ 输出符合规范的 theme_config.json
                   ▼
┌──────────────────────────────────────────┐
│  Python 渲染引擎 (scripts/)               │
│  ├── color_engine.py    (3级配色+对比度)  │
│  ├── image_processor.py (裁切+蒙版+徽章化) │
│  ├── ppt_builder.py     (OOXML 换色+注入) │
│  └── preview_render.py  (转图视觉自检)     │
└──────────────────┬───────────────────────┘
                   │
                   ▼
         专属 .pptx 母版模板
```

---

## 目录结构

```text
ppt-template-skill/
├── SKILL.md                      # Agent Skill 主指令与标准工作流 (SOP)
├── README.md                     # 项目说明、分组开发指南与免责声明
├── LICENSE                       # MIT 开源协议
├── requirements.txt              # Python 依赖清单
├── schemas/
│   └── theme_config.schema.json  # 模块间唯一数据契约 (JSON Schema)
├── assets/
│   └── skeletons/                # 空白高颜值母版骨架 (.pptx，不含第三方标识)
├── scripts/
│   ├── color_engine.py           # 【色彩组】取色、行业映射、色板派生与对比度校验
│   ├── image_processor.py        # 【图像组】16:9裁切、光影斜切蒙版、内页微纹理、校徽徽章化
│   ├── ooxml_effects.py          # 【材质组】OOXML 柔和弥散投影、双色渐变、半透明玻璃拟态
│   ├── ppt_builder.py            # 【引擎组】theme1.xml 换色 + 9版式设计师级渲染 + 原生图表
│   └── preview_render.py         # 【质检组】LibreOffice 转 PNG 供视觉验收
└── tests/
    └── mock_data/                # 虚构单位测试配置 (用于离线单测)
```

---

## 内置 9 种设计师级机构汇报版式（v0.2）

| 序号 | 版式名称 | 适用场景与视觉特性 |
| :---: | :--- | :--- |
| 01 | **封面页（Cover）** | 16:9 建筑斜切光影底图 + 玻璃拟态机构铭牌胶囊 + 大号标题与底部玻璃信息栏 |
| 02 | **目录页（TOC / Agenda）** | 渐变主色左侧栏 + 右侧 2×2 Bento 悬浮阴影卡片与大号装饰编号 |
| 03 | **章节过渡页（Section Divider）** | 建筑光影底图 + 巨幅强调色数字 + 玻璃拟态章节胶囊 |
| 04 | **标准正文页（Action Title）** | 麦肯锡行动标题 + 内页微纹理底图 + 3 列柔和阴影悬浮卡片 |
| 05 | **双栏对比 / 图文混排页（Two-Column）** | 左右悬浮阴影白卡 + 渐变顶栏 + 结构化要点与图文配图区 |
| 06 | **关键指标与原生图表页（KPI & Chart）** | 顶部 3 张 Bento 指标卡 + 底部**真正可编辑的原生主题色柱状图** |
| 07 | **阶段路线图 / 时间轴页（Roadmap）** | 横向渐变主轴 + 4 节点投影徽章 + 4 张里程碑悬浮卡片 |
| 08 | **重点强调 / 金句页（Key Takeaway）** | 135° 双色渐变深底 + 中央半透明玻璃面板 + 核心结论大字 |
| 09 | **致谢封底页（Ending）** | 呼应封面的建筑光影底图 + 居中微光玻璃框包裹校徽与致谢信息 |

---

## 分阶段开发路线图（Roadmap）

- [x] **阶段 1：地基搭建与离线原型（v0.1 已完成）**
  - [x] 分组 A：明确 8 种标准版式规范与开源字体（`Noto Sans SC`）约束
  - [x] 分组 B：实现 `ppt_builder.py` 的 `theme1.xml` 动态换色、8 版式生成与保护区排版
- [x] **阶段 2：视觉美化与色彩自动化（v0.1 已完成）**
  - [x] 分组 C：实现 `image_processor.py` 16:9 裁切、左深右透渐变蒙版与校徽圆角徽章化
  - [x] 分组 D：实现 `color_engine.py` 3 级配色（VI / 纯 Pillow 校徽取色 / 行业规则）与 WCAG 对比度校验
- [ ] **阶段 3：Agent Skill 编排与联网检索**
  - [ ] 分组 E：完善 `SKILL.md` 的联网检索、挑图与执行闭环实测
  - [ ] 分组 F：完善无官方素材时的降级兜底策略
- [ ] **阶段 4：视觉自检闭环与多风格扩展**
  - [ ] 分组 G：完成 `preview_render.py` 渲染预览与多模态视觉自检循环
  - [ ] 分组 H：扩充手工精修的高级母版骨架（简约学术、大气政务、现代科技、清新环保）

---

## 快速开始

```bash
# 1. 创建并激活虚拟环境
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1

# 2. 安装依赖
pip install -r requirements.txt

# 3. 运行端到端测试（自动生成“星辰大学”与“青绿生态研究院”2套 8 版式模板至 output/）
python tests/test_pipeline.py

# 4. 或基于自定义 JSON 配置生成模板
python scripts/ppt_builder.py --config tests/mock_data/starlight_univ.json
```

---

## 免责声明（Disclaimer）

1. **纯工具定位**：本项目仅为 PPT 模板自动化排版与渲染工具，仓库本身**不内置、不存储也不分发**任何真实高校、政府机关或企业的校徽、商标及受版权保护的图片素材。
2. **素材合规要求**：用户在使用本工具通过网络检索或本地导入校徽、Logo 及建筑风景图片时，请确保仅用于个人学习、学术答辩或已获授权的内部汇报场景，并严格遵守对应机构的视觉形象（VI）使用规范及图片版权协议（推荐优先使用官方公开素材及 Wikimedia Commons / Unsplash 等开放许可图源）。
3. **字体合规**：本项目内置的空白母版骨架仅使用免费开源可商用字体（如 Noto Sans SC / 思源黑体、Noto Serif SC / 思源宋体）。

---

## 致谢与灵感来源（Acknowledgements）

本项目为独立编写的开源代码，在架构设计、OOXML 视觉材质、配色算法与咨询级版式规范上受到以下优秀开源项目的启发，特此致谢：

- [GongRzhe/Office-PowerPoint-MCP-Server](https://github.com/GongRzhe/Office-PowerPoint-MCP-Server) — 启发了通过底层 OOXML 注入柔和阴影（`a:outerShdw`）、线性渐变（`a:gradFill`）与半透明材质的视觉增强方案
- [likaku/Mck-ppt-design-skill](https://github.com/likaku/Mck-ppt-design-skill) — 启发了麦肯锡咨询风行动标题（Action Title）、克制留白与结构化卡片排版体系
- [billLiao/PPT-Design-Skill](https://github.com/billLiao/PPT-Design-Skill) — 启发了杂志风 / 瑞士网格（Swiss Grid）字号阶梯与设计令牌思路
- [Ameyanagi/easypptx](https://github.com/Ameyanagi/easypptx) — 启发了网格化卡片与对称布局规范
- [KeMezz/brand-pptx](https://github.com/KeMezz/brand-pptx) — 启发了 `theme.json` 数据契约与安全修改底层 OOXML 的工程思路
- [op7418/guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill) — 启发了基于品牌/校徽主色进行明度与彩度安全收敛的配色策略
- [topbat/ai-ppt-generator](https://github.com/topbat/ai-ppt-generator) — 启发了内页 Logo 与页脚安全保护区的排版理念
- [scanny/python-pptx](https://github.com/scanny/python-pptx) — 强大的 Python PowerPoint 文档构建底层库
