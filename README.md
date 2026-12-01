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
│   ├── image_processor.py        # 【图像组】16:9裁切、渐变蒙版、校徽去底/徽章化
│   ├── ppt_builder.py            # 【引擎组】修改 theme1.xml 与母版/版式元素注入
│   └── preview_render.py         # 【质检组】LibreOffice 转 PNG 供视觉验收
└── tests/
    └── mock_data/                # 虚构单位测试配置 (用于离线单测)
```

---

## 分阶段开发路线图（Roadmap）

- [ ] **阶段 1：地基搭建与离线原型**
  - [ ] 分组 A：设计 1~2 套 16:9 空白母版骨架（开源字体：思源黑体 / 思源宋体）
  - [ ] 分组 B：实现 `ppt_builder.py` 的 `theme1.xml` 动态换色与母版占位替换
- [ ] **阶段 2：视觉美化与色彩自动化**
  - [ ] 分组 C：实现 `image_processor.py` 智能裁切、渐变蒙版与校徽徽章化处理
  - [ ] 分组 D：实现 `color_engine.py` 3 级配色决策与 WCAG 对比度校验
- [ ] **阶段 3：Agent Skill 编排与联网检索**
  - [ ] 分组 E：完善 `SKILL.md` 的检索、挑图与执行闭环
  - [ ] 分组 F：完善无官方素材时的降级兜底策略
- [ ] **阶段 4：视觉自检闭环与多风格扩展**
  - [ ] 分组 G：完成 `preview_render.py` 渲染预览与视觉自检循环
  - [ ] 分组 H：扩充简约学术、大气政务、现代科技、清新环保等多风格骨架

---

## 快速开始

```bash
# 1. 创建并激活虚拟环境
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1

# 2. 安装依赖
pip install -r requirements.txt

# 3. 使用虚构单位的 Mock 配置测试渲染引擎
python scripts/ppt_builder.py --config tests/mock_data/starlight_univ.json
```

---

## 免责声明（Disclaimer）

1. **纯工具定位**：本项目仅为 PPT 模板自动化排版与渲染工具，仓库本身**不内置、不存储也不分发**任何真实高校、政府机关或企业的校徽、商标及受版权保护的图片素材。
2. **素材合规要求**：用户在使用本工具通过网络检索或本地导入校徽、Logo 及建筑风景图片时，请确保仅用于个人学习、学术答辩或已获授权的内部汇报场景，并严格遵守对应机构的视觉形象（VI）使用规范及图片版权协议（推荐优先使用官方公开素材及 Wikimedia Commons / Unsplash 等开放许可图源）。
3. **字体合规**：本项目内置的空白母版骨架仅使用免费开源可商用字体（如 Noto Sans SC / 思源黑体、Noto Serif SC / 思源宋体）。

---

## 致谢与灵感来源（Acknowledgements）

本项目在架构设计与配色算法上受到以下优秀开源项目的启发，特此致谢：

- `KeMezz/brand-pptx` — JSON 配置与 OOXML 安全模板工作流思路
- `op7418/guizang-ppt-skill` — 基于品牌主色的明度与彩度收敛设计思路
- `topbat/ai-ppt-generator` — Logo 与页脚保护区安全校验理念
- `python-pptx` — 强大的 Python PowerPoint 操作库
