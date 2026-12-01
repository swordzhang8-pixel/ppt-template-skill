# 空白母版骨架设计规范（分组 A 指南）

本目录用于存放手工制作的 **16:9 空白母版骨架（`.pptx`）**。

## 命名规范
- `academic.pptx` — 简约学术/高校风
- `formal.pptx` — 大气政务/机关风
- `modern.pptx` — 现代科技/企业风
- `eco_fresh.pptx` — 清新环保/自然风

## 建议包含的 8 个标准版式（Slide Layouts）
1. `0` — 封面页（Cover）
2. `1` — 目录页（TOC / Agenda）
3. `2` — 章节过渡页（Section Divider）
4. `3` — 标准正文页（Content - Single Column）
5. `4` — 双栏对比 / 图文混排页（Two-Column）
6. `5` — 数据 / 关键指标页（KPI & Chart）
7. `6` — 重点强调 / 金句页（Key Takeaway）
8. `7` — 致谢封底页（Ending）

## 占位元素命名约定（在 PowerPoint「选择窗格」中设置）
为方便 `scripts/ppt_builder.py` 精准替换，母版与版式中的占位图形请严格使用以下名称：
- `LOGO_PLACEHOLDER` — 校徽/单位 Logo 占位框
- `BG_COVER_LANDMARK` — 封面标志性建筑背景占位框
- `BG_SECTION_LANDMARK` — 章节页背景占位框

## 字体合规要求
严禁使用商业收费字体（如微软雅黑、方正等）。请统一使用开源可商用字体：
- 无衬线体：`Noto Sans SC`（思源黑体）
- 衬线体：`Noto Serif SC`（思源宋体）
