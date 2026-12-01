---
name: ppt-template-skill
description: >-
  Generate customized PowerPoint (.pptx) master templates tailored to a specific
  university, government agency, or organization. Automatically researches the
  organization's visual identity, derives harmonious theme colors from official VI,
  logo, or domain rules, processes landmark photography with overlays, and builds
  an editable .pptx template via deterministic Python scripts.
---

# OrgPPT Template Generator Skill

当用户要求为某个**学校、科研院所、政府单位或企业**生成专属 PPT 模板时，严格按照以下 5 步标准工作流（SOP）执行。

## Step 1: 机构背景与视觉规范调研

1. 明确用户的目标机构名称（`org_name`）、英文名/简称（`org_name_en`）、机构性质（`org_type`）与期望风格（`style`）。
2. 若用户已提供本地校徽或校园/单位照片，**优先使用用户本地素材**。
3. 若需要联网调研，依次检索：
   - 官方视觉形象识别系统（VI）标准色（如校徽标准色 Hex/RGB）。
   - 机构标志性建筑或代表性景观名称（例如图书馆、主楼、校门、生态湿地等）。

## Step 2: 合规素材搜集与视觉初筛

1. **版权优先原则**：
   - 优先检索机构官网公开视觉素材、Wikimedia Commons、Unsplash、Pexels、Pixabay 等开放许可图源。
   - **严禁**下载带商业图库水印（视觉中国、摄图网等）的图片，**严禁**尝试去除水印。
2. **图片质量门禁**：
   - 校徽：优先透明底 PNG 或矢量转换图；若为白底 JPG，在配置中开启 `"logo_badge": true`。
   - 建筑/风景背景图：必须为**横版（宽 > 高）**，分辨率不低于 `1280x720`。
3. 下载素材到 `./workspace/<org_slug>/`（该目录已被 `.gitignore` 忽略），并用多模态视觉能力人工确认候选图无水印、构图干净。

## Step 3: 色彩决策与配置文件生成

按以下优先级确定主色调，并调用 `scripts/color_engine.py` 生成完整和谐色板（确保 WCAG 文字对比度达标）：
1. 官方 VI 标准色（`vi_official`）
2. 从校徽图像提取主色（`logo_extracted`）
3. 机构性质语义映射（`industry_rule`，如环保→生态绿、政务→正红、科技→深蓝）

将最终参数写入 `./workspace/<org_slug>/theme_config.json`，并确保符合 `schemas/theme_config.schema.json`。

## Step 4: 调用确定性脚本生成模板

执行底层渲染管道：
```bash
python scripts/ppt_builder.py --config ./workspace/<org_slug>/theme_config.json
```

## Step 5: 视觉自检闭环（可选，推荐）

若系统已安装 LibreOffice，运行预览脚本导出 PNG：
```bash
python scripts/preview_render.py --pptx <output_path> --out ./workspace/<org_slug>/preview
```
逐页检查渲染图，确认无以下缺陷：
- 文字与背景图撞色、对比度不足（若有，调高 `bg_overlay_opacity` 后重跑）
- Logo 变形、被裁切或白底突兀（若有，开启 `logo_badge`）
- 版式元素重叠
