---
name: ppt-template-skill
description: >-
  Generate customized PowerPoint (.pptx) master templates tailored to a specific
  university, government agency, or organization. Automatically researches the
  organization's visual identity, derives harmonious theme colors from official VI,
  logo, or domain rules, processes landmark photography with overlays, and builds
  an editable .pptx template via deterministic Python scripts.
---

# ppt-template-skill

## Core Visual & Color Rules（核心视觉铁律，执行前必读）

以下 5 条为本 Skill 的最高优先级硬性规范，任何生成任务都必须严格遵守：

1. **严格遵循 60-30-10 配色法则 + 禁止一切突兀色彩振动（Chromostereopsis）**：
   - 全篇 60% 使用高呼吸感中性画布，30% 使用同类色阶主/副色，仅 10% 使用**精选高级搭配白名单**中的克制点缀色（深蓝→雅致香槟金、政务红→沉稳古铜金、生态绿→温润琥珀、学术紫→香槟金）；
   - **严禁**高饱和的**红配蓝、红配绿、蓝配橙、绿配紫、黄配紫、红配青**直接叠加或大面积相邻；照片与深色背景上的文字/大号编号必须使用纯白（`#FFFFFF`）、浅冰白（`#E2E8F0`）或柔和浅灰（`#CBD5E1`）。
2. **校徽与校名智能和谐变色（不单调、不冲突）**：
   - 暗黑皮肤（`tech_dark`）下，单色校徽与书法校名自动重染为纯白（`#FFFFFF`）；
   - 亮色皮肤下，若**校徽原色与主题主色为邻近和谐色（色相差 `<= 95°`，如蓝校徽 + 绿主题）**，则**保留校徽与书法校名原色**，形成高级丰富的双色层次；仅当两者色相差 `> 95°`（如蓝校徽 + 政务红）可能突兀时，才自动重染为当前主题主色。所有校徽必须自动泛洪去背紧致裁剪，绝不加多余白框。
3. **正文模块边界必须清晰可辨**：所有正文与逻辑图示模块必须具备与画布形成细腻反差的面板底色 + 清晰 `0.85pt` 边界线 + 顶部主题细色条，确保亮色/暗黑/政务皮肤下分区一目了然。
4. **建筑主体右移 + 本部精准匹配 + 多图不重复**：背景建筑自动检测重心并右移至 70% 视觉焦点区，左侧文字锁定在纯净羽化安全区内；严禁混入附属医院/附中/地铁站等非本部图片；封面、各章节页、封底必须使用互不重复的风景照。
5. **开放联想机构灵魂符号底纹（Signature Cultural Motif，不局限于固定预设）**：
   - 调研目标机构、学院或汇报主题时，**主动联想其最具代表性的文化意象/学科灵魂符号**，严禁千篇一律：
     * 例如：高校代表性校花/地标意象、航天→火箭与星球轨道、生科/医学→DNA 双螺旋、海洋/生态→海浪与珊瑚、农林→麦穗与叶脉、建筑→拱桥与斗拱、法学→正义天平、音乐→五线谱、计算机/AI→精密网格节点等。
   - **优先高质量线稿创作（禁止用简陋多边形硬画具象物体）**：对于具象灵魂符号（如代表花卉、火箭星球、麦穗、建筑斗拱等），**优先调用生图工具（`image-generator`，提示词要求「纯白底极简单色钢笔线稿、无文字无阴影」）或开源 SVG 矢量库**生成 `./workspace/<org_slug>/custom_motif.png`，并填入 `assets.custom_motif_path`；引擎会自动精确去除白底、按当前主题色重染、以清晰雅致的 `13%` 透明度等比锁死在母版左下角！
6. **所有文字必须通过自动 QA 门禁**：每次生成后必须运行 `scripts/qa_checker.py`，自动校验 WCAG 对比度、防色彩振动撞色、安全区越界与母版完整性，全部 `[PASS]` 方可交付。

---

当用户要求为某个**学校、科研院所、政府单位或企业**生成专属 PPT 模板时，严格按照以下 5 步标准工作流（SOP）执行。

## Step 1: 机构背景与视觉规范调研

1. 明确用户的目标机构名称（`org_name`）、英文名/简称（`org_name_en`）、二级学院/部门（`sub_org_name`，如有）、**汇报场景**（`scenario`：`defense` 毕业答辩 / `work_report` 工作汇报 / `grant` 科研立项 / `general` 通用）、**具体汇报主题**（`topic`）、**角落文化纹样底纹**（`motif`）以及 **5 大并列视觉风格**（`style`）：
   - `academic`（象牙白学术杂志风，17页全功能母版）
   - `tech_dark`（深空暗黑科技风，17页全功能母版）
   - `formal_gov`（庄重政务红金风，17页全功能母版）
   - `eco_fresh`（自然清新画册风，17页全功能母版）
   - `cinematic`（**电影级全出血画册风**，10页大片构图，支持 `cinematic_tone`: `auto` 随主色 / `obsidian` 曜石黑 / `navy` 深海蓝 / `forest` 幽林绿 / `crimson` 暗绛红 / `ivory` 亮白画册风）
2. 若用户已提供本地校徽、院徽（`secondary_logo_path`）或校园/单位照片，**优先使用用户本地素材**。
3. 若需要联网调研，依次检索：
   - 官方视觉形象识别系统（VI）标准色（如校徽标准色 Hex/RGB）。
   - **官方校训或单位核心理念口号**（`motto`，例如目标高校的官方校训或单位使命标语）。
   - 机构标志性建筑或代表性景观名称（例如图书馆、主楼、校门、生态湿地等）。

## Step 2: 合规素材搜集与视觉初筛（硬性门禁）

1. **版权优先原则**：
   - 优先检索机构官网公开视觉素材、Wikimedia Commons、Unsplash、Pexels、Pixabay 等开放许可图源。
   - **严禁**下载带商业图库水印（视觉中国、摄图网等）的图片，**严禁**尝试去除水印。
2. **主体严格一致性门禁（Entity Precision Gate）**：
   - 检索图片必须**严格限定在目标机构本部**（例如高校仅允许本部校园建筑、校门、湖泊、主楼、图书馆等）。
   - **严禁混入**附属医院（Affiliated Hospital / TFAH 等缩写）、附属中学、校友会、周边地铁站（Metro Station）或名称相近的其他机构照片！
3. **多图不重复与质量门禁**：
   - 校徽（`logo_path`）：优先公开透明底 PNG 或矢量转换图；即使为白底 JPG，脚本也会自动泛洪去背并紧致裁剪（绝不加多余白框）。
   - 官方校名标准字（`wordmark_path`）或标准横向组合（`lockup_path`）：**针对高校及大型机构，优先检索公开的书法体校名标准字 / 校徽校名横向组合图**；若官网图是深底白字，调用 `image_processor.extract_colored_wordmark()` 自动转为纯透明底+主色书法字。
   - **随风格皮肤自适应变色**：引擎会自动识别单色校徽与书法校名——在 `tech_dark` 暗黑风下自动重染为纯白，在 `formal_gov`/`eco_fresh` 等不同主题色皮肤下自动跟随当前主题主色（多彩院徽在暗黑风下自动加微光圆衬保护清晰度）。
   - 地标风景照（`landmark_paths`）：**至少搜集 4 张互不相同的高清横版照片**（宽 > 高，分辨率不低于 `1280x720`），分别分配给「封面、第一章、第二章、致谢封底」，确保全程视觉不单调、绝不撞图。
4. **逐图多模态视觉核验（强制）**：
   - 下载到 `./workspace/<org_slug>/` 后，**每一张**拟写入 `theme_config.json` 的图片都必须通过 `read_file` 亲眼核验：确认（a）确属目标机构本部，（b）无水印、无大片杂乱车辆/路人遮挡，（c）建筑主体清晰、适合右侧构图。未核验通过的图片必须剔除并重选！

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

## Step 5: 强制自动化质检与视觉闭环（不可跳过）

生成 `.pptx` 后，**必须**运行自动化质量门禁脚本：
```bash
python scripts/qa_checker.py --pptx <output_path> --require-unique-bg
```
脚本会自动执行以下 4 项硬性检测：
1. **实际背景像素采样 WCAG 对比度检测**：逐页采样每个文本框正下方的背景色（含羽化照片区域），拦截一切“深底黑字”“浅底白字”或深蓝撞大红等可读性缺陷；
2. **安全区边界检测**：校验封面与章节页的文字框右边界，防止文字越界冲入右侧建筑主体；
3. **母版完整性检测**：确认 11 套原生 `Slide Layouts`（含 3 套不同风景章节页、5 套正文页）全部写入成功；
4. **多图 MD5 防撞图检测**：确认封面、第一章、第二章、封底的背景图 100% 互不重复。

若 `qa_checker.py` 返回任何 `[FAIL]`，Agent 必须根据诊断输出自动调整配色、文字换行宽度或替换重复图片后重跑，**直到全部 `[PASS]` 才允许交付给用户**。

（可选增强）若系统已安装 LibreOffice，还可运行 `python scripts/preview_render.py --pptx <output_path> --out ./workspace/<org_slug>/preview` 导出每页 PNG 做最终多模态人工复核。
