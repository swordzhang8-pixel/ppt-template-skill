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
2. **校徽与标志完整性保护 + 智能变色（不发黑、不丢细字、不强行去背）**：
   - **必须保留原始透明通道（PNG/SVG）**：下载或转换标志素材时严禁无脑转为不透明 JPG（极易导致透明区域发黑损坏）；每次处理后引擎自动运行 `inspect_logo_integrity()` 检查透明通道、发黑损坏、白底矩形残留与细字面积骤降。
   - **明确自动去背适用边界**：四边泛洪去背仅适合干净纯色外底；遇到**封闭内部区域、混合/渐变背景、低清压缩细小文字或本身已透明的 PNG** 时，应显式开启 `assets.skip_logo_bg_removal: true` 保留原图，避免脏边或损伤细字。
   - 暗黑皮肤下，单色校徽与书法校名自动镂空重染为纯白（`#FFFFFF`）；亮色皮肤下邻近和谐色（`<= 95°`）保留官方原色，超过 `95°` 才重染主色防撞色。
3. **正文模块边界必须清晰可辨**：所有正文与逻辑图示模块必须具备与画布形成细腻反差的面板底色 + 清晰 `0.85pt` 边界线 + 顶部主题细色条，确保亮色/暗黑/政务皮肤下分区一目了然。
4. **建筑主体右移 + 本部精准匹配 + 全套图片零重复铁律（Zero-Duplicate Imagery）**：
   - 背景建筑自动检测重心并右移至 70% 视觉焦点区，左侧文字锁定在纯净羽化安全区内；严禁混入附属医院/附中/地铁站等非本部图片；
   - **严禁在整套 PPT 模板中大面积复用同一张照片**：所有拟使用的照片必须经过 MD5 去重；标准 17 页模式封面、各章节页、画廊与封底互不重复（建议准备 **6~8 张**以上不同实景图）；电影画册风（`cinematic`，14 页共 16 个视觉槽位）**必须尽量采集 12~16 张不同景别与场景的高清实景图**（涵盖全景建筑、标志地标、局部特写、科研/业务现场、航拍、晨昏光影等），单页多图画廊（三联画/双图页）绝对禁止同页撞图。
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
   - `cinematic`（**电影级全出血画册风**，14 页大片构图 + 原生电影正文母版，按 `Ctrl+M` 新建自动套用对应主题正文页；支持 `cinematic_tone`: `auto` 随主色 / `obsidian` 曜石黑 / `navy` 深海蓝 / `forest` 幽林绿 / `crimson` 暗绛红 / `ivory` 亮白画册风）
2. 若用户已提供本地校徽、院徽（`secondary_logo_path`）或校园/单位照片，**优先使用用户本地素材**。
3. **外部参考模板换肤 / 风格迁移（Reference Template Rebranding，当用户提供外部 `.pptx` 时启用）**：
   - 若用户直接给出一个好看的本地 `.pptx` 或 GitHub 开源 PPT 模板并希望“在此基础或风格上改成目标机构模板”：
     * **默认模式（`reference_template.mode: "rebrand_inplace"`）**：保留原模板的全部精美版式、图表与矢量骨架，自动重写 `theme1.xml`、智能扫描并重染原模板硬编码品牌色簇为目标机构 VI 色（跳过黑白灰保护文字可读性），并在安全区注入去背且暗底自动镂空变白的机构校徽；同时同步导出 `0` 页 `clean_master.pptx` 与 `4×N` 缩略图墙。
     * **风格提取模式（`reference_template.mode: "style_extract"`）**：自动分析参考模板的明暗与色彩氛围，映射为内置风格后用本引擎全新生成 23 页/14 页专属机构真母版。
4. 若需要联网调研，依次检索：
   - 官方视觉形象识别系统（VI）标准色（如校徽标准色 Hex/RGB）。
   - **官方校训或单位核心理念口号**（`motto`，例如目标高校的官方校训或单位使命标语）。
   - 机构标志性建筑或代表性景观名称（例如图书馆、主楼、校门、生态湿地等）。

## Step 2: 极省 Token 三段式合规采图与视觉初筛（中国大陆 & 海外均免 VPN 开箱即用）

为避免多轮搜图与逐张看图消耗大量 Token 或因跨区网络受限卡死，严格按以下 **三段式漏斗** 获取素材：

1. **第一段 · 本地缓存 / 用户自有图优先（0 网络、0 Token）**：
   - 优先使用用户本地提供的校徽、院徽（`secondary_logo_path`）与实景照片；
   - 若 `./workspace/<org_slug>/photos/assets_manifest.json` 已存在且有已审核图片，直接复用本地缓存，**0 次联网检索**。
2. **第二段 · 全球免 VPN 自动路由脚本批量抓图 +「1 张联系表」集中核验（省 80%+ Token）**：
   - **禁止** LLM 手工多轮网页搜图并逐张调用 `read_file`！直接运行确定性采图脚本（默认 `--region auto`，**中国大陆免 VPN 与海外免 VPN 均自动适配**）：
     ```bash
     python scripts/fetch_assets.py --query "<目标机构名> 校园 建筑 风景" --out ./workspace/<org_slug>/photos --count 10 --region auto
     ```
   - 脚本在 `auto` 模式下自动路由 `cn.bing.com`（中国大陆免 VPN 直连）↔ `www.bing.com` + Wikimedia Commons（海外免 VPN 直连，均带短超时秒降级绝不阻塞），也可显式指定 `--region cn` 或 `--region global`；并在本地自动过滤商业水印图库域名（`vcg / veer / nipic / 58pic / shutterstock / getty`）、过滤非本部黑名单词（`附属医院 / hospital / 附中 / 地铁 / metro / 地图 / 海报`）、过滤低清图并执行 MD5 去重，最后拼成 **1 张带编号的 `contact_sheet.png`**。
   - **仅调用 1 次 `read_file` 查看 `contact_sheet.png`**，一次性完成实体一致性（确属本部、无水印）与色调协调核验，再用 `--select 1,3,5,7` 固化写入缓存清单！
3. **第三段 · 1 轮熔断 + AI 氛围图兜底（绝不死磕搜图）**：
   - 若脚本 1 轮抓到的合规高清图不足 **4–6 张**（触发 `[FUSE TRIGGERED]`），**立即熔断停止联网搜索**，绝不浪费 Token：
     * 优先询问用户是否提供本地照片；
     * 或直接调用 `image-generator` 按当前主题色 / `cinematic_tone` 与机构学科灵魂生成 **2–4 张无文字、无水印、色调 100% 统一** 的氛围摄影大片补位。
4. **品牌徽章与素材质量底线**：
   - 校徽（`logo_path`）与官方书法校名（`wordmark_path` / `lockup_path`）：引擎自动泛洪去背紧致裁剪，并按皮肤自适应变色（暗黑风纯白、亮色风和谐保留原色或防撞色重染）。
   - **宁缺毋滥（主体精准 + 色调统一不可妥协）**：标准 23 页模式准备 **8 张**精品不重复实景图（封面、章节 A/B/C、封底各 1 张不重复，内页由 SVG 矢量图示撑起高级感）；电影画册风（`cinematic`）优先准备 **8–16 张**（或 4–6 张地标照 + 2–4 张同色调氛围图），单页三联画/双图画廊严禁同页重复。

## Step 3: 色彩决策与配置文件生成

按以下优先级确定主色调，并调用 `scripts/color_engine.py` 生成完整和谐色板（确保 WCAG 文字对比度达标）：
1. 官方 VI 标准色（`vi_official`）
2. 从校徽图像提取主色（`logo_extracted`）
3. 机构性质语义映射（`industry_rule`，如环保→生态绿、政务→正红、科技→深蓝）

将最终参数写入 `./workspace/<org_slug>/theme_config.json`，并确保符合 `schemas/theme_config.schema.json`。

## Step 4: 调用确定性脚本生成模板（v2.0 四大核心引擎联动）

执行底层渲染管道：
```bash
python scripts/ppt_builder.py --config ./workspace/<org_slug>/theme_config.json
```
引擎将一次自动完成 4 大高级交付：
1. **咨询级 SVG 矢量图示编译（`scripts/svg_to_pptx.py` + `templates/svg_diagrams/`）**：自动将漏斗图、甘特图、四层系统架构图、因果鱼骨图、三阶段战略路线图、四维环图等带 `{{primary}}` / `{{accent}}` 占位符的 SVG 原型实时注入机构色板，编译为 100% 原生可编辑 PowerPoint 矢量形状（标准风格自动扩展至 23+ 页，后续只需往 `templates/svg_diagrams/` 新增 `.svg` 即可无限扩充至 30–50 页）。
2. **出厂预设动态感（`scripts/pptx_motion.py`）**：默认在封面 → 目录 → 章节/正文页注入克制平滑的 **Morph** 翻页转场（内置 `<mc:AlternateContent>` 自动降级 `fade` 兼容旧版 PowerPoint/WPS），并支持通过 `motion.animate_elements: true` 可选开启正文元素错峰淡入动画。
3. **人机通用双生态模板包（`scripts/brand_pack_exporter.py`，完美搭配 `ppt-master`）**：除生成人类可编辑的真母版 `.pptx` 外，同步产出单目录自包含的 `<output_stem>_brand_pack/`（含 **0 页纯净空母版 `clean_master.pptx`**、去背透明品牌资产 `assets/`、`brand.json`、`style.json` 含 `svg_palette` 与内容安全区坐标、`layouts.json` 含 `semantic_layout_map` 速查表、`AGENT_PROMPT.md` 含防暗黑隐身字与完稿动效/QA 闭环指南），可直接作为底层品牌模板包交给 **`ppt-master`** 或任意 AI 写稿 Agent 生成完整内容 PPT，零删页风险、开箱即用。
4. **4×N 全景缩略图总览墙（`scripts/thumbnail_wall.py`）**：自动输出 `<output_stem>_overview.png` 全页缩略图总览墙，便于快速验收预览与展示。

## Step 5: 强制自动化质检与视觉终检闭环（技术门禁 + 视觉复核缺一不可）

生成 `.pptx` 后，**必须**运行自动化质量门禁脚本：
```bash
python scripts/qa_checker.py --pptx <output_path> --require-unique-bg
```
脚本会自动执行以下 8 项硬性技术检测：
1. **实际背景像素采样 WCAG 对比度检测**；
2. **安全区边界检测**；
3. **自适应模式母版完整性检测**（自动识别 `standard` / `cinematic` / `rebrand` 模式）；
4. **建筑实景背景存在性 + 多图 MD5 防撞图检测**（`--require-unique-bg` / `--require-bg-photo` 会拦截无建筑背景的纯色空壳与重复背景图）；
5. **元素碰撞 / 文本框重叠检测（Collision Gate）**；
6. **OpenXML 局部结构检测**（校验 `<a:lstStyle>` 递增顺序与整数 `sz`）；
7. **校徽/标志视觉健康检测（LogoHealth）**：自动拦截疑似透明转黑底发黑损坏与四角残留白底矩形。

> **重要边界声明**：`qa_checker.py` 的 `[PASS]` **仅代表自动技术门禁通过，不能替代人工/多模态视觉终检**！交付前仍需核验标志细字与英文是否残缺、镂空/内部背景是否干净、建筑主体构图是否美观（可通过 `preview_render.py` 或 PowerPoint 打开复核）。

（可选增强）若系统已安装 LibreOffice，还可运行 `python scripts/preview_render.py --pptx <output_path> --out ./workspace/<org_slug>/preview` 导出每页 PNG 做最终多模态人工复核。

## Updated validation contract

- Preserve transparent logo source files as PNG. Never convert a logo/wordmark/lockup to JPEG.
- `assets.skip_logo_bg_removal=true` preserves original alpha and colors for primary/secondary logos, wordmarks and lockups, including rebrand mode.
- Downloaded images are candidates. Only `--select` marks them reviewed. Reuse a cache only for its matching institution/query.
- Plan eight unique source photos for standard photo templates and sixteen for cinematic photo templates. A strict QA failure for insufficient unique sources requires more assets or an explicitly agreed reduced-photo draft.
- Supply `report_date`, `contact_email` and `website` only when known. Do not invent contact details.
- Inspect `semantic_layout_map` for null entries on foreign templates. Use each layout's master index and local layout index.
- Technical QA cannot replace visual review. A geometry-only overview is not proof of logo integrity or rendered text quality. Review a real render or PowerPoint output before claiming visual acceptance.
- The XML gate performs bounded structural checks. It does not certify complete ECMA-376 schema compliance.
