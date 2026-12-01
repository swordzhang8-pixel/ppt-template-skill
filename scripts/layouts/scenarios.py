"""
场景驱动文案与版式配置库（任务 4）
支持 4 种高频汇报场景：
- general     : 通用综合演示（默认）
- defense     : 学位毕业答辩（含答辩人论文成果、实验消融对比表、研究背景/方法/结果/展望）
- work_report : 年度工作总结与述职汇报
- grant       : 国家自然科学基金 / 科研项目立项申请
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import List, Tuple


@dataclass(frozen=True)
class ScenarioPack:
    name: str
    cover_title: str
    cover_subtitle: str
    cover_meta_prefix: str
    toc_items: List[Tuple[str, str, str]]
    sec1_title: str
    sec1_subtitle: str
    sec2_title: str
    sec2_subtitle: str
    team_slide_tag: str
    team_slide_title: str
    team_slide_subtitle: str
    team_cards: List[Tuple[str, str, str]]  # (大标题/姓名, 标签/职务, 说明)
    table_title: str
    table_data: List[List[str]]
    ending_subtitle: str


def get_scenario(scenario_name: str, topic: str = "") -> ScenarioPack:
    topic_suffix = f"：{topic}" if topic else ""

    if scenario_name == "defense":
        return ScenarioPack(
            name="defense",
            cover_title=f"学位论文答辩汇报\n{topic if topic else '核心机理研究与关键技术创新'}",
            cover_subtitle="硕士 / 博士学位论文答辩  ·  敬请各位答辩委员批评指正",
            cover_meta_prefix="答辩人：XXX   /   指导教师：XXX 教授",
            toc_items=[
                ("01", "研究背景与科学问题", "Research Background & Scientific Questions"),
                ("02", "核心方法与实验设计", "Methodology & Experimental Design"),
                ("03", "实验结果与消融分析", "Experimental Results & Ablation Study"),
                ("04", "研究结论与个人成果", "Conclusions & Academic Achievements"),
            ],
            sec1_title="第一章：研究背景与方法设计",
            sec1_subtitle="PART 01  ·  BACKGROUND & METHODOLOGY",
            sec2_title="第二章：实验验证与成果总结",
            sec2_subtitle="PART 02  ·  EXPERIMENTS & CONCLUSIONS",
            team_slide_tag="04 / 学术履历 · 攻读学位期间成果",
            team_slide_title=f"攻读学位期间代表性科研成果一览{topic_suffix}",
            team_slide_subtitle="已按学术答辩规范替换为「代表论文 / 发明专利 / 参与项目 / 获奖荣誉」四维展示",
            team_cards=[
                ("SCI 一区论文", "第一作者 · IF 9.8", "发表于国际权威期刊，系统揭示了核心作用机理并提出高效定量评估模型。"),
                ("核心期刊论文", "第一作者 · EI/CSCD", "围绕关键实验环节完成多场景实证验证，为后续工程应用奠定数据基础。"),
                ("发明专利 / 软著", "已授权 / 实质审查", "将论文核心算法与监测流程封装为可复用工具链，实现自动化分析部署。"),
                ("科研项目与荣誉", "国家重点研发参与", "深度参与国家级课题子任务，荣获国家奖学金及校级优秀毕业生称号。"),
            ],
            table_title=f"不同方法与消融实验核心指标对比表{topic_suffix}",
            table_data=[
                ["模型 / 实验组别", "精确率 / 指标 A", "召回率 / 指标 B", "本文完整方法", "显著性提升分析"],
                ["传统基准方法", "78.4%", "76.2%", "94.6%", "+16.2% (p < 0.01)"],
                ["消融组 1（去除模块 A）", "85.1%", "83.8%", "94.6%", "验证模块 A 关键贡献"],
                ["消融组 2（去除模块 B）", "88.7%", "86.5%", "94.6%", "验证特征融合有效性"],
                ["多场景泛化测试", "81.0%", "79.5%", "92.3%", "跨区域鲁棒性领先"],
                ["综合计算效率", "1.0x", "1.4x", "3.2x", "推理耗时显著降低"],
            ],
            ending_subtitle="感谢各位答辩委员聆听 · 敬请批评指正",
        )

    if scenario_name == "work_report":
        return ScenarioPack(
            name="work_report",
            cover_title=f"年度工作总结与述职汇报\n{topic if topic else '提质增效 · 聚力攻坚'}",
            cover_subtitle="全面复盘年度重点任务完成情况与下一年度核心工作规划",
            cover_meta_prefix="述职人：XXX",
            toc_items=[
                ("01", "年度核心业绩与指标达成", "Annual Performance & KPI Review"),
                ("02", "重点项目攻坚与亮点复盘", "Key Projects & Highlights"),
                ("03", "现存短板与根因剖析", "Challenges & Root Cause Analysis"),
                ("04", "下年度重点工作与保障计划", "Next Year Roadmap & Action Plan"),
            ],
            sec1_title="第一章：年度业绩与重点亮点",
            sec1_subtitle="PART 01  ·  PERFORMANCE & KEY HIGHLIGHTS",
            sec2_title="第二章：问题复盘与来年规划",
            sec2_subtitle="PART 02  ·  REFLECTION & NEXT YEAR PLAN",
            team_slide_tag="04 / 团队建设 · 核心骨干风采",
            team_slide_title="部门核心团队协同攻坚，超额完成年度目标",
            team_slide_subtitle="展示业务条线负责人、攻坚小组骨干与跨部门协同支撑力量",
            team_cards=[
                ("张某某", "部门负责人", "统筹年度战略分解与跨部门资源协调，确保核心考核指标 100% 达成。"),
                ("李某某", "重点项目主管", "主导年度标杆项目落地，推动业务流程提效 3.2 倍并获年度优秀团队。"),
                ("王某某", "数据与运营骨干", "建立常态化数据看板与复盘机制，驱动关键转化指标连续 4 季度增长。"),
                ("赵某某", "质量与合规专员", "完善制度规范与风控审查闭环，保障全年零重大安全与合规事故。"),
            ],
            table_title="年度核心业务考核指标达成一览表",
            table_data=[
                ["考核维度", "年度目标值", "去年同期", "本年实际达成", "完成率与评价"],
                ["核心业务产出", "100 项", "82 项", "118 项", "118% 超额完成"],
                ["流程平均响应耗时", "≤ 24 小时", "36 小时", "8.5 小时", "提效超 60%"],
                ["服务/交付满意度", "≥ 92%", "89.5%", "97.2%", "创历史新高"],
                ["成本费用控制率", "≤ 100%", "103%", "94.5%", "降本增效显著"],
                ["年度综合考评", "良好", "良好", "优秀 (A+)", "建议作为标杆推广"],
            ],
            ending_subtitle="感谢各位领导与同事支持 · 敬请指导",
        )

    if scenario_name == "grant":
        return ScenarioPack(
            name="grant",
            cover_title=f"科研项目立项申请汇报\n{topic if topic else '关键科学问题与前沿技术攻关'}",
            cover_subtitle="聚焦国家重大需求与学科前沿 · 系统阐明立项依据与可行性方案",
            cover_meta_prefix="项目申请人：XXX",
            toc_items=[
                ("01", "立项依据与关键科学问题", "Rationale & Key Scientific Questions"),
                ("02", "研究内容与核心创新点", "Research Objectives & Innovations"),
                ("03", "技术路线与可行性分析", "Technical Roadmap & Feasibility"),
                ("04", "研究基础与预期考核指标", "Research Foundation & Deliverables"),
            ],
            sec1_title="第一章：立项依据与研究内容",
            sec1_subtitle="PART 01  ·  RATIONALE & OBJECTIVES",
            sec2_title="第二章：技术路线与研究基础",
            sec2_subtitle="PART 02  ·  ROADMAP & FOUNDATION",
            team_slide_tag="04 / 研究团队 · 课题组基础",
            team_slide_title="结构合理的高水平研究团队，具备扎实前期积累",
            team_slide_subtitle="涵盖项目负责人、核心骨干与青年科研人员的多学科协同梯队",
            team_cards=[
                ("张某某", "项目负责人 / 教授", "主持国家级基金 3 项，发表顶级期刊论文 35 篇，统筹总体方案设计。"),
                ("李某某", "子课题负责人", "深耕实验观测与机理建模，负责关键技术攻关与野外/平台实测验证。"),
                ("王某某", "核心成员 / 博后", "负责算法研发与多源数据融合分析，已发表高水平一作论文 6 篇。"),
                ("赵某某", "科研骨干 / 博士生", "承担样本采集、原型系统构建与标准化数据集整理维护工作。"),
            ],
            table_title="项目预期成果与年度考核指标对照表",
            table_data=[
                ["考核指标类别", "第一年度目标", "第二年度目标", "结题总目标", "验收交付形式"],
                ["高水平学术论文", "发表 2 篇", "发表 3 篇", "SCI 一区 ≥ 5 篇", "期刊正式发表/录用"],
                ["发明专利与软著", "申请 1 项", "申请 2 项", "授权 ≥ 3 项", "专利证书/软著登记"],
                ["核心数据集/模型", "完成初版构建", "多点试点验证", "开源发布 1 套", "公开代码与数据报告"],
                ["人才培养指标", "培养硕士 2 名", "培养博士 1 名", "硕博 ≥ 4 名", "学位论文与答辩记录"],
                ["示范应用推广", "方案论证", "1 处示范区", "≥ 2 处规模应用", "第三方应用证明"],
            ],
            ending_subtitle="感谢各位评审专家聆听 · 敬请质询指导",
        )

    # 默认 general 场景
    return ScenarioPack(
        name="general",
        cover_title=f"{topic}\n专题汇报与成果展示" if topic else "请输入演示文稿主标题\n年度工作总结与学术汇报",
        cover_subtitle="在此补充简洁精准的副标题、课题方向或汇报背景说明",
        cover_meta_prefix="汇报人：XXX",
        toc_items=[
            ("01", "项目背景与研究意义", "Background & Strategic Motivation"),
            ("02", "核心方案与逻辑模型", "Methodology & Analytical Models"),
            ("03", "量化成果与实验对比", "Key Results & Quantitative Data"),
            ("04", "总结展望与工作计划", "Conclusion & Future Roadmap"),
        ],
        sec1_title="第一章：项目背景与核心内容",
        sec1_subtitle="PART 01  ·  BACKGROUND & CORE CONTENT",
        sec2_title="第二章：逻辑模型与量化分析",
        sec2_subtitle="PART 02  ·  ANALYTICAL MODELS & DATA INSIGHTS",
        team_slide_tag="04 / 常规正文 · 团队与人物",
        team_slide_title="跨学科核心团队协同攻关，保障项目高水准交付",
        team_slide_subtitle="适用于课题组成员、答辩导师团、项目负责人及组织核心骨干介绍",
        team_cards=[
            ("张某某", "项目负责人 / 教授", "长期从事相关领域前沿研究，主持多项国家级重点项目，发表高水平论文 30 余篇。"),
            ("李某某", "技术架构师 / 副教授", "负责核心系统设计与算法攻关，主导多项成果转化落地并获省部级奖项。"),
            ("王某某", "核心研发 / 博士生", "深耕数据分析与可视化方向，负责实验验证、原型构建与全流程测试。"),
            ("赵某某", "业务协调 / 骨干成员", "负责跨部门沟通、试点调研与标准规范编写，保障项目按期高质量交付。"),
        ],
        table_title="关键方案与实验指标横向对比一览表",
        table_data=[
            ["对比维度 / 方案", "基准方案 A", "改进方案 B", "本项方案 (推荐)", "核心提升说明"],
            ["准确率 / 达标率", "82.4%", "89.1%", "96.8%", "+14.4% 显著领先"],
            ["单次处理耗时", "45 分钟", "18 分钟", "3.2 分钟", "效率提升超 10 倍"],
            ["视觉规范一致性", "一般（人工差异大）", "良好", "极高（自动锁定 VI）", "零排版偏移误差"],
            ["二次编辑扩展性", "低（静态图片）", "中", "高（原生 OOXML）", "支持图表与母版复用"],
            ["综合推荐评级", "★★☆☆☆", "★★★☆☆", "★★★★★", "建议全面推广应用"],
        ],
        ending_subtitle="感谢聆听 · 敬请各位专家批评指正",
    )
