"""
原生 OOXML 翻页转场与错峰动画引擎（v2.0）
严格遵循 ECMA-376 <p:sld> 子元素顺序（cSld -> clrMapOvr -> transition -> timing -> extLst），
确保 Microsoft PowerPoint / WPS 零弹窗丝滑打开：
- morph : Office 2019/365 平滑切换（带 <mc:AlternateContent> 自动降级为 fade，兼容旧版）
- fade  : 克制淡入淡出（经典高端发布会质感）
- push  : 平滑左推转场
- 可选正文元素错峰淡入动画（animate_elements=True 时启用，默认极简克制关闭）
"""

from __future__ import annotations

from typing import Any, Dict, List

from lxml import etree

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def _remove_existing_motion(sld_el: etree._Element) -> None:
    for tag in (f"{{{NS_P}}}transition", f"{{{NS_MC}}}AlternateContent", f"{{{NS_P}}}timing"):
        for old in sld_el.findall(tag):
            sld_el.remove(old)


def _insert_after_clrmap(sld_el: etree._Element, node: etree._Element) -> None:
    """严格按 cSld -> clrMapOvr -> transition -> timing -> extLst 顺序插入。"""
    ext_lst = sld_el.find(f"{{{NS_P}}}extLst")
    if ext_lst is not None:
        idx = list(sld_el).index(ext_lst)
        sld_el.insert(idx, node)
    else:
        sld_el.append(node)


def apply_slide_transition(slide: Any, kind: str = "fade", speed: str = "med") -> None:
    """为单张幻灯片注入原生 OOXML 翻页转场（morph / fade / push / none）。"""
    sld_el = slide._element
    # 移除旧转场节点
    for tag in (f"{{{NS_P}}}transition", f"{{{NS_MC}}}AlternateContent"):
        for old in sld_el.findall(tag):
            sld_el.remove(old)

    if not kind or kind == "none":
        return

    timing = sld_el.find(f"{{{NS_P}}}timing")
    ext_lst = sld_el.find(f"{{{NS_P}}}extLst")

    if kind == "morph":
        ac = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC})
        choice = etree.SubElement(ac, f"{{{NS_MC}}}Choice", Requires="p159", nsmap={"p159": NS_P159})
        tr_m = etree.SubElement(choice, f"{{{NS_P}}}transition", spd=speed)
        etree.SubElement(tr_m, f"{{{NS_P159}}}morph", option="byObject")
        fallback = etree.SubElement(ac, f"{{{NS_MC}}}Fallback")
        tr_f = etree.SubElement(fallback, f"{{{NS_P}}}transition", spd=speed)
        etree.SubElement(tr_f, f"{{{NS_P}}}fade")
        node = ac
    elif kind == "push":
        tr = etree.Element(f"{{{NS_P}}}transition", spd=speed)
        etree.SubElement(tr, f"{{{NS_P}}}push", dir="l")
        node = tr
    else:
        tr = etree.Element(f"{{{NS_P}}}transition", spd=speed)
        etree.SubElement(tr, f"{{{NS_P}}}fade")
        node = tr

    if timing is not None:
        sld_el.insert(list(sld_el).index(timing), node)
    elif ext_lst is not None:
        sld_el.insert(list(sld_el).index(ext_lst), node)
    else:
        sld_el.append(node)


def apply_staggered_fade_in(slide: Any, max_targets: int = 6, stagger_ms: int = 160, dur_ms: int = 380) -> None:
    """
    为当前页面的核心非背景元素注入克制的错峰淡入动画（点击或随页自动错峰进入）。
    仅选择面积适中的主要内容元素，避免背景大图闪烁。
    """
    sld_el = slide._element
    for old in sld_el.findall(f"{{{NS_P}}}timing"):
        sld_el.remove(old)

    # 筛选合适的目标形状 spid（排除全屏背景图）
    target_ids: List[str] = []
    for sh in slide.shapes:
        try:
            w_in = sh.width / 914400.0
            h_in = sh.height / 914400.0
            if w_in >= 12.5 and h_in >= 6.8:
                continue  # 跳过全出血背景图
            if w_in < 0.35 and h_in < 0.35:
                continue  # 跳过极细装饰线
            target_ids.append(str(sh.shape_id))
        except Exception:
            continue
        if len(target_ids) >= max_targets:
            break

    if not target_ids:
        return

    timing = etree.Element(f"{{{NS_P}}}timing")
    tn_lst = etree.SubElement(timing, f"{{{NS_P}}}tnLst")
    par_root = etree.SubElement(tn_lst, f"{{{NS_P}}}par")
    c_tn_root = etree.SubElement(par_root, f"{{{NS_P}}}cTn", id="1", dur="indefinite", restart="never", nodeType="tmRoot")
    child_root = etree.SubElement(c_tn_root, f"{{{NS_P}}}childTnLst")

    seq = etree.SubElement(child_root, f"{{{NS_P}}}seq", concurrent="1", nextAc="seek")
    c_tn_seq = etree.SubElement(seq, f"{{{NS_P}}}cTn", id="2", dur="indefinite", nodeType="mainSeq")
    child_seq = etree.SubElement(c_tn_seq, f"{{{NS_P}}}childTnLst")

    ctn_id = 3
    for idx, spid in enumerate(target_ids):
        par_click = etree.SubElement(child_seq, f"{{{NS_P}}}par")
        ctn_click = etree.SubElement(par_click, f"{{{NS_P}}}cTn", id=str(ctn_id), fill="hold")
        ctn_id += 1
        st_cond = etree.SubElement(ctn_click, f"{{{NS_P}}}stCondLst")
        etree.SubElement(st_cond, f"{{{NS_P}}}cond", delay=str(idx * stagger_ms))
        child_click = etree.SubElement(ctn_click, f"{{{NS_P}}}childTnLst")

        par_eff = etree.SubElement(child_click, f"{{{NS_P}}}par")
        ctn_eff = etree.SubElement(
            par_eff,
            f"{{{NS_P}}}cTn",
            id=str(ctn_id),
            presetID="10",
            presetClass="entr",
            presetSubtype="0",
            fill="hold",
            nodeType="withEffect" if idx > 0 else "afterEffect",
        )
        ctn_id += 1
        st_eff = etree.SubElement(ctn_eff, f"{{{NS_P}}}stCondLst")
        etree.SubElement(st_eff, f"{{{NS_P}}}cond", delay="0")
        child_eff = etree.SubElement(ctn_eff, f"{{{NS_P}}}childTnLst")

        # 设为可见
        set_el = etree.SubElement(child_eff, f"{{{NS_P}}}set")
        c_bhvr_set = etree.SubElement(set_el, f"{{{NS_P}}}cBhvr")
        ctn_set = etree.SubElement(c_bhvr_set, f"{{{NS_P}}}cTn", id=str(ctn_id), dur="1", fill="hold")
        ctn_id += 1
        st_set = etree.SubElement(ctn_set, f"{{{NS_P}}}stCondLst")
        etree.SubElement(st_set, f"{{{NS_P}}}cond", delay="0")
        tgt_set = etree.SubElement(c_bhvr_set, f"{{{NS_P}}}tgtEl")
        etree.SubElement(tgt_set, f"{{{NS_P}}}spTgt", spid=spid)
        attr_lst = etree.SubElement(c_bhvr_set, f"{{{NS_P}}}attrNameLst")
        attr_n = etree.SubElement(attr_lst, f"{{{NS_P}}}attrName")
        attr_n.text = "style.visibility"
        to_el = etree.SubElement(set_el, f"{{{NS_P}}}to")
        etree.SubElement(to_el, f"{{{NS_P}}}strVal", val="visible")

        # 淡入效果
        anim_eff = etree.SubElement(child_eff, f"{{{NS_P}}}animEffect", transition="in", filter="fade")
        c_bhvr_ae = etree.SubElement(anim_eff, f"{{{NS_P}}}cBhvr")
        etree.SubElement(c_bhvr_ae, f"{{{NS_P}}}cTn", id=str(ctn_id), dur=str(dur_ms))
        ctn_id += 1
        tgt_ae = etree.SubElement(c_bhvr_ae, f"{{{NS_P}}}tgtEl")
        etree.SubElement(tgt_ae, f"{{{NS_P}}}spTgt", spid=spid)

    _insert_after_clrmap(sld_el, timing)


def apply_deck_motion(prs: Any, motion_cfg: Dict[str, Any]) -> None:
    """
    为整套演示文稿注入预设动态感：
    - enabled (bool, 默认 True)
    - transition (str: 'morph' | 'fade' | 'push' | 'none', 默认 'morph')
    - animate_elements (bool, 默认 False — 极简克制，仅当显式开启时为正文页注入错峰淡入)
    """
    if not motion_cfg.get("enabled", True):
        return
    transition = motion_cfg.get("transition", "morph")
    animate_elements = bool(motion_cfg.get("animate_elements", False))

    slides = list(prs.slides)
    for idx, slide in enumerate(slides):
        if idx == 0:
            # 封面页用克制淡入
            apply_slide_transition(slide, kind="none" if transition == "none" else "fade", speed="med")
        else:
            apply_slide_transition(slide, kind=transition, speed="med")
            if animate_elements and idx < len(slides) - 1:
                apply_staggered_fade_in(slide)
