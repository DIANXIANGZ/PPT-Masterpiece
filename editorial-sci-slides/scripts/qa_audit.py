#!/usr/bin/env python3
"""
Stage 4 Gate A Evidence-Based Static, Lineage, Visibility & Data QA Auditor (`qa_audit.py`).

Preserves 100% backward compatibility with v1.1.0 (`T01–T07`) while adding:
  - Embedded PPTX media byte & EXIF+RGBA pixel lineage verification against `brief.user_assets`
  - Recursive visibility & nested `<p:grpSp>` coordinate transform (`off`/`ext`/`chOff`/`chExt`/`rot`/`flipH`/`flipV`)
    catching hidden shapes, hidden parent groups, off-canvas grouped/nested shapes, and complex-transform `PENDING`
  - Blueprint-driven per-slide visual completeness, `<a:srcRect>` normalized crop window (`0.0001` tol),
    expected/orphan/drift captions, and `min_detail_px` clarity check (`A01`)
  - Raw-data `data_check` value & unit verification against visible slide text/tables (`F03`/`A03`)
  - Provenance (`PROV_*`) and consecutive `comparison_group` unit-mismatch (`CMP_*`) `PENDING` items
"""

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from PIL import Image
import yaml
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

sys.path.insert(0, str(Path(__file__).resolve().parent))
from asset_lineage import (
    compare_image_to_file,
    exif_oriented_size,
    find_matching_registered_asset,
    resolve_asset_path as lineage_resolve_asset_path,
    src_rect_pct_to_normalized,
)

EMU_PER_INCH = 914400.0
CJK_FULLWIDTH_PUNCT = re.compile(r"[：，。；（）！？【】《》]")
PAGE_NUM_PADDED_RE = re.compile(r"^(\d{2})\s*/\s*(\d{2})$")
PAGE_NUM_SIMPLE_RE = re.compile(r"^\d{1,3}$")


@dataclass
class Finding:
    severity: str   # P0 | P1 | P2
    slide: int      # 0 for deck-level
    category: str
    message: str


@dataclass
class ACResult:
    ac_id: str
    rule: str
    check_type: str
    check: str
    expected: str
    actual: str
    evidence: str
    status: str     # PASS | FAIL | PENDING


def hex_to_rgb(h: str) -> tuple[int, int, int]:
    h = h.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def color_dist(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> int:
    return max(abs(c1[0] - c2[0]), abs(c1[1] - c2[1]), abs(c1[2] - c2[2]))


def box_overlap_ratio(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    area_a = max(1e-6, (ax2 - ax1) * (ay2 - ay1))
    area_b = max(1e-6, (bx2 - bx1) * (by2 - by1))
    return inter / min(area_a, area_b)


def count_zh_tokens(text: str) -> int:
    return len(re.findall(r"[\u4e00-\u9fff]", text)) + len(re.findall(r"[A-Za-z0-9]+", text))


def count_en_words(text: str) -> int:
    return len(re.findall(r"[A-Za-z0-9]+(?:'[A-Za-z]+)?", text))


def resolve_asset_path(raw: str, brief_dir: Path | None) -> Path:
    return lineage_resolve_asset_path(raw, brief_dir=brief_dir)


def get_picture_crop_pct(shp) -> tuple[float, float, float, float]:
    src_rect = shp._element.find(".//" + qn("a:srcRect"))
    if src_rect is None:
        return (0.0, 0.0, 0.0, 0.0)
    vals = []
    for attr in ("l", "t", "r", "b"):
        raw = src_rect.get(attr)
        vals.append(int(raw) / 1000.0 if raw is not None else 0.0)
    return tuple(vals)


def get_run_ea_font(run) -> str | None:
    rPr = run._r.rPr
    if rPr is not None:
        ea = rPr.find(qn("a:ea"))
        if ea is not None and ea.get("typeface"):
            return ea.get("typeface")
    return None


def _rect_contains(outer: tuple[float, float, float, float], inner: tuple[float, float, float, float], tol: float = 0.005) -> bool:
    ox, oy, ow, oh = outer
    ix, iy, iw, ih = inner
    return ix >= ox - tol and iy >= oy - tol and (ix + iw) <= (ox + ow + tol) and (iy + ih) <= (oy + oh + tol)


def is_element_hidden(el) -> bool:
    for nv_tag in ("p:nvPicPr", "p:nvSpPr", "p:nvGrpSpPr", "p:nvGraphicFramePr", "p:nvCxnSpPr"):
        nv = el.find(qn(nv_tag))
        if nv is not None:
            cNvPr = nv.find(qn("p:cNvPr"))
            if cNvPr is not None:
                if str(cNvPr.get("hidden") or "").strip().lower() in ("1", "true"):
                    return True
    return False


def parse_group_xfrm(grp_el) -> tuple[dict | None, str]:
    grp_sp_pr = grp_el.find(qn("p:grpSpPr"))
    xfrm = grp_sp_pr.find(qn("a:xfrm")) if grp_sp_pr is not None else None
    if xfrm is None:
        return None, "父组合缺少 `<a:xfrm>` 变换信息，无法确认页面坐标"
    rot = int(xfrm.get("rot") or 0)
    if rot % 21600000 != 0:
        return None, f"父组合存在旋转变换 (rot={rot})，无法按轴对齐矩形精确确认页面坐标"

    off = xfrm.find(qn("a:off"))
    ext = xfrm.find(qn("a:ext"))
    ch_off = xfrm.find(qn("a:chOff"))
    ch_ext = xfrm.find(qn("a:chExt"))
    if off is None or ext is None or ch_off is None or ch_ext is None:
        return None, "父组合缺少完整 off/ext/chOff/chExt 坐标参数，无法确认页面坐标"

    try:
        off_x, off_y = float(off.get("x")), float(off.get("y"))
        ext_cx, ext_cy = float(ext.get("cx")), float(ext.get("cy"))
        ch_x, ch_y = float(ch_off.get("x")), float(ch_off.get("y"))
        ch_cx, ch_cy = float(ch_ext.get("cx")), float(ch_ext.get("cy"))
    except (TypeError, ValueError):
        return None, "父组合变换参数非数值，无法确认页面坐标"

    if ch_cx <= 0 or ch_cy <= 0 or ext_cx < 0 or ext_cy < 0:
        return None, f"父组合变换尺寸异常 (ext={ext_cx}x{ext_cy}, chExt={ch_cx}x{ch_cy})"

    return {
        "off_x": off_x,
        "off_y": off_y,
        "ext_cx": ext_cx,
        "ext_cy": ext_cy,
        "ch_x": ch_x,
        "ch_y": ch_y,
        "ch_cx": ch_cx,
        "ch_cy": ch_cy,
        "flip_h": str(xfrm.get("flipH") or "").strip().lower() in ("1", "true"),
        "flip_v": str(xfrm.get("flipV") or "").strip().lower() in ("1", "true"),
    }, ""


def resolve_shape_slide_box_in(
    shp,
    group_xfrms: tuple[dict, ...],
    group_xfrm_issue: str,
) -> tuple[tuple[float, float, float, float] | None, str]:
    if group_xfrm_issue:
        return None, group_xfrm_issue
    sp_pr = shp._element.find(qn("p:spPr"))
    leaf_xfrm = sp_pr.find(qn("a:xfrm")) if sp_pr is not None else None
    if leaf_xfrm is not None:
        rot = int(leaf_xfrm.get("rot") or 0)
        if rot % 21600000 != 0:
            return None, f"对象存在旋转变换 (rot={rot})，无法按轴对齐矩形精确确认页面坐标"
    try:
        l, t, w, h = float(shp.left), float(shp.top), float(shp.width), float(shp.height)
    except Exception as exc:
        return None, f"无法读取对象几何坐标 ({exc})"

    for tx in reversed(group_xfrms):
        ch_x, ch_y, ch_cx, ch_cy = tx["ch_x"], tx["ch_y"], tx["ch_cx"], tx["ch_cy"]
        if tx["flip_h"]:
            l = ch_x + (ch_x + ch_cx - (l + w))
        if tx["flip_v"]:
            t = ch_y + (ch_y + ch_cy - (t + h))
        sx = tx["ext_cx"] / ch_cx
        sy = tx["ext_cy"] / ch_cy
        l = tx["off_x"] + (l - ch_x) * sx
        t = tx["off_y"] + (t - ch_y) * sy
        w = w * sx
        h = h * sy

    return (l / EMU_PER_INCH, t / EMU_PER_INCH, (l + w) / EMU_PER_INCH, (t + h) / EMU_PER_INCH), ""


def iter_shapes_with_visibility(
    shapes,
    parent_hidden: bool = False,
    parent_group_name: str | None = None,
    group_xfrms: tuple[dict, ...] = (),
    group_xfrm_issue: str = "",
):
    for shp in shapes:
        own_hidden = is_element_hidden(shp._element)
        eff_hidden = parent_hidden or own_hidden
        if parent_hidden:
            reason = f"所属组合 `{parent_group_name or 'Group'}` 被隐藏 (hidden=1)"
        elif own_hidden:
            reason = "对象自身被隐藏 (p:cNvPr hidden=1)"
        else:
            reason = ""

        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            grp_lbl = parent_group_name if parent_hidden else (shp.name or "Group")
            if group_xfrm_issue:
                next_xfrms, next_issue = group_xfrms, group_xfrm_issue
            else:
                tx, err = parse_group_xfrm(shp._element)
                if err:
                    next_xfrms, next_issue = group_xfrms, f"所属组合 `{shp.name or 'Group'}` {err}"
                else:
                    next_xfrms, next_issue = (*group_xfrms, tx), ""
            yield from iter_shapes_with_visibility(
                shp.shapes,
                parent_hidden=eff_hidden,
                parent_group_name=grp_lbl,
                group_xfrms=next_xfrms,
                group_xfrm_issue=next_issue,
            )
        else:
            slide_box_in, xfrm_issue = (None, "") if eff_hidden else resolve_shape_slide_box_in(shp, group_xfrms, group_xfrm_issue)
            yield shp, eff_hidden, reason, slide_box_in, xfrm_issue


def evaluate_acceptance_criteria(
    br: dict | None,
    bp: dict | None,
    prs: Presentation,
    slide_visible_paragraphs: dict[int, list[str]],
    slide_titles: dict[int, str],
    placed_assets: dict[str, list[dict]],
    placed_details: dict[str, list[dict]],
    untagged_pictures: list[dict],
    all_assets_by_id: dict[str, dict],
    brief_dir: Path | None,
    hidden_assets: dict[str, list[dict]] | None = None,
) -> list[ACResult]:
    results: list[ACResult] = []
    total_slides = len(prs.slides)

    if br and br.get("acceptance_criteria"):
        for ac in br["acceptance_criteria"]:
            cid = str(ac.get("id", "AC?"))
            rule = str(ac.get("rule", ""))
            ctype = str(ac.get("check_type", "manual"))
            chk = ac.get("check")
            exp = ac.get("expected")

            if ctype in ("manual", "visual"):
                results.append(
                    ACResult(
                        ac_id=cid, rule=rule, check_type=ctype, check=str(chk or ctype),
                        expected=str(exp if exp is not None else "人工/视觉逐页确认"),
                        actual="待复核",
                        evidence="人工/视觉复核项，须逐页核验并记录结果后方可通过",
                        status="PENDING",
                    )
                )
                continue

            if not chk:
                results.append(
                    ACResult(
                        ac_id=cid, rule=rule, check_type=ctype, check="(未指定)",
                        expected="未提供结构化 expected", actual="未自动判定",
                        evidence=f"旧版纯文字规则未指定 check 字段，保留原文（{rule}），不从自然语言猜测通过条件，转人工核验",
                        status="PENDING",
                    )
                )
                continue

            chk_name = str(chk).strip()

            if chk_name == "slide_count":
                if isinstance(exp, bool) or not isinstance(exp, int) or exp <= 0:
                    results.append(
                        ACResult(cid, rule, ctype, chk_name, str(exp), str(total_slides), "expected 不是正整数，无法自动判定，转人工核验", "PENDING")
                    )
                else:
                    ok = total_slides == exp
                    results.append(
                        ACResult(
                            ac_id=cid, rule=rule, check_type=ctype, check=chk_name,
                            expected=f"{exp} 页", actual=f"{total_slides} 页",
                            evidence=f"期望 {exp}，实际 {total_slides}，结果 {'PASS' if ok else 'FAIL'}",
                            status="PASS" if ok else "FAIL",
                        )
                    )
                continue

            if chk_name == "verbatim":
                targets: list[str] = []
                if isinstance(exp, str) and exp.strip():
                    targets = [exp.strip()]
                elif isinstance(exp, list):
                    targets = [str(x).strip() for x in exp if str(x).strip()]
                else:
                    targets = [str(x).strip() for x in (br.get("content_requirements") or {}).get("verbatim_phrases") or [] if str(x).strip()]

                if not targets:
                    results.append(ACResult(cid, rule, ctype, chk_name, "(空)", "无目标原句", "未提供期望原句列表，转人工核验", "PENDING"))
                    continue

                hits, misses = [], []
                for phrase in targets:
                    matched_pages = []
                    for s_idx in sorted(slide_visible_paragraphs.keys()):
                        paras = slide_visible_paragraphs[s_idx]
                        if any(phrase in p for p in paras) or (phrase in "\n".join(paras)):
                            matched_pages.append(f"第{s_idx:02d}页")
                    if matched_pages:
                        hits.append(f"「{phrase}」→{','.join(matched_pages)}")
                    else:
                        misses.append(f"「{phrase}」")

                ok = len(misses) == 0
                ev_parts = []
                if hits:
                    ev_parts.append("命中: " + "；".join(hits))
                if misses:
                    ev_parts.append("缺失原句: " + "、".join(misses))
                results.append(
                    ACResult(
                        ac_id=cid, rule=rule, check_type=ctype, check=chk_name,
                        expected=f"{len(targets)} 条原句", actual=f"命中 {len(hits)}/{len(targets)}",
                        evidence=" | ".join(ev_parts), status="PASS" if ok else "FAIL",
                    )
                )
                continue

            if chk_name == "outline_order":
                raw_outline = exp if isinstance(exp, list) and exp else (br.get("content_requirements") or {}).get("mandatory_outline") or []
                if not raw_outline:
                    results.append(ACResult(cid, rule, ctype, chk_name, "(空)", "无章节列表", "未指定期望章节顺序，转人工核验", "PENDING"))
                    continue

                sections = []
                for item in raw_outline:
                    if isinstance(item, dict):
                        sec_name = str(item.get("section", "")).strip()
                        kws = [str(k).strip() for k in (item.get("keywords") or [sec_name]) if str(k).strip()]
                    else:
                        sec_name = str(item).strip()
                        kws = [sec_name]
                    if sec_name:
                        sections.append((sec_name, kws))

                mappings, missing_secs = [], []
                for sec_name, kws in sections:
                    found_page = None
                    for s_idx in sorted(slide_titles.keys()):
                        if any(kw in slide_titles[s_idx] for kw in kws):
                            found_page = s_idx
                            break
                    mappings.append((sec_name, found_page))
                    if found_page is None:
                        missing_secs.append(sec_name)

                order_errors = []
                prev_sec, prev_page = None, -1
                for sec_name, pg in mappings:
                    if pg is not None:
                        if pg < prev_page:
                            order_errors.append(f"「{sec_name}」(第{pg:02d}页) 倒序早于「{prev_sec}」(第{prev_page:02d}页)")
                        prev_sec, prev_page = sec_name, pg

                ok = (len(missing_secs) == 0) and (len(order_errors) == 0)
                map_str = "，".join(f"{s}→{'第%02d页' % p if p else '缺失'}" for s, p in mappings)
                ev_parts = [f"映射: {map_str}"]
                if missing_secs:
                    ev_parts.append("缺失章节: " + "、".join(missing_secs))
                if order_errors:
                    ev_parts.append("章节倒序: " + "；".join(order_errors))
                results.append(
                    ACResult(
                        ac_id=cid, rule=rule, check_type=ctype, check=chk_name,
                        expected=" → ".join(s for s, _ in sections),
                        actual="顺序一致" if ok else ("缺章" if missing_secs else "倒序"),
                        evidence=" | ".join(ev_parts), status="PASS" if ok else "FAIL",
                    )
                )
                continue

            if chk_name == "required_assets":
                req_ids: list[str] = []
                if isinstance(exp, str) and exp.strip():
                    req_ids = [exp.strip()]
                elif isinstance(exp, list):
                    req_ids = [str(x).strip() for x in exp if str(x).strip()]
                else:
                    req_ids = [aid for aid, ua in all_assets_by_id.items() if ua.get("usage_rule") == "mandatory"]

                if not req_ids:
                    results.append(ACResult(cid, rule, ctype, chk_name, "(空)", "无必选素材", "未指定必选素材列表，转人工核验", "PENDING"))
                    continue

                ev_ok, ev_fail, ev_pend = [], [], []
                for aid in req_ids:
                    ua = all_assets_by_id.get(aid) or {}
                    crop_pol = ua.get("crop_policy", "preserve_full")
                    recs = placed_assets.get(aid) or []
                    hid_recs = (hidden_assets or {}).get(aid) or []
                    for hrec in hid_recs:
                        ev_fail.append(
                            f"{aid}@第{hrec['slide']:02d}页({hrec['shape_name']}): 不可见（{hrec['reason']}），不计入有效必选整图"
                        )
                    if not recs:
                        if hid_recs:
                            continue
                        if placed_details.get(aid):
                            ev_fail.append(
                                f"{aid}: 仅存在局部细节图（{', '.join(d['shape_name'] for d in placed_details[aid])}），缺失必选完整原图（局部图不可替代原图）"
                            )
                        elif untagged_pictures:
                            ev_pend.append(f"{aid}: 未找到标记对象 user_asset::{aid}（页面存在 {len(untagged_pictures)} 个未标源图片，无法确认来源，转人工）")
                        else:
                            ev_fail.append(f"{aid}: 缺失（成品中未置入）")
                        continue

                    for rec in recs:
                        s_num = rec["slide"]
                        sname = rec["shape_name"]
                        crop_vals = rec["crop_pct"]
                        cropped = any(abs(v) > 0.5 for v in crop_vals)
                        rend_ar = rec["rendered_ar"]
                        orig_ar = None
                        apath_raw = ua.get("path", "")
                        if apath_raw:
                            ap = resolve_asset_path(apath_raw, brief_dir)
                            if ap.exists():
                                ow, oh = exif_oriented_size(ap)
                                orig_ar = ow / max(1, oh)

                        issues = []
                        if crop_pol == "preserve_full":
                            if cropped:
                                issues.append(f"被裁切 srcRect={crop_vals}")
                            if orig_ar is not None:
                                err_pct = abs(rend_ar - orig_ar) / max(1e-6, orig_ar) * 100.0
                                if err_pct > 3.0:
                                    issues.append(f"宽高比畸变 {err_pct:.1f}% (原={orig_ar:.3f}, 现={rend_ar:.3f})")
                        l_f, t_f, r_f, b_f = [v / 100.0 for v in crop_vals]
                        vis_win = (l_f, t_f, max(0.0, 1.0 - l_f - r_f), max(0.0, 1.0 - t_f - b_f))
                        for pr in ua.get("protected_regions") or []:
                            prect = tuple(float(v) for v in pr.get("rect", [0, 0, 0, 0]))
                            if not _rect_contains(vis_win, prect):
                                issues.append(f"裁去保护区域 `{pr.get('label', 'scale_bar')}`")
                        if rec.get("transform_status") == "PENDING":
                            ev_pend.append(f"{aid}@第{s_num:02d}页({sname}): {rec.get('transform_note', '复杂变换无法自动确认画布坐标，转人工核验')}")
                            continue
                        if rec.get("media_status") == "FAIL":
                            issues.append(rec.get("media_note", "嵌入图片内容与登记原件不符"))
                        elif rec.get("media_status") == "PENDING":
                            ev_pend.append(f"{aid}@第{s_num:02d}页({sname}): {rec.get('media_note', '无法证实嵌入图片同源，转人工核验')}")
                            continue
                        if issues:
                            ev_fail.append(f"{aid}@第{s_num:02d}页({sname}): " + "；".join(issues))
                        else:
                            ar_note = f"纵横比={rend_ar:.3f}" if orig_ar is None else f"纵横比误差={abs(rend_ar - orig_ar) / orig_ar * 100:.1f}%"
                            ev_ok.append(f"{aid}@第{s_num:02d}页({sname}, {ar_note})")

                status = "FAIL" if ev_fail else ("PENDING" if ev_pend else "PASS")
                results.append(
                    ACResult(
                        ac_id=cid, rule=rule, check_type=ctype, check=chk_name,
                        expected=", ".join(req_ids),
                        actual=f"通过 {len(ev_ok)} / 失败 {len(ev_fail)} / 待核验 {len(ev_pend)}",
                        evidence=" | ".join(ev_ok + ev_fail + ev_pend),
                        status=status,
                    )
                )
                continue

            results.append(
                ACResult(
                    ac_id=cid, rule=rule, check_type=ctype, check=chk_name,
                    expected=str(exp if exp is not None else "-"),
                    actual="未知检查项",
                    evidence=f"不支持的检查项 `{chk_name}`，无法自动判定，不得自动通过，转人工核验",
                    status="PENDING",
                )
            )

    # Auto-append Provenance & Comparison-Group PENDING items
    for aid, ua in all_assets_by_id.items():
        if (aid in placed_assets or aid in placed_details) and ua.get("purpose") == "evidence":
            if not ua.get("source") or not ua.get("license"):
                results.append(
                    ACResult(
                        ac_id=f"PROV_{aid}",
                        rule=f"核验实拍/观测素材 {aid} 的来源与许可声明",
                        check_type="manual", check="provenance",
                        expected="source 与 license 非空", actual="缺失字段",
                        evidence=f"素材 {aid} 缺少 source 或 license 声明，无法自动确认授权与出处，转人工核验",
                        status="PENDING",
                    )
                )

    if bp and isinstance(bp.get("slides"), list):
        prev_cg = None
        for s in bp["slides"]:
            cg = s.get("comparison_group")
            if isinstance(prev_cg, dict) and isinstance(cg, dict) and prev_cg.get("id") and prev_cg.get("id") == cg.get("id"):
                if prev_cg.get("unit") != cg.get("unit") or prev_cg.get("axis_range") != cg.get("axis_range"):
                    results.append(
                        ACResult(
                            ac_id=f"CMP_S{s.get('slide_number')}",
                            rule=f"连续对比组 `{cg['id']}` 单位与坐标一致性核对",
                            check_type="manual", check="comparison_group",
                            expected=f"unit={prev_cg.get('unit')}, axis={prev_cg.get('axis_range')}",
                            actual=f"unit={cg.get('unit')}, axis={cg.get('axis_range')}",
                            evidence=f"第{s.get('slide_number'):02d}页与前页单位或坐标范围不一致，严禁未经说明直接比较或自动换算",
                            status="PENDING",
                        )
                    )
            prev_cg = cg

    return results


def audit_deck(
    pptx_path: Path,
    tokens: dict,
    blueprint: dict | None = None,
    brief: dict | None = None,
    template_profile: dict | None = None,
    brief_dir: Path | None = None,
) -> tuple[list[Finding], list[ACResult], dict]:
    findings: list[Finding] = []
    prs = Presentation(str(pptx_path))
    c = tokens["canvas"]
    limits = tokens["qa_limits"]
    chrome = tokens.get("chrome") or {"show_page_num": True, "page_num_format": "padded"}

    bp = blueprint.get("blueprint", blueprint) if blueprint else None
    br = brief.get("brief", brief) if brief else None

    exp_w_in = float(c["width_in"])
    exp_h_in = float(c["height_in"])
    if bp and isinstance((bp.get("deck_meta") or {}).get("canvas_cm"), list) and len(bp["deck_meta"]["canvas_cm"]) == 2:
        exp_w_in = float(bp["deck_meta"]["canvas_cm"][0]) / 2.54
        exp_h_in = float(bp["deck_meta"]["canvas_cm"][1]) / 2.54
    w_in = prs.slide_width / EMU_PER_INCH
    h_in = prs.slide_height / EMU_PER_INCH
    if abs(w_in - exp_w_in) > 0.05 or abs(h_in - exp_h_in) > 0.05:
        findings.append(
            Finding("P0", 0, "Canvas", f"Slide size is {w_in:.3f}x{h_in:.3f} in, expected {exp_w_in:.3f}x{exp_h_in:.3f} in.")
        )
    mode = (bp.get("deck_meta", {}).get("mode") if bp else None) or (br.get("mode") if br else "preset") or "preset"
    lang = (bp.get("deck_meta", {}).get("language") if bp else None) or (br.get("meta", {}).get("language") if br else "zh") or "zh"

    allowed_rgbs = [hex_to_rgb(v) for v in tokens["palette"].values() if isinstance(v, str) and v.startswith("#")]
    allowed_rgbs += [hex_to_rgb(v) for v in limits.get("allowed_extra_colors", []) if isinstance(v, str) and v.startswith("#")]
    tol = int(limits.get("color_tolerance_rgb", 18))

    enforced_fonts = set(limits.get("enforced_fonts") or [])
    if enforced_fonts:
        lang_key = "en" if lang == "en" else "zh"
        enforced_fonts.add(tokens["typography"][lang_key].get("kpi_font", "Georgia"))
        enforced_fonts.add(tokens["typography"][lang_key].get("footer_font", "Songti SC"))

    master_pzs = list((template_profile or {}).get("master_protected_zones") or [])
    layout_pzs_by_idx = {
        lay["index"]: (lay.get("protected_zones") or [])
        for lay in (template_profile or {}).get("slide_layouts") or []
    }

    mandatory_assets: dict[str, dict] = {}
    all_assets_by_id: dict[str, dict] = {}
    if br:
        for ua in br.get("user_assets") or []:
            if isinstance(ua, dict) and ua.get("asset_id"):
                all_assets_by_id[ua["asset_id"]] = ua
                if ua.get("usage_rule") == "mandatory":
                    mandatory_assets[ua["asset_id"]] = ua

    placed_assets: dict[str, list[dict]] = {}
    placed_details: dict[str, list[dict]] = {}
    hidden_assets: dict[str, list[dict]] = {}
    untagged_pictures: list[dict] = []
    slide_visible_paragraphs: dict[int, list[str]] = {}
    slide_titles: dict[int, str] = {}
    full_deck_text_chunks: list[str] = []
    extra_pending_acs: list[ACResult] = []
    seen_pending_ids: set[str] = set()

    def add_pending_ac(ac: ACResult):
        if ac.ac_id not in seen_pending_ids:
            seen_pending_ids.add(ac.ac_id)
            extra_pending_acs.append(ac)

    def verify_picture_media(shp, s_idx: int, aid: str, obj_label: str) -> tuple[str, str]:
        ua = all_assets_by_id.get(aid)
        if not ua:
            return "PASS", ""
        try:
            blob = shp.image.blob
        except Exception as exc:
            findings.append(
                Finding("P0", s_idx, "BrokenMediaLink", f"第 {s_idx:02d} 页 · {obj_label} 媒体关联损坏或无法读取 ({exc})。")
            )
            return "FAIL", "媒体关联损坏"

        reg_rel = str(ua.get("path") or "").strip()
        reg_path = resolve_asset_path(reg_rel, brief_dir)
        verdict, detail = compare_image_to_file(blob, reg_path)
        if verdict in ("EXACT_BYTES", "EXACT_PIXELS"):
            return "PASS", detail

        other_aid, _, other_rel = find_matching_registered_asset(blob, all_assets_by_id, brief_dir, exclude_aid=aid)
        if other_aid:
            msg = (
                f"第 {s_idx:02d} 页 · {obj_label}：期望 {aid}（{reg_rel}）；"
                f"实际嵌入内容与 {other_aid}（{other_rel}）一致；结果 FAIL。建议重新从 {aid} 生成。"
            )
            findings.append(Finding("P0", s_idx, "AssetSourceMismatch", msg))
            return "FAIL", msg

        safe_oid = re.sub(r"[^A-Za-z0-9_]+", "_", obj_label).strip("_") or aid
        note = (
            f"缺少登记原件（{reg_rel}），无法比对摘要证实与 {aid} 同源"
            if verdict == "MISSING_ORIGINAL"
            else f"嵌入图片与原件 {aid}（{reg_rel}）字节及像素均不一致（{detail}），可能经重编码或换图，无法证实同源"
        )
        add_pending_ac(
            ACResult(
                ac_id=f"SRC_S{s_idx}_{safe_oid}",
                rule=f"核验第 {s_idx:02d} 页 `{obj_label}` 嵌入图片与 `{aid}` 同源性",
                check_type="manual", check="media_lineage",
                expected=f"{aid} ({reg_rel})", actual="无法自动证实同源",
                evidence=f"第 {s_idx:02d} 页 · {obj_label}：{note}，严禁自动通过，转人工核验",
                status="PENDING",
            )
        )
        return "PENDING", note

    total_slides = len(prs.slides)
    stats = {
        "total_slides": total_slides,
        "checked_shapes": 0,
        "mode": mode,
        "blueprint_visual_audit": "已提供蓝图，按蓝图逐页核对视觉对象、裁切与数据" if bp else "未提供蓝图，仅执行静态检查，无法核对蓝图局部完整性",
    }
    forbid_details_tpl = bool((br.get("template_spec") or {}).get("forbid_detail_views", False)) if br else False

    for s_idx, slide in enumerate(prs.slides, 1):
        is_cover = s_idx == 1
        is_closing = s_idx == total_slides
        is_content = not is_cover and not is_closing
        slide_visible_paragraphs[s_idx] = []
        title_candidates: list[tuple[float, str]] = []
        slide_pictures: list[dict] = []
        slide_hidden_pictures: dict[str, list[dict]] = {}
        slide_captions: dict[str, tuple[str, str]] = {}
        slide_captions_by_name: dict[str, str] = {}

        slide_pzs = list(master_pzs)
        if bp and s_idx <= len(bp.get("slides") or []):
            tli = bp["slides"][s_idx - 1].get("template_layout_index")
            if tli in layout_pzs_by_idx:
                slide_pzs.extend(layout_pzs_by_idx[tli])

        text_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
        body_texts: list[str] = []
        found_page_num = False
        found_footer_left = False

        for shp, is_hidden, hidden_reason, slide_box_in, xfrm_issue in iter_shapes_with_visibility(slide.shapes):
            if shp.name == "__background__":
                continue
            stats["checked_shapes"] += 1

            if is_hidden:
                if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    hrec = {"slide": s_idx, "shape_name": shp.name, "reason": hidden_reason, "kind_flag": "hidden"}
                    slide_hidden_pictures.setdefault(shp.name, []).append(hrec)
                    if shp.name.startswith("user_asset::"):
                        hidden_assets.setdefault(shp.name.split("::")[1], []).append(hrec)
                continue

            has_complex_xfrm = bool(xfrm_issue or slide_box_in is None)
            if has_complex_xfrm:
                x1, y1 = shp.left / EMU_PER_INCH, shp.top / EMU_PER_INCH
                x2, y2 = x1 + shp.width / EMU_PER_INCH, y1 + shp.height / EMU_PER_INCH
                is_hairline = (shp.height / EMU_PER_INCH) < 0.06 or (shp.width / EMU_PER_INCH) < 0.06
                if shp.shape_type == MSO_SHAPE_TYPE.PICTURE and shp.name.startswith(("user_asset::", "detail::")):
                    safe_oid = re.sub(r"[^A-Za-z0-9_]+", "_", shp.name).strip("_") or "pic"
                    add_pending_ac(
                        ACResult(
                            ac_id=f"XFORM_S{s_idx}_{safe_oid}",
                            rule=f"核验第 {s_idx:02d} 页 `{shp.name}` 复杂变换后的画布可见性",
                            check_type="manual", check="transform_visibility",
                            expected="对象完整位于画布内且可见", actual="存在旋转或复杂组合变换",
                            evidence=f"第 {s_idx:02d} 页 `{shp.name}`：{xfrm_issue}，无法自动确认画布位置，转人工核验",
                            status="PENDING",
                        )
                    )
            else:
                x1, y1, x2, y2 = slide_box_in
                is_hairline = (y2 - y1) < 0.06 or (x2 - x1) < 0.06
                is_off = (
                    (x2 <= 0.001) or (x1 >= w_in - 0.001) or (y2 <= 0.001) or (y1 >= h_in - 0.001)
                    or (x2 <= x1) or (y2 <= y1)
                )
                if is_off:
                    off_reason = f"完全移出画布外（页面坐标 ({x1:.2f},{y1:.2f})-({x2:.2f},{y2:.2f}) in，画布 {w_in:.2f}x{h_in:.2f} in）"
                    if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                        hrec = {"slide": s_idx, "shape_name": shp.name, "reason": off_reason, "kind_flag": "offcanvas"}
                        slide_hidden_pictures.setdefault(shp.name, []).append(hrec)
                        if shp.name.startswith("user_asset::"):
                            hidden_assets.setdefault(shp.name.split("::")[1], []).append(hrec)
                    elif not (shp.name.startswith("caption::") or shp.name.endswith("_cap")):
                        findings.append(
                            Finding("P0", s_idx, "Bounds", f"Shape `{shp.name}` is completely off-canvas ({x1:.2f},{y1:.2f})-({x2:.2f},{y2:.2f}).")
                        )
                    continue

                if x1 < -0.05 or y1 < -0.05 or x2 > w_in + 0.05 or y2 > h_in + 0.05:
                    findings.append(
                        Finding("P0", s_idx, "Bounds", f"Shape `{shp.name}` extends outside slide bounds ({x1:.2f},{y1:.2f})-({x2:.2f},{y2:.2f}).")
                    )

                if slide_pzs and not is_hairline:
                    for pz in slide_pzs:
                        ov = box_overlap_ratio((x1, y1, x2, y2), (pz["x1"], pz["y1"], pz["x2"], pz["y2"]))
                        if ov > 0.02:
                            findings.append(
                                Finding("P0", s_idx, "ProtectedZone", f"Shape `{shp.name}` overlaps template protected zone `{pz.get('name', 'logo/header')}` ({ov * 100:.1f}%).")
                            )

            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                rend_ar = max(1e-6, x2 - x1) / max(1e-6, y2 - y1)
                crop_pct = get_picture_crop_pct(shp)
                pic_rec = {
                    "slide": s_idx, "shape": shp, "shape_name": shp.name,
                    "rendered_ar": rend_ar, "crop_pct": crop_pct, "box": (x1, y1, x2, y2),
                    "transform_status": "PENDING" if has_complex_xfrm else "PASS",
                    "transform_note": xfrm_issue,
                }
                slide_pictures.append(pic_rec)
                if shp.name.startswith("user_asset::"):
                    parts = shp.name.split("::")
                    aid = parts[1]
                    oid_lbl = parts[2] if len(parts) > 2 else shp.name
                    m_status, m_note = verify_picture_media(shp, s_idx, aid, oid_lbl)
                    pic_rec["media_status"], pic_rec["media_note"] = m_status, m_note
                    placed_assets.setdefault(aid, []).append({
                        "slide": s_idx, "shape_name": shp.name, "rendered_ar": rend_ar, "crop_pct": crop_pct,
                        "media_status": m_status, "media_note": m_note,
                        "transform_status": pic_rec["transform_status"], "transform_note": xfrm_issue,
                    })
                    ua = all_assets_by_id.get(aid)
                    if ua:
                        l_f, t_f, r_f, b_f = [v / 100.0 for v in crop_pct]
                        vis_win = (l_f, t_f, max(0.0, 1.0 - l_f - r_f), max(0.0, 1.0 - t_f - b_f))
                        for pr in ua.get("protected_regions") or []:
                            if not _rect_contains(vis_win, tuple(float(v) for v in pr.get("rect", [0, 0, 0, 0]))):
                                findings.append(
                                    Finding("P0", s_idx, "ProtectedRegion", f"Whole asset `{aid}` (`{shp.name}`) cropped protected region `{pr.get('label', 'scale_bar')}`.")
                                )
                        if ua.get("crop_policy", "preserve_full") == "preserve_full":
                            if any(abs(v) > 0.5 for v in crop_pct):
                                findings.append(Finding("P0", s_idx, "AssetFidelity", f"User asset `{aid}` has non-zero crop srcRect={crop_pct} violating preserve_full."))
                            apath = resolve_asset_path(ua.get("path", ""), brief_dir)
                            if apath.exists():
                                ow, oh = exif_oriented_size(apath)
                                orig_ar = ow / max(1, oh)
                                err_pct = abs(rend_ar - orig_ar) / max(1e-6, orig_ar) * 100.0
                                if err_pct > 3.0:
                                    findings.append(
                                        Finding("P0", s_idx, "AssetFidelity", f"User asset `{aid}` aspect ratio distorted by {err_pct:.1f}% (orig={orig_ar:.3f}, rendered={rend_ar:.3f}).")
                                    )
                elif shp.name.startswith("detail::"):
                    parts = shp.name.split("::")
                    aid = parts[1] if len(parts) > 1 else ""
                    oid = parts[2] if len(parts) > 2 else ""
                    m_status, m_note = verify_picture_media(shp, s_idx, aid, oid or shp.name)
                    pic_rec["media_status"], pic_rec["media_note"] = m_status, m_note
                    placed_details.setdefault(aid, []).append({
                        "slide": s_idx, "shape_name": shp.name, "object_id": oid,
                        "rendered_ar": rend_ar, "crop_pct": crop_pct,
                        "media_status": m_status, "media_note": m_note,
                    })
                    l_f, t_f, r_f, b_f = [v / 100.0 for v in crop_pct]
                    if l_f < -0.001 or t_f < -0.001 or r_f < -0.001 or b_f < -0.001 or (l_f + r_f) >= 0.999 or (t_f + b_f) >= 0.999:
                        findings.append(Finding("P0", s_idx, "DetailCropBounds", f"Detail `{shp.name}` has invalid a:srcRect crop {crop_pct}."))
                    else:
                        ua = all_assets_by_id.get(aid) or {}
                        apath = resolve_asset_path(ua.get("path", ""), brief_dir) if ua.get("path") else None
                        if apath and apath.exists():
                            ow, oh = exif_oriented_size(apath)
                            orig_crop_ar = (ow * (1.0 - l_f - r_f)) / max(1.0, oh * (1.0 - t_f - b_f))
                            err_pct = abs(rend_ar - orig_crop_ar) / max(1e-6, orig_crop_ar) * 100.0
                            if err_pct > 3.0:
                                findings.append(
                                    Finding("P0", s_idx, "DetailFidelity", f"Detail `{shp.name}` stretched by {err_pct:.1f}% (expected AR={orig_crop_ar:.3f}, got {rend_ar:.3f}).")
                                )
                else:
                    untagged_pictures.append({"slide": s_idx, "shape_name": shp.name, "rendered_ar": rend_ar})

            has_text = shp.has_text_frame and shp.text_frame.text.strip() != ""
            if has_text and not is_hairline:
                merged_paras = ["".join(r.text for r in p.runs).strip() for p in shp.text_frame.paragraphs]
                merged_paras = [mp for mp in merged_paras if mp]
                slide_visible_paragraphs[s_idx].extend(merged_paras)
                txt = "\n".join(merged_paras)
                full_deck_text_chunks.append(txt)

                if shp.name in ("title", "cover_title", "closing_title", "t1", "t2") or y1 < 1.35:
                    title_candidates.append((y1, txt))

                if shp.name.startswith("caption::"):
                    cap_oid = shp.name.split("::", 1)[1]
                    slide_captions[cap_oid] = (shp.name, txt)
                    slide_captions_by_name[shp.name] = txt
                elif shp.name.endswith("_cap"):
                    slide_captions_by_name[shp.name] = txt

                if not shp.name.startswith("vis_donut_"):
                    text_boxes.append((shp.name, (x1, y1, x2, y2)))

                pnum_fmt = chrome.get("page_num_format", "padded")
                is_pnum_shape = shp.name == "page_num" or bool(PAGE_NUM_PADDED_RE.match(txt))
                if is_pnum_shape:
                    found_page_num = True
                    if is_cover:
                        findings.append(Finding("P1", s_idx, "PageNumber", "Cover slide should not display a page number."))
                    elif pnum_fmt == "padded":
                        m = PAGE_NUM_PADDED_RE.match(txt)
                        if not m or int(m.group(1)) != s_idx or int(m.group(2)) != total_slides:
                            findings.append(Finding("P0", s_idx, "PageNumber", f"Page number `{txt}` does not match `{s_idx:02d} / {total_slides:02d}`."))
                    elif pnum_fmt == "simple":
                        if not PAGE_NUM_SIMPLE_RE.match(txt) or int(txt) != s_idx:
                            findings.append(Finding("P0", s_idx, "PageNumber", f"Page number `{txt}` does not match `{s_idx}`."))
                elif shp.name == "footer_left" or (y1 >= c["footer_rule_y_in"] and x1 < 4.0):
                    found_footer_left = True
                elif shp.name not in ("title", "kicker", "cover_title", "cover_subtitle", "cover_context", "cover_meta") and not shp.name.startswith(("vis_sc_", "vis_bc_", "vis_ms_")):
                    body_texts.append(txt)

                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        if r.font.size:
                            pt = r.font.size.pt
                            if shp.name in ("footer_left", "page_num", "closing_refs") or shp.name.startswith(("vis_sc_", "vis_bc_", "vis_ms_", "caption::")) or shp.name.endswith("_cap"):
                                if pt < limits["min_footer_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Shape `{shp.name}` font {pt:.1f}pt < floor {limits['min_footer_pt']}pt."))
                            elif shp.name in ("title", "cover_title"):
                                if pt < limits["min_title_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Title `{shp.name}` font {pt:.1f}pt < floor {limits['min_title_pt']}pt."))
                            elif not shp.name.startswith(("step_badge_", "rm_node_", "num_b_")):
                                if pt < limits["min_body_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Body `{shp.name}` font {pt:.1f}pt < floor {limits['min_body_pt']}pt."))

                        if enforced_fonts:
                            ea_f = get_run_ea_font(r)
                            actual_f = ea_f or r.font.name
                            if actual_f and actual_f not in enforced_fonts:
                                findings.append(Finding("P1", s_idx, "CustomFont", f"Shape `{shp.name}` uses font `{actual_f}`, outside user-enforced fonts {sorted(enforced_fonts)}."))

                        if r.font.color and r.font.color.type == 1 and r.font.color.rgb:
                            rgb_val = tuple(r.font.color.rgb)
                            if min(color_dist(rgb_val, a) for a in allowed_rgbs) > tol:
                                findings.append(Finding("P1", s_idx, "Palette", f"Text in `{shp.name}` uses off-palette color #{rgb_val[0]:02X}{rgb_val[1]:02X}{rgb_val[2]:02X}."))

                if lang == "en":
                    m = CJK_FULLWIDTH_PUNCT.search(txt)
                    if m:
                        findings.append(Finding("P1", s_idx, "Punctuation", f"English slide shape `{shp.name}` contains full-width CJK punctuation `{m.group(0)}`."))

            if shp.has_table:
                tbl = shp.table
                for row in tbl.rows:
                    for cell in row.cells:
                        ct = cell.text.strip()
                        if ct:
                            body_texts.append(ct)
                            slide_visible_paragraphs[s_idx].append(ct)
                            full_deck_text_chunks.append(ct)
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.text.strip() and r.font.size and r.font.size.pt < limits["min_table_pt"]:
                                    findings.append(Finding("P1", s_idx, "Typography", f"Table cell font {r.font.size.pt:.1f}pt < floor {limits['min_table_pt']}pt."))

        title_candidates.sort(key=lambda t: t[0])
        slide_titles[s_idx] = " ".join(t[1] for t in title_candidates)

        for i in range(len(text_boxes)):
            n1, b1 = text_boxes[i]
            for j in range(i + 1, len(text_boxes)):
                n2, b2 = text_boxes[j]
                ov = box_overlap_ratio(b1, b2)
                if ov > float(limits.get("overlap_area_ratio_fail", 0.08)):
                    findings.append(Finding("P0", s_idx, "Overlap", f"Shapes `{n1}` and `{n2}` overlap ({ov * 100:.1f}% of smaller box)."))

        if is_content:
            joined = " ".join(body_texts)
            if lang == "zh":
                cnt = count_zh_tokens(joined)
                if cnt > limits["max_body_chars_zh_fail"]:
                    findings.append(Finding("P1", s_idx, "Density", f"Body density {cnt} > hard limit {limits['max_body_chars_zh_fail']}."))
                elif cnt > limits["max_body_chars_zh_warn"]:
                    findings.append(Finding("P2", s_idx, "Density", f"Body density {cnt} > soft target {limits['max_body_chars_zh_warn']}."))
            elif lang == "en":
                cnt = count_en_words(joined)
                if cnt > limits["max_body_words_en_fail"]:
                    findings.append(Finding("P1", s_idx, "Density", f"Body word count {cnt} > hard limit {limits['max_body_words_en_fail']}."))
                elif cnt > limits["max_body_words_en_warn"]:
                    findings.append(Finding("P2", s_idx, "Density", f"Body word count {cnt} > soft target {limits['max_body_words_en_warn']}."))

        if chrome.get("show_page_num", True) and not is_cover and not found_page_num:
            findings.append(Finding("P0", s_idx, "PageNumber", "Missing page number."))
        if is_content and not found_footer_left:
            findings.append(Finding("P1", s_idx, "Footer", "Content slide missing left source/epistemic disclaimer footer."))

        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        if not notes_txt:
            findings.append(Finding("P1", s_idx, "SpeakerNotes", "Slide missing speaker notes."))

        # Blueprint-driven per-slide visual completeness, visibility, crop window, caption & raw-data audit
        reported_hidden_names: set[str] = set()
        if bp and s_idx <= len(bp.get("slides") or []):
            bp_slide = bp["slides"][s_idx - 1]

            # ------------------------------------------------------------------
            # D01: Per-Datum Binding Audit (Chart Bars + Tables + Multi-Series + Denominators)
            # Never lets correct numbers in title/notes mask swapped or wrong chart/table data!
            # ------------------------------------------------------------------
            def _parse_num(s_val) -> float | None:
                if isinstance(s_val, (int, float)) and not isinstance(s_val, bool):
                    return float(s_val)
                m_num = re.search(r"[-+]?\d+(?:\.\d+)?", str(s_val or ""))
                return float(m_num.group(0)) if m_num else None

            def _norm_tok(s_val: str) -> str:
                return re.sub(r"\s+", "", str(s_val or "")).lower()

            # 1) Parse structured bar_chart shapes (`vis_bc_*`) on this slide
            bc_cats: dict[int, str] = {}
            bc_vals: dict[int, str] = {}
            bc_bars: dict[int, tuple[float, float, float, float, bool]] = {}  # idx -> (x1,y1,x2,y2,has_rot)
            bc_yt_vals: list[float] = []
            bc_yaxis_box: tuple[float, float, float, float] | None = None
            ms_series_labels: list[str] = []
            ms_point_labels: list[tuple[str, str]] = []  # (shape_name, text)
            ms_yt_vals: list[float] = []
            slide_tables: list[tuple[list[str], list[list[str]]]] = []
            chart_text_blobs: list[str] = []

            for shp_c in slide.shapes:
                nm = shp_c.name or ""
                if shp_c.has_table:
                    tbl = shp_c.table
                    if len(tbl.rows) >= 2:
                        hdrs = [c_cell.text.strip() for c_cell in tbl.rows[0].cells]
                        trows = [[c_cell.text.strip() for c_cell in r_row.cells] for r_row in list(tbl.rows)[1:]]
                        slide_tables.append((hdrs, trows))
                txt_c = shp_c.text_frame.text.strip() if shp_c.has_text_frame else ""
                if nm.startswith(("vis_bc_", "vis_ms_")) and txt_c:
                    chart_text_blobs.append(txt_c)
                if nm.startswith("vis_bc_cat_"):
                    try:
                        bc_cats[int(nm.rsplit("_", 1)[1])] = txt_c
                    except ValueError:
                        pass
                elif nm.startswith("vis_bc_val_"):
                    try:
                        bc_vals[int(nm.rsplit("_", 1)[1])] = txt_c
                    except ValueError:
                        pass
                elif nm.startswith("vis_bc_bar_"):
                    try:
                        bi = int(nm.rsplit("_", 1)[1])
                        sp_pr = shp_c._element.find(qn("p:spPr"))
                        xf = sp_pr.find(qn("a:xfrm")) if sp_pr is not None else None
                        rot_b = int(xf.get("rot") or 0) if xf is not None else 0
                        bx1 = shp_c.left / EMU_PER_INCH
                        by1 = shp_c.top / EMU_PER_INCH
                        bx2 = bx1 + shp_c.width / EMU_PER_INCH
                        by2 = by1 + shp_c.height / EMU_PER_INCH
                        bc_bars[bi] = (bx1, by1, bx2, by2, (rot_b % 21600000 != 0))
                    except ValueError:
                        pass
                elif nm == "vis_bc_yaxis":
                    ay1 = shp_c.top / EMU_PER_INCH
                    bc_yaxis_box = (shp_c.left / EMU_PER_INCH, ay1, (shp_c.left + shp_c.width) / EMU_PER_INCH, ay1 + shp_c.height / EMU_PER_INCH)
                elif nm.startswith("vis_bc_yt_"):
                    nv = _parse_num(txt_c)
                    if nv is not None:
                        bc_yt_vals.append(nv)
                elif nm.startswith("vis_ms_series_"):
                    ms_series_labels.append(txt_c)
                elif nm.startswith("vis_ms_pt_") and txt_c:
                    ms_point_labels.append((nm, txt_c))
                elif nm.startswith("vis_ms_yt_"):
                    nv = _parse_num(txt_c)
                    if nv is not None:
                        ms_yt_vals.append(nv)

            bc_ymin = min(bc_yt_vals) if bc_yt_vals else None
            bc_ymax = max(bc_yt_vals) if bc_yt_vals else None
            bc_axis_h = (bc_yaxis_box[3] - bc_yaxis_box[1]) if bc_yaxis_box else None
            bc_any_rot = any(v[4] for v in bc_bars.values())
            if bc_bars and (bc_any_rot or bc_axis_h is None or bc_axis_h <= 0.05 or bc_ymin is None or bc_ymax is None or bc_ymax <= bc_ymin):
                add_pending_ac(
                    ACResult(
                        ac_id=f"CHART_READ_S{s_idx}",
                        rule=f"核验第 {s_idx:02d} 页柱图坐标与图形编码可读性",
                        check_type="manual", check="chart_encoding",
                        expected="完整无旋转纵轴与刻度",
                        actual="柱图纵轴缺失或含旋转变换",
                        evidence=f"第 {s_idx:02d} 页柱图图形几何无法可靠解析，转人工核验",
                        status="PENDING",
                    )
                )

            slide_text_blob = "\n".join(slide_visible_paragraphs[s_idx])
            chart_and_footer_blob = "\n".join(chart_text_blobs + [t for n, t in [(s.name, s.text_frame.text) for s in slide.shapes if s.has_text_frame] if n in ("footer_left", "vis_bc_top", "vis_bc_unit", "vis_ms_top")])

            seen_denoms_by_unit: dict[str, set[str]] = {}
            for dc in bp_slide.get("data_check") or []:
                lbl = str(dc.get("label", "")).strip()
                cat_key = str(dc.get("category") or dc.get("period") or "").strip()
                cond_key = str(dc.get("condition") or "").strip()
                series_key = str(dc.get("series") or "").strip()
                val = str(dc.get("value", "")).strip()
                exp_num = _parse_num(dc.get("numeric_value") if dc.get("numeric_value") is not None else val)
                unit = str(dc.get("unit", "")).strip()
                denom = str(dc.get("denominator", "")).strip()
                target_type = str(dc.get("target_type", "auto")).strip()

                if denom:
                    if unit:
                        seen_denoms_by_unit.setdefault(unit, set()).add(denom)
                    if _norm_tok(denom) not in _norm_tok(slide_text_blob):
                        findings.append(
                            Finding("P0", s_idx, "DenominatorMissing", f"第 {s_idx:02d} 页数据项 `{lbl or cat_key}` 未在页面交代分母/口径 `{denom}`。")
                        )

                # Identity matching in Bar Chart (order-independent!)
                matched_bc_idx = None
                if bc_cats and target_type in ("auto", "bar_chart"):
                    search_keys = [k for k in (cat_key, cond_key, lbl) if k]
                    for bi, ctxt in bc_cats.items():
                        nc = _norm_tok(ctxt)
                        if any(_norm_tok(sk) in nc or nc in _norm_tok(sk) for sk in search_keys):
                            matched_bc_idx = bi
                            break

                if matched_bc_idx is not None or (target_type == "bar_chart" and bc_cats):
                    if matched_bc_idx is None:
                        findings.append(
                            Finding("P0", s_idx, "DataValueMismatch", f"第 {s_idx:02d} 页柱图未找到数据类别 `{cat_key or cond_key or lbl}`（期望值 `{val}`）。")
                        )
                    else:
                        actual_val_txt = bc_vals.get(matched_bc_idx, "")
                        actual_num = _parse_num(actual_val_txt)
                        val_num = _parse_num(val)
                        val_match = (val == actual_val_txt) or (
                            val_num is not None and actual_num is not None and abs(val_num - actual_num) <= 1e-3
                        )
                        if not val_match:
                            findings.append(
                                Finding(
                                    "P0", s_idx, "DataValueMismatch",
                                    f"第 {s_idx:02d} 页柱图类别 `{cat_key or bc_cats[matched_bc_idx]}` 标签错误：期望 `{val}`，实际 `{actual_val_txt}`（标题/备注正确不能覆盖图表错误）。",
                                )
                            )
                        # Graphical bar-height encoding verification!
                        if (
                            exp_num is not None
                            and matched_bc_idx in bc_bars
                            and not bc_any_rot
                            and bc_axis_h and bc_axis_h > 0.05
                            and bc_ymin is not None and bc_ymax is not None and bc_ymax > bc_ymin
                        ):
                            bx1, by1, bx2, by2, _ = bc_bars[matched_bc_idx]
                            bh = max(0.0, by2 - by1)
                            encoded_num = bc_ymin + (bh / bc_axis_h) * (bc_ymax - bc_ymin)
                            tol_val = max(0.03 * (bc_ymax - bc_ymin), 0.25)
                            if abs(encoded_num - exp_num) > tol_val:
                                findings.append(
                                    Finding(
                                        "P0", s_idx, "ChartEncodingMismatch",
                                        f"第 {s_idx:02d} 页柱图类别 `{cat_key or bc_cats[matched_bc_idx]}` 图形编码（柱高）与数值不符：期望对应 {exp_num}，实际柱高对应 {encoded_num:.2f}。",
                                    )
                                )
                        if unit and unit not in (actual_val_txt + "\n" + chart_and_footer_blob + "\n" + slide_text_blob):
                            findings.append(Finding("P0", s_idx, "DataMismatch", f"第 {s_idx:02d} 页柱图缺少单位 `{unit}`（指标：{lbl or cat_key}）。"))
                    continue

                # Identity matching in Table (row + optional column header binding!)
                matched_tbl = False
                if slide_tables and target_type in ("auto", "table"):
                    row_keys = [k for k in (cat_key, cond_key, lbl) if k]
                    for hdrs, trows in slide_tables:
                        col_idx = None
                        if series_key:
                            for ci, htxt in enumerate(hdrs):
                                if _norm_tok(series_key) in _norm_tok(htxt) or _norm_tok(htxt) in _norm_tok(series_key):
                                    col_idx = ci
                                    break
                        for r_cells in trows:
                            r0_norm = _norm_tok(r_cells[0]) if r_cells else ""
                            if r0_norm and any(_norm_tok(rk) in r0_norm or r0_norm in _norm_tok(rk) for rk in row_keys):
                                matched_tbl = True
                                if col_idx is not None and col_idx < len(r_cells):
                                    actual_cell = r_cells[col_idx]
                                    c_num = _parse_num(actual_cell)
                                    ok_cell = (val in actual_cell) or (exp_num is not None and c_num is not None and abs(exp_num - c_num) <= 1e-3)
                                    if not ok_cell:
                                        findings.append(
                                            Finding(
                                                "P0", s_idx, "DataValueMismatch",
                                                f"第 {s_idx:02d} 页表格行 `{r_cells[0]}` 列 `{hdrs[col_idx]}` 数值错误：期望 `{val}`，实际 `{actual_cell}`。",
                                            )
                                        )
                                else:
                                    row_joined = " | ".join(r_cells)
                                    if val and val not in row_joined:
                                        findings.append(
                                            Finding(
                                                "P0", s_idx, "DataValueMismatch",
                                                f"第 {s_idx:02d} 页表格行 `{r_cells[0]}` 数值错误：期望包含 `{val}`，实际 `{row_joined}`。",
                                            )
                                        )
                                break
                        if matched_tbl:
                            break
                if matched_tbl:
                    if unit and unit not in slide_text_blob:
                        findings.append(Finding("P0", s_idx, "DataMismatch", f"第 {s_idx:02d} 页表格缺少原数据单位 `{unit}`（指标：{lbl or cat_key}）。"))
                    continue
                elif target_type == "table" and slide_tables:
                    findings.append(Finding("P0", s_idx, "DataValueMismatch", f"第 {s_idx:02d} 页表格未找到数据行 `{cat_key or cond_key or lbl}`（期望 `{val}`）。"))
                    continue

                # Identity matching in Multi-Series chart (`vis_ms_*`)
                if (ms_series_labels or ms_point_labels) and target_type in ("auto", "multi_series"):
                    if series_key and not any(_norm_tok(series_key) in _norm_tok(slb) for slb in ms_series_labels):
                        findings.append(
                            Finding("P0", s_idx, "DataValueMismatch", f"第 {s_idx:02d} 页多序列图缺少序列身份 `{series_key}`。")
                        )
                    if val and not any(val in ptxt for _, ptxt in ms_point_labels) and val not in slide_text_blob:
                        findings.append(
                            Finding("P0", s_idx, "DataValueMismatch", f"第 {s_idx:02d} 页多序列图缺少关键数值/异常点 `{val}`（序列：{series_key or lbl}）。")
                        )
                    if unit and unit not in slide_text_blob:
                        findings.append(Finding("P0", s_idx, "DataMismatch", f"第 {s_idx:02d} 页多序列图缺少单位 `{unit}`。"))
                    continue

                # Fallback text/KPI verification
                if val and val not in slide_text_blob:
                    findings.append(Finding("P0", s_idx, "DataMismatch", f"第 {s_idx:02d} 页缺少原数据数值 `{val}`（指标：{lbl or cat_key}）。"))
                if unit and unit not in slide_text_blob:
                    findings.append(Finding("P0", s_idx, "DataMismatch", f"第 {s_idx:02d} 页缺少原数据单位 `{unit}`（指标：{lbl or cat_key}）。"))

            # B05 Denominator Merge Guard: same unit + multiple distinct denominators must NEVER be added/subtracted together
            for u_k, d_set in seen_denoms_by_unit.items():
                if len(d_set) > 1:
                    if not bp_slide.get("separate_denominator_panels"):
                        findings.append(
                            Finding(
                                "P0", s_idx, "DenominatorMismatch",
                                f"第 {s_idx:02d} 页同一单位 `{u_k}` 下存在多个不同分母 {sorted(d_set)}，须分栏/分图呈现并声明 `separate_denominator_panels: true`，禁止直接相加减或合并。",
                            )
                        )

            # 必修 1: Denominator formula / numerator-vs-denominator reversal guard
            # Catches altering ONLY the denominator wording while keeping every number unchanged!
            dspec = bp_slide.get("denominator_spec")
            if isinstance(dspec, dict):
                exp_den = str(dspec.get("expected_denominator") or "").strip()
                if exp_den and _norm_tok(exp_den) not in _norm_tok(slide_text_blob):
                    findings.append(
                        Finding(
                            "P0", s_idx, "DenominatorMismatch",
                            f"第 {s_idx:02d} 页分母口径缺失或已被篡改：期望明确写明分母 `{exp_den}`（保留原数字不能掩盖分母错误）。",
                        )
                    )
                for bad_pat in dspec.get("forbidden_patterns") or []:
                    if str(bad_pat).strip() and _norm_tok(str(bad_pat)) in _norm_tok(slide_text_blob):
                        findings.append(
                            Finding(
                                "P0", s_idx, "DenominatorMismatch",
                                f"第 {s_idx:02d} 页命中错误分母/分子倒置表述 `{bad_pat}`，必须修正为正确分母 `{exp_den}`。",
                            )
                        )

            # D02: Data reconciliation & simulated-data disclosure check
            rec_spec = bp_slide.get("data_reconciliation") or {}
            if isinstance(rec_spec, dict):
                if rec_spec.get("simulated") is True:
                    if not any(tok in slide_text_blob for tok in ("模拟", "示例", "simulated", "synthetic")):
                        findings.append(
                            Finding("P1", s_idx, "SimulatedDisclosure", f"第 {s_idx:02d} 页使用模拟数据但未在可见页脚或正文标明「模拟」。")
                        )
                for wc in rec_spec.get("weighted_checks") or []:
                    w_list = [float(x) for x in (wc.get("weights") or [])]
                    r_list = [float(x) for x in (wc.get("rates") or [])]
                    exp_p = wc.get("expected_pct")
                    if w_list and len(w_list) == len(r_list) and sum(w_list) > 0 and exp_p is not None:
                        calc_p = sum(w * r for w, r in zip(w_list, r_list)) / sum(w_list)
                        if abs(calc_p - float(exp_p)) > 0.05:
                            findings.append(
                                Finding(
                                    "P0", s_idx, "ReconciliationMismatch",
                                    f"第 {s_idx:02d} 页汇总加权核对不自洽（{wc.get('label', '')}）：按原始明细加权应为 {calc_p:.2f}%，宣称 {float(exp_p):.2f}%（偏差 > 0.05 pp）。",
                                )
                            )

            # 研测 1: Cross-time same-location metadata check (within-slide or across comparison_group)
            cg_slide = bp_slide.get("comparison_group") or {}
            if isinstance(cg_slide, dict) and cg_slide.get("kind") == "same_location_over_time":
                vis_locs = []
                vis_dates = []
                for vo in bp_slide.get("visuals") or []:
                    ua_v = all_assets_by_id.get(str(vo.get("asset_id") or "")) or {}
                    loc = vo.get("location_id") or ua_v.get("location_id")
                    dt = vo.get("observation_date") or ua_v.get("observation_date")
                    vis_locs.append((vo.get("object_id") or vo.get("asset_id"), loc))
                    vis_dates.append((vo.get("object_id") or vo.get("asset_id"), dt))
                non_empty_locs = {l for _, l in vis_locs if l}
                if len(non_empty_locs) > 1:
                    findings.append(
                        Finding(
                            "P0", s_idx, "LocationMismatch",
                            f"第 {s_idx:02d} 页同地跨期对照混入不同地点 {sorted(non_empty_locs)}，禁止输出同地貌前后对照结论。",
                        )
                    )
                if any(l is None or str(l).strip() == "" for _, l in vis_locs):
                    add_pending_ac(
                        ACResult(
                            ac_id=f"LOC_META_S{s_idx}",
                            rule=f"核验第 {s_idx:02d} 页同地跨期影像地点元数据",
                            check_type="manual", check="location_metadata",
                            expected="全部对照图具备一致 location_id",
                            actual=str(vis_locs),
                            evidence=f"第 {s_idx:02d} 页部分对照影像缺少 location_id，无法确认同地貌配准，转人工确认",
                            status="PENDING",
                        )
                    )
                if any(d is None or str(d).strip() == "" for _, d in vis_dates):
                    add_pending_ac(
                        ACResult(
                            ac_id=f"DATE_META_S{s_idx}",
                            rule=f"核验第 {s_idx:02d} 页跨期影像拍摄日期元数据",
                            check_type="manual", check="observation_date",
                            expected="全部对照图具备 observation_date",
                            actual=str(vis_dates),
                            evidence=f"第 {s_idx:02d} 页部分跨期影像缺少 observation_date，时间待核，转人工确认",
                            status="PENDING",
                        )
                    )

            # 艺测 1: Protected-Region Foreground Occlusion Audit on every visible placed picture
            for pr_rec in slide_pictures:
                if pr_rec.get("hidden") or pr_rec.get("off_canvas") or pr_rec.get("box") is None:
                    continue
                pname = pr_rec["shape_name"]
                aid_p = ""
                if pname.startswith("user_asset::"):
                    aid_p = pname.split("::")[1]
                elif pname.startswith("detail::"):
                    aid_p = pname.split("::")[1]
                ua_p = all_assets_by_id.get(aid_p)
                if not ua_p or not (ua_p.get("protected_regions") or []):
                    continue
                px1, py1, px2, py2 = pr_rec["box"]
                pw_in = max(1e-6, px2 - px1)
                ph_in = max(1e-6, py2 - py1)
                l_f, t_f, r_f, b_f = [v / 100.0 for v in pr_rec["crop_pct"]]
                vis_w = max(1e-6, 1.0 - l_f - r_f)
                vis_h = max(1e-6, 1.0 - t_f - b_f)
                for preg in ua_p.get("protected_regions") or []:
                    rx, ry, rw, rh = [float(v) for v in preg.get("rect", [0, 0, 0, 0])]
                    # Map source-image normalized protected rect into visible crop coordinates -> slide inches
                    ix1 = max(rx, l_f)
                    iy1 = max(ry, t_f)
                    ix2 = min(rx + rw, 1.0 - r_f)
                    iy2 = min(ry + rh, 1.0 - b_f)
                    if ix2 <= ix1 or iy2 <= iy1:
                        continue
                    sx1 = px1 + ((ix1 - l_f) / vis_w) * pw_in
                    sy1 = py1 + ((iy1 - t_f) / vis_h) * ph_in
                    sx2 = px1 + ((ix2 - l_f) / vis_w) * pw_in
                    sy2 = py1 + ((iy2 - t_f) / vis_h) * ph_in
                    pr_box = (sx1, sy1, sx2, sy2)
                    pr_area = max(1e-6, (sx2 - sx1) * (sy2 - sy1))
                    for tb_name, tb_box in text_boxes:
                        if tb_name in ("footer_left", "page_num") or tb_name.startswith("vis_"):
                            continue
                        ox1 = max(pr_box[0], tb_box[0])
                        oy1 = max(pr_box[1], tb_box[1])
                        ox2 = min(pr_box[2], tb_box[2])
                        oy2 = min(pr_box[3], tb_box[3])
                        if ox2 > ox1 and oy2 > oy1:
                            ov_pr = ((ox2 - ox1) * (oy2 - oy1)) / pr_area
                            if ov_pr > 0.02:
                                findings.append(
                                    Finding(
                                        "P0", s_idx, "ProtectedRegionOcclusion",
                                        f"第 {s_idx:02d} 页文本对象 `{tb_name}` 遮挡了受保护语义区域 `{aid_p}.{preg.get('label', 'protected')}`（重叠 {ov_pr * 100:.1f}%）。",
                                    )
                                )

            bp_visuals = bp_slide.get("visuals") or []
            if bp_visuals:
                expected_whole_counts: dict[str, int] = {}
                expected_items: list[dict] = []
                oid_to_expected_pic: dict[str, str] = {}
                expected_pic_names: set[str] = set()

                for vo in bp_visuals:
                    aid = str(vo.get("asset_id") or "")
                    oid = str(vo.get("object_id") or "")
                    meta_a = all_assets_by_id.get(aid) or {}
                    exp_cap = vo.get("caption") if vo.get("caption") is not None else meta_a.get("caption", "")
                    exp_cap_str = str(exp_cap or "").strip()
                    srect = vo.get("source_rect")
                    if srect is not None:
                        if forbid_details_tpl:
                            continue
                        exp_name = f"detail::{aid}::{oid}"
                        expected_items.append({
                            "kind": "detail", "asset_id": aid, "object_id": oid,
                            "expected_name": exp_name, "source_rect": tuple(float(v) for v in srect),
                            "expected_caption": exp_cap_str, "min_detail_px": int(vo.get("min_detail_px", 220)),
                        })
                    else:
                        expected_whole_counts[aid] = expected_whole_counts.get(aid, 0) + 1
                        exp_name = f"user_asset::{aid}" if expected_whole_counts[aid] == 1 else f"user_asset::{aid}::{oid}"
                        expected_items.append({
                            "kind": "whole", "asset_id": aid, "object_id": oid,
                            "expected_name": exp_name, "source_rect": None,
                            "expected_caption": exp_cap_str,
                        })
                    oid_to_expected_pic[oid] = exp_name
                    expected_pic_names.add(exp_name)

                pics_by_name: dict[str, list[dict]] = {}
                for pr in slide_pictures:
                    pics_by_name.setdefault(pr["shape_name"], []).append(pr)

                renamed_pics = [pr for pr in slide_pictures if pr["shape_name"] not in expected_pic_names and not pr["shape_name"].startswith("detail::")]
                missing_pic_names: set[str] = set()

                for exp in expected_items:
                    exp_name, aid, oid = exp["expected_name"], exp["asset_id"], exp["object_id"]
                    matches = pics_by_name.get(exp_name) or []
                    hidden_matches = slide_hidden_pictures.get(exp_name) or []

                    if len(matches) == 0:
                        if hidden_matches:
                            reported_hidden_names.add(exp_name)
                            h_reason = hidden_matches[0]["reason"]
                            is_off = hidden_matches[0].get("kind_flag") == "offcanvas"
                            cat = ("OffCanvasDetail" if exp["kind"] == "detail" else "OffCanvasVisual") if is_off else ("HiddenDetail" if exp["kind"] == "detail" else "HiddenVisual")
                            lbl = "局部图" if exp["kind"] == "detail" else "完整原图"
                            findings.append(
                                Finding("P0", s_idx, cat, f"第 {s_idx:02d} 页预期{lbl} `{exp_name}`（asset_id={aid}, object_id={oid}）不可见：{h_reason}，不计入有效对象或必选素材。")
                            )
                        else:
                            ua = all_assets_by_id.get(aid)
                            ambiguous_match = False
                            if renamed_pics and ua:
                                reg_p = resolve_asset_path(str(ua.get("path") or ""), brief_dir)
                                for rp in renamed_pics:
                                    try:
                                        v_r, _ = compare_image_to_file(rp["shape"].image.blob, reg_p)
                                        if v_r in ("EXACT_BYTES", "EXACT_PIXELS"):
                                            ambiguous_match = True
                                            break
                                    except Exception:
                                        pass
                            if ambiguous_match:
                                add_pending_ac(
                                    ACResult(
                                        ac_id=f"NAME_S{s_idx}_{oid}",
                                        rule=f"核验第 {s_idx:02d} 页对象 `{oid}` 名称变更与定位",
                                        check_type="manual", check="visual_identity",
                                        expected=exp_name, actual="存在同源但名称已修改的图片对象",
                                        evidence=f"第 {s_idx:02d} 页未找到原名 `{exp_name}`，但存在未命名/改名同源图，无法唯一绑定，转人工核验",
                                        status="PENDING",
                                    )
                                )
                            else:
                                missing_pic_names.add(exp_name)
                                cat = "MissingDetail" if exp["kind"] == "detail" else "MissingVisual"
                                lbl = "局部图" if exp["kind"] == "detail" else "完整原图"
                                findings.append(Finding("P0", s_idx, cat, f"第 {s_idx:02d} 页缺少预期{lbl} `{exp_name}`（asset_id={aid}, object_id={oid}）。"))
                    elif len(matches) > 1:
                        cat = "DuplicateDetail" if exp["kind"] == "detail" else "DuplicateVisual"
                        lbl = "局部图" if exp["kind"] == "detail" else "完整原图"
                        findings.append(Finding("P0", s_idx, cat, f"第 {s_idx:02d} 页出现重复{lbl} `{exp_name}`（期望 1，实际 {len(matches)}）。"))

                    if exp["kind"] == "detail" and matches:
                        ex, ey, ew, eh = exp["source_rect"]
                        for m_rec in matches:
                            ax, ay, aw, ah = src_rect_pct_to_normalized(m_rec["crop_pct"])
                            max_err = max(abs(ax - ex), abs(ay - ey), abs(aw - ew), abs(ah - eh))
                            if max_err > 0.0001:
                                findings.append(
                                    Finding(
                                        "P0", s_idx, "DetailCropMismatch",
                                        f"第 {s_idx:02d} 页局部图 `{exp_name}` 裁切窗口错位：期望 [{ex:.4f}, {ey:.4f}, {ew:.4f}, {eh:.4f}]，"
                                        f"实际 [{ax:.4f}, {ay:.4f}, {aw:.4f}, {ah:.4f}]（最大偏差 {max_err:.4f} > 0.0001）。",
                                    )
                                )
                        # F01/F02/A01: detail clarity adequacy check
                        ua = all_assets_by_id.get(aid) or {}
                        apath = resolve_asset_path(str(ua.get("path") or ""), brief_dir) if ua.get("path") else None
                        if apath and apath.exists():
                            ow, oh = exif_oriented_size(apath)
                            cw_px, ch_px = int(round(ow * ew)), int(round(oh * eh))
                            min_px = exp["min_detail_px"]
                            if min(cw_px, ch_px) < min_px:
                                safe_oid = re.sub(r"[^A-Za-z0-9_]+", "_", oid).strip("_") or "det"
                                add_pending_ac(
                                    ACResult(
                                        ac_id=f"DETAIL_RES_S{s_idx}_{safe_oid}",
                                        rule=f"核验第 {s_idx:02d} 页局部图 `{exp_name}` 清晰度是否足够辨认细节",
                                        check_type="manual", check="detail_resolution",
                                        expected=f"短边 >= {min_px} px",
                                        actual=f"{cw_px}x{ch_px} px",
                                        evidence=f"第 {s_idx:02d} 页 `{exp_name}` 裁切区域仅 {cw_px}x{ch_px} px（低于 {min_px} px），细节不可辨，请补充该部位近照，严禁凭空补画",
                                        status="PENDING",
                                    )
                                )

                    exp_cap_txt = exp.get("expected_caption", "")
                    if exp_cap_txt and exp_name not in reported_hidden_names:
                        cap_name = None
                        actual_cap = None
                        if f"caption::{oid}" in slide_captions_by_name:
                            cap_name, actual_cap = f"caption::{oid}", slide_captions_by_name[f"caption::{oid}"]
                        elif f"{exp_name}_cap" in slide_captions_by_name:
                            cap_name, actual_cap = f"{exp_name}_cap", slide_captions_by_name[f"{exp_name}_cap"]
                        if actual_cap is None:
                            findings.append(Finding("P0", s_idx, "MissingCaption", f"第 {s_idx:02d} 页缺少蓝图要求的图注对象（object_id={oid}，期望文字「{exp_cap_txt}」）。"))
                        elif actual_cap.strip() != exp_cap_txt.strip():
                            safe_oid = re.sub(r"[^A-Za-z0-9_]+", "_", oid).strip("_") or "cap"
                            add_pending_ac(
                                ACResult(
                                    ac_id=f"CAP_S{s_idx}_{safe_oid}",
                                    rule=f"核验第 {s_idx:02d} 页图注 `{cap_name}` 内容变更",
                                    check_type="manual", check="caption_content",
                                    expected=exp_cap_txt, actual=actual_cap,
                                    evidence=f"第 {s_idx:02d} 页图注 `{cap_name}` 内容与蓝图不一致，请人工核对是否与画面事实相符",
                                    status="PENDING",
                                )
                            )

                for pname, plist in pics_by_name.items():
                    if pname.startswith("detail::") and pname not in expected_pic_names:
                        findings.append(Finding("P0", s_idx, "UnexpectedDetail", f"第 {s_idx:02d} 页出现蓝图未声明的多余局部图 `{pname}`（数量 {len(plist)}）。"))

                for cap_oid, (cap_sname, cap_txt) in slide_captions.items():
                    target_pic = oid_to_expected_pic.get(cap_oid)
                    if target_pic and target_pic in missing_pic_names:
                        findings.append(Finding("P0", s_idx, "OrphanCaption", f"第 {s_idx:02d} 页存在孤立图注 `{cap_sname}`（「{cap_txt}」），对应图片对象 `{target_pic}` 缺失。"))
                    elif not target_pic:
                        if not any(pr["shape_name"].endswith(f"::{cap_oid}") for pr in slide_pictures):
                            findings.append(Finding("P0", s_idx, "OrphanCaption", f"第 {s_idx:02d} 页存在孤立图注 `{cap_sname}`（「{cap_txt}」），未找到对应图片对象。"))

        for h_name, h_list in slide_hidden_pictures.items():
            if h_name in reported_hidden_names:
                continue
            if h_name.startswith(("user_asset::", "detail::")):
                h_reason = h_list[0]["reason"]
                is_off = h_list[0].get("kind_flag") == "offcanvas"
                cat = ("OffCanvasDetail" if h_name.startswith("detail::") else "OffCanvasVisual") if is_off else ("HiddenDetail" if h_name.startswith("detail::") else "HiddenVisual")
                lbl = "局部图" if h_name.startswith("detail::") else "完整原图"
                findings.append(Finding("P0", s_idx, cat, f"第 {s_idx:02d} 页{lbl} `{h_name}` 不可见：{h_reason}，不计入有效对象或必选素材。"))

    if mode == "custom" and br:
        for aid, ua in mandatory_assets.items():
            if aid not in placed_assets:
                extra = " (only detail crops found; detail views cannot substitute for mandatory whole original)" if aid in placed_details else ""
                findings.append(Finding("P0", 0, "MandatoryAsset", f"Mandatory whole user asset `{aid}` ({ua.get('path')}) not found in compiled PPTX{extra}."))
        full_text = "\n".join(full_deck_text_chunks)
        for vp in (br.get("content_requirements") or {}).get("verbatim_phrases") or []:
            if vp and vp not in full_text:
                findings.append(Finding("P0", 0, "VerbatimPhrase", f"Required verbatim phrase `{vp}` missing from compiled PPTX."))

    ac_results = evaluate_acceptance_criteria(
        br, bp, prs, slide_visible_paragraphs, slide_titles, placed_assets, placed_details,
        untagged_pictures, all_assets_by_id, brief_dir, hidden_assets=hidden_assets
    )
    ac_results.extend(extra_pending_acs)
    for acr in ac_results:
        if acr.status == "FAIL":
            findings.append(Finding("P0", 0, "AcceptanceCriteria", f"{acr.ac_id} (`{acr.check}`) FAILED: {acr.evidence}"))

    stats["found_user_assets"] = sorted(placed_assets.keys())
    return findings, ac_results, stats


def write_report(
    report_path: Path,
    pptx_path: Path,
    findings: list[Finding],
    ac_results: list[ACResult],
    stats: dict,
    visual_verified: bool = False,
):
    p0 = [f for f in findings if f.severity == "P0"]
    p1 = [f for f in findings if f.severity == "P1"]
    p2 = [f for f in findings if f.severity == "P2"]
    ac_fail = [a for a in ac_results if a.status == "FAIL"]
    ac_pend = [a for a in ac_results if a.status == "PENDING"]
    ac_pass = [a for a in ac_results if a.status == "PASS"]
    mode = stats.get("mode", "preset")

    if p0 or p1 or ac_fail:
        final_status = f"REJECTED (FAIL · {mode.upper()} MODE)"
    elif ac_pend or not visual_verified:
        final_status = f"GATE A AUTO-CHECK PASS — PENDING MANUAL/VISUAL REVIEW ({mode.upper()} MODE)"
    else:
        final_status = f"FINAL QUALIFIED (PASS · {mode.upper()} MODE)"

    lines = [
        f"# Gate A Evidence-Based QA Report — `{pptx_path.name}`",
        "",
        f"- **Mode**: `{mode}`",
        f"- **Status**: **{final_status}**",
        f"- **Slides Audited**: {stats['total_slides']}",
        f"- **Shapes Inspected**: {stats['checked_shapes']}",
        f"- **Blueprint Visual Audit**: {stats.get('blueprint_visual_audit', '-')}",
        f"- **Static Defect Summary**: `P0 (Blocker): {len(p0)}` | `P1 (Major): {len(p1)}` | `P2 (Minor): {len(p2)}`",
        f"- **Acceptance Criteria Summary**: `PASS: {len(ac_pass)}` | `FAIL: {len(ac_fail)}` | `PENDING: {len(ac_pend)}`",
        "",
    ]

    if not findings:
        lines.append("> All automated static checks passed with zero P0/P1 defects.")
    else:
        lines.extend([
            "## Static & Contract Findings",
            "",
            "| Severity | Slide | Category | Details |",
            "| :--- | :---: | :--- | :--- |",
        ])
        for f in findings:
            s_lbl = "Deck" if f.slide == 0 else f"Slide {f.slide:02d}"
            lines.append(f"| **{f.severity}** | {s_lbl} | {f.category} | {f.message} |")

    if ac_results:
        lines.extend([
            "",
            "## Acceptance Criteria Evidence Table (Per-Item Independent Audit)",
            "",
            "| ID | Check | Expected | Actual | Evidence | Status |",
            "| :--- | :--- | :--- | :--- | :--- | :---: |",
        ])
        for a in ac_results:
            ev_clean = a.evidence.replace("|", "\\|")
            lines.append(f"| **{a.ac_id}** | `{a.check}` | {a.expected} | {a.actual} | {ev_clean} | **{a.status}** |")

    lines.extend([
        "",
        "## Sign-Off Rule",
        "- Only when `P0 = 0`, `P1 = 0`, `AC FAIL = 0`, `AC PENDING = 0`, AND slide-by-slide visual/manual review is complete may the deck be marked `FINAL QUALIFIED (PASS)`.",
        f"- Visual slide-by-slide review recorded: `{'YES' if visual_verified else 'NO (PENDING)'}`",
    ])

    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Gate A: Evidence-Based Static, Lineage, Visibility & Data QA Audit.")
    parser.add_argument("--pptx", type=Path, required=True)
    parser.add_argument("--tokens", type=Path, required=True)
    parser.add_argument("--blueprint", type=Path, default=None)
    parser.add_argument("--brief", type=Path, default=None)
    parser.add_argument("--template-profile", type=Path, default=None)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--visual-verified", action="store_true", help="Mark slide-by-slide visual review as completed.")
    parser.add_argument("--strict-final", action="store_true", help="Exit non-zero if any PENDING criteria remain.")
    args = parser.parse_args()

    tokens = yaml.safe_load(args.tokens.open("r", encoding="utf-8"))
    bp = yaml.safe_load(args.blueprint.open("r", encoding="utf-8")) if (args.blueprint and args.blueprint.exists()) else None
    brief = yaml.safe_load(args.brief.open("r", encoding="utf-8")) if (args.brief and args.brief.exists()) else None
    tpl_profile = yaml.safe_load(args.template_profile.open("r", encoding="utf-8")) if (args.template_profile and args.template_profile.exists()) else None
    brief_dir = args.brief.parent if args.brief else None

    findings, ac_results, stats = audit_deck(
        args.pptx, tokens, blueprint=bp, brief=brief, template_profile=tpl_profile, brief_dir=brief_dir
    )
    write_report(args.report, args.pptx, findings, ac_results, stats, visual_verified=args.visual_verified)

    p0 = sum(1 for f in findings if f.severity == "P0")
    p1 = sum(1 for f in findings if f.severity == "P1")
    p2 = sum(1 for f in findings if f.severity == "P2")
    ac_fail = sum(1 for a in ac_results if a.status == "FAIL")
    ac_pend = sum(1 for a in ac_results if a.status == "PENDING")

    print(f"=== Gate A Evidence QA ({stats['mode']} mode): {args.pptx.name} ===")
    print(f"  Static: P0={p0}, P1={p1}, P2={p2} | AC: FAIL={ac_fail}, PENDING={ac_pend} -> Report: {args.report}")
    for a in ac_results:
        print(f"  [AC {a.status:<7}] {a.ac_id} ({a.check}): {a.evidence}")

    if p0 or p1 or ac_fail:
        for f in findings:
            if f.severity in ("P0", "P1") and f.category != "AcceptanceCriteria":
                print(f"  [{f.severity}] Slide {f.slide:02d} ({f.category}): {f.message}")
        print("RESULT: FAIL")
        return 1
    if args.strict_final and (ac_pend > 0 or not args.visual_verified):
        print("RESULT: PENDING (strict-final blocks sign-off while PENDING items remain)")
        return 2
    print("RESULT: PASS" if (ac_pend == 0 and args.visual_verified) else "RESULT: GATE_A_PASS_PENDING_REVIEW")
    return 0


if __name__ == "__main__":
    sys.exit(main())
