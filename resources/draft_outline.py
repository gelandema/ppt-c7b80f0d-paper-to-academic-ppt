#!/usr/bin/env python3
"""Create an evidence-grounded first draft outline from the prepared source.

The draft is deliberately marked meta.draft=true. It is a buildable baseline, not a
finished talk: the authoring Agent should reshape claims, figures, and notes.
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
from pathlib import Path

from p2d_common import (
    CAPTION_RE, SECTION_RE, clean_space, compact, dump_json, load_json, norm,
    notes_to_text, numeric_tokens, truncate, unique_preserve,
)

ROLE_WEIGHT = {
    "title": 0.65, "overview": 1.0, "problem": 1.0, "method": 1.15,
    "results": 1.35, "discussion": 1.0, "limitations": 0.85, "conclusion": 0.75,
}

ROLE_CUES = {
    "overview": ("problem/gap", "results"),
    "problem": ("problem/gap",),
    "method": ("methods",),
    "results": ("results", "comparison"),
    "discussion": ("results", "limitations", "comparison"),
    "limitations": ("limitations",),
    "conclusion": ("conclusion", "results"),
}

SENTENCE_SPLIT = re.compile(r"(?<=[.!?。！？；;])\s+|(?<=[。！？])")
CLAIM_RE = re.compile(r"(?i)\b(?:we|our|this (?:study|paper|work)|the results?|results? (?:show|indicate|reveal))\b|本文|我们|结果表明|结果显示")


def roles_for(count):
    if count <= 0:
        return []
    if count == 1:
        return ["overview"]
    if count == 2:
        return ["title", "overview"]
    if count == 3:
        return ["title", "overview", "conclusion"]
    if count == 4:
        return ["title", "problem", "results", "conclusion"]
    if count == 5:
        return ["title", "problem", "method", "results", "conclusion"]
    if count <= 8:
        return ["title", "problem", "method"] + ["results"] * (count - 5) + ["limitations", "conclusion"]
    counts = {"problem": 1, "method": 1, "results": 1, "discussion": 1}
    cycle = ["results", "method", "results", "discussion", "problem"]
    body_count = count - 3
    for i in range(max(0, body_count - 4)):
        counts[cycle[i % len(cycle)]] += 1
    return (["title"] + ["problem"] * counts["problem"] + ["method"] * counts["method"]
            + ["results"] * counts["results"] + ["discussion"] * counts["discussion"]
            + ["limitations", "conclusion"])


def allocate_seconds(roles, duration):
    if not roles or not duration:
        return [None] * len(roles)
    total = int(round(float(duration) * 60))
    weights = [ROLE_WEIGHT.get(r, 1.0) for r in roles]
    denom = sum(weights)
    raw = [total * w / denom for w in weights]
    secs = [int(math.floor(x)) for x in raw]
    remainder = total - sum(secs)
    order = sorted(range(len(roles)), key=lambda i: (-(raw[i] - secs[i]), i))
    for i in order[:remainder]:
        secs[i] += 1
    return secs


def split_sentences(text):
    text = clean_space(text)
    if not text:
        return []
    parts = [clean_space(x) for x in SENTENCE_SPLIT.split(text) if clean_space(x)]
    merged = []
    for part in parts:
        if merged and (len(merged[-1]) < 30 and not merged[-1].endswith((".", "。", "!", "！", "?", "？", ";", "；"))):
            merged[-1] = merged[-1] + " " + part
        else:
            merged.append(part)
    return merged


def safe_quote(page_text, candidate_text):
    """Return a verbatim substring of the extracted page text when possible."""
    candidate = clean_space(candidate_text)
    if not candidate:
        return ""
    if compact(candidate) in compact(page_text):
        return candidate
    # Match a sentence or a line against the page's extraction order.
    for sentence in split_sentences(candidate):
        if compact(sentence) in compact(page_text):
            return sentence
    for line in page_text.splitlines():
        line = clean_space(line)
        if len(line) >= 20 and compact(line) in compact(candidate):
            return line
    return candidate  # caller can detect it is not verifiable


def build_blocks(source):
    blocks = []
    figures_by_page = {}
    for fig in source.get("figures", []):
        figures_by_page.setdefault(fig["page"], []).append(fig)
    for page in source.get("paper", {}).get("pages", []):
        p = page.get("page")
        for bi, block in enumerate(page.get("blocks", [])):
            text = clean_space(block.get("text", ""))
            if len(text) < 20:
                continue
            lower = text.lower()
            cues = []
            if re.search(r"\b(?:we|our|this (?:study|paper|work)|herein)\b|本文|我们|本研究", lower):
                cues.append("own_work")
            if re.search(r"\b(?:baseline|compared?|versus|vs\.?|control|prior|previous|existing)\b|对比|基线|相比", lower):
                cues.append("comparison")
            if re.search(r"\b(?:problem|challenge|gap|remains?|lack|limitation)\b|问题|挑战|空白", lower):
                cues.append("problem/gap")
            if re.search(r"\b(?:method|approach|algorithm|framework|pipeline|protocol|we propose|we introduce)\b|方法|提出|框架|流程", lower):
                cues.append("methods")
            if re.search(r"\b(?:result|finding|show|demonstrat|achiev|improv|reduce|increase|outperform|significantly)\b|结果|表明|显示|提高|降低", lower):
                cues.append("results")
            if re.search(r"\b(?:limitation|future work|cannot|not reported|only|fails?|uncertain|threat|caveat)\b|局限|限制|尚不|未报告|未来", lower):
                cues.append("limitations")
            if re.search(r"\b(?:in conclusion|conclude|summary|overall|we show)\b|结论|综上|总之", lower):
                cues.append("conclusion")
            blocks.append({
                "locator": "p%db%d" % (p, bi), "page": p, "block": bi,
                "text": text, "cues": cues, "rank": bi,
                "is_caption": bool(CAPTION_RE.match(text)),
                "is_section": bool(SECTION_RE.match(text)),
                "has_number": bool(numeric_tokens(text)),
                "has_figure": bool(figures_by_page.get(p)),
                "figure_count": len(figures_by_page.get(p, [])),
            })
    return blocks, figures_by_page


def choose_block(role, blocks, used, page_figures=None):
    preferred = set(ROLE_CUES.get(role, ()))
    if role == "overview":
        preferred |= {"methods", "results", "problem/gap"}

    def score(item):
        value = 0.0
        cues = set(item["cues"])
        if cues & preferred:
            value += 6.0
        if role in {"results", "discussion"} and "results" in cues:
            value += 3.0
        if role == "method" and "methods" in cues:
            value += 4.0
        if role == "limitations" and "limitations" in cues:
            value += 5.0
        if role == "conclusion" and "conclusion" in cues:
            value += 5.0
        if role == "problem" and "problem/gap" in cues:
            value += 4.0
        if item["has_number"]:
            value += 2.0 if role in {"results", "method", "discussion"} else 0.5
        if item["has_figure"] and role in {"results", "method", "discussion"}:
            value += 3.5 + min(2.0, item["figure_count"] * 0.5)
        if re.search(r"\b(?:abstract|summary|conclusion|introduction)\b", item["text"], re.I):
            value += 1.0
        if item["page"] == 1 and role not in {"problem", "overview", "conclusion"}:
            value -= 1.5
        if item["is_caption"]:
            value -= 9.0
        if item["is_section"]:
            value -= 5.0
        if len(item["text"]) > 900:
            value -= 3.0
        # Slightly prefer early occurrences; ties remain deterministic.
        value += max(0.0, 1.0 - item["page"] * 0.02)
        return value

    pool = [b for b in blocks if b["locator"] not in used and not b["is_caption"] and not b["is_section"]
            and 60 <= len(b["text"]) <= 850]
    if not pool:
        pool = [b for b in blocks if b["locator"] not in used and not b["is_caption"]]
    if not pool:
        return None
    # Prefer pages with a figure for result-like roles by boosting them in score (already included).
    return max(pool, key=score)


def claim_and_title(block):
    sentences = [s for s in split_sentences(block["text"]) if len(s) >= 24]
    if not sentences:
        sentences = [block["text"]]
    # Favor a sentence with a numeric result or explicit contribution.
    chosen = sorted(sentences, key=lambda s: (
        2 if numeric_tokens(s) else 0) + (2 if CLAIM_RE.search(s) else 0) + min(2.0, len(s) / 120.0),
        reverse=True)[0]
    claim = truncate(chosen, 220, "…")
    # The visible title is a compact claim, not a section label.
    title = claim.rstrip(".。!?！？;；")
    title = truncate(title, 92, "…")
    return title, claim


def select_bullets(block, all_blocks, used, role, max_bullets=3):
    sentences = [s for s in split_sentences(block["text"]) if len(s) >= 22 and compact(s) != compact(block["text"])]
    # Prefer factual sentences with numbers/method cues and avoid exact duplication.
    preferred = set(ROLE_CUES.get(role, ()))
    ranked = sorted(sentences, key=lambda s: (
        (2 if numeric_tokens(s) else 0) + (1 if re.search(r"\b(?:because|however|while|whereas|but|therefore|when|under|using)\b", s, re.I) else 0)
        + (1 if 45 <= len(s) <= 170 else 0)), reverse=True)
    bullets = []
    for sentence in ranked:
        if len(bullets) >= max_bullets:
            break
        value = truncate(sentence, 160, "…")
        if compact(value) and all(compact(value) != compact(x) for x in bullets):
            bullets.append(value)
    if len(bullets) < max_bullets:
        for other in all_blocks:
            if len(bullets) >= max_bullets:
                break
            if other["locator"] in used or other["page"] != block["page"] or other["is_caption"]:
                continue
            for sentence in split_sentences(other["text"]):
                if len(bullets) >= max_bullets:
                    break
                if 24 <= len(sentence) <= 170 and all(compact(sentence) != compact(x) for x in bullets):
                    bullets.append(sentence)
    return bullets[:max_bullets]


def select_figure(page, figures_by_page, used_figures):
    candidates = [f for f in figures_by_page.get(page, []) if f["id"] not in used_figures]
    if not candidates:
        return None
    # Prefer high confidence and figure over table.
    candidates.sort(key=lambda f: (f.get("confidence") == "high", f.get("kind") == "figure",
                                   -f["bbox"][1], f["id"]))
    return candidates[0]


def classify_visual(caption, kind):
    text = (caption or "").lower()
    if re.search(r"schematic|diagram|illustration|concept|workflow|framework|overview|pipeline|architecture", text):
        return "schematic"
    if re.search(r"synthetic|simulated|mock|toy|illustrative", text):
        return "synthetic_data"
    if kind == "table" or re.search(r"result|performance|comparison|measured|experiment|benchmark|accuracy|loss|latency|curve|distribution|evaluation", text):
        return "experimental_data"
    return "other_source_visual"


def evidence_for_figure(fig):
    return {
        "page": fig["page"], "kind": fig["kind"],
        "figure": fig["label"] if fig["kind"] == "figure" else None,
        "table": fig["label"] if fig["kind"] == "table" else None,
        "verbatim_quote": fig["caption"],
        "source_bbox": fig["bbox"],
        "status": "candidate_visual",
        "figure_id": fig["id"],
        "needs_review": True,
    }


def notes_for(role, page, locator, language, fig=None):
    if language == "zh":
        templates = {
            "title": ("先说明论文要解决的问题，再交代本次汇报的视角与范围。", "把听众注意力放在论文的核心贡献上，而不是逐段复述摘要。", "若被问到研究动机，请回到摘要与引言中作者明确陈述的问题与缺口。", "补充证据：优先引用摘要后的第一段研究缺口，不要补造领域背景。"),
            "overview": ("用一句话连接研究问题与本页主张，然后说明下面证据页的阅读顺序。", "区分作者明确报告的结果与仍需保留的条件。", "若被问到证据边界，请指出对应章节和页码，避免扩大结论。", "补充证据：回查本页定位的原文块，补充样本、条件或对照信息。"),
            "problem": ("先交代已有方法的不足，再引出本文要解决的具体问题。", "强调缺口的实际后果，不要把背景铺垫讲成独立结论。", "若被问到为何选择这个问题，请回到引言中作者给出的缺口陈述。", "补充证据：引用问题定义页的原始表述，避免把领域常识当作论文发现。"),
            "method": ("按输入、处理和输出说明方法主线，只解释与后面证据直接相关的设计。", "强调关键设计选择的目的，略过与主线无关的实现细节。", "若被问到方法为何可行，请指向方法章节中的设计理由或消融证据。", "补充证据：查阅方法页原文和对应流程图的图注。"),
            "results": ("先交代实验条件，再解释支持本页主张的证据，最后指出它支撑哪一条结论。", "强调数值的比较对象、单位和适用条件，避免把相关性说成因果。", "若被问到数值来源，请回到本页图注/表格和相应结果段落核对。", "补充证据：准备同条件下的基线、样本量和误差信息，但不要改变原值。"),
            "discussion": ("把本页证据放回全文论证链，说明它支持什么、还需要什么限定。", "区分已经得到的结论和仍属解释性的判断。", "若被问到与既有工作的差异，请对照讨论章节中的比较对象与条件。", "补充证据：回查讨论段落的比较结论，不把他人结果说成本文结果。"),
            "limitations": ("说明结论的适用边界和未验证情形，再把话题收束到仍然成立的结论。", "对局限保持直接表述，不要用模糊措辞掩盖未报告的信息。", "若被问到外部有效性，请指出论文自己报告的范围限制与未来工作。", "补充证据：引用局限段落或未来工作，不要补造作者没有声明的限制。"),
            "conclusion": ("回到研究问题，用证据支持的主结论收尾，并给出一句后续方向。", "只总结已被本报告证据支撑的内容，不引入新数字。", "若被问到最后的问题，请先回答证据边界，再指向补充材料中的具体页。", "补充证据：回查结论段和关键证据页，保持总结与正文一致。"),
        }
    else:
        templates = {
            "title": ("Open with the research problem and the angle of this talk; do not read the abstract aloud.", "Put the audience on the paper's contribution, not on a full table of contents.", "If asked why the problem matters, return to the gap explicitly stated in the abstract/introduction.", "Backup: cite the first gap statement after the abstract; add field context only if it is in the paper."),
            "overview": ("Connect the research problem to this page's claim and preview the evidence that follows.", "Distinguish what the authors report from what remains conditional or interpretive.", "If the evidence boundary is questioned, point to the cited section and page rather than widening the claim.", "Backup: return to the anchored block for sample, condition, and comparator details."),
            "problem": ("State the shortcoming of prior approaches before naming the specific problem this paper tackles.", "Stress the consequence of the gap; do not turn background framing into an independent result.", "If asked why this problem was chosen, cite the gap statement in the introduction.", "Backup: quote the problem definition on the cited page; do not import field assumptions as findings."),
            "method": ("Walk through inputs, processing and outputs; keep only design choices needed for the evidence pages.", "Explain the purpose of the key design choice and skip implementation details outside the mainline.", "If asked why the method should work, point to the design rationale or ablation reported in the method section.", "Backup: consult the method page and the caption of its pipeline/flow figure."),
            "results": ("Give the condition first, then explain the evidence behind the page claim and which conclusion it supports.", "Stress the comparator, unit and applicable condition; do not turn association into causation.", "If asked where a value comes from, return to the figure/table caption and the matching results paragraph.", "Backup: prepare the baseline, sample size and uncertainty from the cited page, without changing values."),
            "discussion": ("Place this evidence back into the argument and say what it supports and what remains qualified.", "Separate supported conclusions from interpretations that are still tentative.", "If asked how it differs from prior work, point to the comparator and condition used in the discussion.", "Backup: re-read the discussion paragraph; do not attribute others' results to this paper."),
            "limitations": ("Name the boundary of validity and the untested cases, then return to the conclusion that still holds.", "State limitations directly; do not blur information the paper leaves unreported.", "If asked about external validity, point to the authors' own scope statement or future work.", "Backup: cite the limitation/future-work paragraph; do not add limitations the paper never states."),
            "conclusion": ("Return to the research question, summarize only evidence-backed conclusions, and close with one follow-up direction.", "Do not introduce any new number in the closing summary.", "If a final question arises, answer within the evidence boundary and point to the relevant backup page.", "Backup: revisit the conclusion and decisive evidence pages so the ending matches the body."),
        }
    t, e, q, s = templates.get(role, templates["overview"])
    return {
        "transition": t,
        "emphasis": e + (" (Evidence anchor: p.%s, block %s.)" % (page, locator) if language != "zh" else "（证据定位：p.%s，%s。）" % (page, locator)),
        "question": q,
        "supplemental_evidence": s + (" Chart/table candidate: %s." % fig["label"] if fig else ""),
    }


def make_draft(source):
    c = source["constraints"]
    language = c.get("language", "en")
    count = int(c.get("target_slide_count") or 12)
    roles = roles_for(count)
    paper_pages = {p["page"]: p.get("text", "") for p in source.get("paper", {}).get("pages", [])}
    blocks, figures_by_page = build_blocks(source)
    used, used_figures, used_figure_ids = set(), set(), set()
    seconds = allocate_seconds(roles, c.get("duration_minutes"))
    title = source.get("paper", {}).get("metadata", {}).get("title") or "Research paper"
    abstract_block = next((b for b in blocks if b["page"] == 1 and len(b["text"]) >= 120), blocks[0] if blocks else None)
    slides = []
    for index, role in enumerate(roles):
        slide = {
            "id": "S%02d" % (index + 1), "role": role,
            "title": "", "claim": "", "bullets": [], "evidence": [], "assets": [],
            "notes": {}, "layout": "bullets",
        }
        if seconds[index] is not None:
            slide["seconds"] = seconds[index]
        if role == "title":
            slide["title"] = title
            subtitle = ""
            if abstract_block:
                sentences = split_sentences(abstract_block["text"])
                subtitle = truncate(sentences[0], 160, "…") if sentences else truncate(abstract_block["text"], 160, "…")
            slide["claim"] = subtitle
            slide["subtitle"] = subtitle
            slide["layout"] = "cover"
            if title:
                page_text = paper_pages.get(1, "")
                slide["evidence"].append({
                    "page": 1, "kind": "text", "section": "Title page",
                    "verbatim_quote": safe_quote(page_text, title),
                    "status": "text_verified",
                })
            slide["notes"] = notes_for("title", 1, "p1b0", language)
            slides.append(slide)
            continue
        block = choose_block(role, blocks, used, figures_by_page)
        if block is None:
            block = next((b for b in blocks if b["locator"] not in used), None)
        if block is None:
            # Honest placeholder for a pathological/missing-text source.
            slide["title"] = "Content unavailable from readable source"
            slide["claim"] = slide["title"]
            slide["bullets"] = ["The source text layer was unavailable; verify the original before delivery."]
            slide["notes"] = notes_for(role, 1, "unavailable", language)
            slide["evidence"] = [{"page": 1, "kind": "text", "verbatim_quote": "",
                                  "status": "unavailable"}]
            slides.append(slide)
            continue
        used.add(block["locator"])
        title_value, claim_value = claim_and_title(block)
        slide["title"] = title_value
        slide["claim"] = claim_value
        slide["bullets"] = select_bullets(block, blocks, used, role, max_bullets=3 if count >= 10 else 2)
        if not slide["bullets"]:
            # Short/pathological sources may exhaust nearby prose blocks; keep the baseline
            # buildable with the exact block text rather than emitting an empty content page.
            slide["bullets"] = [truncate(block["text"], 180)]
        page_text = paper_pages.get(block["page"], "")
        evidence = {
            "page": block["page"], "kind": "text",
            "section": next((s["title"] for s in source.get("sections", [])
                             if s["page"] == block["page"]), None),
            "verbatim_quote": safe_quote(page_text, block["text"]),
            "status": "text_verified",
        }
        # Attach one candidate visual when the same page has one.
        fig = select_figure(block["page"], figures_by_page, used_figures) if role in {"results", "method", "discussion"} else None
        if fig:
            used_figures.add(fig["id"])
            used_figure_ids.add(fig["id"])
            evidence["source_bbox"] = fig["bbox"]
            evidence["figure_id"] = fig["id"]
            evidence["status"] = "candidate_visual" if not fig.get("needs_review") is False else "verified_visual"
            if fig["kind"] == "table":
                evidence["table"] = fig["label"]
            else:
                evidence["figure"] = fig["label"]
            evidence["verbatim_quote"] = fig["caption"]
            slide["assets"] = [{"evidence_index": 0, "figure_id": fig["id"],
                                "kind": classify_visual(fig.get("caption", ""), fig.get("kind", "figure")),
                                "needs_review": True}]
            slide["layout"] = "figure"
        elif role == "method":
            slide["layout"] = "bullets"
        elif role in {"results", "discussion"}:
            slide["layout"] = "bullets"
        else:
            slide["layout"] = "bullets"
        slide["evidence"].append(evidence)
        slide["notes"] = notes_for(role, block["page"], block["locator"], language, fig)
        slides.append(slide)
    outline = {
        "schema": "p2d-outline/2",
        "case_id": source.get("case_id", ""),
        "source_pdf": source.get("paper", {}).get("path"),
        "template": source.get("constraints", {}).get("template_path"),
        "starting_deck": source.get("constraints", {}).get("starting_deck_path"),
        "target_slide_count": count,
        "language": language,
        "audience": c.get("audience"),
        "time_minutes": c.get("duration_minutes"),
        "output_contract": source.get("output_contract"),
        "font_policy": {
            "title_pt": max(30.0, float(c.get("title_min_pt", 26))),
            "body_pt": max(20.0, float(c.get("body_min_pt", 18))),
            "caption_pt": 11.0,
            "table_pt": max(14.0, min(18.0, float(c.get("body_min_pt", 18)))),
            "title_min_pt": float(c.get("title_min_pt", 26)),
            "body_min_pt": float(c.get("body_min_pt", 18)),
        },
        "slides": slides,
        "meta": {
            "draft": True,
            "generator": "source_pack + draft_outline v2",
            "warning": "Buildable verbatim baseline; rewrite claims/bullets/notes before delivery and inspect every selected crop.",
            "unreviewed_figures": sorted(used_figure_ids),
        },
    }
    return outline


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--source", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()
    source = load_json(args.source)
    if args.out.exists() and not args.force:
        print(json.dumps({"status": "kept_existing", "outline": str(args.out)}, ensure_ascii=False))
        return 0
    outline = make_draft(source)
    dump_json(args.out, outline)
    print(json.dumps({"status": "draft_written", "slides": len(outline["slides"]),
                      "figures_attached": len(outline["meta"]["unreviewed_figures"]),
                      "outline": str(args.out), "marked_draft": True}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
