#!/usr/bin/env python3
"""make_pptx.py - 从精读笔记生成 .pptx 汇报文件（视觉重做版 v5）

视觉设计：Apple 发布会极简大字 + McKinsey 咨询行动标题与极简表格。
白底大留白，墨色正文，单一深蓝强调色，标题下细线，页脚浅灰细线。
封面左对齐大字 + kicker + 2pt 强调色短线。关键数字页大数字卡片。
图页白底无边框 + FIGURE N 标签。表格极简咨询风（无竖线无交替底色）。

v5 修复：
1. 关键数字页：删除正则猜测，改为 --key-numbers-file JSON 策展（Agent 挑选，脚本只渲染）。
2. 图注对位：只在图片所在同一页内找图注（禁止跨页借用），词边界截断（≤300字）。
3. 表格分页均衡：续页重复表头，每页数据行 ≥3。
4. 正文内嵌来源标签剥离：[来源：…] 统一落页脚。

v6 矢量图兜底：
5. 当 extract_images_from_pdf 提取不到内嵌光栅图时（如 GRF 矢量图论文），
   用 PyMuPDF page.get_pixmap(dpi=200) 渲染含 Figure 图注的整页为 PNG 配图。
   渲染图不经过 PIL 纯色/黑图过滤，图注沿用同页最近图注块逻辑。

v7（v13 修复）：
6. 图注驱动提取 extract_figures_from_pdf：逐页以 Figure/图N 图注为锚，
   同页内容图按距离贪心配对，覆盖全部插图并按图号出页；旧的「全篇分数
   top-4」降为无图注文档的兜底。整页背景图与封面页小装饰图（logo）排除。
7. 表格页标题取笔记来源标注中的原始表号（表N/Table N），不再顺序重编号；
   parse_note 修正表格来源归属（表格后的独立 [来源] 行归属该表）。

v8（v14 小修）：
8. 关键数字页长 value 按估算宽度自适应缩小字号，避免换行压 label（F2）。
9. 表格来源为空时回退节级来源，页脚不再出现空的"来源："（F3）；
   来源无原始表号的表不再按顺序编造表号，标题不带（表 N）（F4）。

v9（v15 F1）：
10. 图内文字层检测：图片放置框内独立文本层 ≥10 字符时（期刊排版的图框
    图片 + 文字层叠加），改用区域渲染（200 DPI、clip 放置框外扩 4pt）
    替代 XObject 提取，避免图页只剩空框；图注路径与旧 top-N 路径同口径。

v10（v16 小修）：
11. 公式提取改直取笔记「核心公式」块（小节或加粗标记两种形态），旧关键词
    启发式仅作无标记旧笔记的兜底——文字式公式不再整页丢失（F9）。
12. 图注框在窄图时独立加宽（≥6.8in），并按页脚上方可用高度自适应字号
    （11→8.5pt）、仍放不下则截断加省略号——长图注不再溢出压页脚（F6）。

v11（v17 F12）：
13. 区域渲染的标签扩张改贴邻迭代（只吞间距 ≤14pt 的块、逐步生长）并加
    面积上限（≤原图框 2.5 倍）——远处同版面文本（作者单位行等）不再被
    单趟并集误吞、裁剪矩形不再横跨半页。

用法：
  python make_pptx.py --note <deep-note.md> --output <out.pptx> [--pdf paper.pdf] [--key-numbers-file kn.json] [--title T] [--authors A] [--venue V]
"""

import argparse
import io
import json
import math
import re
import sys
from pathlib import Path

# 主题常量 —— Apple 极简 + McKinsey 咨询
WHITE = "FFFFFF"
INK = "1A1A1A"        # 正文墨色
GRAY = "6E6E73"       # 次级灰
LIGHT_GRAY = "D9D9D9" # 细线灰
ACCENT = "1F3864"     # 单一强调色（深蓝）
FONT = "Microsoft YaHei"
KICKER = "论文精读 · 组会汇报"


def error_output(msg, suggestion=""):
    return {"status": "error", "error": msg, "suggestion": suggestion}


# ---------------------------------------------------------------------------
# 文本清理工具
# ---------------------------------------------------------------------------

def clean_md(text):
    """清理 Markdown 标记。返回 (纯文本, 是否整段加粗)。"""
    if not text:
        return "", False
    t = text.strip()
    bold = False
    if t.startswith("**") and t.endswith("**") and len(t) > 4:
        bold = True
        t = t[2:-2]
    t = re.sub(r"\*\*(.+?)\*\*", r"\1", t)
    t = re.sub(r"`(.+?)`", r"\1", t)
    t = t.replace("*", "")
    return t.strip(), bold


def clean_md_plain(text):
    t, _ = clean_md(text)
    return t


def is_placeholder(line):
    s = line.strip()
    patterns = ["【贴图区", "【占位", "【贴图占位】", "【图片嵌入失败", "TODO"]
    return any(p in s for p in patterns)


def trim_bullet(text, max_chars=110):
    if len(text) <= max_chars:
        return text
    parts = re.split(r"(?<=[。.；;！!？?])", text)
    result = ""
    count = 0
    for p in parts:
        if p.strip():
            result += p
            count += 1
            if count >= 2:
                break
    if len(result) > max_chars + 30:
        result = result[:max_chars] + "…"
    return result if result else text[:max_chars] + "…"


def strip_source_tag(text):
    """剥离正文中的 [来源：…] 标记，返回 (纯文本, [来源标签列表])。"""
    sources = []
    def _collect(m):
        sources.append(m.group(1).strip())
        return ""
    t = re.sub(r"\[来源[：:](.+?)\]", _collect, text)
    return t.strip(), sources


def split_lead_in(text):
    """将要点按冒号切为 (引导词, 其余)，用于引导词加粗。"""
    m = re.match(r"^(.{2,30}?[：:])(\s*.+)$", text)
    if m:
        return m.group(1), m.group(2).strip()
    return None, text


# ---------------------------------------------------------------------------
# 笔记解析
# ---------------------------------------------------------------------------

def parse_note(text):
    lines = text.split("\n")
    result = {
        "title": "", "authors": "", "venue": "", "source_file": "",
        "tldr": "", "research_question": "", "contribution": "", "audience": "",
        "motivation": [], "method": [], "experiment": [], "conclusion": [],
        "questions": [], "formulas": [], "tables": [], "table_sources": [],
        "terms": [], "figure_descs": [],
    }

    for line in lines:
        if line.startswith("# "):
            result["title"] = line[2:].strip().replace(" · 精读笔记", "")
            break

    for line in lines:
        if line.startswith(">"):
            m = re.search(r"作者：(.+?)[\u3000|]\s*发表：(.+?)(?:[\u3000|]\s*来源文件：(.+?))?\s*$", line)
            if m:
                result["authors"] = m.group(1).strip()
                result["venue"] = (m.group(2) or "").strip()
                result["source_file"] = (m.group(3) or "").strip()
            break

    sections = {}
    cur_key = None
    cur_lines = []
    for line in lines:
        if line.startswith("## ") or line.startswith("### "):
            if cur_key:
                sections[cur_key] = cur_lines
            cur_key = line.lstrip("# ").strip()
            cur_lines = []
        else:
            cur_lines.append(line)
    if cur_key:
        sections[cur_key] = cur_lines

    for line in sections.get("一页速览", []):
        if "**TL;DR**" in line:
            result["tldr"] = re.sub(r"^- \*\*TL;DR\*\*[：:]\s*", "", line).strip()
        elif "**研究问题**" in line:
            result["research_question"] = re.sub(r"^- \*\*研究问题\*\*[：:]\s*", "", line).strip()
        elif "**一句话贡献**" in line:
            result["contribution"] = re.sub(r"^- \*\*一句话贡献\*\*[：:]\s*", "", line).strip()
        elif "**适合谁读**" in line:
            result["audience"] = re.sub(r"^- \*\*适合谁读\*\*[：:]\s*", "", line).strip()

    # 动机：保留原文含 [来源] 标记，后续 strip_source_tag 统一处理
    result["motivation"] = [l.strip() for l in sections.get("动机", []) if l.strip()]

    mk = next((k for k in sections if "方法拆解" in k), None)
    if mk:
        for l in sections[mk]:
            s = l.strip()
            if s:
                result["method"].append(s)
        # 公式：直取模板规定的「核心公式」块，不再靠关键词猜测——旧启发式
        # 只认含 =/softmax/Attention 等的行，文字式公式会被整页漏掉（v16 F9）
        fk = next((k for k in sections if "核心公式" in k), None)
        if fk:
            # 「核心公式」自成小节时，整节非空行即公式
            for l in sections[fk]:
                s = l.strip()
                if s and not s.startswith("```"):
                    result["formulas"].append(s)
        else:
            in_formula = False
            for l in sections[mk]:
                s = l.strip()
                if "核心公式" in s:
                    in_formula = True
                    rest = re.sub(r"^\*\*核心公式\*\*[：:]\s*", "", s).strip()
                    if rest:
                        result["formulas"].append(rest)
                    continue
                if in_formula:
                    if (s.startswith("**白话") or s.startswith("**为何")
                            or s.startswith("**算法步骤") or s.startswith("[来源")):
                        break
                    if s and not s.startswith("```"):
                        result["formulas"].append(s)
        if not result["formulas"]:
            # 兜底：没有「核心公式」块的旧笔记沿用关键词启发式
            for s in result["method"]:
                if any(c in s for c in ["=", "softmax", "Attention", "MultiHead", "PE(", "FFN", "max(0"]):
                    if not s.startswith("白话") and not s.startswith("为何"):
                        result["formulas"].append(s)

    ek = next((k for k in sections if "实验与结果" in k), None)
    if ek:
        cur_tbl = []
        cur_src = ""

        def _flush_table(src_override=None):
            nonlocal cur_tbl, cur_src
            if cur_tbl:
                result["tables"].append(cur_tbl)
                result["table_sources"].append(
                    cur_src if src_override is None else src_override)
                cur_tbl = []
                cur_src = ""

        for l in sections[ek]:
            s = l.strip()
            if s.startswith("|") and "|" in s[1:]:
                cur_tbl.append(s)
            elif not s:
                # 空行不触发 flush：表格后的独立 [来源] 行应归属该表，
                # 需等到下一个非空行再决定来源归属
                continue
            else:
                sm = re.search(r"\[来源[：:](.+?)\]", s)
                # 独立成行的 [来源：...]（模板格式）：紧跟在表格之后时是该表的
                # 来源标注，不是下一张表的前置来源（旧逻辑会把表号整体错位一格）
                standalone_src = bool(sm) and bool(
                    re.fullmatch(r"\*{0,2}\[来源[：:].+?\]\*{0,2}", s))
                if cur_tbl and standalone_src:
                    _flush_table(sm.group(1).strip())
                    result["experiment"].append(s)
                    continue
                _flush_table()
                if sm:
                    cur_src = sm.group(1).strip()
                if s:
                    result["experiment"].append(s)
        _flush_table()

    ck = next((k for k in sections if "结论与局限" in k), None)
    if ck:
        result["conclusion"] = [l.strip() for l in sections[ck] if l.strip()]

    qks = [k for k in sections if "批判性提问" in k or k in ("方法假设", "实验公平性", "复现缺口")]
    for qk in qks:
        for l in sections[qk]:
            s = l.strip()
            if re.match(r"^(\d+)\.\s*(.+)", s):
                result["questions"].append(s)

    tk = next((k for k in sections if "术语表" in k), None)
    if tk:
        for l in sections[tk]:
            s = l.strip()
            if s.startswith("|") and not re.match(r"^\|[\s-]+\|", s):
                cells = [c.strip() for c in s.split("|")[1:-1]]
                if len(cells) >= 2 and cells[0] and not cells[0].startswith("英文"):
                    result["terms"].append(f"{cells[0]} — {cells[1]}")

    for l in lines:
        s = l.strip()
        if re.search(r"[Ff]igure\s*\d", s) and len(s) > 20:
            result["figure_descs"].append(s[:150])

    return result


# ---------------------------------------------------------------------------
# 关键数字加载（Agent 策展 JSON，脚本不做正则猜测）
# ---------------------------------------------------------------------------

def load_key_numbers(json_path):
    """从 JSON 文件加载 Agent 策展的关键数字。
    JSON 为数组，每项 {"value": "...", "label": "...", "note": "..."(可选)}。
    返回 (items, error_msg)。items 为 None 表示不生成关键数字页。"""
    if not json_path:
        return None, None
    p = Path(json_path)
    if not p.exists():
        return None, None
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception as e:
        return None, f"读取 key-numbers JSON 失败：{e}"
    if not isinstance(data, list) or len(data) == 0:
        return None, None
    items = []
    for item in data:
        value = item.get("value", "").strip()
        label = item.get("label", "").strip()
        note = item.get("note", "").strip()
        if not value or not label:
            continue
        if len(label) > 40:
            return None, f"key-numbers label 过长（>40字）：'{label}'，请缩短"
        items.append({"value": value, "label": label, "note": note})
    if len(items) < 2:
        return None, None  # 不足 2 项，不生成关键数字页
    return items[:4], None  # 最多 4 项


# ---------------------------------------------------------------------------
# 图片提取 + 图注对位
# ---------------------------------------------------------------------------

# 图内文字层检测阈值：图片放置框内的独立文本层字符数达到此值，判定该图的
# 文字标注不在图片 XObject 内（期刊排版常见：图框是图片、文字是叠加的文本
# 层），抽 XObject 会得到空框图，须改用区域渲染（v15 F1）
TEXT_LAYER_MIN_CHARS = 10


def _text_layer_chars(page, bbox):
    """统计落在图片放置框内的「图内标签」文本层字符数。

    只计短块（≤60 字符）且排除图注块：正文/图注恰好压在一个未实际绘制的
    图片放置框上时（如 V-Net 第 9 页的隐藏 XObject，框内是图注与正文），
    长 prose 块不应触发区域渲染——真正的图内标签都是短块。"""
    try:
        import fitz
        rect = fitz.Rect(bbox[0] - 2, bbox[1] - 2, bbox[2] + 2, bbox[3] + 2)
        chars = 0
        for b in page.get_text("blocks"):
            txt = b[4].strip()
            if not txt or len(txt) > 60:
                continue
            if re.match(r"(?:Figure|Fig\.?|图)\s*\d", txt):
                continue
            bx = fitz.Rect(b[:4])
            inter = bx & rect
            if not inter.is_empty and inter.get_area() > 0.6 * bx.get_area():
                chars += len(txt)
        return chars
    except Exception:
        return 0


def _region_render_png(page, bbox, dpi=200, pad=4, avoid=None):
    """按图片放置框区域渲染页面（外扩 pad pt），保留叠加在图片上的文本层。
    返回 (png_bytes, w_px, h_px)，失败返回 None。

    图外标签处理：饼图/散点图等的标签常排在图片框之外（仍是文本层），
    只按框裁剪会把标签切掉一半。故先把裁剪区扩张，吞入附近的「标签状」
    文本块（短文本、窄块、非图注开头、不以句末标点结尾）。

    扩张方式（v17 F12）：贴邻迭代——只吞与当前裁剪框间距 ≤14pt 的块，
    逐步生长。旧单趟并集会把 40+pt 外的同版面文本（如论文首页的作者
    单位行）一并吞入、裁剪矩形横跨半页。真标签都贴着图（实测 ≤11pt）。
    另设面积上限：裁剪面积不超过原图框的 2.5 倍，防止链式误吞。

    avoid（v18 F13）：配对图注的 bbox。图注由 PPT 单独排版，扩张不得
    越过图注——图注自身的续行块不以 Figure 开头、能骗过上面的图注
    过滤，链式生长会连图注之后的页脚一并吞入（DDPM 图 1 实测）。
    按图注相对原图框的方位，把生长后的裁剪边收回到图注近边外 2pt。"""
    try:
        import fitz
        clip = fitz.Rect(bbox[0], bbox[1], bbox[2], bbox[3])
        base_area = max(clip.get_area(), 1.0)
        outer = fitz.Rect(clip.x0 - 64, clip.y0 - 64,
                          clip.x1 + 64, clip.y1 + 64)
        page_w = page.rect.width
        cands = []
        for b in page.get_text("blocks"):
            txt = b[4].strip()
            if not txt or len(txt) > 100:
                continue  # 长块是正文段落，不是图标签
            if re.match(r"(?:Figure|Fig\.?|图)\s*\d", txt):
                continue  # 图注块不吞（图注由 PPT 单独排版）
            if re.search(r"[。.!?；;]\s*$", txt):
                continue  # 以句末标点结尾的是正文句子（如"……如图 1 所示。"），不是标签
            bx = fitz.Rect(b[:4])
            if bx.width > 0.45 * page_w:
                continue  # 宽块是正文行
            if bx.intersects(outer):
                cands.append(bx)

        def _gap(a, b):
            dx = max(b.x0 - a.x1, a.x0 - b.x1, 0.0)
            dy = max(b.y0 - a.y1, a.y0 - b.y1, 0.0)
            return max(dx, dy)

        changed = True
        while changed:
            changed = False
            for bx in list(cands):
                if _gap(clip, bx) <= 14:
                    grown = clip | bx
                    if grown.get_area() <= 2.5 * base_area:
                        clip = grown
                        cands.remove(bx)
                        changed = True
        clip = fitz.Rect(clip.x0 - pad, clip.y0 - pad,
                         clip.x1 + pad, clip.y1 + pad)
        if avoid is not None:
            av = fitz.Rect(avoid)
            orig = fitz.Rect(bbox[0], bbox[1], bbox[2], bbox[3])
            if av.y0 >= orig.y1 - 4 or \
                    av.y0 > orig.y0 + 0.6 * orig.height:
                # 图注在图下方，或压在并集下部（图片自带白边填充时图注
                # 会落进并集框，如 DDPM 图 1）；图注占版面独立空间，
                # 收回下边不会切到面板的可见内容
                if av.y0 - 2 > clip.y0 + 10:
                    clip.y1 = min(clip.y1, av.y0 - 2)
            elif av.y1 <= orig.y0 + 4 or \
                    av.y1 < orig.y0 + 0.4 * orig.height:
                if av.y1 + 2 < clip.y1 - 10:
                    clip.y0 = max(clip.y0, av.y1 + 2)
            elif av.x0 >= orig.x1 - 4:  # 图注在图右侧
                clip.x1 = min(clip.x1, av.x0 - 2)
            elif av.x1 <= orig.x0 + 4:  # 图注在图左侧
                clip.x0 = max(clip.x0, av.x1 + 2)
        clip &= page.rect
        pix = page.get_pixmap(dpi=dpi, clip=clip)
        return pix.tobytes("png"), pix.w, pix.h
    except Exception:
        return None


def _char_em(ch):
    """单字符的近似 em 宽度（与 KN 页估算同权重）。"""
    if ch == "%":
        return 0.85
    if ch in "→←↑↓" or ord(ch) >= 0x2E80:
        return 1.0
    if ch in ".,:; ":
        return 0.30
    if ch in "-+/":
        return 0.45
    return 0.56


def _text_em(s):
    return sum(_char_em(c) for c in s)


def _fit_caption(text, width_in, avail_h_in):
    """给图注选字号：按框宽估算折行数，在可用高度内取最大字号（11→8.5pt）；
    仍放不下则按可容纳行数截断并加省略号。返回 (text, size_pt)。"""
    for sz in (11, 10, 9, 8.5):
        cap_em = width_in * 72.0 / sz * 0.94  # 每行 em 容量（留 6% 余量）
        lines = max(1, math.ceil(_text_em(text) / cap_em))
        if lines * (sz * 1.2 / 72.0) <= avail_h_in:
            return text, sz
    sz = 8.5
    cap_em = width_in * 72.0 / sz * 0.94
    max_lines = max(1, int(avail_h_in / (sz * 1.2 / 72.0)))
    budget = cap_em * max_lines - 1.0  # 留省略号的位置
    acc = 0.0
    for i, ch in enumerate(text):
        acc += _char_em(ch)
        if acc > budget:
            return text[:i].rstrip() + "…", sz
    return text, sz


def _maybe_region_render(page, ib, w, h, bbox):
    """图含独立文本层时用区域渲染替换 XObject 提取结果，否则原样返回。
    返回 (img_bytes, w, h)。"""
    if bbox is None:
        return ib, w, h
    if _text_layer_chars(page, bbox) < TEXT_LAYER_MIN_CHARS:
        return ib, w, h
    rendered = _region_render_png(page, bbox)
    if rendered is None:
        return ib, w, h
    png, rw, rh = rendered
    return png, rw, rh


def extract_images_from_pdf(pdf_path, max_images=4, min_size=200):
    """用 PyMuPDF (fitz) 从 PDF 提取内嵌图片，PIL 像素统计过滤。
    返回 [(img_bytes, page_num, w, h, mean, std, bbox), ...] 或 None。
    bbox 为图片在 PDF 页面上的位置 (x0, y0, x1, y1)，用于图注对位。"""
    try:
        import fitz
    except ImportError:
        return None
    try:
        from PIL import Image, ImageStat
    except ImportError:
        return None

    candidates = []
    try:
        doc = fitz.open(pdf_path)
        for pnum in range(len(doc)):
            page = doc[pnum]
            # 获取页面上所有图片的放置信息（含 bbox）
            img_infos = page.get_image_info()
            for img_info in page.get_images(full=True):
                xref = img_info[0]
                try:
                    bi = doc.extract_image(xref)
                    ib = bi["image"]
                    w = bi.get("width", 0)
                    h = bi.get("height", 0)
                    if w < min_size or h < min_size:
                        continue
                    # 第 1 页（封面页）装饰图门槛：宽或高 <400px 不作内容图
                    # （如期刊 logo 300x300，靠尺寸与位置双重排除）
                    if pnum == 0 and (w < 400 or h < 400):
                        continue
                    ratio = w / h
                    if ratio > 4.0 or ratio < 0.25:
                        continue
                    img = Image.open(io.BytesIO(ib))
                    stat = ImageStat.Stat(img)
                    mean_val = sum(stat.mean) / len(stat.mean)
                    std_val = sum(stat.stddev) / len(stat.stddev)
                    if std_val < 8:
                        continue
                    if (mean_val < 6 or mean_val > 249) and std_val < 15:
                        continue
                    info_score = std_val * (1 + (w * h) / 1000000)
                    # 查找该 xref 在页面上的 bbox（get_image_info 无 xref 字段，
                    # 须用 get_image_rects(xref) 取放置框）
                    bbox = None
                    try:
                        rects = page.get_image_rects(xref)
                        if rects:
                            r0 = rects[0]
                            bbox = (r0.x0, r0.y0, r0.x1, r0.y1)
                    except Exception:
                        bbox = None
                    # 整页背景图排除：bbox 覆盖页面 ≥90% 的是版式背景层，非内容图
                    if bbox:
                        page_area = page.rect.width * page.rect.height
                        if page_area > 0:
                            cover = ((bbox[2] - bbox[0]) * (bbox[3] - bbox[1])) / page_area
                            if cover >= 0.9:
                                continue
                    candidates.append((ib, pnum + 1, w, h, mean_val, std_val, info_score, bbox))
                except Exception:
                    continue
        doc.close()
    except Exception:
        pass

    candidates.sort(key=lambda x: x[6], reverse=True)
    selected = candidates[:max_images]
    # 入选图含独立文本层时改用区域渲染（与图注路径同口径，v15 F1）：
    # doc 已关闭，重开后逐张替换
    try:
        import fitz
        doc2 = fitz.open(pdf_path)
        fixed = []
        for c in selected:
            ib, pnum1, w, h, mean_v, std_v, _score, bbox = c
            if bbox is not None and 1 <= pnum1 <= len(doc2):
                ib, w, h = _maybe_region_render(doc2[pnum1 - 1], ib, w, h, bbox)
            fixed.append((ib, pnum1, w, h, mean_v, std_v, bbox))
        doc2.close()
        return fixed
    except Exception:
        return [(c[0], c[1], c[2], c[3], c[4], c[5], c[7]) for c in selected]


def _truncate_caption_body(caption_body, max_caption=300):
    """图注正文词边界截断：优先在完整句号处断，其次在空格处加省略号。"""
    if len(caption_body) <= max_caption:
        return caption_body
    truncated = caption_body[:max_caption]
    last_period = max(truncated.rfind(". "), truncated.rfind("。"))
    if last_period > max_caption * 0.5:
        return truncated[:last_period + 1]
    last_space = truncated.rfind(" ")
    if last_space > max_caption * 0.5:
        return truncated[:last_space] + "…"
    return truncated + "…"


def _page_caption_candidates(page, max_caption=300):
    """提取一页中所有以 Figure/Fig/图 N 开头的图注块。

    返回 [(fig_num_str, caption_text, bbox), ...]（按块在页面中的顺序）。
    仅匹配块首，避免把正文中间提到的 "Figure N" 当图注；正文段落若以
    "图N 展示了..." 开头也会命中，由调用方按与图片的距离择优。
    """
    candidates = []
    blocks = page.get_text("dict")
    for block in blocks.get("blocks", []):
        if block.get("type") != 0:  # 只看文本块
            continue
        lines = []
        for line in block.get("lines", []):
            span_text = "".join(span.get("text", "") for span in line.get("spans", []))
            lines.append(span_text)
        block_text = " ".join(lines).strip()
        if not block_text:
            continue
        m = re.match(r"(?:Figure|Fig\.?|图)\s*(\d+)\.?\s*(.+)", block_text, re.IGNORECASE)
        if m and len(m.group(2)) >= 5:
            fig_num = m.group(1)
            caption_body = m.group(2).strip()
            caption_body = re.sub(r"^[:：。\s]+", "", caption_body)
            caption_body = _truncate_caption_body(caption_body, max_caption)
            caption = f"Figure {fig_num}. {caption_body}"
            candidates.append((fig_num, caption, block.get("bbox")))
    return candidates


def extract_figure_caption_from_pdf(pdf_path, page_num, img_bbox=None, max_caption=300):
    """从 PDF 指定页（仅同一页，不跨页）提取 Figure/Fig 图注原文。
    img_bbox: 图片在页面上的位置 (x0,y0,x1,y1)，用于多图注时选最近的。
    返回图注文本或 None。"""
    try:
        import fitz
    except ImportError:
        return None
    try:
        doc = fitz.open(pdf_path)
        pidx = page_num - 1
        if pidx < 0 or pidx >= len(doc):
            doc.close()
            return None
        page = doc[pidx]
        caption_candidates = [(cap, num, bbox) for num, cap, bbox
                                in _page_caption_candidates(page, max_caption)]
        doc.close()

        if not caption_candidates:
            return None

        # 只有一个图注块 → 直接返回
        if len(caption_candidates) == 1:
            return caption_candidates[0][0]

        # 多个图注块 → 选与图片位置最近的
        if img_bbox and all(c[2] is not None for c in caption_candidates):
            img_cx = (img_bbox[0] + img_bbox[2]) / 2
            img_cy = (img_bbox[1] + img_bbox[3]) / 2
            best = None
            best_dist = float("inf")
            for caption, fig_num, bbox in caption_candidates:
                cap_cx = (bbox[0] + bbox[2]) / 2
                cap_cy = (bbox[1] + bbox[3]) / 2
                dist = (img_cx - cap_cx) ** 2 + (img_cy - cap_cy) ** 2
                if dist < best_dist:
                    best_dist = dist
                    best = caption
            return best

        # 拿不到 bbox → 取第一个图注块
        return caption_candidates[0][0]
    except Exception:
        return None


def _figure_panel_group(page, seed_idx, img_cands, used_img, captions, cap_idx):
    """F13：为已配对的种子面板找同属一幅复合图的其余面板，返回索引列表
    （含种子）。复合图在 PDF 里常是多张独立光栅图排成行/列/网格，贪心
    配对只取离图注最近的一张，图页便只剩一个面板。

    候选面板须同时满足：
    - 未被任何图注配对占用；
    - 中心距本图注不比距同页任一其他图注远，且与本图注之间不隔着
      另一条图注（纵向中心不落在两者之间）；
    - 水平方向落在「图注 ∪ 种子面板」横向跨度外扩 36pt 内（图注通常
      横贯整幅图宽；此条主要挡双栏版面另一栏的无关图）；
    - 宽、高均在种子面板的 1/3–3 倍内（同一复合图的面板尺寸相近；
      此条挡住「大图吞邻页小图组」——如 V-Net 图 5 的整幅柱状图与上方
      另一图的 MRI 小格仅隔 18pt、对齐又合规，无此条会被误并）。
    然后从种子出发迭代生长：与当前并集行对齐或列对齐（投影重叠 ≥
    较小边 50%）且间距 ≤100pt 的候选并入（实测面板间距：YOLO 图 1
    为 88.8pt、CLIP 图 21 列间 62.4pt / 行间 12.9pt）；并集面积超过
    页面 60% 即不再吞入，防止链式误吞整页。"""
    try:
        import fitz
    except ImportError:
        return [seed_idx]
    cap_bbox = captions[cap_idx][2]
    if cap_bbox is None:
        return [seed_idx]
    seed_bbox = img_cands[seed_idx][3]
    seed_w = seed_bbox[2] - seed_bbox[0]
    seed_h = seed_bbox[3] - seed_bbox[1]

    def _size_ok(bbox):
        w = bbox[2] - bbox[0]
        h = bbox[3] - bbox[1]
        return (seed_w / 3 <= w <= seed_w * 3
                and seed_h / 3 <= h <= seed_h * 3)

    cap_cx = (cap_bbox[0] + cap_bbox[2]) / 2
    cap_cy = (cap_bbox[1] + cap_bbox[3]) / 2
    span_x0 = min(cap_bbox[0], seed_bbox[0]) - 36
    span_x1 = max(cap_bbox[2], seed_bbox[2]) + 36
    others = [c[2] for j, c in enumerate(captions)
              if j != cap_idx and c[2] is not None]

    def _eligible(bbox):
        cx = (bbox[0] + bbox[2]) / 2
        cy = (bbox[1] + bbox[3]) / 2
        if bbox[2] < span_x0 or bbox[0] > span_x1:
            return False
        d2 = (cx - cap_cx) ** 2 + (cy - cap_cy) ** 2
        for ob in others:
            ocx = (ob[0] + ob[2]) / 2
            ocy = (ob[1] + ob[3]) / 2
            if (cx - ocx) ** 2 + (cy - ocy) ** 2 < d2:
                return False  # 离别的图注更近
            lo, hi = min(cy, cap_cy), max(cy, cap_cy)
            if lo < ocy < hi:
                return False  # 与本图注之间隔着另一条图注
        return True

    pool = [i for i in range(len(img_cands))
            if i != seed_idx and i not in used_img
            and _eligible(img_cands[i][3])
            and _size_ok(img_cands[i][3])]
    group = [seed_idx]
    union = fitz.Rect(seed_bbox)
    page_area = page.rect.width * page.rect.height
    changed = True
    while changed:
        changed = False
        for i in list(pool):
            b = fitz.Rect(img_cands[i][3])
            y_ov = min(union.y1, b.y1) - max(union.y0, b.y0)
            x_ov = min(union.x1, b.x1) - max(union.x0, b.x0)
            if y_ov < 0.5 * min(union.height, b.height) and \
                    x_ov < 0.5 * min(union.width, b.width):
                continue  # 既不行对齐也不列对齐
            dx = max(b.x0 - union.x1, union.x0 - b.x1, 0.0)
            dy = max(b.y0 - union.y1, union.y0 - b.y1, 0.0)
            if max(dx, dy) > 100:
                continue
            grown = union | b
            if page_area > 0 and grown.get_area() > 0.6 * page_area:
                continue
            union = grown
            group.append(i)
            pool.remove(i)
            changed = True
    return group


def extract_figures_from_pdf(pdf_path, max_figures=10, min_size=200, max_ratio=6.0):
    """按图注驱动提取论文插图：逐页找 Figure/图N 图注块，把同页内容图按
    与图注的距离贪心配对。返回 [(img_bytes, page_num, fig_num, caption, w, h), ...]，
    按图号升序；无可配对插图时返回 []，PyMuPDF/PIL 不可用时返回 None。

    旧路径 extract_images_from_pdf 是「全篇图片按信息量分数取 top-N」，
    插图稍多就漏提（且与图号无关）。本函数以图注为锚：
    - 覆盖全部有图注的插图（上限 max_figures），按图号出页
    - 整页背景图（bbox 覆盖页面 ≥90%）排除；第 1 页宽或高 <400px 的
      装饰图（如期刊 logo）排除
    - 长宽比上限放宽到 max_ratio，容纳宽幅截图类插图（如 1655x345 的示意图）
    - 复合图（多张光栅图排成行/列/网格、共用一条图注）整组并集区域渲染
      成一张完整插图，不再只取离图注最近的单个面板（v18 F13）
    """
    try:
        import fitz
    except ImportError:
        return None
    try:
        from PIL import Image, ImageStat
    except ImportError:
        return None

    figures = []
    seen_fig_nums = set()
    try:
        doc = fitz.open(pdf_path)
        for pnum in range(len(doc)):
            page = doc[pnum]
            captions = _page_caption_candidates(page)
            if not captions:
                continue

            # 本页图片候选：按 xref 去重（保留面积最大的放置框）
            # 注意：get_image_info() 的字典不含 xref，放置框须用 get_image_rects(xref) 取
            by_xref = {}
            for img_info in page.get_images(full=True):
                xref = img_info[0]
                try:
                    rects = page.get_image_rects(xref)
                except Exception:
                    rects = []
                for r in rects:
                    bbox = (r.x0, r.y0, r.x1, r.y1)
                    area = (bbox[2] - bbox[0]) * (bbox[3] - bbox[1])
                    if xref not in by_xref or area > by_xref[xref][1]:
                        by_xref[xref] = (bbox, area)

            page_area = page.rect.width * page.rect.height
            img_cands = []
            for xref, (bbox, area) in by_xref.items():
                if page_area > 0 and area / page_area >= 0.9:
                    continue  # 整页背景层
                try:
                    bi = doc.extract_image(xref)
                    ib = bi["image"]
                    w = bi.get("width", 0)
                    h = bi.get("height", 0)
                except Exception:
                    continue
                if w < min_size or h < min_size:
                    continue
                if pnum == 0 and (w < 400 or h < 400):
                    continue  # 封面页装饰图（如期刊 logo 300x300）
                ratio = w / h
                if ratio > max_ratio or ratio < 1 / max_ratio:
                    continue
                try:
                    img = Image.open(io.BytesIO(ib))
                    stat = ImageStat.Stat(img)
                    mean_val = sum(stat.mean) / len(stat.mean)
                    std_val = sum(stat.stddev) / len(stat.stddev)
                except Exception:
                    continue
                if std_val < 8:
                    continue
                if (mean_val < 6 or mean_val > 249) and std_val < 15:
                    continue
                img_cands.append((ib, w, h, bbox))
            if not img_cands:
                continue

            # 贪心配对：所有 (图, 图注) 组合按中心距离升序，互不冲突地指派
            pairs = []
            for ci, (fig_num, cap_text, cap_bbox) in enumerate(captions):
                if cap_bbox is None:
                    continue
                cap_cx = (cap_bbox[0] + cap_bbox[2]) / 2
                cap_cy = (cap_bbox[1] + cap_bbox[3]) / 2
                for ii2, (ib, w, h, bbox) in enumerate(img_cands):
                    img_cx = (bbox[0] + bbox[2]) / 2
                    img_cy = (bbox[1] + bbox[3]) / 2
                    dist = (img_cx - cap_cx) ** 2 + (img_cy - cap_cy) ** 2
                    pairs.append((dist, ii2, ci))
            pairs.sort(key=lambda x: x[0])
            used_img = set()
            used_cap = set()
            assignments = []
            for dist, ii2, ci in pairs:
                if ii2 in used_img or ci in used_cap:
                    continue
                used_img.add(ii2)
                used_cap.add(ci)
                assignments.append((ci, ii2))
            for ci, ii2 in assignments:
                fig_num, cap_text, cap_bbox = captions[ci]
                try:
                    fnum_int = int(fig_num)
                except ValueError:
                    continue
                if fnum_int in seen_fig_nums:
                    continue
                seen_fig_nums.add(fnum_int)
                ib, w, h, bbox = img_cands[ii2]
                # 复合图多面板：种子面板之外还有同图面板时，整组并集区域
                # 渲染成一张完整插图（v18 F13）；渲染失败退回单面板路径
                group = _figure_panel_group(page, ii2, img_cands, used_img,
                                             captions, ci)
                if len(group) > 1:
                    used_img.update(group)
                    ux0 = min(img_cands[g][3][0] for g in group)
                    uy0 = min(img_cands[g][3][1] for g in group)
                    ux1 = max(img_cands[g][3][2] for g in group)
                    uy1 = max(img_cands[g][3][3] for g in group)
                    rendered = _region_render_png(page, (ux0, uy0, ux1, uy1),
                                                  avoid=cap_bbox)
                    if rendered is not None:
                        png, rw, rh = rendered
                        figures.append((png, pnum + 1, fnum_int, cap_text, rw, rh))
                        continue
                # 图含独立文本层时改用区域渲染，避免图页只剩空框（v15 F1）
                ib, w, h = _maybe_region_render(page, ib, w, h, bbox)
                figures.append((ib, pnum + 1, fnum_int, cap_text, w, h))
        doc.close()
    except Exception:
        pass

    figures.sort(key=lambda x: x[2])
    return figures[:max_figures]


# ---------------------------------------------------------------------------
# 矢量图兜底：整页 pixmap 渲染
# ---------------------------------------------------------------------------

def render_vector_figure_pages(pdf_path, max_pages=4, dpi=200):
    """矢量图兜底：当 PDF 提取不到内嵌光栅图时，渲染含 Figure/图 图注的整页。

    某些论文（如 GRF）的插图是矢量图形而非内嵌光栅图，
    extract_images_from_pdf 提取不到任何图片。此函数扫描各页文本块，
    找到含 "Figure N." / "Fig. N." / "图N" 图注块（caption 形式，块首匹配）的页面，
    用 page.get_pixmap(dpi) 渲染整页为 PNG 图像作为配图。中英文图注兼支持。

    渲染图是整页截图，不经过 PIL 纯色/黑图过滤（整页不会是纯色）。
    返回 [(img_bytes, page_num, w_px, h_px), ...] 或 None（PyMuPDF 不可用时）。"""
    try:
        import fitz
    except ImportError:
        return None

    results = []
    try:
        doc = fitz.open(pdf_path)
        for pnum in range(len(doc)):
            if len(results) >= max_pages:
                break
            page = doc[pnum]
            # 检查该页是否有 Figure/Fig 图注块（caption 形式：块首匹配）
            blocks = page.get_text("dict")
            has_caption = False
            for block in blocks.get("blocks", []):
                if block.get("type") != 0:
                    continue
                lines = []
                for line in block.get("lines", []):
                    span_text = "".join(span.get("text", "") for span in line.get("spans", []))
                    lines.append(span_text)
                block_text = " ".join(lines).strip()
                if re.match(r"(?:Figure|Fig\.?|图)\s*\d+", block_text, re.IGNORECASE):
                    has_caption = True
                    break
            if not has_caption:
                continue
            # 渲染整页为 pixmap
            mat = fitz.Matrix(dpi / 72.0, dpi / 72.0)
            pix = page.get_pixmap(matrix=mat)
            img_bytes = pix.tobytes("png")
            results.append((img_bytes, pnum + 1, pix.width, pix.height))
        doc.close()
    except Exception:
        pass

    return results


# ---------------------------------------------------------------------------
# 表格分页均衡
# ---------------------------------------------------------------------------

def balance_table_rows(rows, header, max_per_page=10, min_last=3):
    """将表格数据行均衡分页，续页重复表头。
    rows: 数据行列表（不含表头）
    header: 表头行
    返回 [[header+rows_page1], [header+rows_page2], ...]"""
    if not rows:
        return [[header]]
    # 先按 max_per_page 分页
    pages = [rows[i:i+max_per_page] for i in range(0, len(rows), max_per_page)]
    # 均衡：若最后一页不足 min_last 行，从倒数第二页移行
    while len(pages) >= 2 and len(pages[-1]) < min_last:
        prev = pages[-2]
        need = min_last - len(pages[-1])
        if len(prev) <= need + min_last:
            break  # 移了会让前一页太少，停止
        moved = prev[-need:]
        pages[-2] = prev[:-need]
        pages[-1] = moved + pages[-1]
    # 每页前面加表头
    return [[header] + p for p in pages]


# ---------------------------------------------------------------------------
# PPT 生成
# ---------------------------------------------------------------------------

def try_import_pptx():
    try:
        from pptx import Presentation
        from pptx.util import Inches, Pt
        return True
    except ImportError:
        return False


def make_pptx(note_data, output_path, overrides, pdf_path=None, key_numbers=None):
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.enum.text import PP_ALIGN
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE

    title = overrides.get("title") or note_data["title"] or "未命名论文"
    authors = overrides.get("authors") or note_data["authors"] or "未知作者"
    venue = overrides.get("venue") or note_data["venue"] or "未知出处"

    short_title = title[:20] + "…" if len(title) > 20 else title

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    pg_ctr = [1]

    def _set_font(run, sz, bold=False, color=INK, italic=False):
        run.font.size = Pt(sz)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = RGBColor.from_string(color)
        run.font.name = FONT

    def cblk(slide, chex, l, t, w, h):
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor.from_string(chex)
        sh.line.fill.background()
        return sh

    def atxt(slide, l, t, w, h, text, sz=14, bold=False, color=INK,
             align=PP_ALIGN.LEFT, line_spacing=1.15, spacing_pt=0):
        tb = slide.shapes.add_textbox(l, t, w, h)
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = text
        _set_font(run, sz, bold, color)
        p.alignment = align
        try:
            p.line_spacing = line_spacing
            if spacing_pt:
                p.space_after = Pt(spacing_pt)
        except Exception:
            pass
        return tb

    def footer(slide, src):
        """页脚：上方浅灰细线 + 左侧来源 + 右侧页码，9pt 灰。"""
        cblk(slide, LIGHT_GRAY, Inches(0.5), Inches(6.95), Inches(12.3), Pt(0.75))
        atxt(slide, Inches(0.5), Inches(7.02), Inches(10.5), Inches(0.35),
             f"{short_title} · 来源：{src}", sz=9, color=GRAY)
        atxt(slide, Inches(11.0), Inches(7.02), Inches(1.8), Inches(0.35),
             str(pg_ctr[0]), sz=9, color=GRAY, align=PP_ALIGN.RIGHT)

    def title_header(sl, stitle):
        """内容页标题：30pt 墨色粗体 + 下方 0.75pt 浅灰细线。"""
        atxt(sl, Inches(0.9), Inches(0.35), Inches(11.5), Inches(0.8),
             stitle, sz=30, bold=True, color=INK, line_spacing=1.1)
        cblk(sl, LIGHT_GRAY, Inches(0.9), Inches(1.15), Inches(11.5), Pt(0.75))

    # ---- 封面：左对齐大字 + kicker + 2pt 强调色短线 ----
    s0 = prs.slides.add_slide(blank)
    # kicker（11pt 灰，字距拉开感）
    atxt(s0, Inches(0.9), Inches(1.0), Inches(8), Inches(0.4),
         KICKER, sz=11, color=GRAY)
    # 标题（40-44pt 墨色粗体，左对齐，行距1.1）
    title_sz = 40 if len(title) <= 40 else 36
    atxt(s0, Inches(0.9), Inches(1.5), Inches(11.5), Inches(2.0),
         title, sz=title_sz, bold=True, color=INK, line_spacing=1.1)
    # 2pt 强调色短线（宽1.2英寸）
    cblk(s0, ACCENT, Inches(0.9), Inches(3.6), Inches(1.2), Pt(2))
    # 作者（14pt 灰）
    atxt(s0, Inches(0.9), Inches(3.9), Inches(11.5), Inches(0.5),
         authors, sz=14, color=GRAY)
    # 出处（12pt 灰）
    atxt(s0, Inches(0.9), Inches(4.4), Inches(11.5), Inches(0.4),
         venue, sz=12, color=GRAY)
    # 底部细线 + 小字
    cblk(s0, LIGHT_GRAY, Inches(0.9), Inches(6.8), Inches(11.5), Pt(0.5))
    atxt(s0, Inches(0.9), Inches(6.9), Inches(11.5), Inches(0.35),
         "论文精读助手生成 · 组会汇报", sz=9, color=GRAY)

    # ---- 内容页（极简：30pt标题 + 17-18pt正文 + 引导词加粗 + ≤4条） ----
    def content_slide(stitle, bullets, src, max_b=4):
        filtered = [b for b in bullets if not is_placeholder(b)]
        if not filtered:
            filtered = ["笔记未提供"]
        cleaned = []
        page_sources = []
        for b in filtered:
            # 剥离 [来源] 标记
            txt, srcs = strip_source_tag(b)
            page_sources.extend(srcs)
            txt = clean_md_plain(txt)
            txt = trim_bullet(txt, 110)
            if txt:
                cleaned.append(txt)
        chunks = [cleaned[i:i+max_b] for i in range(0, len(cleaned), max_b)] or [["笔记未提供"]]
        # 合并来源标签
        src_combined = src
        if page_sources:
            uniq = list(dict.fromkeys(page_sources))
            src_combined = ", ".join(uniq[:3])

        for ci, chunk in enumerate(chunks):
            sl = prs.slides.add_slide(blank)
            t = stitle if ci == 0 else f"{stitle}（续{ci}）"
            title_header(sl, t)
            # 正文区域：17pt，行距1.3，段后12pt，引导词加粗
            tb = sl.shapes.add_textbox(Inches(0.9), Inches(1.45),
                                       Inches(11.5), Inches(5.0))
            tf = tb.text_frame
            tf.word_wrap = True
            for i, b in enumerate(chunk):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                lead, rest = split_lead_in(b)
                if lead:
                    r1 = p.add_run()
                    r1.text = lead + " "
                    _set_font(r1, 17, bold=True, color=INK)
                    r2 = p.add_run()
                    r2.text = rest
                    _set_font(r2, 17, bold=False, color=INK)
                else:
                    r = p.add_run()
                    r.text = b
                    _set_font(r, 17, bold=False, color=INK)
                try:
                    p.line_spacing = 1.3
                    p.space_after = Pt(12)
                except Exception:
                    pass
            footer(sl, src_combined)
            pg_ctr[0] += 1

    # ---- 关键数字页（Agent 策展 JSON 渲染） ----
    def key_numbers_slide(numbers, src):
        if not numbers or len(numbers) < 2:
            return False
        sl = prs.slides.add_slide(blank)
        title_header(sl, "关键数字")
        n = len(numbers)
        # 卡片横排，等宽
        margin = 0.9
        gap = 0.3
        total_w = 13.333 - 2 * margin
        card_w = (total_w - gap * (n - 1)) / n
        card_h = 2.5
        top = 2.2
        for i, item in enumerate(numbers):
            left = margin + i * (card_w + gap)
            value = item.get("value", "")
            label = item.get("label", "")
            note = item.get("note", "")
            # 大数字强调色粗体，基准 40pt；长 value（如 "27%→14%"）按估算
            # 文本宽度自适应缩小字号，避免换行后第二行压到 label（v14 F2）
            def _est_em(s):
                w = 0.0
                for ch in s:
                    if ch == "%":
                        w += 0.85
                    elif ch in "→←↑↓" or ord(ch) >= 0x2E80:
                        w += 1.0
                    elif ch in ".,:; ":
                        w += 0.30
                    elif ch in "-+/":
                        w += 0.45
                    else:
                        w += 0.56
                return w

            vsz = 40
            est_w = _est_em(value) * vsz / 72 * 1.06  # 6% 安全余量
            if est_w > card_w * 0.96:
                vsz = max(18, int(40 * (card_w * 0.96) / est_w))
            atxt(sl, Inches(left), Inches(top), Inches(card_w), Inches(1.0),
                 value, sz=vsz, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
            # label 11pt 灰（指标名）
            atxt(sl, Inches(left), Inches(top + 1.1), Inches(card_w), Inches(0.4),
                 label, sz=11, color=GRAY, align=PP_ALIGN.CENTER, line_spacing=1.2)
            # note 10pt 灰（说明，可选）
            if note:
                atxt(sl, Inches(left), Inches(top + 1.55), Inches(card_w), Inches(0.6),
                     note, sz=10, color=GRAY, align=PP_ALIGN.CENTER, line_spacing=1.2)
            # 卡片间竖细线（非最后一个）
            if i < n - 1:
                line_x = left + card_w + gap / 2
                cblk(sl, LIGHT_GRAY, Inches(line_x), Inches(top - 0.2),
                     Pt(0.75), Inches(card_h))
        footer(sl, src)
        pg_ctr[0] += 1
        return True

    # ---- 表格页（极简咨询风：无竖线无交替底色，表头灰字+墨色线） ----
    def table_slide(ttitle, trows, src):
        clean = [r for r in trows if not re.match(r"^\|[\s-]+\|", r)]
        if len(clean) < 2:
            return
        cols = len(clean[0].split("|")) - 2
        if cols < 1:
            return
        header = clean[0]
        data_rows = clean[1:]
        # 分页均衡：每页最多 10 行数据，最后一页至少 3 行
        pages = balance_table_rows(data_rows, header, max_per_page=10, min_last=3)

        for ci, page in enumerate(pages):
            sl = prs.slides.add_slide(blank)
            t = ttitle if ci == 0 else f"{ttitle}（续{ci}）"
            title_header(sl, t)
            rows = len(page)
            tbl_top = 1.45
            tbl_h = min(5.0, 0.35 * rows + 0.3)
            ts = sl.shapes.add_table(rows, cols, Inches(0.9), Inches(tbl_top),
                                     Inches(11.5), Inches(tbl_h))
            tbl = ts.table
            # 去掉默认样式：first_row/horz_banding 关闭
            try:
                tbl.first_row = False
                tbl.horz_banding = False
            except Exception:
                pass

            for i, rl in enumerate(page):
                cells = [c.strip() for c in rl.split("|")[1:-1]]
                is_header_row = (i == 0)
                for j, v in enumerate(cells):
                    if j >= cols:
                        break
                    cell = tbl.cell(i, j)
                    cell_txt, cell_bold = clean_md(v)
                    cell.text = cell_txt[:80]
                    # 白色底
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor.from_string(WHITE)
                    for p in cell.text_frame.paragraphs:
                        p.alignment = PP_ALIGN.LEFT
                        for run in p.runs:
                            if is_header_row:
                                _set_font(run, 11, bold=False, color=GRAY)
                            else:
                                # 论文自身结果行加粗墨色（含 ** 标记的行）
                                _set_font(run, 11, bold=cell_bold, color=INK)
            footer(sl, src)
            pg_ctr[0] += 1

    # ---- 图片页（白底无边框 + FIGURE N 标签 + 11pt 灰图注） ----
    def image_slide(img_bytes, pnum, fig_label, caption, src, native_w, native_h):
        sl = prs.slides.add_slide(blank)
        title_header(sl, "关键图")
        # 图片占页面宽度约 78%，居中
        max_w_in = 13.333 * 0.78
        max_h_in = 4.0
        native_w_in = native_w / 96.0
        native_h_in = native_h / 96.0
        scale = min(max_w_in / native_w_in, max_h_in / native_h_in)
        place_w = native_w_in * scale
        place_h = native_h_in * scale
        left = (13.333 - place_w) / 2
        top = 1.7 + (max_h_in - place_h) / 2

        # FIGURE N 标签（强调色 11pt 大写感）
        if fig_label:
            atxt(sl, Inches(left), Inches(top - 0.35), Inches(place_w), Inches(0.3),
                 fig_label, sz=11, bold=True, color=ACCENT)

        try:
            sl.shapes.add_picture(io.BytesIO(img_bytes),
                                  Inches(left), Inches(top),
                                  Inches(place_w), Inches(place_h))
        except Exception:
            atxt(sl, Inches(left), Inches(top + 1), Inches(place_w), Inches(1),
                 "【图片嵌入失败】", sz=16, color=GRAY, align=PP_ALIGN.CENTER)

        # 图注（灰，左对齐）：窄图时图注框独立加宽，并按页脚线上方的可用
        # 高度自适应字号/截断——长图注不再溢出压页脚（v16 F6）
        if caption:
            cap_top = top + place_h + 0.15
            cap_w = min(10.4, max(place_w, 6.8))
            cap_left = (13.333 - cap_w) / 2 if cap_w > place_w else left
            avail_h = 6.92 - cap_top
            cap_text, cap_sz = _fit_caption(caption, cap_w, avail_h)
            atxt(sl, Inches(cap_left), Inches(cap_top),
                 Inches(cap_w), Inches(max(avail_h, 0.3)),
                 cap_text, sz=cap_sz, color=GRAY, line_spacing=1.2)
        footer(sl, src)
        pg_ctr[0] += 1

    # ===================== 组装幻灯片 =====================

    # ---- 一句话结论 ----
    contrib = note_data.get("contribution", "") or note_data.get("tldr", "")
    content_slide("一句话结论", [contrib] if contrib else ["笔记未提供"],
                  "精读笔记 · 一页速览")

    # ---- 关键数字页（Agent 策展 JSON，无则不生成） ----
    if key_numbers:
        key_numbers_slide(key_numbers, "精读笔记 · 一页速览")

    # ---- 背景与问题 ----
    rq = note_data.get("research_question", "")
    mot = note_data.get("motivation", [])[:3]
    bts = ([f"研究问题：{rq}"] if rq else []) + mot
    content_slide("背景与问题", bts or ["笔记未提供"], "精读笔记 · 动机")

    # ---- 方法核心机制 ----
    mth = note_data.get("method", [])[:4]
    content_slide("方法核心机制", mth or ["笔记未提供"], "精读笔记 · 方法拆解")

    # ---- 关键图/公式 ----
    fms = note_data.get("formulas", [])[:4]
    fb = [clean_md_plain(f) for f in fms if f and not is_placeholder(f)]
    if not fb:
        fb = ["笔记未提供公式"]
    content_slide("关键图/公式", fb, "精读笔记 · 方法拆解")

    # ---- 图片页（图注驱动优先，旧分数路径保覆盖） ----
    figures = None
    images = None
    if pdf_path:
        figures = extract_figures_from_pdf(pdf_path)
        images = extract_images_from_pdf(pdf_path)
    # 图注驱动结果不少于旧路径时优先（图号/图注准确、按图号排序）；
    # 否则用旧路径保覆盖（如 Attention 图 2 的双面板图，图注路径只配到一幅）
    figures_used = False
    if figures and (not images or len(figures) >= len(images)):
        for (ib, pg, fnum, cap, w, h) in figures:
            image_slide(ib, pg, f"FIGURE {fnum}", cap, f"论文 PDF 第 {pg} 页", w, h)
        figures_used = True
        images = None
    if images:
        for idx, (ib, pg, w, h, mean_val, std_val, bbox) in enumerate(images):
            # 从 PDF 同页提取原图注（禁止跨页借用）
            cap = None
            fig_label = None
            if pdf_path:
                cap = extract_figure_caption_from_pdf(pdf_path, pg, img_bbox=bbox)
            if cap:
                # 提取 Figure/图 编号做标签
                fm = re.match(r"(?:Figure|Fig\.?|图)\s*(\d+)", cap, re.IGNORECASE)
                if fm:
                    fig_label = f"FIGURE {fm.group(1)}"
            else:
                # 中性标注（同页找不到图注）
                cap = f"原文图片（来源：论文 PDF 第 {pg} 页）"
            image_slide(ib, pg, fig_label, cap, f"论文 PDF 第 {pg} 页", w, h)
    elif pdf_path and images is not None and len(images) == 0:
        # 矢量图兜底：内嵌光栅图提取不到时，渲染含 Figure 图注的整页
        rendered = render_vector_figure_pages(pdf_path)
        if rendered:
            for ib, pg, w, h in rendered:
                cap = extract_figure_caption_from_pdf(pdf_path, pg)
                fig_label = None
                if cap:
                    fm = re.match(r"(?:Figure|Fig\.?|图)\s*(\d+)", cap, re.IGNORECASE)
                    if fm:
                        fig_label = f"FIGURE {fm.group(1)}"
                else:
                    cap = f"原文图片（来源：论文 PDF 第 {pg} 页，矢量图整页渲染）"
                image_slide(ib, pg, fig_label, cap, f"论文 PDF 第 {pg} 页", w, h)
        else:
            content_slide("关键图（PDF 无可用图片）",
                          ["PDF 中未提取到符合条件的内嵌图片（已过滤纯色/黑图/极端长宽比），"
                           "且未找到含 Figure 图注的页面可做矢量图渲染"],
                          "论文 PDF")
    elif not figures_used:
        content_slide("关键图", ["未提供 --pdf 参数，无内嵌图片可提取"],
                      "精读笔记 · 方法拆解")

    # ---- 实验与关键数字（全量表格） ----
    tbls = note_data.get("tables", [])
    tsrs = note_data.get("table_sources", [])
    if tbls:
        for ti, tbl in enumerate(tbls[:3]):
            src = tsrs[ti] if ti < len(tsrs) else ""
            # 表在笔记中无独立来源标注时（如数据集表），回退到节级来源，
            # 避免页脚只剩空的"来源："（v14 F3）
            if not (src or "").strip():
                src = "精读笔记 · 实验与结果"
            # 表格页标题取笔记来源标注中的原始表号（如 [来源：§4.3 表4]），
            # 不按 PPT 内出现顺序重新编号——笔记表序与原表序不一致时会错位；
            # 来源无表号时不标号：按顺序编的号会与原文表号相撞（如数据集表
            # 被标"表 1"、结果表原文也是 Table 1），且等于替原文编造表号（v14 F4）
            tm = re.search(r"(?:表|Table)\s*(\d+)", src or "")
            if tm:
                ttitle = f"实验与关键数字（表 {tm.group(1)}）"
            else:
                ttitle = "实验与关键数字"
            table_slide(ttitle, tbl, src)
        # 表格之外的实验文本（按子实验分组，每组取标题+首条内容）
        exp_all = note_data.get("experiment", [])
        exp_groups = []
        cur_g = []
        for e in exp_all:
            if e.startswith("####"):
                if cur_g:
                    exp_groups.append(cur_g)
                cur_g = [e]
            else:
                cur_g.append(e)
        if cur_g:
            exp_groups.append(cur_g)
        exp_selected = []
        for g in exp_groups:
            exp_selected.extend(g[:2])
        exp = exp_selected[:10]
        if exp:
            content_slide("实验设置与补充", exp, "精读笔记 · 实验与结果")
    else:
        exp = note_data.get("experiment", [])[:8]
        content_slide("实验与关键数字", exp or ["笔记未提供"],
                      "精读笔记 · 实验与结果")

    # ---- 批判性讨论（只取前3条） ----
    qs = note_data.get("questions", [])
    content_slide("批判性讨论", qs[:3] if qs else ["笔记未提供"],
                  "精读笔记 · 批判性提问清单 前3条")

    # ---- 总结与后续工作 ----
    concl = note_data.get("conclusion", [])[:4]
    content_slide("总结与后续工作", concl or ["笔记未提供"],
                  "精读笔记 · 结论与局限")

    # ---- 备份页（最多5条，1页） ----
    rq2 = qs[3:] if len(qs) > 3 else []
    if rq2:
        content_slide("备份页：导师追问", rq2[:5], "精读笔记 · 批判性提问清单")
    else:
        content_slide("备份页：导师追问", ["笔记未提供更多提问"],
                      "精读笔记 · 批判性提问清单")

    # ---- 确保至少 10 页 ----
    if len(prs.slides) < 10:
        terms = note_data.get("terms", [])[:8]
        content_slide("关键术语速查", terms or ["笔记未提供术语表"],
                      "精读笔记 · 术语表")

    prs.save(output_path)
    return {"status": "success", "output": output_path, "slides": len(prs.slides)}


# ---------------------------------------------------------------------------
# 主入口
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="从精读笔记生成 .pptx 汇报文件")
    parser.add_argument("--note", required=True, help="精读笔记 Markdown 文件路径")
    parser.add_argument("--output", required=True, help="输出 .pptx 文件路径")
    parser.add_argument("--pdf", default=None, help="论文 PDF 路径（用于提取图片）")
    parser.add_argument("--key-numbers-file", default=None,
                        help="关键数字 JSON 路径（Agent 策展，数组格式）")
    parser.add_argument("--title", default=None)
    parser.add_argument("--authors", default=None)
    parser.add_argument("--venue", default=None)
    args = parser.parse_args()

    if not try_import_pptx():
        print(json.dumps(error_output("python-pptx 未安装",
              "pip install python-pptx，或走逐页文案稿降级"), ensure_ascii=False))
        sys.exit(2)

    np = Path(args.note)
    if not np.exists():
        print(json.dumps(error_output(f"笔记文件不存在：{args.note}"), ensure_ascii=False))
        sys.exit(1)

    try:
        text = np.read_text(encoding="utf-8")
    except Exception as e:
        print(json.dumps(error_output(f"读取笔记失败：{e}"), ensure_ascii=False))
        sys.exit(1)

    nd = parse_note(text)
    ov = {k: v for k, v in {"title": args.title, "authors": args.authors,
                            "venue": args.venue}.items() if v}

    # 加载 Agent 策展的关键数字 JSON
    kn_items, kn_err = load_key_numbers(args.key_numbers_file)
    if kn_err:
        print(json.dumps(error_output(kn_err), ensure_ascii=False))
        sys.exit(1)

    try:
        r = make_pptx(nd, args.output, ov, args.pdf, key_numbers=kn_items)
        print(json.dumps(r, ensure_ascii=False))
    except Exception as e:
        print(json.dumps(error_output(f"生成 .pptx 失败：{e}"), ensure_ascii=False))
        sys.exit(1)


if __name__ == "__main__":
    main()
