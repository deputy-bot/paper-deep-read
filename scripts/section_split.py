#!/usr/bin/env python3
"""section_split.py — 按常见章节标题启发式切分长文

用法:
    python section_split.py --input <文本文件> [--output <输出文件>]
    python section_split.py --text "<正文>" [--output <输出文件>]
    python section_split.py --input <文本文件> --pdf <PDF文件> [--output <输出文件>]

功能:
    - 识别常见学术 / 技术文档章节标题（中英文），按章节切分
    - 支持编号标题（"1 Introduction"、"1. Introduction."、罗马数字、Appendix A）
    - 过滤正文长句残片，三级小节不升格为一级
    - 可选与 PDF 书签/目录（pypdf outline）交叉校验
    - 输出带章节名和出处锚点的结构化 JSON
    - 纯标准库，不联网，不调用外部 API
    - 识别不到章节时降级为按空行段落 / 固定长度切分

输出 JSON:
    {"status":"success","sections":[{"name","anchor","level","start_line","end_line","text"}],"meta":{...}}
    失败: {"status":"error","error":"..."}

退出码: 0 成功 / 2 失败
"""

import argparse
import hashlib
import json
import re
import sys
from pathlib import Path


# 常见章节标题（小写匹配）
SECTION_TITLES_EN = [
    "abstract", "introduction", "background", "preliminaries", "related work",
    "related works", "prior work", "literature review", "overview",
    "method", "methods", "methodology", "approach", "model", "models",
    "architecture", "framework", "design", "implementation",
    "experiment", "experiments", "experimental setup", "experiments and results",
    "evaluation", "results", "analysis", "discussion",
    "conclusion", "conclusions", "conclusion and future work", "future work",
    "references", "bibliography", "acknowledgments", "acknowledgements",
    "acknowledgement", "appendix", "appendices",
]

SECTION_TITLES_ZH = [
    "摘要", "引言", "背景", "预备知识", "相关工作", "文献综述", "概述", "综述",
    "方法", "模型", "架构", "框架", "设计", "实现",
    "实验", "实验设置", "实验与结果", "评估", "结果", "分析", "讨论",
    "结论", "总结", "未来工作", "展望",
    "参考文献", "致谢", "附录",
]

SECTION_TITLES_ZH_LOWER = [t.lower() for t in SECTION_TITLES_ZH]

# 编号标题正则
# "1 Introduction" / "1. Introduction" / "1. Introduction. Text..."
RE_NUM_HEADING = re.compile(r"^(\d+)\.?\s+(.+)$")
# "3.2 Subsection" / "3.2.1 Sub-subsection"
RE_SUBSECTION = re.compile(r"^(\d+\.\d+(?:\.\d+)*)\.?\s+(.+)$")
# 罗马数字 "I. Introduction" / "II. Background"
RE_ROMAN_HEADING = re.compile(r"^([IVXLC]+)\.\s+(.+)$")
# Appendix "APPENDIX A: TITLE" / "Appendix A. Title"
RE_APPENDIX = re.compile(r"^(?:APPENDIX|Appendix)\s+([A-Z0-9])\s*[:.]\s*(.+)$", re.IGNORECASE)
# "Abstract" 或 "Abstract. Text..."
RE_ABSTRACT = re.compile(r"^(Abstract)\s*[.\:]?\s*(.*)$", re.IGNORECASE)


def normalize_title(line: str) -> str:
    """提取一行去掉编号 / Markdown 标记后的标题文本"""
    s = line.strip()
    s = re.sub(r"^#+\s*", "", s)            # 去掉 markdown 标题符
    s = re.sub(r"^(?:\d+(?:\.\d+)*)\.?\s+", "", s)  # 去掉 1. / 1.1
    s = re.sub(r"^(?:[IVXLC]+)\.\s+", "", s)        # 去掉 I. / II.
    return s.strip()


def match_known(title_lower: str) -> bool:
    t = title_lower.strip().lower()
    if t in SECTION_TITLES_EN or t in SECTION_TITLES_ZH_LOWER:
        return True
    # 包含匹配：仅对多词已知标题用 startswith，避免单词误匹配
    for k in SECTION_TITLES_EN:
        if " " in k and t.startswith(k + " "):
            return True
    return False


def clean_md_title(title: str) -> str:
    return re.sub(r"[`*_]", "", title).strip()


# 完整句子型"标题"特征词：编号列表项（如提示词模板中的 "2. The given..."、
# "4. The generated test case must be a class."）本质是正文句子而非章节名
RE_SENTENCE_TITLE = re.compile(
    r"\b(please|should|must\s+be|you\s+can|you\s+should|we\s+can|it\s+is|this\s+is)\b",
    re.IGNORECASE,
)


def is_template_or_sentence_title(title: str) -> bool:
    """判断候选标题是否为模板/代码内容或完整正文句子（非真实章节名）。

    - 含 '#'：正文里引用的 Markdown 标记泄漏进标题（如 "The given ##Example Tests..."）
    - 含 '{' 或 '}'：模板占位符（如 "{issue_title}"）
    - 含祈使/情态句式特征词：完整的英文句子（如 "Please use the special code
      format..."、"The generated test case must be a class."）
    """
    t = title.strip()
    if "#" in t or "{" in t or "}" in t:
        return True
    if RE_SENTENCE_TITLE.search(t):
        return True
    return False


def is_body_fragment(title: str) -> bool:
    """判断提取出的标题是否实际上是正文残片"""
    t = title.strip()
    if not t:
        return True
    # 过长 → 大概率是正文
    if len(t) > 80:
        return True
    # 以句号/逗号/分号结尾 → 正文句子
    if t.endswith((".", ",", ";", "。", "，", "；")):
        return True
    # 含句号+空格+大写（多句话）→ 正文
    if re.search(r"[.]\s+[A-Z]", t):
        return True
    # 全小写且较长 → 正文
    if len(t) > 40 and t == t.lower():
        return True
    # 含多个逗号且较长 → 正文列举
    if t.count(",") >= 2 and len(t) > 30:
        return True
    # 主要是数字/小数/特殊符号 → 表格数据行
    alnum = sum(c.isalnum() for c in t)
    digits = sum(c.isdigit() for c in t)
    if alnum > 0 and digits / alnum > 0.5:
        return True
    # 全大写且含逗号 → 运行页眉（如 "ATHEY, TIBSHIRANI AND WAGER"）
    if t.isupper() and "," in t:
        return True
    # 全大写、无逗号、但很长（>60字符）→ 可能是运行页眉或正文
    if t.isupper() and len(t) > 60:
        return True
    # 含 URL → 正文
    if "http" in t.lower():
        return True
    return False


def is_data_line(raw: str) -> bool:
    """判断一行是否为表格数据行（多个数字以空格分隔）。"""
    parts = raw.strip().split()
    if len(parts) < 2:
        return False
    num_count = sum(1 for p in parts if re.match(r"^[\d.]+$", p))
    return num_count >= len(parts) * 0.6


def starts_with_capital(title: str) -> bool:
    """标题应以大写字母或中文字符开头。"""
    if not title:
        return False
    c = title[0]
    return c.isupper() or '\u4e00' <= c <= '\u9fff'


def extract_title_from_numbered(raw: str) -> tuple:
    """从编号行提取标题，处理 '1. Introduction. Random forests...' 格式。
    返回 (title, level) 或 (None, 0)。
    """
    # 表格数据行直接排除
    if is_data_line(raw):
        return (None, 0)

    # 先试子节 "3.2.1 Scaled Dot-Product Attention"
    m = RE_SUBSECTION.match(raw)
    if m:
        num = m.group(1)
        rest = m.group(2).strip()
        level = num.count(".") + 1  # 3.2 → 2, 3.2.1 → 3
        # 提取标题部分：取到第一个句号+空格为止
        title = re.split(r"[.]\s+[A-Z]", rest, maxsplit=1)[0].strip()
        title = title.rstrip(".")
        if is_body_fragment(title) or is_template_or_sentence_title(title) \
                or not starts_with_capital(title):
            return (None, 0)
        return (title, level)

    # 再试一级编号 "1 Introduction" / "1. Introduction"
    m = RE_NUM_HEADING.match(raw)
    if m:
        num_val = int(m.group(1))
        # 章节号通常不超过 50；655、800 等是地址/页码
        if num_val > 50:
            return (None, 0)
        rest = m.group(2).strip()
        # 提取标题部分：取到第一个句号+空格为止（GRF 格式 "Introduction. Random forests..."）
        title = re.split(r"[.]\s+[A-Z]", rest, maxsplit=1)[0].strip()
        title = title.rstrip(".")
        if is_body_fragment(title) or is_template_or_sentence_title(title) \
                or not starts_with_capital(title):
            return (None, 0)
        return (title, 1)

    return (None, 0)


def is_section_heading(line: str, allow_markdown: bool = True) -> tuple:
    """判断一行是否为章节标题，返回 (是否标题, 规范化标题, 层级)

    allow_markdown=False 时不把 Markdown 风格标题（# / ##）当作章节：
    用于正文大量引用提示词模板/代码的文档（模板内的 # 标题是引用内容，
    不是文档自身结构），由 split_by_headings 按占位符行数量判定。
    """
    # 两端 strip：期刊 PDF 提取的一级标题常带前导空格（如 " 1 研究背景与相关工作"），
    # 只 rstrip 会让编号正则从行首匹配失败，导致整节漏检
    raw = line.strip()
    if not raw:
        return (False, "", 0)

    # Markdown 标题
    m = re.match(r"^(#{1,6})\s+(.+?)\s*$", raw)
    if m and allow_markdown:
        title = clean_md_title(m.group(2).strip())
        level = len(m.group(1))
        # 模板占位符行（如 "# {issue_title}"）不是章节
        if "{" in title or "}" in title:
            return (False, "", 0)
        if is_body_fragment(title):
            return (False, "", 0)
        return (True, title, level)

    # 行不能太长（放宽到 120 以容纳编号前缀）
    if len(raw) > 120:
        return (False, "", 0)

    # --- Appendix ---
    m = RE_APPENDIX.match(raw)
    if m:
        letter = m.group(1).upper()
        title = m.group(2).strip().rstrip(".")
        if not is_body_fragment(title):
            return (True, f"Appendix {letter}: {title}", 1)

    # --- Abstract (可能带同行正文 "Abstract. Convolutional...") ---
    m = RE_ABSTRACT.match(raw)
    if m:
        return (True, "Abstract", 1)

    # --- 罗马数字编号 "I. Introduction" ---
    m = RE_ROMAN_HEADING.match(raw)
    if m:
        title = m.group(2).strip().rstrip(".")
        if not is_body_fragment(title):
            return (True, title, 1)

    # --- 阿拉伯数字编号 "1 Introduction" / "1. Introduction." / "3.2.1 Sub" ---
    title, level = extract_title_from_numbered(raw)
    if title:
        return (True, title, level)

    # --- 无编号已知标题 ---
    if len(raw) > 80:
        return (False, "", 0)

    title = normalize_title(raw)
    if not title or len(title) > 80:
        return (False, "", 0)

    if title.endswith((".", ",", ";", "。", "，", "；")):
        return (False, "", 0)

    # 全大写行（如 INTRODUCTION, GENERALIZED RANDOM FORESTS）
    if title.isupper() and len(title) >= 3 and match_known(title.lower()):
        return (True, title.title(), 1)

    if match_known(title.lower()) and not is_body_fragment(title):
        # 检查原始行是否有编号前缀来判断层级
        level = 2 if re.match(r"^\d+\.\d+", raw) else 1
        return (True, title, level)

    return (False, "", 0)


def make_anchor(name: str, index: int) -> str:
    slug = re.sub(r"[^\w\u4e00-\u9fff]+", "-", name.lower()).strip("-") or "sec"
    h = hashlib.md5(f"{index}-{name}".encode("utf-8")).hexdigest()[:6]
    return f"sec-{index + 1:02d}-{slug}-{h}"


def dedup_running_headers(sections: list) -> list:
    """去除重复的运行页眉：同名章节出现多次时，只保留第一次，后续合并入前一个章节。"""
    if not sections:
        return sections

    seen_names = {}
    result = []
    for s in sections:
        name_key = s["name"].strip().lower()
        if name_key in seen_names and s["level"] == seen_names[name_key]:
            # 重复出现 → 合并到 result 的最后一个章节
            if result:
                result[-1]["lines"].extend(s["lines"])
                result[-1]["end_line"] = s["end_line"]
            # 不单独添加
        else:
            seen_names[name_key] = s["level"]
            result.append(s)
    return result


def extract_embedded_abstract(sections: list) -> list:
    """从 Front Matter 中提取无标记摘要（期刊投稿版式）。

    期刊投稿版式（如 Annals of Statistics）的摘要没有独立标题行，
    而是跟在标题/作者/机构信息块之后、第一个编号章节之前。

    判定条件（全部满足才触发）：
    1. 存在 Front Matter 章节（level 0），且行数 ≥ 10
    2. Front Matter 之后紧跟的章节以编号开头（如 "1. Introduction"）
    3. Front Matter 内部存在连续正文段 ≥ 5行且 ≥ 300字符
    4. 从最长连续正文段起始行到 Front Matter 末尾拆出为 Abstract

    不误伤其他版式的保障：
    - Attention/V-Net 摘要已被独立标记识别，Front Matter 仅含信息块，
      连续正文段不足5行（Attention 2行、V-Net 4行），不会触发。
    - 条件2排除下一章节非编号开头的文档。
    - 条件3的阈值（≥5行且≥300字符）排除版权声明等短段落。
    """
    if not sections:
        return sections

    # 找 Front Matter
    fm_idx = None
    for i, s in enumerate(sections):
        if s["name"] == "Front Matter" and s["level"] == 0:
            fm_idx = i
            break
    if fm_idx is None:
        return sections

    fm = sections[fm_idx]
    fm_lines = fm["lines"]
    if len(fm_lines) < 10:
        return sections

    # 条件2：下一章节必须是编号标题（如 "1. Introduction"）
    if fm_idx + 1 >= len(sections):
        return sections
    next_sec = sections[fm_idx + 1]
    if next_sec["level"] != 1:
        return sections
    next_first = next_sec["lines"][0] if next_sec["lines"] else ""
    if not re.match(r"^\d+\.?\s", next_first.strip()):
        return sections

    # 判定正文行：较长、不含邮箱/arXiv、不全大写
    def is_prose(line):
        s = line.strip()
        if len(s) <= 40:
            return False
        if "@" in s or "arXiv" in s:
            return False
        if s.isupper():
            return False
        return True

    # 找最长的连续正文段
    best_start, best_len, best_chars = None, 0, 0
    cur_start, cur_len, cur_chars = None, 0, 0

    for j, line in enumerate(fm_lines):
        if is_prose(line):
            if cur_start is None:
                cur_start = j
            cur_len += 1
            cur_chars += len(line.strip())
        else:
            if cur_len > best_len:
                best_start, best_len, best_chars = cur_start, cur_len, cur_chars
            cur_start, cur_len, cur_chars = None, 0, 0
    if cur_len > best_len:
        best_start, best_len, best_chars = cur_start, cur_len, cur_chars

    # 条件3：连续正文段足够长
    if best_start is None or best_len < 5 or best_chars < 300:
        return sections

    # 拆分：从 best_start 到 Front Matter 末尾都是摘要
    abstract_lines = fm_lines[best_start:]
    info_lines = fm_lines[:best_start]

    abs_start_line = fm["start_line"] + best_start
    abs_end_line = fm["end_line"]

    fm["lines"] = info_lines
    fm["end_line"] = fm["start_line"] + max(len(info_lines) - 1, 0)

    abstract_section = {
        "name": "Abstract",
        "anchor": make_anchor("abstract", fm_idx + 1),
        "level": 1,
        "start_line": abs_start_line,
        "end_line": abs_end_line,
        "lines": abstract_lines,
    }

    sections.insert(fm_idx + 1, abstract_section)
    return sections


# 独立成行的模板占位符（如 "{issue_description}"）：论文正文引用提示词模板时大量出现
RE_BARE_PLACEHOLDER = re.compile(r"^\s*\{[^{}]*\}\s*$")


def split_by_headings(lines: list) -> list:
    # 文档含 ≥3 个独立占位符行 → 判定正文在引用提示词模板/代码块，
    # 其中的 Markdown 风格标题是引用内容而非文档结构，禁用 Markdown 标题识别
    placeholder_lines = sum(1 for l in lines if RE_BARE_PLACEHOLDER.match(l))
    allow_markdown = placeholder_lines < 3

    sections = []
    current = None

    for i, line in enumerate(lines):
        is_head, title, level = is_section_heading(line, allow_markdown=allow_markdown)

        if is_head:
            if current is not None:
                current["end_line"] = i
                sections.append(current)
            current = {
                "name": title,
                "anchor": make_anchor(title, len(sections)),
                "level": level,
                "start_line": i + 1,
                "end_line": None,
                "lines": [line],
            }
        else:
            if current is None:
                current = {
                    "name": "Front Matter",
                    "anchor": make_anchor("front-matter", 0),
                    "level": 0,
                    "start_line": 1,
                    "end_line": None,
                    "lines": [],
                }
            current["lines"].append(line)

    if current is not None:
        current["end_line"] = len(lines)
        sections.append(current)

    return sections


def merge_small_sections(sections: list, min_chars: int = 120) -> list:
    """合并过小的碎片章节回前一章节。

    误检出的"标题"（模板字段行、编号列表项残片等）往往只辖几十字符的碎片，
    把这类叶子碎片并回前一章节可消除假章节。保护规则：若碎片之后紧跟更低
    层级章节，它是真实父章节（如仅有标题行的 "Results" / "Training"，
    内容都在子节里），不合并。第一个章节（Front Matter）不作被合并对象。
    """
    if len(sections) <= 1:
        return sections
    result = [sections[0]]
    for idx in range(1, len(sections)):
        s = sections[idx]
        text_len = sum(len(l) for l in s["lines"])
        next_level = sections[idx + 1]["level"] if idx + 1 < len(sections) else None
        is_parent = next_level is not None and next_level > s["level"]
        if text_len < min_chars and not is_parent:
            prev = result[-1]
            prev["lines"].extend(s["lines"])
            prev["end_line"] = s["end_line"]
        else:
            result.append(s)
    return result


def split_fallback(lines: list, chunk_size: int = 60) -> list:
    """降级切分：按空行段落合并，过长再按行数切"""
    sections = []
    buf = []
    buf_start = 1

    def flush():
        if buf:
            sections.append({
                "name": f"Part {len(sections) + 1}",
                "anchor": make_anchor(f"part-{len(sections) + 1}", len(sections)),
                "level": 1,
                "start_line": buf_start,
                "end_line": buf_start + len(buf) - 1,
                "lines": list(buf),
            })

    for i, line in enumerate(lines):
        buf.append(line)
        if len(buf) >= chunk_size and line.strip() == "":
            flush()
            buf = []
            buf_start = i + 2

    flush()
    return sections


def read_pdf_outline(pdf_path: str) -> list:
    """尝试用 pypdf 读取 PDF 书签/目录。返回 [{title, level}] 或空列表。"""
    try:
        from pypdf import PdfReader
    except ImportError:
        try:
            from PyPDF2 import PdfReader
        except ImportError:
            return []

    try:
        reader = PdfReader(pdf_path)
        outlines = []

        def _walk(items, level=1):
            for item in items:
                if isinstance(item, list):
                    _walk(item, level + 1)
                else:
                    title = getattr(item, "title", "") or ""
                    if title.strip():
                        outlines.append({"title": title.strip(), "level": level})

        _walk(reader.outline)
        return outlines
    except Exception:
        return []


def cross_check_outline(sections: list, outline: list) -> dict:
    """交叉校验切分结果与 PDF 目录。"""
    if not outline:
        return {"available": False}

    outline_titles = [o["title"].lower().strip() for o in outline if o["level"] == 1]
    section_names = [s["name"].lower().strip() for s in sections if s["level"] <= 1]

    matched = 0
    unmatched_outline = []

    for ot in outline_titles:
        found = False
        for sn in section_names:
            # 模糊匹配：一方包含另一方
            if ot in sn or sn in ot:
                found = True
                break
            # 词级重叠
            ot_words = set(ot.split())
            sn_words = set(sn.split())
            if ot_words and sn_words and len(ot_words & sn_words) / max(len(ot_words), len(sn_words)) > 0.5:
                found = True
                break
        if found:
            matched += 1
        else:
            unmatched_outline.append(ot)

    return {
        "available": True,
        "outline_l1_count": len(outline_titles),
        "matched": matched,
        "unmatched_outline_titles": unmatched_outline[:10],
    }


def generate_warnings(sections: list, method: str, outline_check: dict) -> list:
    """生成告警列表。"""
    warnings = []

    l1_sections = [s for s in sections if s["level"] <= 1]
    l1_count = len(l1_sections)

    # 章节数过少
    if method == "heading-heuristic" and l1_count < 3:
        warnings.append(f"一级章节数仅 {l1_count}，可能漏检标题")

    # 检查是否有残片章节名
    for s in l1_sections:
        name = s["name"]
        if is_body_fragment(name):
            warnings.append(f"章节名疑似正文残片: '{name[:60]}' (line {s['start_line']})")
        # 检查是否包含三级编号被升格
        if re.match(r"^\d+\.\d+\.\d+", name):
            warnings.append(f"三级小节疑似升格为一级: '{name}' (line {s['start_line']})")

    # outline 交叉校验告警
    if outline_check.get("available"):
        unmatched = outline_check.get("unmatched_outline_titles", [])
        if unmatched:
            warnings.append(f"PDF目录中有 {len(unmatched)} 个一级标题未匹配: {unmatched[:3]}")

    return warnings


def to_output(sections: list, method: str, total_lines: int,
              warnings: list = None, outline_check: dict = None) -> dict:
    out_sections = []
    for s in sections:
        text = "\n".join(s["lines"]).strip()
        end = s["end_line"] if s["end_line"] else s["start_line"] + len(s["lines"]) - 1
        out_sections.append({
            "name": s["name"],
            "anchor": s["anchor"],
            "level": s["level"],
            "start_line": s["start_line"],
            "end_line": end,
            "text": text,
        })
    meta = {
        "total_lines": total_lines,
        "section_count": len(out_sections),
        "method": method,
    }
    if warnings:
        meta["warnings"] = warnings
    if outline_check and outline_check.get("available"):
        meta["outline_check"] = outline_check
    return {
        "status": "success",
        "sections": out_sections,
        "meta": meta,
    }


def main():
    parser = argparse.ArgumentParser(
        description="按常见章节标题启发式切分长文（纯标准库，不联网）"
    )
    parser.add_argument("--input", default=None, help="输入文本文件路径")
    parser.add_argument("--text", default=None, help="直接传入正文文本")
    parser.add_argument("--pdf", default=None, help="PDF文件路径（可选，用于读取书签交叉校验）")
    parser.add_argument("--output", default=None, help="输出 JSON 文件路径（默认 stdout）")
    args = parser.parse_args()

    if not args.input and not args.text:
        print(json.dumps({"status": "error", "error": "需要 --input 或 --text"}, ensure_ascii=False))
        sys.exit(2)

    if args.input:
        src = Path(args.input).expanduser()
        if not src.exists():
            print(json.dumps({"status": "error", "error": f"文件不存在: {src}"}, ensure_ascii=False))
            sys.exit(2)
        content = src.read_text(encoding="utf-8", errors="replace")
    else:
        content = args.text

    lines = content.split("\n")
    sections = split_by_headings(lines)
    sections = dedup_running_headers(sections)
    sections = extract_embedded_abstract(sections)
    sections = merge_small_sections(sections)

    if len(sections) <= 1:
        sections = split_fallback(lines)
        method = "fallback-paragraph"
    else:
        method = "heading-heuristic"

    # PDF outline 交叉校验
    outline_check = {"available": False}
    if args.pdf:
        outline = read_pdf_outline(args.pdf)
        outline_check = cross_check_outline(sections, outline)

    # 生成告警
    warnings = generate_warnings(sections, method, outline_check)

    result = to_output(sections, method, len(lines), warnings, outline_check)
    text = json.dumps(result, ensure_ascii=False)

    if args.output:
        Path(args.output).write_text(text, encoding="utf-8")
    else:
        print(text)
    sys.exit(0)


if __name__ == "__main__":
    main()
