#!/usr/bin/env python3
"""term_extract.py — 抽取高频专名术语候选，供生成术语表

用法:
    python term_extract.py --input <文本文件> [--top 30] [--output <输出文件>]

功能:
    - 抽取候选术语：全大写缩写、CamelCase 词、引号 / 书名号内术语、高频首字母大写 n-gram
    - 统计频率，取 top N
    - 纯标准库，不联网，不调用外部 API
    - 输出 JSON，供 Agent 补中英对照与一句话解释

输出 JSON:
    {"status":"success","terms":[{"term","count","kind","sample"}],"meta":{...}}

退出码: 0 成功 / 2 失败
"""

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path


# 简略英文停用词（仅用于 n-gram 过滤）
STOPWORDS = {
    "the", "a", "an", "of", "in", "on", "for", "to", "and", "or", "with", "by",
    "is", "are", "was", "were", "be", "been", "as", "at", "from", "that", "this",
    "we", "our", "their", "it", "its", "which", "such", "these", "those", "than",
    "then", "into", "via", "using", "based", "over", "under", "about", "but",
    "not", "no", "yes", "if", "else", "when", "where", "while", "also", "more",
    "most", "less", "least", "each", "all", "both", "other", "same", "new", "old",
}


def extract_acronyms(text: str) -> Counter:
    """全大写缩写：2-6 个字母，如 BERT, GAN, NLP, LSTM"""
    c = Counter()
    for m in re.finditer(r"\b[A-Z][A-Z0-9]{1,6}\b", text):
        term = m.group(0)
        # 排除常见非术语（如 HTML 标签、I, A 等单字母已被长度限制排除）
        c[term] += 1
    return c


def extract_camelcase(text: str) -> Counter:
    """CamelCase 词：如 Transformer, ResNet, BERTScore（首字母大写 + 内部大写）"""
    c = Counter()
    for m in re.finditer(r"\b[A-Z][a-z]+(?:[A-Z][a-z]*)+\b", text):
        c[m.group(0)] += 1
    return c


def extract_quoted(text: str) -> Counter:
    """引号 / 书名号内术语"""
    c = Counter()
    # 双引号 / 单引号 / 中文引号 / 书名号
    for m in re.finditer(r'"([^"\n]{2,40})"', text):
        c[m.group(1).strip()] += 1
    for m in re.finditer(r"'([^'\n]{2,40})'", text):
        c[m.group(1).strip()] += 1
    for m in re.finditer(r"“([^”\n]{2,40})”", text):
        c[m.group(1).strip()] += 1
    for m in re.finditer(r"《([^》\n]{2,40})》", text):
        c[m.group(1).strip()] += 1
    return c


def extract_capitalized_ngrams(text: str) -> Counter:
    """高频首字母大写 2-3 词短语，如 Neural Network, Language Model

    用 [ \\t] 而非 \\s 限定词间分隔，避免跨行误匹配产生噪声候选。
    """
    c = Counter()
    for m in re.finditer(
        r"\b([A-Z][a-z]+(?:[ \t]+[A-Z][a-z]+){1,2})\b", text
    ):
        phrase = m.group(1)
        words = phrase.split()
        if all(w.lower() not in STOPWORDS for w in words):
            c[phrase] += 1
    return c


def sample_context(term: str, text: str, radius: int = 40) -> str:
    """取术语首次出现的上下文片段"""
    idx = text.find(term)
    if idx < 0:
        return ""
    start = max(0, idx - radius)
    end = min(len(text), idx + len(term) + radius)
    snippet = text[start:end].replace("\n", " ").strip()
    return snippet


def merge_counters(counters: list) -> list:
    """合并多种来源的术语，去重，保留 kind 标签"""
    seen = {}  # term -> {"count","kind"}
    for counter, kind in counters:
        for term, count in counter.items():
            term = term.strip()
            if not term or len(term) < 2:
                continue
            key = term
            if key in seen:
                seen[key]["count"] += count
            else:
                seen[key] = {"count": count, "kind": kind}
    return seen


def main():
    parser = argparse.ArgumentParser(
        description="抽取高频专名术语候选（纯标准库，不联网）"
    )
    parser.add_argument("--input", required=True, help="输入文本文件路径")
    parser.add_argument("--top", type=int, default=30, help="返回前 N 个术语（默认 30）")
    parser.add_argument("--output", default=None, help="输出 JSON 文件路径（默认 stdout）")
    args = parser.parse_args()

    src = Path(args.input).expanduser()
    if not src.exists():
        print(json.dumps({"status": "error", "error": f"文件不存在: {src}"}, ensure_ascii=False))
        sys.exit(2)

    text = src.read_text(encoding="utf-8", errors="replace")
    if not text.strip():
        print(json.dumps({"status": "error", "error": "输入文本为空"}, ensure_ascii=False))
        sys.exit(2)

    counters = [
        (extract_acronyms(text), "acronym"),
        (extract_camelcase(text), "camelcase"),
        (extract_quoted(text), "quoted"),
        (extract_capitalized_ngrams(text), "ngram"),
    ]
    seen = merge_counters(counters)

    # 按频率排序，取 top
    ranked = sorted(seen.items(), key=lambda kv: kv[1]["count"], reverse=True)
    top = ranked[: args.top] if args.top > 0 else ranked

    terms = [
        {
            "term": term,
            "count": info["count"],
            "kind": info["kind"],
            "sample": sample_context(term, text),
        }
        for term, info in top
    ]

    result = {
        "status": "success",
        "terms": terms,
        "meta": {
            "total_candidates": len(seen),
            "top": len(terms),
            "chars": len(text),
        },
    }
    out = json.dumps(result, ensure_ascii=False)

    if args.output:
        Path(args.output).write_text(out, encoding="utf-8")
    else:
        print(out)
    sys.exit(0)


if __name__ == "__main__":
    main()
