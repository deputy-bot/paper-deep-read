#!/usr/bin/env python3
"""extract_text.py — 从 PDF 或文本文件提取纯文本

用法:
    python extract_text.py --input <文件路径> [--output <输出文件路径>]

功能:
    - .txt / .md / .text：直接读取
    - .pdf：优先用 pypdf 提取；pypdf 不可用时尝试 pdftotext；都不可用则返回错误并给出降级提示
    - 不调用任何外部 API，不联网
    - 输出 JSON 到 stdout（或 --output 指定文件）

输出 JSON:
    成功: {"status":"success","method":"plaintext|pypdf|pdftotext","text":"...","meta":{"pages":N,"chars":N,"source":"..."}}
    失败: {"status":"error","error":"...","hint":"..."}

退出码: 0 成功 / 2 失败
"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

# 扫描版 PDF 检测阈值：有效（非空白）文本字符数低于此值视为无文本层
SCANNED_MIN_CHARS = 10


def effective_char_count(text: str) -> int:
    """统计非空白字符数（去除所有空白/换行/制表符后剩余字符长度）。

    扫描版 PDF 的 pypdf 提取结果可能仅含若干换行符（如 15 页 → 14 个 '\\n'），
    用 len(text) 会把这些空白算进去导致误判为有文本层。改用非空白字符计数
    可正确识别"实质无文本"的情况。
    """
    return len(re.sub(r"\s", "", text))


def scanned_pdf_error(path: Path) -> dict:
    """扫描版 PDF（无文本层）错误：提取到的有效文本不足阈值字符。"""
    return {
        "status": "error",
        "error": f"PDF疑似扫描版（无文本层）：提取到的有效文本不足 "
                 f"{SCANNED_MIN_CHARS} 字符。",
        "hint": (
            "替代方案（任选其一）："
            "1) 换用带文本层的电子版 PDF（如 arXiv / 出版社官方版）；"
            "2) 用 OCR 工具（如 Tesseract）将扫描版转为文本后作为 .txt 输入；"
            "3) 将 PDF 另存为 .txt 后作为输入；"
            "4) 直接把论文正文粘贴给 Agent，由 Agent 用自身阅读能力完成精读。"
        ),
        "meta": {"source": str(path)},
    }


def read_text_file(path: Path) -> dict:
    """直接读取纯文本文件"""
    text = path.read_text(encoding="utf-8", errors="replace")
    return {
        "status": "success",
        "method": "plaintext",
        "text": text,
        "meta": {
            "pages": 1,
            "chars": len(text),
            "source": str(path),
        },
    }


def extract_with_pypdf(path: Path) -> dict:
    """用 pypdf 提取 PDF 文本"""
    try:
        from pypdf import PdfReader
    except ImportError:
        try:
            # 兼容旧版 PyPDF2
            from PyPDF2 import PdfReader  # type: ignore
        except ImportError:
            return {"status": "error", "error": "pypdf not installed"}

    try:
        reader = PdfReader(str(path))
        pages = []
        for page in reader.pages:
            try:
                pages.append(page.extract_text() or "")
            except Exception:
                pages.append("")
        text = "\n".join(pages)
        return {
            "status": "success",
            "method": "pypdf",
            "text": text,
            "meta": {
                "pages": len(reader.pages),
                "chars": len(text),
                "source": str(path),
            },
        }
    except Exception as e:
        return {"status": "error", "error": f"pypdf 解析失败: {e}"}


def extract_with_pdftotext(path: Path) -> dict:
    """用系统命令 pdftotext 提取 PDF 文本"""
    if shutil.which("pdftotext") is None:
        return {"status": "error", "error": "pdftotext not found in PATH"}

    try:
        result = subprocess.run(
            ["pdftotext", "-enc", "UTF-8", str(path), "-"],
            capture_output=True,
            timeout=120,
        )
        if result.returncode != 0:
            return {
                "status": "error",
                "error": f"pdftotext 失败 (code={result.returncode}): "
                         + result.stderr.decode("utf-8", errors="replace")[:200],
            }
        text = result.stdout.decode("utf-8", errors="replace")
        return {
            "status": "success",
            "method": "pdftotext",
            "text": text,
            "meta": {
                "pages": -1,
                "chars": len(text),
                "source": str(path),
            },
        }
    except subprocess.TimeoutExpired:
        return {"status": "error", "error": "pdftotext 超时"}
    except Exception as e:
        return {"status": "error", "error": f"pdftotext 调用异常: {e}"}


def extract(path: Path) -> dict:
    """根据扩展名选择提取方式"""
    suffix = path.suffix.lower()

    if suffix in (".txt", ".md", ".text", ".markdown"):
        return read_text_file(path)

    if suffix == ".pdf":
        # 优先 pypdf
        res = extract_with_pypdf(path)
        if res["status"] == "success" and effective_char_count(res.get("text", "")) >= SCANNED_MIN_CHARS:
            return res  # 正常论文路径：pypdf 提取到足够有效文本

        # pypdf 不可用/崩溃，或提取文本过短（疑似扫描版）→ 尝试 pdftotext
        res2 = extract_with_pdftotext(path)
        if res2["status"] == "success" and effective_char_count(res2.get("text", "")) >= SCANNED_MIN_CHARS:
            return res2  # pdftotext 提取到足够有效文本

        # 到这里：要么两个工具都失败，要么提取文本都过短
        # 若至少有一个工具成功提取了（但文本过短）→ 疑似扫描版
        if res["status"] == "success" or res2["status"] == "success":
            return scanned_pdf_error(path)

        # 两个工具都不可用/崩溃
        return {
            "status": "error",
            "error": "无法提取 PDF 文本：pypdf 与 pdftotext 均不可用或失败。",
            "hint": (
                "降级方案（任选其一）："
                "1) pip install pypdf 后重试；"
                "2) 安装 poppler-utils 获得 pdftotext 后重试；"
                "3) 将 PDF 另存为 .txt 后作为输入；"
                "4) 直接把论文正文粘贴给 Agent，由 Agent 用自身阅读能力完成精读。"
            ),
            "details": [res.get("error"), res2.get("error")],
        }

    # 不支持的扩展名：明确报错，不按文本硬读——.docx 等二进制格式硬读只会
    # 得到乱码并返回假 success，下游会基于乱码继续生成笔记（v14 F5）
    return {
        "status": "error",
        "error": f"不支持的文件类型 {suffix or '(无扩展名)'}：仅支持 .pdf / .txt / .md。",
        "hint": (
            "替代方案（任选其一）："
            "1) 将文件另存/导出为 .pdf 或 .txt 后重试；"
            "2) 直接把论文正文粘贴给 Agent，由 Agent 用自身阅读能力完成精读。"
        ),
        "meta": {"source": str(path)},
    }


def main():
    parser = argparse.ArgumentParser(
        description="从 PDF 或文本文件提取纯文本（不联网，不调用外部 API）"
    )
    parser.add_argument("--input", required=True, help="输入文件路径（.pdf/.txt/.md）")
    parser.add_argument("--output", default=None, help="输出 JSON 文件路径（默认 stdout）")
    args = parser.parse_args()

    src = Path(args.input).expanduser()
    if not src.exists():
        out = {
            "status": "error",
            "error": f"文件不存在: {src}",
            "hint": "请确认路径正确，或直接粘贴论文正文给 Agent。",
        }
        print(json.dumps(out, ensure_ascii=False), file=sys.stdout)
        sys.exit(2)

    result = extract(src)
    text = json.dumps(result, ensure_ascii=False)

    if args.output:
        Path(args.output).write_text(text, encoding="utf-8")
    else:
        print(text)

    sys.exit(0 if result.get("status") == "success" else 2)


if __name__ == "__main__":
    main()
