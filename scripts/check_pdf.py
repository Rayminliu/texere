"""PDF 目视验收：python scripts/check_pdf.py <file.pdf> [--max-empty N] [--near-empty-chars N] [--strict-last] [页码...]

输出总页数与"近空白页"清单，并把指定页（默认 1-3 页）渲染为 PNG 到 PDF 同目录的
check_pages/，供肉眼检查版式。

两道门，都只看「没有图片的页」：
  1. 空白页（正文 < 10 字）：口径与 validate 的 blank_pages 同一来源
     （_verify.find_blank_pages）。超过 --max-empty 即 FAIL；--max-empty 可放宽。
     签字 / 盖章 / 「以下无正文」等有意稀疏页豁免，不计入。
  2. 近空白页（正文 < 60 字，--near-empty-chars 可调）：比空白页更严的目视门槛，
     抓「一页只有一两行」的失控分页。
       - 末页近空白且非全空 → 只告警不判失败（正文自然收尾的短末页是真实文档的
         常态）；要按严格口径把短末页也判失败，加 --strict-last。
       - 其余页近空白（含 0 字的真空末页，多半是失控分页/空段）→ FAIL。

所以本脚本的结论永远等于或严于 validate 的 blank_pages，不会出现 validate 豁免、
这里却判失败的相反结论。

退出码（供 CI 使用）：
  0 = 通过
  1 = PDF 无页，或空白页数超过 --max-empty，或存在非末页的近空白页（--strict-last 时含短末页）
  2 = 命令行参数不合法（argparse）

  python scripts/check_pdf.py out.pdf && echo OK
"""

import argparse
import os
import sys

import pymupdf
from _shared import BASELINE_DPI, force_utf8_stdio
from _verify import find_blank_pages

NEAR_EMPTY_CHARS = 60  # 正文少于这个字符数且无图 → 视为近空白页
DEFAULT_PAGES = (1, 2, 3)
# DPI 单一来源：口径同 snapshot.py / validate.py，收敛到 _shared.BASELINE_DPI，
# 避免同一文档在不同工具里因 DPI 不同得到相反的视觉漂移结论。
SNAPSHOT_DPI = BASELINE_DPI


def _build_parser():
    p = argparse.ArgumentParser(
        prog="check_pdf.py",
        description="PDF 目视验收：报总页数、空白页与近空白页清单，并渲染指定页为 PNG 供肉眼检查。",
        epilog=(
            "退出码：0=通过；1=PDF 无页、空白页超过 --max-empty，或有非末页的近空白页"
            "（--strict-last 时含短末页）；2=参数不合法。"
        ),
    )
    p.add_argument("pdf", help="待检查的 PDF")
    p.add_argument(
        "pages",
        nargs="*",
        type=int,
        metavar="PAGE",
        help="要渲染成 PNG 的页码（默认 %s）" % " ".join(str(x) for x in DEFAULT_PAGES),
    )
    p.add_argument(
        "--max-empty",
        dest="max_empty",
        type=int,
        default=0,
        help="允许的空白页数（正文不足 10 字且无图；默认 0）",
    )
    p.add_argument(
        "--near-empty-chars",
        dest="near_empty_chars",
        type=int,
        default=NEAR_EMPTY_CHARS,
        help="近空白页的正文 字数阈值（默认 %d 字，无图时生效；比空白页更严的目视门槛）"
        % NEAR_EMPTY_CHARS,
    )
    p.add_argument(
        "--strict-last",
        action="store_true",
        help="末页近空白也判失败（默认只告警：正文自然收尾的短末页是常态）",
    )
    return p


def find_near_empty(doc, min_chars=NEAR_EMPTY_CHARS):
    """近空白页清单：正文 <min_chars 字且没有图片。有图的封面/附图页不算空。"""
    sparse = []
    for i, page in enumerate(doc):
        text = page.get_text().strip()
        imgs = len(page.get_images(full=True))
        if len(text) < min_chars and imgs == 0:
            sparse.append((i + 1, len(text), text[:40].replace("\n", " / ")))
    return sparse


def render_pages(doc, pdf, wanted):
    """把 wanted 里的页渲染成 PNG 到 PDF 同目录的 check_pages/，返回写出的路径。"""
    out_dir = os.path.join(os.path.dirname(os.path.abspath(pdf)), "check_pages")
    os.makedirs(out_dir, exist_ok=True)
    written = []
    for pno in wanted or list(DEFAULT_PAGES):
        if 1 <= pno <= doc.page_count:
            pix = doc[pno - 1].get_pixmap(dpi=SNAPSHOT_DPI)
            path = os.path.join(out_dir, "p%03d.png" % pno)
            pix.save(path)
            written.append(path)
    return written


def main(argv=None):
    # 副作用只在入口执行（且必须在 argparse 之前：--help / 报错文案也要走 UTF-8）
    force_utf8_stdio()

    a = _build_parser().parse_args(argv)
    doc = pymupdf.open(a.pdf)
    try:
        print("pages:", doc.page_count)

        # 第一道门：空白页。判定与 validate 的 blank_pages 同一来源（含签章页豁免）
        found = find_blank_pages(doc)
        blank_nos = {pno for pno, _chars, _t in found["blank"]}
        exempt_nos = set(found["exempt"])
        print("blank pages:", len(blank_nos), "(max allowed: %d)" % a.max_empty)
        for pno, chars, head in found["blank"]:
            print("   p%-3d chars=%-4d %s" % (pno, chars, head))
        if exempt_nos:
            print(
                "exempt (intentionally sparse): %d page(s) %s"
                % (len(exempt_nos), sorted(exempt_nos))
            )

        # 第二道门：近空白页（更严）。有意稀疏页同样豁免；空白页不重复计入——
        # 它们已在第一道门列出，合并计总数时再加回来。
        near_only = exempt_nos | blank_nos
        sparse = [s for s in find_near_empty(doc, a.near_empty_chars) if s[0] not in near_only]
        print("near-empty pages:", len(sparse))
        last_page = doc.page_count
        # 末页豁免（R4 #4）：有字的短末页是正文自然收尾，降级为告警；
        # 0 字的真空末页不算——它多半是失控分页/空段，仍然是缺陷。
        soft = [s for s in sparse if s[0] == last_page and s[1] > 0]
        hard = [s for s in sparse if s not in soft]
        for pno, chars, head in sparse:
            print("   p%-3d chars=%-4d %s" % (pno, chars, head))
        for pno, chars, _t in soft:
            print(
                "WARN: 第 %d 页（末页）仅 %d 字（阈值 %d）——正文自然收尾，未判失败"
                % (pno, chars, a.near_empty_chars)
            )
            print("      要收回末页可微调段后距/行距；要按严格口径判失败加 --strict-last")

        for path in render_pages(doc, a.pdf, a.pages):
            print("rendered", path)

        if doc.page_count == 0:
            print("FAIL: PDF 没有页")
            return 1
        # --max-empty 放宽的是「必须失败」的页总数（空白页 + 非末页的近空白页），
        # 与 0.9.3 及以前一致
        hard_total = sorted(blank_nos | {s[0] for s in hard})
        if len(hard_total) > a.max_empty:
            print(
                "FAIL: 空白/近空白页 %d 页 %s，超过阈值 %d"
                % (len(hard_total), hard_total, a.max_empty)
            )
            return 1
        if a.strict_last and soft:
            print("FAIL: --strict-last 下末页近空白也判失败")
            return 1
        print("PASS: 空白页检查通过")
        return 0
    finally:
        # 不关句柄就一直占着这份 PDF，Windows 上后续删除 / 重导会 PermissionError
        doc.close()


if __name__ == "__main__":
    sys.exit(main())
