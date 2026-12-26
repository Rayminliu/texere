"""统一入口：渲染 → 真机导 PDF → 完整验收 → 证据，一条命令走完。

用法:
  python scripts/build.py --src <md目录> --out <out.docx> --verify
  python scripts/build.py --src chapters/ --out bid.docx --config cfg.json --verify --json

与分两步跑（render --pdf --check 再 validate）的差别：
  - PDF 只导出一次。验收吃的就是交付的那份 PDF，它的 sha256 进证据清单。
  - 验收拿到的是合并后的正文（已套 content_fixes），源内容与图片检查不再 SKIP。
  - 退出码反映完整结论。渲染器不可用时 docx 照常产出，PDF 相关检查记 SKIP，
    退出码 1——没验收过的件不冒充合格。

产物:
  <out.docx>  <out.pdf>  <out 同目录>/evidence/{report.json, signature, page-NNN.png, build.json}

退出码: 0 = 全部检查 PASS；1 = 有 FAIL/ERROR、点名必须通过的检查被跳过，或缺图。
"""

import argparse
import contextlib
import json
import os
import shutil
import sys
import tempfile

import render
import validate
from _evidence import BUILD_SUMMARY_NAME, _scrub_path, summarize
from _shared import __version__, force_utf8_stdio
from renderers import SUPPORTED_RENDERERS

# --verify 下必须通过的检查。没点名的三项各有原因：package_integrity / section_count
# 是 docx 结构事实，任何 FAIL 本来就退出 1；toc_field 是 SKIP/PASS 二态（无目录不算错）；
# visual_drift 只在有基线时才有意义（build 里给了 --baseline 才加进名单）。
REQUIRED_BY_DEFAULT = (
    "source_content",
    "image_embedding",
    "page_numbering",
    "blank_pages",
    "renderer_acceptance",
)


@contextlib.contextmanager
def _stdout_to_stderr():
    """--json 时把管线日志挪到 stderr，stdout 只留一份 JSON。"""
    real = sys.stdout
    sys.stdout = sys.stderr
    try:
        yield
    finally:
        sys.stdout = real


def build(
    src,
    out,
    config=None,
    renderer_name="word",
    verify=True,
    evidence_dir=None,
    profile_path=None,
    baseline=None,
    allow_skip=(),
    keep_work=False,
    discard_work=False,
    renderer=None,
):
    """编排本体，返回 (summary 字典, 退出码)。不直接 sys.exit，便于测试与复用。

    renderer：注入渲染器（测试用 FakeRenderer），缺省按 renderer_name 取。
    """
    if keep_work and discard_work:
        raise ValueError("--keep-work 与 --discard-work 互斥")
    work_mode = (
        render._Workdir.KEEP
        if keep_work
        else render._Workdir.DISCARD
        if discard_work
        else render._Workdir.AUTO
    )
    result = render.render(
        src,
        out,
        config,
        want_pdf=True,
        want_check=False,
        renderer_name=renderer_name,
        work_mode=work_mode,
        require_renderer=not verify,
        summary=not verify,
    )
    docx, pdf = result["docx"], result["pdf"]
    if not verify:
        return None, (0 if result["images_ok"] else 1)

    evidence_dir = evidence_dir or os.path.join(os.path.dirname(os.path.abspath(docx)), "evidence")
    profile = {}
    if profile_path:
        with open(profile_path, encoding="utf-8-sig") as f:
            profile = json.load(f)
    baseline_dir = baseline or profile.get("baseline_dir")

    # 验收吃合并后的正文：content_fixes / 引号配对 / grid 对齐都体现在这里，
    # 拿原始章节去比会对不上。图片定位与 pandoc 同一套搜索路径。
    work = tempfile.mkdtemp(prefix="texere_build_")
    try:
        merged_md = os.path.join(work, "all.md")
        with open(merged_md, "w", encoding="utf-8") as f:
            f.write(result["merged"])
        report = validate.generate_evidence_package(
            docx,
            evidence_dir,
            profile,
            baseline_dir=baseline_dir,
            source_md=merged_md,
            # 经由 render 模块取：测试注入点只有一处
            renderer=renderer or render.get_renderer(renderer_name),
            config_path=config,
            reference_doc=result["reference"],
            resource_paths=result["resource_paths"],
            reused_pdf=(pdf, result["render_res"]) if pdf else None,
        )
    finally:
        shutil.rmtree(work, ignore_errors=True)

    required = list(REQUIRED_BY_DEFAULT) + (["visual_drift"] if baseline_dir else [])
    required = [n for n in required if n not in set(allow_skip)]
    summary = summarize(report, required)

    def issue(code, message, recoverable):
        summary["issues"].insert(0, _issue(code, "renderer_acceptance", recoverable, message))

    if not pdf:
        why = result["render_res"].errors[0] if result["render_res"].errors else "未知原因"
        issue(
            "RENDERER_UNAVAILABLE" if not result["renderer_available"] else "EXPORT_FAILED",
            f"PDF 未导出（{renderer_name}）：{why}；PDF 相关检查已跳过",
            True,
        )
    if not result["images_ok"]:
        summary["issues"].insert(
            0,
            _issue(
                "IMAGES_MISSING",
                "image_embedding",
                False,
                "源 Markdown 引用的图片没有全部嵌入 docx",
            ),
        )
    if not result["images_ok"]:
        summary["status"] = "failed"
    summary["artifacts"] = {
        "docx": out,
        "pdf": pdf,
        "evidence": evidence_dir,
        "report": os.path.join(evidence_dir, "report.json"),
    }
    summary["version"] = __version__
    # 证据目录里的副本不带机器路径（证据是对外交付物，与 report.json 的 cli 行同一规矩）：
    # 只留文件名。stdout 的 --json 保留调用方给的路径，Agent 要靠它找文件。
    delivered = dict(summary)
    delivered["artifacts"] = {
        "docx": _scrub_path(out),
        "pdf": _scrub_path(pdf) if pdf else None,
        "evidence": _scrub_path(evidence_dir),
        "report": "report.json",
    }
    with open(os.path.join(evidence_dir, BUILD_SUMMARY_NAME), "w", encoding="utf-8") as f:
        json.dump(delivered, f, ensure_ascii=False, indent=2)
        f.write("\n")
    return summary, (0 if summary["status"] == "ok" else 1)


def _issue(code, check, recoverable, message, severity="error"):
    return {
        "code": code,
        "check": check,
        "severity": severity,
        "recoverable": recoverable,
        "message": message,
    }


def _print_summary(summary):
    s = summary["summary"]
    print("─" * 40)
    print(
        "%s  通过 %d/%d，跳过 %d，失败 %d"
        % (
            summary["status"].upper(),
            s.get("passed", 0),
            s.get("total", 0),
            s.get("skipped", 0),
            s.get("failed", 0),
        )
    )
    for i in summary["issues"]:
        mark = "○" if i["code"] == "REQUIRED_CHECK_SKIPPED" else "✗"
        print("  %s [%s] %s" % (mark, i["code"], i["message"]))
    a = summary["artifacts"]
    print("产物: %s%s" % (a["docx"], ("  +  %s" % a["pdf"]) if a["pdf"] else "  （无 PDF）"))
    print("证据: %s" % a["evidence"])
    if summary["status"] != "ok":
        print(
            '复核证据: python scripts/verify_evidence.py "%s" --docx "%s"'
            % (a["evidence"], a["docx"])
        )


def main():
    # 副作用只在入口执行；--json 时 stdout 只输出 JSON，日志走 stderr
    force_utf8_stdio()
    ap = argparse.ArgumentParser(
        prog="build.py",
        description="一条命令：Markdown → docx → 真机 PDF → 完整验收 → 证据包。",
        epilog=(
            "退出码：0=全部检查 PASS；1=有 FAIL/ERROR、点名必须通过的检查被跳过，或缺图。\n"
            "没有渲染器的机器上 docx 照常产出，PDF 相关检查记 SKIP、退出码 1。"
        ),
    )
    ap.add_argument("--src", required=True, help="Markdown 源：单个 .md 或目录（按文件名序合并）")
    ap.add_argument("--out", required=True, help="输出 docx 路径（同名文件会被覆盖）")
    ap.add_argument("--config", help="config.json 路径（全部键都有默认值）")
    ap.add_argument(
        "--renderer",
        choices=list(SUPPORTED_RENDERERS),
        default="word",
        help="PDF 导出渲染器（默认 word）",
    )
    ap.add_argument(
        "--verify",
        action="store_true",
        help="导出后跑完整 9 项验收并产出证据包（默认只渲染 + 导 PDF）",
    )
    ap.add_argument("--evidence", help="证据目录（默认：<out 所在目录>/evidence）")
    ap.add_argument("--profile", help="Profile JSON（可声明 baseline_dir）")
    ap.add_argument("--baseline", help="视觉基线目录；给了就把 visual_drift 也列为必须通过")
    ap.add_argument(
        "--allow-skip",
        nargs="*",
        default=None,
        metavar="CHECK",
        help="允许这些必须通过的检查被跳过；不带名字 = 全部允许",
    )
    ap.add_argument(
        "--json", action="store_true", help="结论以 JSON 输出到 stdout（供 Agent / CI）"
    )
    ap.add_argument("--keep-work", action="store_true", help="保留渲染中间产物（同 render.py）")
    ap.add_argument("--discard-work", action="store_true", help="立即回收中间产物（同 render.py）")
    ap.add_argument("--version", action="version", version="texere " + __version__)
    a = ap.parse_args()

    allow = [] if a.allow_skip is None else a.allow_skip
    if allow and not a.verify:
        ap.error("--allow-skip 只在 --verify 下有意义")
    ctx = _stdout_to_stderr() if a.json else contextlib.nullcontext()
    with ctx:
        summary, code = build(
            a.src,
            a.out,
            a.config,
            renderer_name=a.renderer,
            verify=a.verify,
            evidence_dir=a.evidence,
            profile_path=a.profile,
            baseline=a.baseline,
            allow_skip=allow,
            keep_work=a.keep_work,
            discard_work=a.discard_work,
        )
    if a.json:
        if summary is None:
            summary = {
                "schema": 1,
                "status": "ok" if code == 0 else "failed",
                "artifacts": {"docx": a.out},
                "issues": [],
            }
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    elif summary is not None:
        _print_summary(summary)
    sys.exit(code)


if __name__ == "__main__":
    main()
