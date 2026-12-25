"""Evidence / Manifest 能力的纯逻辑核（横切，不反向控制其它能力）。

从 validate.py 外提：报告骨架构建 _new_report（含 pandoc provenance memo
_pandoc_version）、把单条 CheckResult 记进报告并累计 summary 的 _tally、落盘
report.json 的 _write_report，以及显式证据清单 build_manifest 与写盘壳
_write_signature。validate.py 作为 thin CLI 壳 re-export 这些符号，保持
report.json / signature 输出逐字节不变（build_manifest 返回有序行，
_write_signature 用 writelines 落盘，与原逐行 f.write 结果逐字节等价）。

裸名 sibling import，禁止反向 import validate。
"""

import glob
import json
import os
import re
import sys
from datetime import datetime

from _shared import __version__
from _shared import sha256_file as _sha256_file
from _verify import ERROR, FAIL, PASS, SKIP

_PANDOC_VERSION_CACHE = None


def _pandoc_version() -> str:
    """pandoc 版本进证据：provenance 缺「转换器是谁」就少一环（外部审计 R2）。

    memo：spawn 一次 pandoc 约百毫秒，同一进程内多次写证据不该重复探；
    encoding 显式 UTF-8：GBK locale 下 text=True 解码子进程输出会炸。
    """
    global _PANDOC_VERSION_CACHE
    if _PANDOC_VERSION_CACHE is not None:
        return _PANDOC_VERSION_CACHE
    try:
        import subprocess

        out = subprocess.run(
            ["pandoc", "--version"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            # 探测必须有时限：这条在 report.json 的写入关键路径上（metadata.pandoc_version），
            # pandoc 挂起会让整个证据包永不产出。超时走下面的 except → "unknown"，
            # 不改变任何检查结论，只是不再永挂（与 renderers._soffice_version 同档）。
            timeout=30,
        ).stdout
        _PANDOC_VERSION_CACHE = (out.splitlines() or ["unknown"])[0].strip()
    except Exception:
        _PANDOC_VERSION_CACHE = "unknown"
    return _PANDOC_VERSION_CACHE


def _scrub_path(arg: str) -> str:
    """剥掉路径的目录部分只留文件名；剥空了回落到原值（不许把参数弄丢）。"""
    return os.path.basename(arg.rstrip("/\\")) or arg


def _cli_line() -> str:
    """命令行进证据，但不带目录：证据是对外交付物。

    以前直接 `" ".join(sys.argv)`，真跑一次的 report.json 里就是
    `...\\scripts\\validate.py C:\\Users\\<user>\\AppData\\Local\\Temp\\...`——
    把操作者的用户名、工作目录与临时路径一并交给客户/审计方。选项名与
    文件名保留（它们才回答「用哪些开关跑的哪份文档」）。
    """
    parts = []
    for i, a in enumerate(sys.argv):
        if i == 0:
            parts.append(_scrub_path(a))
        elif a.startswith("-") and "=" in a:
            flag, _, val = a.partition("=")
            parts.append(f"{flag}={_scrub_path(val)}")
        elif a.startswith("-"):
            parts.append(a)
        else:
            parts.append(_scrub_path(a))
    return " ".join(parts)


def _new_report(docx_path: str, profile: dict, config_path: str, reference_doc: str) -> dict:
    """报告骨架：metadata + 空 checks + 归零的 summary。"""
    return {
        "metadata": {
            "timestamp": datetime.now().isoformat(),
            "document": os.path.basename(docx_path),
            "tool_version": __version__,
            "profile": profile or {},
            # provenance：证据要能回答「哪个产物 + 哪份契约 + 哪个转换器」（外部审计 R2）
            "cli": _cli_line(),
            "pandoc_version": _pandoc_version(),
            "config_sha256": _sha256_file(config_path),
            "reference_sha256": _sha256_file(reference_doc),
        },
        "checks": {},
        # skipped 独立于 passed：「没检查」不许冒充实测通过。
        "summary": {"total": 0, "passed": 0, "failed": 0, "skipped": 0},
    }


def _tally(report: dict, res, name: str = None):
    """把一条 CheckResult 记进 report 并累计 summary。

    FAIL 与 ERROR 都算不合格（检查崩了不等于文档合格）；SKIP 单独计数。
    """
    key = name or res.name
    report["checks"][key] = {
        "status": res.status,
        "message": res.message,
        "evidence": res.evidence,
    }
    report["summary"]["total"] += 1
    if res.status == PASS:
        report["summary"]["passed"] += 1
    elif res.status == SKIP:
        report["summary"]["skipped"] += 1
    else:
        report["summary"]["failed"] += 1


def build_manifest(report: dict, out_dir: str, docx_path: str, report_path: str) -> list:
    """显式证据清单：返回 signature 文件的有序文本行（每行自带结尾换行）。

    这是 checksum manifest，不是密码学签名：没有密钥，任何人都能重算这些 hash。
    它证明的是「这份证据记录了哪个产物」，不是「这份证据没被改过」。
    _write_report 必须先落盘（它的 hash 要进清单），顺序不能反。
    全量文件清单：report.json + 全部截图的 sha256——证据目录里任何一个文件
    被事后改动都可检出（此前只盖 docx 与 report，截图是漏项）。
    signature 自身排除（自引用不可行）；排序保证清单确定性。
    """
    evidence_files = {}
    for name in sorted(os.listdir(out_dir)):
        p = os.path.join(out_dir, name)
        if name == "signature" or not os.path.isfile(p):
            continue
        evidence_files[name] = _sha256_file(p)

    lines = [
        "# texere validation manifest (checksums, not a cryptographic signature)\n",
        "# Generated: %s\n" % report["metadata"]["timestamp"],
        "document_hash: %s\n" % _sha256_file(docx_path),
        "report_hash: %s\n" % _sha256_file(report_path),
        "checks_passed: %d/%d\n" % (report["summary"]["passed"], report["summary"]["total"]),
        # 单独记 skipped：证据里也要能看出「9 项里有几项其实没查」
        "checks_skipped: %d\n" % report["summary"]["skipped"],
        "generated_at: %s\n" % report["metadata"]["timestamp"],
        "tool_version: %s\n" % __version__,
        "pandoc_version: %s\n" % report["metadata"].get("pandoc_version", "unknown"),
    ]
    # 契约指纹：config 与 ref.docx 决定版式——证据缺了它们就缺「哪个契约」这一环
    if report["metadata"].get("config_sha256"):
        lines.append("config_sha256: %s\n" % report["metadata"]["config_sha256"])
    if report["metadata"].get("reference_sha256"):
        lines.append("reference_sha256: %s\n" % report["metadata"]["reference_sha256"])
    # 源与产物的对应关系（0.9.4）：哪份源 md、哪份 PDF——此前验收过的 PDF 在临时目录里
    # 验完即删，证据只能说「验过某个 docx」，说不出「验的是不是交付的那份 PDF」。
    if report["metadata"].get("source_sha256"):
        lines.append("source_sha256: %s\n" % report["metadata"]["source_sha256"])
    pdf_meta = report["metadata"].get("pdf") or {}
    if pdf_meta.get("sha256"):
        lines.append("pdf_sha256: %s\n" % pdf_meta["sha256"])
    if pdf_meta.get("pages") is not None:
        lines.append("pdf_pages: %s\n" % pdf_meta["pages"])
    for name, digest in evidence_files.items():
        lines.append("file[%s]: %s\n" % (name, digest))
    return lines


def _write_report(report: dict, out_dir: str) -> str:
    """先落盘 report.json —— 它的 hash 要进证据清单，顺序不能反。"""
    report_path = os.path.join(out_dir, "report.json")
    with open(report_path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
        f.write("\n")
    return report_path


SCREENSHOT_RE = re.compile(r"^page-\d{3}\.png$")


def purge_stale_screenshots(out_dir: str) -> dict:
    """验收开始前清掉证据目录里上一轮的 page-NNN.png；返回 {"removed": [...], "stuck": [...]}。

    截图只写首页 / 中间页 / 尾页三张，文件名带页码。同一个目录先验 272 页的文档、
    再验 12 页的，上一轮的 page-136.png 没人覆盖，却会被 build_manifest 一并盖进
    新清单——旧截图冒充本次证据。这些文件是本工具的产物（名字模式固定），
    开跑就删；删不掉（被图片查看器占用）只记名字，由 metadata.stale_screenshots 留痕。
    """
    done = {"removed": [], "stuck": []}
    if not os.path.isdir(out_dir):
        return done
    for p in sorted(glob.glob(os.path.join(out_dir, "page-*.png"))):
        name = os.path.basename(p)
        if not SCREENSHOT_RE.match(name):
            continue
        try:
            os.remove(p)
            done["removed"].append(name)
        except OSError:
            done["stuck"].append(name)
    return done


def unmet_required(report: dict, required) -> list:
    """--require 的判定：名单内不是 PASS 的检查，返回 [(name, status, message)]。

    SKIP 也算未满足——「必须通过」的意思是「查了且合格」，没查到不算。
    名单里出现报告没有的名字由调用方先拒掉（拼写错误不该静默通过）。
    """
    out = []
    for name in required:
        chk = report["checks"].get(name)
        if chk is None or chk["status"] != PASS:
            out.append((name, chk["status"] if chk else "UNKNOWN", chk["message"] if chk else ""))
    return out


def verify_manifest(evidence_dir: str, docx_path: str = None, pdf_path: str = None) -> dict:
    """复核证据包：signature 记的每个 hash 与目录里现在的文件对不对得上。

    回答的是「这份证据自写出之后有没有被动过、它记录的是哪个产物」。
    不是密码学签名：谁都能重写 signature 与文件——它挡的是事后误改与混入，
    挡不了蓄意伪造整包。

    返回 {"ok", "problems", "files_checked", "manifest": {清单里的字段}}；
    problems 的 code：MANIFEST_MISSING / MANIFEST_NOT_TEXERE / FILE_MISSING /
    FILE_CHANGED / EXTRA_FILE / REPORT_UNREADABLE / SUMMARY_MISMATCH /
    DOCUMENT_MISMATCH / PDF_MISMATCH / PDF_HASH_ABSENT。

    docx_path / pdf_path：给了就核对清单记的 hash 是不是这两份文件——
    「交付的这份就是验过的那份」由这一步落实。
    """
    res = {"ok": False, "problems": [], "files_checked": 0, "manifest": {}}
    sig_path = os.path.join(evidence_dir, "signature")
    if not os.path.isfile(sig_path):
        res["problems"].append(
            {"code": "MANIFEST_MISSING", "detail": "证据目录里没有 signature 清单"}
        )
        return res
    try:
        with open(sig_path, encoding="utf-8") as f:
            lines = f.read().splitlines()
    except OSError as e:
        res["problems"].append({"code": "MANIFEST_MISSING", "detail": f"清单读不了：{e}"})
        return res

    def add(code, detail):
        res["problems"].append({"code": code, "detail": detail})

    fields, listed = {}, {}
    for ln in lines:
        if not ln:
            continue
        if ln.startswith("#"):
            if "texere patch signature" in ln:
                add(
                    "MANIFEST_NOT_TEXERE",
                    "这是 patch.py 的签名文件，不是验收证据清单；本命令只复核 validate 的证据包",
                )
            continue
        m = re.match(r"^file\[(.+)\]: ([0-9a-f]{64})$", ln)
        if m:
            listed[m.group(1)] = m.group(2)
            continue
        key, sep, val = ln.partition(": ")
        if sep:
            fields[key] = val
    res["manifest"] = fields
    if not listed and not res["problems"]:
        add("MANIFEST_NOT_TEXERE", "清单里没有任何 file[...] 条目，不是 texere 验收证据清单")
        return res

    # 1. 清单盖到的文件：存在且 hash 一致
    for name, digest in sorted(listed.items()):
        p = os.path.join(evidence_dir, name)
        if not os.path.isfile(p):
            add("FILE_MISSING", f"{name} 在清单里，文件不在了")
            continue
        res["files_checked"] += 1
        actual = _sha256_file(p)
        if actual != digest:
            add(
                "FILE_CHANGED",
                f"{name} 的内容与清单记录不符（清单 {digest[:16]}…，实际 {(actual or '')[:16]}…）",
            )
    # 2. 目录里多出的、清单没盖住的文件
    for name in sorted(os.listdir(evidence_dir)):
        if name in ("signature", BUILD_SUMMARY_NAME) or not os.path.isfile(
            os.path.join(evidence_dir, name)
        ):
            continue
        if name not in listed:
            add("EXTRA_FILE", f"{name} 在证据目录里，但清单没有记录")
    # 3. 清单 ↔ report.json 自洽
    report_path = os.path.join(evidence_dir, "report.json")
    if os.path.isfile(report_path):
        try:
            with open(report_path, encoding="utf-8") as f:
                report = json.load(f)
            s = report.get("summary", {})
            if "checks_passed" in fields:
                want = "%s/%s" % (s.get("passed"), s.get("total"))
                if fields["checks_passed"] != want:
                    add(
                        "SUMMARY_MISMATCH",
                        f"清单记 checks_passed: {fields['checks_passed']}，"
                        f"report.json 的 summary 是 {want}",
                    )
            if "checks_skipped" in fields and str(s.get("skipped")) != fields["checks_skipped"]:
                add(
                    "SUMMARY_MISMATCH",
                    f"清单记跳过 {fields['checks_skipped']} 项，report.json 记 {s.get('skipped')} 项",
                )
        except (OSError, ValueError) as e:
            add("REPORT_UNREADABLE", f"report.json 读不了：{e}")
    # 4. 交付物 ↔ 清单
    if docx_path and "document_hash" in fields:
        actual = _sha256_file(docx_path)
        if actual is None:
            add("DOCUMENT_MISMATCH", f"找不到 docx：{docx_path}")
        elif actual != fields["document_hash"]:
            add("DOCUMENT_MISMATCH", "这份 docx 不是清单记录的那份（sha256 不符）")
    if pdf_path:
        if "pdf_sha256" not in fields:
            add("PDF_HASH_ABSENT", "清单没有记 PDF 的 hash（0.9.4 之前生成的证据包，无法核对 PDF）")
        else:
            actual = _sha256_file(pdf_path)
            if actual is None:
                add("PDF_MISMATCH", f"找不到 PDF：{pdf_path}")
            elif actual != fields["pdf_sha256"]:
                add("PDF_MISMATCH", "这份 PDF 不是验收过的那份（sha256 不符）")
    res["ok"] = not res["problems"]
    return res


# build.py 在 signature 之后写进证据目录的汇总（它要读 signature 落盘后的结果），
# 清单盖不到它；verify_manifest 对这个名字单独放行。
BUILD_SUMMARY_NAME = "build.json"

SUMMARY_SCHEMA = 1


def summarize(report: dict, required=()) -> dict:
    """把 report.json 压成给 Agent / CI 的结论：status + summary + checks + issues。

    required：必须通过的检查名（--require / build --verify 的默认名单）。名单内
    SKIP 也算未满足——没查到不等于合格。

    issues 的 code：
      REQUIRED_CHECK_SKIPPED  点名必须通过的检查被跳过（装渲染器 / 给 --source-md 后可恢复）
      CHECK_FAILED / CHECK_ERROR  任一检查 FAIL / ERROR（不论是否点名）
    status 的口径：
      failed  任一检查 FAIL/ERROR
      partial  没失败，但点名必须通过的检查被跳过（覆盖不全，装渲染器等之后可恢复）
      ok      其余情况（没点名的检查被跳过算「不适用」，不算缺口）
    只做归纳，不改变任何检查结论。
    """
    checks = report.get("checks", {})
    issues = []
    failed = skipped = 0
    for name, chk in checks.items():
        status = chk.get("status")
        if status == SKIP:
            skipped += 1
        elif status != PASS:
            failed += 1
        if name in required and status != PASS:
            issues.append(
                {
                    "code": "REQUIRED_CHECK_SKIPPED" if status == SKIP else "CHECK_FAILED",
                    "check": name,
                    "severity": "error",
                    "recoverable": status == SKIP,
                    "message": chk.get("message", ""),
                }
            )
        elif status in (FAIL, ERROR):
            issues.append(
                {
                    "code": "CHECK_ERROR" if status == ERROR else "CHECK_FAILED",
                    "check": name,
                    "severity": "error",
                    "recoverable": False,
                    "message": chk.get("message", ""),
                }
            )
    # 没点名的检查被跳过（无目录的 toc_field、无基线的 visual_drift）是「不适用」，
    # 不影响结论；点名必须通过的检查被跳过才是覆盖缺口。
    unmet_skip = any(i["code"] == "REQUIRED_CHECK_SKIPPED" for i in issues)
    status = "failed" if failed else "partial" if unmet_skip else "ok"
    return {
        "schema": SUMMARY_SCHEMA,
        "status": status,
        "summary": dict(report.get("summary", {})),
        "checks": {
            n: {"status": c.get("status"), "message": c.get("message", "")}
            for n, c in checks.items()
        },
        "issues": issues,
    }


def _write_signature(report: dict, out_dir: str, docx_path: str, report_path: str):
    """证据清单写盘壳：把 build_manifest 的有序行落盘（逐字节等价原逐行写）。"""
    sig_path = os.path.join(out_dir, "signature")
    with open(sig_path, "w", encoding="utf-8") as f:
        f.writelines(build_manifest(report, out_dir, docx_path, report_path))
