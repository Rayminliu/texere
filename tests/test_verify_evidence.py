"""verify_evidence：证据复核的零 Word 用例。

先生成一份真实的证据包（_NoopRenderer，PDF 派生检查 SKIP），再逐种破坏方式
验证都能被检出。破坏方式对应真实会发生的四件事：截图被替换、report.json 被改、
清单被删行、目录里混进旧文件。
"""

import json
import os
import sys

from docx import Document

KIT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(KIT, "scripts")
sys.path.insert(0, SCRIPTS)

import validate as v  # noqa: E402
from _evidence import verify_manifest  # noqa: E402


def _package(tmp_path, make_docx, noop_renderer, monkeypatch):
    """生成一份证据包：带一张真截图（monkeypatch 掉 _write_screenshots 写一张假图）。"""
    docx = make_docx("doc.docx", ["正文一段"])
    out = str(tmp_path / "ev")

    def one_shot(pdf, dst):
        with open(os.path.join(dst, "page-001.png"), "wb") as f:
            f.write(b"\x89PNG fake page one")

    monkeypatch.setattr(v, "_write_screenshots", one_shot)
    v.generate_evidence_package(docx, out, renderer=noop_renderer)
    return docx, out


def _codes(res):
    return [p["code"] for p in res["problems"]]


def test_intact_package_passes(tmp_path, make_docx, noop_renderer, monkeypatch):
    docx, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    res = verify_manifest(out, docx_path=docx)
    assert res["ok"], res["problems"]
    assert res["files_checked"] == 2  # report.json + page-001.png
    assert res["manifest"]["document_hash"] == v._sha256_file(docx)


def test_tampered_screenshot_is_caught(tmp_path, make_docx, noop_renderer, monkeypatch):
    _, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    with open(os.path.join(out, "page-001.png"), "wb") as f:
        f.write(b"\x89PNG a different page")
    res = verify_manifest(out)
    assert not res["ok"]
    assert "FILE_CHANGED" in _codes(res)
    assert any("page-001.png" in p["detail"] for p in res["problems"])


def test_edited_report_is_caught(tmp_path, make_docx, noop_renderer, monkeypatch):
    """把 report.json 里的 SKIP 改成 PASS：hash 对不上，summary 也与清单矛盾。"""
    _, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    p = os.path.join(out, "report.json")
    report = json.load(open(p, encoding="utf-8"))
    report["checks"]["renderer_acceptance"]["status"] = "PASS"
    report["summary"]["passed"] += 1
    report["summary"]["skipped"] -= 1
    with open(p, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False)
    codes = _codes(verify_manifest(out))
    assert "FILE_CHANGED" in codes
    assert "SUMMARY_MISMATCH" in codes


def test_missing_manifest_line_is_caught(tmp_path, make_docx, noop_renderer, monkeypatch):
    """清单里删掉截图那一行：截图成了清单没盖住的文件。"""
    _, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    p = os.path.join(out, "signature")
    lines = [ln for ln in open(p, encoding="utf-8").read().splitlines() if "page-001.png" not in ln]
    with open(p, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    assert "EXTRA_FILE" in _codes(verify_manifest(out))


def test_extra_file_is_caught(tmp_path, make_docx, noop_renderer, monkeypatch):
    _, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    with open(os.path.join(out, "page-136.png"), "wb") as f:
        f.write(b"stale screenshot from an earlier run")
    res = verify_manifest(out)
    assert [p["detail"] for p in res["problems"] if p["code"] == "EXTRA_FILE"] == [
        "page-136.png 在证据目录里，但清单没有记录"
    ]


def test_deleted_file_is_caught(tmp_path, make_docx, noop_renderer, monkeypatch):
    _, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    os.remove(os.path.join(out, "page-001.png"))
    assert "FILE_MISSING" in _codes(verify_manifest(out))


def test_deliverables_are_matched(tmp_path, make_docx, noop_renderer, monkeypatch):
    """--docx 对另一份改过的文件：检出；给 --pdf 而清单没有 pdf hash：也算对不上。"""
    docx, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    other = tmp_path / "other.docx"
    Document().save(str(other))
    codes = _codes(verify_manifest(out, docx_path=str(other), pdf_path=str(tmp_path / "x.pdf")))
    assert codes == ["DOCUMENT_MISMATCH", "PDF_HASH_ABSENT"]


def test_pdf_hash_round_trips(tmp_path, make_docx, noop_renderer):
    """真有 PDF 时（复用 build 导出的那份）清单记 pdf_sha256，--pdf 核对通过。"""
    import pymupdf
    from renderers import RenderResult

    docx = make_docx("doc.docx", ["正文一段"])
    pdf = tmp_path / "d.pdf"
    d = pymupdf.open()
    d.new_page().insert_text((72, 100), "这是第一页的正文内容，足够长，不算空白页")
    d.save(str(pdf))
    d.close()
    v.generate_evidence_package(
        docx,
        str(tmp_path / "ev"),
        renderer=noop_renderer,
        reused_pdf=(str(pdf), RenderResult(ok=True, renderer_name="Fake", renderer_version="0")),
    )
    res = verify_manifest(str(tmp_path / "ev"), docx_path=docx, pdf_path=str(pdf))
    assert res["ok"], res["problems"]
    assert res["manifest"]["pdf_sha256"] == v._sha256_file(str(pdf))
    assert res["manifest"]["pdf_pages"] == "1"
    with open(str(pdf), "ab") as f:
        f.write(b"appended")
    assert "PDF_MISMATCH" in _codes(verify_manifest(str(tmp_path / "ev"), pdf_path=str(pdf)))


def test_patch_signature_is_refused(tmp_path):
    (tmp_path / "signature").write_text(
        "# texere patch signature\n# Generated: now\ndocument_hash: x\n", encoding="utf-8"
    )
    res = verify_manifest(str(tmp_path))
    assert res["problems"][0]["code"] == "MANIFEST_NOT_TEXERE"


def test_missing_manifest(tmp_path):
    assert verify_manifest(str(tmp_path / "nope"))["problems"][0]["code"] == "MANIFEST_MISSING"


def test_cli_exit_codes(tmp_path, make_docx, noop_renderer, monkeypatch):
    docx, out = _package(tmp_path, make_docx, noop_renderer, monkeypatch)
    import subprocess

    exe = os.path.join(SCRIPTS, "verify_evidence.py")
    ok = subprocess.run(
        [sys.executable, exe, out, "--docx", docx, "--json"], capture_output=True, text=True
    )
    assert ok.returncode == 0, ok.stderr
    assert json.loads(ok.stdout)["ok"] is True
    with open(os.path.join(out, "page-001.png"), "wb") as f:
        f.write(b"replaced")
    bad = subprocess.run(
        [sys.executable, exe, out], capture_output=True, text=True, encoding="utf-8"
    )
    assert bad.returncode == 1
    assert "FILE_CHANGED" in bad.stdout and "page-001.png" in bad.stdout
