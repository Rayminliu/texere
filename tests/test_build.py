"""build.py：统一入口的零 Word 用例。

用 renderers.FakeRenderer 顶替真渲染器（把一份现成 PDF 复制成导出结果），
走通「渲染 → 一次导出 → 完整验收 → 证据」全链，不启动 Office。
"""

import hashlib
import json
import os
import subprocess
import sys

import pytest

KIT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(KIT, "scripts")
sys.path.insert(0, SCRIPTS)

pymupdf = pytest.importorskip("pymupdf", reason="需要 PyMuPDF")

import build as b  # noqa: E402
import render  # noqa: E402
import validate as v  # noqa: E402
from _evidence import verify_manifest  # noqa: E402
from renderers import FakeRenderer  # noqa: E402


def _fake_pdf(path, pages=3):
    """带页脚页码与足够正文的 PDF：页码 / 空白页检查据此 PASS 而不是 SKIP。"""
    d = pymupdf.open()
    for i in range(pages):
        page = d.new_page()
        page.insert_text((72, 100), "这是正文内容，足够长，不会被当成空白页。", fontname="china-s")
        page.insert_text((72, 720), "- %d -" % (i + 1))
    d.save(str(path))
    d.close()


class _Unavailable:
    @classmethod
    def available(cls):
        return (False, "测试用：渲染器不在")

    def render(self, docx, pdf, *, save_updated_fields=False):
        raise AssertionError("渲染器不可用时不该导出")


@pytest.fixture
def fake_renderer(tmp_path, monkeypatch):
    """注入 FakeRenderer，并记录导出次数。"""
    _fake_pdf(tmp_path / "fake.pdf")
    inst = FakeRenderer(str(tmp_path / "fake.pdf"))
    calls = []
    real = inst.render

    def counted(*a, **kw):
        calls.append(a)
        return real(*a, **kw)

    inst.render = counted
    monkeypatch.setattr(render, "get_renderer", lambda name=None: inst)
    monkeypatch.setattr(
        v, "export_pdf_once", lambda *a, **k: (_ for _ in ()).throw(AssertionError("不该二次导出"))
    )
    return inst, calls


def _src(tmp_path, text="# 一级标题\n\n正文第一段，旧词旧词旧词旧词。\n"):
    src = tmp_path / "src"
    src.mkdir()
    (src / "01.md").write_text(text, encoding="utf-8")
    return str(src)


def test_verify_passes_with_single_export(tmp_path, fake_renderer):
    inst, calls = fake_renderer
    summary, code = b.build(_src(tmp_path), str(tmp_path / "out" / "doc.docx"), verify=True)

    assert calls and len(calls) == 1, "整条链只允许导出一次 PDF"
    assert code == 0, summary
    assert summary["status"] == "ok"
    assert summary["summary"]["total"] == 9
    for name in b.REQUIRED_BY_DEFAULT:
        assert summary["checks"][name]["status"] == "PASS", name
    a = summary["artifacts"]
    assert os.path.exists(a["docx"]) and os.path.exists(a["pdf"])
    assert os.path.basename(a["report"]) == "report.json"


def test_evidence_is_bound_to_delivered_files(tmp_path, fake_renderer):
    """验收的 PDF 就是交付的那份：清单里的 pdf hash 与 artifact 一致，复核通过。"""
    summary, _ = b.build(_src(tmp_path), str(tmp_path / "doc.docx"), verify=True)
    a = summary["artifacts"]
    res = verify_manifest(a["evidence"], docx_path=a["docx"], pdf_path=a["pdf"])
    assert res["ok"], res["problems"]
    assert res["manifest"]["pdf_sha256"] == hashlib.sha256(open(a["pdf"], "rb").read()).hexdigest()
    # build.json 在清单之后写入，不算是混入的文件
    assert os.path.exists(os.path.join(a["evidence"], "build.json"))


def test_validation_uses_merged_text_not_raw_chapters(tmp_path, fake_renderer):
    """content_fixes 只体现在合并正文里：拿原始章节去比，源内容检查必然 FAIL。"""
    cfg = tmp_path / "cfg.json"
    cfg.write_text(
        json.dumps({"content_fixes": [["旧词旧词旧词旧词", "新词新词新词新词"]]}), encoding="utf-8"
    )
    summary, code = b.build(
        _src(tmp_path), str(tmp_path / "doc.docx"), config=str(cfg), verify=True
    )
    assert summary["checks"]["source_content"]["status"] == "PASS", summary["checks"]
    assert code == 0


def test_missing_renderer_still_delivers_docx_and_exits_1(tmp_path, monkeypatch):
    monkeypatch.setattr(render, "get_renderer", lambda name=None: _Unavailable())
    out = str(tmp_path / "doc.docx")
    summary, code = b.build(_src(tmp_path), out, verify=True)

    assert os.path.exists(out), "没有渲染器也要交出 docx"
    assert code == 1
    assert summary["status"] == "partial"
    assert summary["artifacts"]["pdf"] is None
    codes = [i["code"] for i in summary["issues"]]
    assert codes[0] == "RENDERER_UNAVAILABLE"
    assert summary["issues"][0]["recoverable"] is True
    assert "REQUIRED_CHECK_SKIPPED" in codes
    # docx 结构检查照常真跑
    assert summary["checks"]["source_content"]["status"] == "PASS"
    assert summary["checks"]["package_integrity"]["status"] == "PASS"


def test_allow_skip_accepts_named_skips(tmp_path, monkeypatch):
    monkeypatch.setattr(render, "get_renderer", lambda name=None: _Unavailable())
    names = ["renderer_acceptance", "page_numbering", "blank_pages", "visual_drift"]
    summary, code = b.build(
        _src(tmp_path), str(tmp_path / "doc.docx"), verify=True, allow_skip=names
    )
    assert code == 0 and summary["status"] == "ok", summary


def test_without_verify_behaves_like_render_pdf(tmp_path, fake_renderer, monkeypatch):
    # 不带 --verify 时走 render --pdf 的原预检（会探真渲染器）；这里只验证编排
    monkeypatch.setattr(render, "preflight", lambda *a, **k: None)
    summary, code = b.build(_src(tmp_path), str(tmp_path / "doc.docx"), verify=False)
    assert summary is None and code == 0
    assert os.path.exists(str(tmp_path / "doc.pdf"))
    assert not os.path.exists(str(tmp_path / "evidence"))


def test_cli_json_is_the_only_stdout(tmp_path, fake_renderer):
    inst, _ = fake_renderer
    code = (
        "import sys; sys.path.insert(0, %r)\n"
        "import render, build, renderers\n"
        "render.get_renderer = lambda name=None: renderers.FakeRenderer(%r)\n"
        "sys.argv = ['build.py', '--src', %r, '--out', %r, '--verify', '--json']\n"
        "build.main()\n" % (SCRIPTS, inst.source_pdf, _src(tmp_path), str(tmp_path / "doc.docx"))
    )
    r = subprocess.run([sys.executable, "-c", code], capture_output=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    data = json.loads(r.stdout)  # stdout 必须恰好是一份 JSON
    assert data["schema"] == 1 and data["status"] == "ok"
    assert set(data["artifacts"]) == {"docx", "pdf", "evidence", "report"}
    assert data["issues"] == []
    # stdout 的 JSON 带调用方给的路径；证据目录里的 build.json 只留文件名。
    # 不能拿 str(tmp_path) 直接去 JSON 文本里匹配：Windows 上 JSON 把反斜杠转义成 \\，
    # 永远匹配不上（这条此前只在 Linux CI 上才失败）——按 artifacts 的值逐个断言。
    assert os.path.isabs(data["artifacts"]["docx"])
    saved = json.load(open(os.path.join(str(tmp_path), "evidence", "build.json"), encoding="utf-8"))
    assert saved["artifacts"] == {
        "docx": "doc.docx",
        "pdf": "doc.pdf",
        "evidence": "evidence",
        "report": "report.json",
    }
    assert {k: v for k, v in saved.items() if k != "artifacts"} == {
        k: v for k, v in data.items() if k != "artifacts"
    }
