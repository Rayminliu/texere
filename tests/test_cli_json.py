"""机器可读输出（0.9.4）：doctor --json 与 validate --json 的结构契约。

Agent 不该解析对齐过的表格文本——「备选渲染器:libreoffice 缺失」曾被读成验收
前置条件（真实事故）。JSON 里每个依赖都带 required，明说哪些行不需要行动。
"""

import json
import os
import subprocess
import sys

KIT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(KIT, "scripts")
sys.path.insert(0, SCRIPTS)

import render  # noqa: E402


class _R:
    def __init__(self, ok):
        self._ok = ok

    @classmethod
    def available(cls):
        raise AssertionError("应经由注入的实例探测")


def _patch_renderers(monkeypatch, word_ok):
    class _Word:
        @classmethod
        def available(cls):
            return (word_ok, "Word 16" if word_ok else "未安装 Word")

    class _Alt:
        @classmethod
        def available(cls):
            return (False, "未安装")

    monkeypatch.setattr(
        render, "get_renderer", lambda name=None: _Word() if name == "word" else _Alt()
    )
    monkeypatch.setattr(render, "_pandoc", lambda: ("C:/pandoc/pandoc.exe", "3.6"))


def test_doctor_facts_mark_optional_rows(monkeypatch):
    _patch_renderers(monkeypatch, word_ok=True)
    f = render.doctor_facts()
    by = {d["name"]: d for d in f["dependencies"]}
    assert by["pandoc"]["required"] is True and by["pandoc"]["ok"] is True
    # 备选渲染器缺失：ok=False 但 required=False —— 不需要行动
    assert by["备选渲染器:libreoffice"] == {
        "name": "备选渲染器:libreoffice",
        "state": "未安装",
        "ok": False,
        "required": False,
    }
    assert f["missing"] == []
    assert f["pipeline"] == {"docx": "READY", "pdf": "READY", "check": "READY"}


def test_doctor_facts_missing_core_dependency(monkeypatch):
    _patch_renderers(monkeypatch, word_ok=False)
    real = render.importlib.import_module

    def no_docx(name, *a, **k):
        if name == "docx":
            raise ImportError("no python-docx")
        return real(name, *a, **k)

    monkeypatch.setattr(render.importlib, "import_module", no_docx)
    f = render.doctor_facts()
    by = {d["name"]: d for d in f["dependencies"]}
    assert by["python-docx"]["ok"] is False and by["python-docx"]["required"] is True
    assert f["missing"] == ["python-docx"]
    assert f["pipeline"] == {"docx": "NOT READY", "pdf": "NOT READY", "check": "NOT READY"}
    assert f["default_renderer_available"] is False
    assert f["install_hint"] == "pip install -r requirements.txt"


def test_doctor_json_is_pure_json_and_exits_by_core(monkeypatch, capsys):
    _patch_renderers(monkeypatch, word_ok=True)
    assert render.doctor(as_json=True) == 0
    data = json.loads(capsys.readouterr().out)  # stdout 恰好一份 JSON
    assert data["pipeline"]["pdf"] == "READY"
    # 文本模式措辞不变（缺核心依赖的安装指引仍指向 requirements.txt）
    assert render.doctor() == 0
    assert "OK：核心依赖齐备。" in capsys.readouterr().out


def test_doctor_rejects_render_arguments():
    r = subprocess.run(
        [sys.executable, os.path.join(SCRIPTS, "render.py"), "--doctor", "--src", "x.md"],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert r.returncode == 2
    assert "--doctor 只做环境自检" in r.stderr


def test_validate_json_reports_failed_checks(tmp_path):
    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"PK\x03\x04invalid")
    r = subprocess.run(
        [
            sys.executable,
            os.path.join(SCRIPTS, "validate.py"),
            str(bad),
            "--out",
            str(tmp_path / "ev"),
            "--json",
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert r.returncode == 1
    data = json.loads(r.stdout)  # 人读报告与日志都转到了 stderr
    assert data["schema"] == 1 and data["status"] == "failed"
    assert data["summary"]["total"] == 9
    codes = {i["check"]: i["code"] for i in data["issues"]}
    assert codes["package_integrity"] == "CHECK_FAILED"
    assert data["artifacts"]["document"] == "bad.docx"
    assert "Document Validation" in r.stderr and "Document Validation" not in r.stdout


def test_validate_json_rejects_unknown_required_name(tmp_path):
    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"PK\x03\x04invalid")
    r = subprocess.run(
        [
            sys.executable,
            os.path.join(SCRIPTS, "validate.py"),
            str(bad),
            "--out",
            str(tmp_path / "ev"),
            "--json",
            "--require",
            "no_such_check",
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert r.returncode == 1
    assert "no_such_check" in r.stderr
    json.loads(r.stdout)
