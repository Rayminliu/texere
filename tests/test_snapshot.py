"""snapshot.py / check_pdf.py 的退出码与快照比对逻辑。

用 pymupdf 现场造 PDF，不需要 Word，秒级可跑。
"""

import os
import subprocess
import sys

import pytest

KIT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

pymupdf = pytest.importorskip("pymupdf", reason="需要 PyMuPDF")

LOREM = (
    "This sentence is long enough to be treated as real body text "
    "by the near-empty page detector in check_pdf.py. " * 2
)


def make_pdf(path, lines, pages=1):
    doc = pymupdf.open()
    for _ in range(pages):
        page = doc.new_page()
        for i, t in enumerate(lines):
            page.insert_text((72, 100 + i * 18), t, fontsize=11)
    doc.save(str(path))
    return str(path)


def run_script(name, *args):
    # 固定子进程编码，否则 Windows 下拿到的是 GBK 字节，断言会假失败
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    return subprocess.run(
        [sys.executable, os.path.join(KIT, "scripts", name), *args],
        capture_output=True,
        env=env,
    )


def test_check_pdf_passes_on_text_page(tmp_path):
    pdf = make_pdf(tmp_path / "ok.pdf", [LOREM])
    r = run_script("check_pdf.py", pdf)
    assert r.returncode == 0, r.stdout.decode("utf-8", "replace")


def test_check_pdf_fails_on_empty_page(tmp_path):
    pdf = make_pdf(tmp_path / "empty.pdf", [], pages=1)
    r = run_script("check_pdf.py", pdf)
    assert r.returncode == 1, "空白页必须让验收失败（CI 靠退出码判定）"


def test_check_pdf_max_empty_relaxes(tmp_path):
    pdf = make_pdf(tmp_path / "empty.pdf", [])
    r = run_script("check_pdf.py", pdf, "--max-empty", "1")
    assert r.returncode == 0, "放宽阈值后应通过"


def test_snapshot_roundtrip(tmp_path):
    """录基线后比对自身必须一致。"""
    pdf = make_pdf(tmp_path / "a.pdf", [LOREM])
    assert run_script("snapshot.py", pdf, "--update").returncode == 0
    r = run_script("snapshot.py", pdf)
    assert r.returncode == 0, r.stdout.decode("utf-8", "replace")


def test_snapshot_detects_drift(tmp_path):
    """版式变了必须失败。"""
    base = tmp_path / "base.pdf"
    make_pdf(base, [LOREM])
    assert run_script("snapshot.py", str(base), "--update").returncode == 0

    # 同一路径重新生成、内容不同 -> 与基线不符
    make_pdf(base, ["COMPLETELY DIFFERENT CONTENT " * 6])
    r = run_script("snapshot.py", str(base))
    assert r.returncode == 1, "内容变了却通过，快照就白做了"


def test_snapshot_detects_page_count_change(tmp_path):
    base = tmp_path / "pages.pdf"
    make_pdf(base, [LOREM], pages=2)
    assert run_script("snapshot.py", str(base), "--update").returncode == 0
    make_pdf(base, [LOREM], pages=3)
    assert run_script("snapshot.py", str(base)).returncode == 1


def test_diff_ratio_semantics():
    """完全相同=0；长度不同=1；逐字节算比例。"""
    import importlib.util

    scripts = os.path.join(KIT, "scripts")
    if scripts not in sys.path:  # snapshot.py 依赖兄弟模块 _shared（BASELINE_DPI）
        sys.path.insert(0, scripts)
    spec = importlib.util.spec_from_file_location(
        "snapshot", os.path.join(KIT, "scripts", "snapshot.py")
    )
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    assert mod.diff_ratio(b"abc", b"abc") == 0.0
    assert mod.diff_ratio(b"abc", b"abd") == pytest.approx(1 / 3)
    assert mod.diff_ratio(b"abc", b"ab") == 1.0
    # 跨块一致性：分块短路不能改语义——差异落在第二块内部也只数得到的那些字节
    a = bytes(range(256)) * 600  # 153600 字节 > 64K 块
    b = bytearray(a)
    b[70000] ^= 0xFF
    assert mod.diff_ratio(a, bytes(b)) == pytest.approx(1 / len(a))


def test_snapshot_requires_baseline(tmp_path):
    pdf = make_pdf(tmp_path / "nobase.pdf", [LOREM])
    r = run_script("snapshot.py", pdf)
    assert r.returncode == 1
    # sys.exit 的提示走 stderr
    assert "基线" in (r.stdout + r.stderr).decode("utf-8", "replace")


def test_snapshot_renderer_mismatch_rejected(tmp_path):
    """基线 meta 记录的渲染器与本次 --renderer 不一致必须拒绝（跨渲染器像素不可比）。"""
    pdf = make_pdf(tmp_path / "r.pdf", [LOREM])
    assert run_script("snapshot.py", pdf, "--update").returncode == 0
    # 模拟目录被挪错位置：word 录制的基线躺在了 libreoffice 的目录里
    os.rename(tmp_path / "baselines" / "word", tmp_path / "baselines" / "libreoffice")
    r = run_script("snapshot.py", pdf, "--renderer", "libreoffice")
    assert r.returncode == 1
    assert "不可比" in (r.stdout + r.stderr).decode("utf-8", "replace")


def test_snapshot_renderers_use_separate_dirs(tmp_path):
    """两个渲染器各录各的基线（baselines/<renderer>/），互不覆盖。"""
    pdf = make_pdf(tmp_path / "r.pdf", [LOREM])
    assert run_script("snapshot.py", pdf, "--update", "--renderer", "word").returncode == 0
    assert run_script("snapshot.py", pdf, "--update", "--renderer", "libreoffice").returncode == 0
    assert (tmp_path / "baselines" / "word" / "meta.json").exists()
    assert (tmp_path / "baselines" / "libreoffice" / "meta.json").exists()


def test_bad_cli_usage_fails_with_argparse_code():
    """迁 argparse 后，参数边界错误统一由 argparse 报退出码 2。

    手解 argv 时代这些用法要么 IndexError 崩栈（--dpi 缺值），要么静默忽略
    （未知选项拼错），CI 里拿到的是「没跑到检查」而不是「命令写错了」。
    """
    for args in [
        ("snapshot.py", ["x.pdf", "--dpi"]),  # 缺参数值
        ("snapshot.py", ["x.pdf", "--renderer", "nosuch"]),  # 非法枚举
        ("snapshot.py", ["x.pdf", "--nope"]),  # 未知选项
        ("snapshot.py", []),  # 连 pdf 都没给
        ("check_pdf.py", []),  # 同上
        ("check_pdf.py", ["x.pdf", "--max-empty", "abc"]),  # 非整数
    ]:
        name, extra = args
        r = run_script(name, *extra)
        assert r.returncode == 2, (args, r.returncode, r.stderr[:200])
        assert b"usage" in r.stderr.lower(), args


def test_help_is_available_for_all_three_scripts():
    """argparse 的附带收益：三个手解脚本第一次有可用的 --help。"""
    for name in ("snapshot.py", "check_pdf.py", "finalize.py"):
        r = run_script(name, "--help")
        assert r.returncode == 0, (name, r.returncode)
        assert b"usage" in r.stdout.lower(), name


# ---------------------------------------------------------------------------
# R4 #4：末页豁免——有字的短末页只告警，真空末页照旧判失败
# ---------------------------------------------------------------------------


def make_two_page_pdf(path, page1_lines, page2_lines):
    doc = pymupdf.open()
    for lines in (page1_lines, page2_lines):
        page = doc.new_page()
        for i, t in enumerate(lines):
            page.insert_text((72, 100 + i * 18), t, fontsize=11)
    doc.save(str(path))
    return str(path)


def test_short_last_page_warns_not_fails(tmp_path):
    pdf = make_two_page_pdf(tmp_path / "tail.pdf", [LOREM], ["Conclusion."])
    r = run_script("check_pdf.py", pdf)
    out = r.stdout.decode("utf-8", "replace")
    assert r.returncode == 0, "有字的短末页是正文自然收尾，不该判失败"
    assert "WARN" in out and "末页" in out


def test_strict_last_fails_short_last_page(tmp_path):
    pdf = make_two_page_pdf(tmp_path / "tail.pdf", [LOREM], ["Conclusion."])
    r = run_script("check_pdf.py", pdf, "--strict-last")
    assert r.returncode == 1, "--strict-last 下短末页必须失败"


def test_blank_last_page_still_fails(tmp_path):
    pdf = make_two_page_pdf(tmp_path / "blank.pdf", [LOREM], [])
    r = run_script("check_pdf.py", pdf)
    assert r.returncode == 1, "0 字的真空末页是失控分页，豁免不适用于它"


def test_near_empty_chars_threshold_configurable(tmp_path):
    pdf = make_two_page_pdf(tmp_path / "tail.pdf", [LOREM], ["Conclusion."])
    r = run_script("check_pdf.py", pdf, "--near-empty-chars", "5")
    out = r.stdout.decode("utf-8", "replace")
    assert r.returncode == 0 and "WARN" not in out, "阈值放低后 10 字末页不再算近空白"


# ---------------------------------------------------------------- 口径统一（0.9.4）
# 空白页判定与签章页豁免的单一来源是 _verify.find_blank_pages；check_pdf 与
# validate 的 blank_pages 都消费它。此前 check_pdf 不认签章页豁免：同一页
# validate 放行、--check 判失败，两个入口给出相反结论。


def _pdf_with_middle_pages(path, *middle):
    """正文页 / 若干中间页 / 正文页——中间页夹在文档中段，不享受末页豁免。

    正文页写成两行：内置 CJK 字体下超宽的单行会被页面右缘截掉，提取不到 60 字。
    """
    doc = pymupdf.open()
    for lines in ([LOREM, LOREM], *middle, [LOREM, LOREM]):
        page = doc.new_page()
        for i, t in enumerate(lines):
            page.insert_text((72, 100 + i * 18), t, fontsize=11, fontname="china-s")
    doc.save(str(path))
    return str(path)


def _validate_blank_status(pdf):
    """跑 validate 的 blank_pages 检查本体（不起 Word，直接喂 PDF）。"""
    sys.path.insert(0, os.path.join(KIT, "scripts"))
    import validate as v

    return v.check_blank_pages(pdf).status


def test_signature_page_agrees_across_check_and_validate(tmp_path):
    """签章页：validate 豁免，--check 也放行（此前 --check 判 FAIL）。"""
    pdf = _pdf_with_middle_pages(tmp_path / "sign.pdf", ["签字：", "盖章："])
    r = run_script("check_pdf.py", pdf)
    out = r.stdout.decode("utf-8", "replace")
    assert r.returncode == 0, out
    assert "exempt (intentionally sparse): 1 page(s) [2]" in out
    assert _validate_blank_status(pdf) == "PASS"


def test_runaway_short_page_agrees_across_check_and_validate(tmp_path):
    """正文中段只有一行：validate 视为非空白（有字），--check 按更严的近空白判失败。"""
    pdf = _pdf_with_middle_pages(tmp_path / "short.pdf", ["Only one line here."])
    r = run_script("check_pdf.py", pdf)
    assert r.returncode == 1, "--check 的近空白门槛比 validate 严，这一页必须报出来"
    assert _validate_blank_status(pdf) == "PASS"


def test_truly_blank_page_fails_both(tmp_path):
    pdf = _pdf_with_middle_pages(tmp_path / "blank.pdf", [])
    assert run_script("check_pdf.py", pdf).returncode == 1
    assert _validate_blank_status(pdf) == "FAIL"


def test_max_empty_relaxes_hard_pages_by_count(tmp_path):
    """--max-empty 按页数放宽必须失败的页（空白页与非末页近空白页一并计）。"""
    one_short = _pdf_with_middle_pages(tmp_path / "one.pdf", ["Only one line here."])
    assert run_script("check_pdf.py", one_short, "--max-empty", "1").returncode == 0
    two_short = _pdf_with_middle_pages(
        tmp_path / "two.pdf", ["Only one line here."], ["Another stray line."]
    )
    assert run_script("check_pdf.py", two_short, "--max-empty", "1").returncode == 1
