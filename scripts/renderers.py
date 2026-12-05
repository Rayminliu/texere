"""Renderer 抽象：把「docx → PDF」从核心里抽出来。

Texere 的核心（compile / OOXML / source / image / profile / metadata / evidence）
不依赖任何 Office。只有「真机验收 + 出 PDF」这一步需要具体渲染器，这一层就是
RendererAdapter：

    WordRenderer             —— 本机 Microsoft Word（COM）        【当前默认】
    LibreOfficeRenderer      —— 本机 LibreOffice headless（soffice，CI / Linux 友好）
    WPSRenderer              —— 本机 WPS Writer（COM: KWPS.Application）

核心只认统一能力：

    render(docx) -> RenderResult

一旦这层成立，Texere 就从「Word automation tool」变成「Document acceptance
engine」，Word / WPS / LibreOffice 只是不同的「事实渲染器」。

设计约束（不变式）：
- PDF 派生检查（page_numbering / blank_pages / visual_drift）只读 RenderResult.pdf，
  绝不感知具体渲染器——这是 renderer-agnostic 的硬护栏，见 tests/test_renderer.py。
- 渲染器只负责 docx → pdf（+ 身份 / 告警），page_images 等下游处理由 PyMuPDF
  完成，不进 renderer 契约。
- 默认只读验收：在临时副本上刷新域 / 重排 / 导 PDF，绝不写回输入 docx；
  只有 save_updated_fields=True 才写回（render --pdf 的交付物需要）。

注意：本模块只依赖标准库；pywin32 等 Office 依赖在具体渲染器的方法内惰性导入，
因此没有安装 Word 的机器也能 import 本模块（只是 WordRenderer.render 会返回
ok=False 的结构化错误）。
"""

import abc
import os
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field


@dataclass
class RenderResult:
    """一次渲染的产物。核心 / 检查只消费这里的东西，不直接碰 Office。"""

    ok: bool
    pdf: str | None = None
    renderer_name: str = ""
    renderer_version: str = ""
    engine_path: str = ""
    warnings: list = field(default_factory=list)
    errors: list = field(default_factory=list)
    stats: dict = field(default_factory=dict)


class RendererAdapter(abc.ABC):
    """docx → PDF 的统一契约。具体渲染器（Word / LO / WPS / test）实现 render()。"""

    @abc.abstractmethod
    def render(
        self,
        docx_path: str,
        pdf_path: str,
        *,
        save_updated_fields: bool = False,
    ) -> RenderResult:
        """把 docx_path 渲染 / 导出为 pdf_path。

        save_updated_fields=True 时允许把刷新后的域写回原 docx（交付物需要）；
        默认 False 表示只读验收，原 docx 字节不可变。
        """
        raise NotImplementedError


class _ComRenderer(RendererAdapter):
    """本机 Office COM 渲染器的公共骨架（Word / WPS 共用）。

    两条链之前逐行平行（各约 70 行）：复制临时件 → CoInitialize → DispatchEx →
    开文档 → 更域 → ExportAsFixedFormat → 清理。任何一边改动（僵尸进程、
    陈旧产物、超时看门狗）都得记着改另一边——收敛成骨架后，子类只声明
    ProgID 和差异钩子。
    """

    PROGID = ""  # COM 程序标识，如 Word.Application
    LABEL = ""  # 拿不到 COM 属性、以及失败兜底时的渲染器名
    ENGINE = ""  # available() 报错措辞里的产品名（Word / WPS）
    TMP_PREFIX = "texere_render_"
    # 引擎身份校验标记（小写子串，匹配 DispatchEx 拉起进程的宿主目录）：
    # WPS 的 Word 兼容模式会把 Name/Version 一并谎报成 Microsoft Word（实测
    # 12.1.0.29690：Name='Microsoft Word'，Version='12.0'，宿主却是 Kingsoft），
    # 反向地 WPS 兼容安装也会劫持 Word.Application——Name 不可信，app.Path 才是
    # 不撒谎的身份信号。探测结果的 why 若不含 ENGINE，按宿主路径校验身份；
    # 解析到别家引擎时按不可用处理——证据不得谎报渲染引擎（renderer_name 进
    # report.metadata，是 provenance 的一部分）。空元组 = 不校验。
    PATH_MARKERS: tuple[str, ...] = ()

    # available() 探测结果缓存（按 PROGID）：DispatchEx 拉起 Office 是百毫秒级，
    # doctor / validate / preflight 在同一进程里反复探是纯浪费；失败结果也缓存，
    # 单进程生命周期内环境不会中途装好 pywin32。
    _AVAIL_CACHE = {}

    # ------------------------------------------------------------------ 钩子
    def probe_label(self, app) -> str:
        """available() 探测成功时回报的能力标签。"""
        return getattr(app, "Name", self.LABEL)

    def display_name(self, app) -> str:
        """render() 成功时写进证据的 renderer_name。"""
        return self.LABEL

    def configure_app(self, app):
        """应用级设置钩子（Word 需要关 DisplayAlerts）。"""

    def prepare_document(self, doc):
        """导出前的域更新；Word 子类额外刷 TOC + 重排。"""
        doc.Fields.Update()

    def collect_stats(self, app, doc) -> dict:
        """页数 / 字数等统计；不支持的渲染器返回 {}。"""
        return {}

    # ------------------------------------------------------------------ 骨架
    @classmethod
    def available(cls):
        if cls.PROGID in _ComRenderer._AVAIL_CACHE:
            return _ComRenderer._AVAIL_CACHE[cls.PROGID]
        result = cls._probe_available()
        _ComRenderer._AVAIL_CACHE[cls.PROGID] = result
        return result

    @classmethod
    def _probe_available(cls):
        try:
            import pythoncom  # noqa: F401
            import win32com.client as win32  # noqa: F401
        except ImportError:
            return False, "未安装 pywin32（%s 渲染器需要它）" % cls.ENGINE
        try:
            pythoncom.CoInitialize()
            app = None
            try:
                app = win32.DispatchEx(cls.PROGID)
                host = ""
                try:
                    host = getattr(app, "Path", "") or ""
                except Exception:
                    host = ""  # 属性探测失败不拦路：身份校验退回宽松模式
                if cls.PATH_MARKERS and not any(m in host.lower() for m in cls.PATH_MARKERS):
                    # 谁在接单比谁自称什么重要：Name 可以被兼容模式谎报，宿主目录不能
                    return False, (
                        "%s 的 ProgID 被本机解析到其他引擎（宿主 %s）——"
                        "按不可用处理，避免证据谎报渲染引擎" % (cls.ENGINE, host or "未知")
                    )
                name = cls().probe_label(app)
            finally:
                # DispatchEx 成功后探属性也会失败，Quit 必须无条件执行，
                # 否则留下一个看不见的 Office 进程占用文档锁
                if app is not None:
                    try:
                        app.Quit()
                    except Exception:
                        pass
                pythoncom.CoUninitialize()
        except Exception as e:
            return False, "%s 启动失败（%s：%s）" % (cls.ENGINE, type(e).__name__, e)
        # why 必须自带引擎身份（test_wps_renderer_skips_when_missing 断言）：
        # WPS 兼容层会把 Name 谎报成 Microsoft Word，缺 ENGINE 字样会误判身份
        if cls.ENGINE.lower() not in name.lower():
            name = "%s（%s）" % (cls.ENGINE, name)
        return True, name

    def render(
        self,
        docx_path: str,
        pdf_path: str,
        *,
        save_updated_fields: bool = False,
    ) -> RenderResult:
        WD_PDF = 17
        co_initialized = False
        tmp_dir = tempfile.mkdtemp(prefix=self.TMP_PREFIX)
        tmp_src = os.path.join(tmp_dir, os.path.basename(docx_path))
        try:
            # 惰性 import 留在 try 内：pywin32 缺失也要走结构化失败，
            # 而不是裸抛 ModuleNotFoundError（契约：失败必须结构化，绝不抛栈）
            import pythoncom
            import win32com.client as win32

            shutil.copy2(docx_path, tmp_src)
            pythoncom.CoInitialize()
            co_initialized = True
            app = win32.DispatchEx(self.PROGID)
            app.Visible = False
            self.configure_app(app)
            result = None
            try:
                doc = app.Documents.Open(os.path.abspath(tmp_src), False, False, False)
                ok = False
                stats = {}
                try:
                    self.prepare_document(doc)
                    stats = self.collect_stats(app, doc)
                    doc.ExportAsFixedFormat(os.path.abspath(pdf_path), WD_PDF)
                    ok = os.path.exists(pdf_path)
                    if save_updated_fields:
                        doc.SaveAs(os.path.abspath(docx_path))
                finally:
                    # 中途抛异常也得关文档：否则 app.Quit() 可能卡在
                    # 「保存更改？」提示上（DisplayAlerts 只压得住 Word）
                    try:
                        doc.Close(0)
                    except Exception:
                        pass
                result = RenderResult(
                    ok=ok,
                    pdf=pdf_path if ok else None,
                    renderer_name=self.display_name(app),
                    renderer_version=getattr(app, "Version", ""),
                    engine_path=getattr(app, "Path", ""),
                    warnings=[],
                    errors=[],
                    stats=stats,
                )
            finally:
                # app.Quit() 偶发 RPC 错误（本机实测 Windows fatal exception
                # 0x800706be）。Python 语义下 finally 里的异常会丢掉已经算好的
                # return，被外层 except 吞成 ok=False —— PDF 明明导出成功却报
                # 失败。验收器不能并「不确定成功」与「确定失败」，故这里只记
                # warning，不改结论（与上面 doc.Close 同法）。
                try:
                    app.Quit()
                except Exception as e:
                    if result is not None:
                        result.warnings.append(f"app.Quit(): {type(e).__name__}: {e}")
                    # result is None 时已有异常在传播，不拿 Quit 异常掩盖真因
            return result
        except Exception as e:  # 捕获一切 Office 异常，转成结构化 Result（不抛栈）
            return RenderResult(
                ok=False,
                pdf=None,
                renderer_name=self.LABEL,
                renderer_version="",
                engine_path="",
                warnings=[],
                errors=[f"{type(e).__name__}: {e}"],
                stats={},
            )
        finally:
            if co_initialized:
                pythoncom.CoUninitialize()
            shutil.rmtree(tmp_dir, ignore_errors=True)


class WordRenderer(_ComRenderer):
    PATH_MARKERS = ("microsoft office", "officedesktop", "winword")
    """本机 Microsoft Word（COM）渲染器——即原 finalize.py 的 Word / COM 逻辑。"""

    PROGID = "Word.Application"
    LABEL = "Microsoft Word"
    ENGINE = "Word"
    TMP_PREFIX = "texere_render_"

    def probe_label(self, app) -> str:
        # Word 的 Name/Version 都可靠，拼成 “Microsoft Word 16.0”
        return "%s %s" % (app.Name, app.Version)

    def configure_app(self, app):
        app.DisplayAlerts = 0  # 只有 Word 有这个属性

    def prepare_document(self, doc):
        for i in range(1, doc.TablesOfContents.Count + 1):
            doc.TablesOfContents(i).Update()
        doc.Fields.Update()
        doc.Repaginate()  # 页数统计前必须重排，否则 ComputeStatistics 拿旧版面

    def collect_stats(self, app, doc) -> dict:
        WD_PAGES, WD_WORDS = 2, 0
        return {
            "pages": doc.ComputeStatistics(WD_PAGES),
            "words": doc.ComputeStatistics(WD_WORDS),
            "tables": doc.Tables.Count,
            "inline_shapes": doc.InlineShapes.Count,
            "sections": doc.Sections.Count,
        }


class FakeRenderer(RendererAdapter):
    """测试 / 演示用渲染器：不调用任何 Office，仅把 source_pdf 复制到 pdf_path。

    用途 ONLY：证明 RendererAdapter 接口可被「无 Office」的实现满足
    （renderer-agnostic 护栏），以及在没有 Word 的 CI 上跑通管线。
    它不是真实保真 oracle，不可用于实际文档验收。
    """

    def __init__(self, source_pdf: str):
        self.source_pdf = source_pdf

    def render(
        self,
        docx_path: str,
        pdf_path: str,
        *,
        save_updated_fields: bool = False,
    ) -> RenderResult:
        if not os.path.exists(self.source_pdf):
            return RenderResult(
                ok=False,
                pdf=None,
                renderer_name="Fake",
                renderer_version="0",
                engine_path="",
                warnings=[],
                errors=[f"source_pdf 不存在: {self.source_pdf}"],
                stats={},
            )
        shutil.copy2(self.source_pdf, pdf_path)
        return RenderResult(
            ok=True,
            pdf=pdf_path,
            renderer_name="Fake",
            renderer_version="0",
            engine_path="",
            warnings=[],
            errors=[],
            stats={},
        )


def _soffice_version(exe: str) -> str:
    """尽力取 LibreOffice 版本（仅供 renderer 元数据；失败返回空串）。"""
    try:
        r = subprocess.run(
            [exe, "--version"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=30,
        )
        lines = (r.stdout or r.stderr or "").splitlines()
        return lines[0].strip() if lines else ""
    except Exception:
        return ""


def _kill_process_tree(pid):
    """跨平台强杀进程及其子进程（LibreOffice / WPS 会拉起多个子进程）。

    Windows 用 taskkill /T 杀整棵进程树；POSIX 用 killpg 杀独立会话。
    捕获一切异常并兜底单进程 SIGKILL——目的是「绝不留下 zombie」。
    """
    if pid is None:
        return
    try:
        if os.name == "nt":
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(pid)],
                capture_output=True,
                timeout=15,
            )
        else:
            import signal

            os.killpg(os.getsid(pid), signal.SIGKILL)
    except Exception:
        try:
            import signal

            os.kill(pid, signal.SIGKILL)
        except Exception:
            pass


class LibreOfficeRenderer(RendererAdapter):
    """LibreOffice headless（soffice）渲染器——跨平台，CI / Linux 友好。

    用 `soffice --headless --convert-to pdf` 把 docx 导出到 outdir，再搬到目标
    pdf_path。不依赖 Windows / COM，因此可在无 Word 的容器里跑真机验收。
    """

    @classmethod
    def available(cls):
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if exe:
            return True, exe
        # 措辞即契约：LibreOffice 是**备选**渲染器（无 Word/WPS 的机器才需要）。
        # 曾经写成「CI 需装 libreoffice-headless」——CI 专属提示漏进用户机器的
        # --doctor 输出，agent 读成「验收需要 LibreOffice」，在有 Word 的机器上
        # 白装几百 MB（真实事故，见 CHANGELOG）。这里的每句话都会被 agent 当
        # 行动指令执行，写之前先问：一台有 Word 的机器读到它该做什么？什么都不做。
        return False, "未安装（备选渲染器——本机有 Word/WPS 时无需安装）"

    def render(
        self,
        docx_path: str,
        pdf_path: str,
        *,
        save_updated_fields: bool = False,
        timeout: int = 600,
    ) -> RenderResult:
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if not exe:
            return RenderResult(
                ok=False,
                pdf=None,
                renderer_name="LibreOffice",
                renderer_version="",
                engine_path="",
                warnings=[],
                errors=["LibreOffice 不可用：未找到 soffice / libreoffice"],
                stats={},
            )
        out_dir = os.path.dirname(os.path.abspath(pdf_path)) or "."
        src = os.path.abspath(docx_path)
        produced = os.path.join(out_dir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
        # 删除陈旧产物，避免上次运行残留的 PDF 冒充本次成功
        if os.path.exists(produced):
            os.remove(produced)
        proc = None
        try:
            proc = subprocess.Popen(
                [exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, src],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                start_new_session=True,
            )
            try:
                out, err = proc.communicate(timeout=timeout)
            except subprocess.TimeoutExpired:
                # 超时必须强杀整棵进程树，否则 soffice 卡死会留下 zombie（见 SCRIPT_HELP 边界）
                _kill_process_tree(proc.pid)
                try:
                    proc.wait(timeout=10)
                except Exception:
                    pass
                return RenderResult(
                    ok=False,
                    pdf=None,
                    renderer_name="LibreOffice",
                    engine_path=exe,
                    warnings=[],
                    errors=[f"LibreOffice 导出超时 ({timeout}s)，已强杀进程树"],
                    stats={},
                )
            version = _soffice_version(exe)
            if proc.returncode != 0:
                err_text = (err or out or b"").decode("utf-8", "replace").strip()[:300]
                return RenderResult(
                    ok=False,
                    pdf=None,
                    renderer_name="LibreOffice",
                    renderer_version=version,
                    engine_path=exe,
                    warnings=[],
                    errors=[f"LibreOffice 退出码 {proc.returncode}：{err_text}"],
                    stats={},
                )
            if os.path.exists(produced):
                if os.path.abspath(produced) != os.path.abspath(pdf_path):
                    shutil.move(produced, pdf_path)
                ok = os.path.exists(pdf_path)
                warnings = []
                if save_updated_fields:
                    warnings.append(
                        "LibreOffice 渲染器不支持把刷新后的域写回 docx；"
                        "交付 docx 请改用 Word / WPS 渲染器"
                    )
                return RenderResult(
                    ok=ok,
                    pdf=pdf_path if ok else None,
                    renderer_name="LibreOffice",
                    renderer_version=version,
                    engine_path=exe,
                    warnings=warnings,
                    errors=[],
                    stats={},
                )
            err_text = (
                (err or out or b"").decode("utf-8", "replace").strip() or "soffice 未产出 PDF"
            )[:300]
            return RenderResult(
                ok=False,
                pdf=None,
                renderer_name="LibreOffice",
                engine_path=exe,
                renderer_version=version,
                warnings=[],
                errors=[err_text],
                stats={},
            )
        except Exception as e:
            if proc is not None and proc.poll() is None:
                _kill_process_tree(proc.pid)
            return RenderResult(
                ok=False,
                pdf=None,
                renderer_name="LibreOffice",
                engine_path=exe,
                warnings=[],
                errors=[f"{type(e).__name__}: {e}"],
                stats={},
            )


class WPSRenderer(_ComRenderer):
    """本机 WPS Writer（COM: KWPS.Application）渲染器——与 WordRenderer 平行。

    仅在装了 WPS Office 的 Windows 上可用；逻辑与 WordRenderer 一致（开文档 →
    更新域 → 导 PDF），只换了 ProgID，且不刷 TOC / 不收统计——因此它除了声明
    差异属性外无需写任何代码（共用 _ComRenderer 骨架）。
    未验证环境里用 available() 探测。
    """

    PROGID = "KWPS.Application"
    LABEL = "WPS Writer"
    ENGINE = "WPS"
    TMP_PREFIX = "texere_render_wps_"
    PATH_MARKERS = ("kingsoft", "wps office")


# 渲染器能力探测统一入口（每个渲染器各自声明 available()）
SUPPORTED_RENDERERS = ("word", "libreoffice", "wps")


def get_renderer(name: str | None = None) -> RendererAdapter:
    """按名字返回渲染器实例（默认 word）。

    只做名字→实现的映射，不在此处探测可用性——可用性请在调用方用
    type(r).available() 显式检查（doctor / preflight 已这么做）。
    """
    name = (name or "word").lower()
    if name == "word":
        return WordRenderer()
    if name == "libreoffice":
        return LibreOfficeRenderer()
    if name == "wps":
        return WPSRenderer()
    raise ValueError("未知渲染器: %s（支持 %s）" % (name, ", ".join(SUPPORTED_RENDERERS)))
