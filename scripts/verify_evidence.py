"""复核验收证据：python scripts/verify_evidence.py <证据目录> [--docx X.docx] [--pdf X.pdf] [--json]

signature 清单记了 report.json、每张截图与被验收文档的 sha256；本命令把它们
与目录里现在的文件逐一重算比对，回答「这份证据自写出后动过没有、记录的是哪个产物」。

  全部一致            退出 0
  任何一处对不上      退出 1，逐条列出
  目录里没有清单      退出 1

--docx / --pdf：核对交付的这两份文件就是清单记录的那两份。给 --pdf 而清单没有
pdf_sha256（0.9.4 之前生成的证据包）同样算对不上。

它挡的是事后误改与旧文件混入，不是密码学签名：清单与文件都能被一起重写。
复核的是 validate.py 的证据包；patch.py 的 signature 是另一种格式，会被明确拒绝。
"""

import argparse
import json
import sys

from _evidence import verify_manifest
from _shared import force_utf8_stdio


def main():
    # 副作用只在入口执行（且必须在 argparse 之前：--help / 报错文案也要走 UTF-8）
    force_utf8_stdio()
    ap = argparse.ArgumentParser(
        prog="verify_evidence.py",
        description="复核验收证据：重算 signature 清单里每个文件的 sha256 并逐项比对。",
        epilog="退出码：0=清单与文件全部一致；1=有对不上的地方或没有清单。",
    )
    ap.add_argument("evidence_dir", help="validate.py 输出的证据目录（含 signature）")
    ap.add_argument("--docx", help="交付的 docx：核对其 sha256 与清单的 document_hash")
    ap.add_argument("--pdf", help="交付的 PDF：核对其 sha256 与清单的 pdf_sha256")
    ap.add_argument("--json", action="store_true", help="结果以 JSON 输出（供 Agent / CI）")
    a = ap.parse_args()

    res = verify_manifest(a.evidence_dir, a.docx, a.pdf)
    if a.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        m = res["manifest"]
        print("证据目录: %s" % a.evidence_dir)
        if m:
            print(
                "生成时间: %s    texere %s"
                % (m.get("generated_at", "?"), m.get("tool_version", "?"))
            )
            passed = m.get("checks_passed", "?")
            skipped = m.get("checks_skipped", "0")
            print("检查结论: 通过 %s（跳过 %s 项）" % (passed, skipped))
        print("核对文件: %d 个" % res["files_checked"])
        if res["ok"]:
            print("\n✅ 证据完好：清单记录的文件与现在的内容一致")
        else:
            print("\n❌ 证据对不上（%d 处）：" % len(res["problems"]))
            for p in res["problems"]:
                print("   [%s] %s" % (p["code"], p["detail"]))
    sys.exit(0 if res["ok"] else 1)


if __name__ == "__main__":
    main()
