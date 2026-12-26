# Texere 脚本帮助文档

## build.py - 一条命令：渲染 → PDF → 完整验收 → 证据

交付前用这个。它把 `render.py --pdf` 与 `validate.py` 串成一步，并修掉分两步跑的三处失真：

- **PDF 只导出一次**：验收吃的就是交付的那份 PDF，其 sha256 进证据清单（`pdf_sha256`）
- **验收拿到合并后的正文**（已套 `content_fixes`）：`source_content` / `image_embedding` 不再因为没有
  `--source-md` 而被跳过
- **退出码反映完整结论**：`--check` 只查空白页并截图，不是完整验收；这里跑的是全部 9 项

### 用法
```bash
python scripts/build.py --src <md目录> --out <out.docx> --verify [OPTIONS]
```

### 示例
```bash
python scripts/build.py --src chapters/ --out bid.docx --config cfg.json --verify

# 加版式基线比对（此时 visual_drift 也列为必须通过）
python scripts/build.py --src chapters/ --out bid.docx --verify --baseline baselines/word

# 给 Agent / CI：stdout 只有一份 JSON，日志走 stderr
python scripts/build.py --src chapters/ --out bid.docx --verify --json
```

### 产物
```
bid.docx
bid.pdf
evidence/            # 默认在 docx 同目录下，--evidence 可改
├── report.json      # 9 项检查的结构化报告
├── signature        # 校验清单（含 document_hash / pdf_sha256 / source_sha256）
├── page-NNN.png     # 首页 / 中间页 / 尾页截图
└── build.json       # 与 --json 相同的结论；路径只留文件名（证据是对外交付物）
```

### 参数说明
- `--src <md|dir>`: Markdown 源（同 `render.py`）
- `--out <docx>`: 输出 docx；PDF 取同名 `.pdf`
- `--config <file>`: config.json（同 `render.py`）
- `--renderer <word|libreoffice|wps>`: PDF 导出渲染器（默认 word）
- `--verify`: 导出后跑完整 9 项验收并产出证据包。不带它时等同于 `render.py --pdf`
- `--evidence <dir>`: 证据目录（默认：docx 所在目录下的 `evidence/`）
- `--profile <file>`: Profile JSON（可声明 `baseline_dir`）
- `--baseline <dir>`: 视觉基线目录；给了就把 `visual_drift` 列为必须通过
- `--allow-skip [CHECK …]`: 允许这些必须通过的检查被跳过；不带名字 = 全部允许。
  **谨慎**：它让「没验收」重新变成退出码 0
- `--json`: 结论以 JSON 输出到 stdout（见下）
- `--keep-work` / `--discard-work`: 中间产物去留（同 `render.py`）

### 必须通过的检查
`--verify` 下 `source_content`、`image_embedding`、`page_numbering`、`blank_pages`、`renderer_acceptance`
（给了 `--baseline` 再加 `visual_drift`）必须 PASS，被跳过也算未满足。其余三项任何 FAIL/ERROR 本来就退出 1。
没装渲染器的机器上：docx 照常产出，PDF 相关四项记 SKIP，退出码 1。

### JSON 结论
```json
{
  "schema": 1,
  "status": "ok | partial | failed",
  "artifacts": {"docx": "...", "pdf": "...", "evidence": "...", "report": "..."},
  "summary": {"total": 9, "passed": 6, "failed": 0, "skipped": 3},
  "checks": {"source_content": {"status": "PASS", "message": "..."}},
  "issues": [
    {"code": "RENDERER_UNAVAILABLE", "check": "renderer_acceptance",
     "severity": "error", "recoverable": true, "message": "..."}
  ]
}
```
- `status`：`failed` 有检查 FAIL/ERROR 或缺图；`partial` 没失败但点名必须通过的检查被跳过；`ok` 其余
- 没点名的检查被跳过（无目录的 `toc_field`、无基线的 `visual_drift`）算「不适用」，不影响 status
- `issues[].code`：`RENDERER_UNAVAILABLE` 渲染器不在 / `EXPORT_FAILED` 导出失败 /
  `REQUIRED_CHECK_SKIPPED` 点名必须通过的检查被跳过 / `CHECK_FAILED` / `CHECK_ERROR` / `IMAGES_MISSING`
- `recoverable: true` 表示补齐前置条件（装渲染器、给基线）后重跑即可，文档本身未必有问题

### 退出码
- `0` 全部适用检查 PASS，且点名必须通过的检查都已通过
- `1` 有检查 FAIL/ERROR、点名必须通过的检查被跳过，或缺图

---

## render.py - Markdown 渲染为正式文档

### 用法
```bash
python scripts/render.py [OPTIONS]
```

### 示例
```bash
# 环境自检
python scripts/render.py --doctor

# 开箱演示：渲染仓库自带的真实标书示例（正文 + config 全齐，不用先配任何东西）
python scripts/render.py --src examples/tender --out 标书.docx --config examples/tender/config.json --pdf

# 渲染真实文档
python scripts/render.py \
  --src chapters/ \
  --out bid.docx \
  --config config.json \
  --pdf \
  --check

# 给 Agent / CI：环境自检的结构化结果
python scripts/render.py --doctor --json

# 指定版本
python scripts/render.py --version
```

### 参数说明
- `--src <dir|file.md>`: Markdown 源（目录按文件名序合并，也可直接给单个 .md 文件）（必需）
- `--out <file>`: 输出 DOCX 文件路径（必需；父目录自动创建，同名文件会被覆盖，与源 Markdown 同路径会被拒绝）
- `--config <file>`: 配置文件路径（可选）
- `--pdf`: 生成 PDF 格式（默认用本机 Word 渲染器，可用 `--renderer` 切换为 libreoffice / wps）
- `--check`: 检查 PDF 视觉质量（需要 PyMuPDF）；页面截图默认移到中间产物目录，`--keep-pages` 留在 PDF 同目录 check_pages/
- `--keep-work`: 跑完**保留**中间产物（`all.md` / `body.docx` / `check_pages/`）并打印返修指引，不删
- `--discard-work`: 跑完**立即回收**中间产物（与 `--keep-work` 互斥；默认终端保留 24 小时 / 非交互立即回收）
- `--renderer <word|libreoffice|wps>`: PDF 导出渲染器（默认 word）
- `--doctor`: 环境自检
- `--json`: 仅配合 `--doctor`：自检结果以 JSON 输出。每个依赖带 `ok` / `required`——
  `required: false` 的行（备选渲染器、可选依赖）缺失不需要行动；`pipeline` 给出
  docx / pdf / check 三条管线是否 READY。与 `--src` / `--out` 互斥
- `--version`: 显示版本号

### 中间产物的去留

交付物产出后，中间产物默认**先留着**（以前跑完就 rmtree，用户看过 PDF 说“这页要改”时
只能整链重跑）；0.9.0 起**不再向用户提问**——渲染成功后突然被问「验收确认」是把内部
工作流强加给用户。分三种情形：

| 情形 | 行为 |
|---|---|
| 人在终端前（stdin + stdout 都是 TTY） | 静默保留 + 一行提示（位置 / 24 小时自动回收 / `--discard-work` 立即删） |
| 脚本 / CI / 输出被管道接管 | 跑完即回收（常驻服务器的批量渲染不依赖「下次启动才回收」），并提示改用 `--keep-work` |
| 渲染失败 / 缺图退出 | 一律回收（那时目录里没有可交付的东西，留着只会涨磁盘） |

留着不担心长期占地：超过 24 小时的旧目录会在下次 `render.py` 启动时自动回收。
返修时不必重跑渲染：拿 `body.docx` 直接用 `patch.py` / `edit.py` 改，或对照 `check_pages/`
里的截图定位问题。

渲染成功的最后一行是 `✓ 完成：…`——报告产出的 docx / pdf、页数（`--pdf`，读自 PDF
本身）与截图位置（`--check --keep-pages`）；只出 docx 时报文件大小并提示如何加 `--pdf`。

### 输出示例

```text
[1/3] merged 2 md files (3342 chars)
[2/3] pandoc -> body.docx
[3/3] postprocess -> 标书.docx
✓ 完成：标书.docx + 标书.pdf（23 页，可打开 PDF 预览）
```

细节行（`[work]` / `[check]` / pandoc 的 WARNING）只在有话要说时出现；要完整现场加
`--keep-work`。

grid table 在合并阶段**自动对齐**（0.9.2 起）：手写的错位表格按显示宽度重排后再交给
pandoc，源文件不写回；单元格内容逐字自校验，对不了的大声 `[warn]`。pipe table 不受影响。

---

## post.py - 文档后处理

### 用法
```bash
python scripts/post.py <body.docx> <out.docx> [config.json]
```

### 功能
- 注入封面和目录
- 设置页眉页脚
- 表格样式化
- 题注居中格式化

### CLI
参数由 argparse 解析：少给 `body.docx` / `out.docx`、或写了不认识的选项，
统一打印 usage 并以**退出码 2** 结束（不再 IndexError 崩栈或静默忽略）。`--help` 可查完整说明。

---

## validate.py - 文档验证器

### 用法
```bash
python scripts/validate.py <document.docx> [OPTIONS]
```

### 示例
```bash
# 完整验证
python scripts/validate.py bid.docx

# 生成证据包
python scripts/validate.py bid.docx --out evidence/

# 自定义空白页阈值
python scripts/validate.py bid.docx --max-empty 2

# 使用 profile 进行视觉基线比对
python scripts/validate.py bid.docx --profile profiles/formal-cn-v1.json

# 把 profile 当成可执行契约强制执行（profile.<field> 计入门禁）
python scripts/validate.py bid.docx --profile profiles/formal-cn-v1.json --enforce-profile

# 验收策略模式：profile 契约层 FAIL 降级为 WARN（亮黄灯，退出码 0）
python scripts/validate.py bid.docx --profile profiles/formal-cn-v1.json --enforce-profile --acceptance-mode advisory

# 验收策略模式：契约层硬失败（strict 与默认的差别只在契约层可配 severity）
python scripts/validate.py bid.docx --profile profiles/formal-cn-v1.json --enforce-profile --acceptance-mode strict

# 静默模式（仅输出摘要）
python scripts/validate.py bid.docx --quiet
```

### 参数说明
- `<document.docx>`: 待验证的文档（必需）
- `--out <dir>`: 证据包输出目录（默认：evidence）
- `--profile <file>`: Profile JSON，附进证据包报告（可声明 baseline_dir）
- `--baseline <dir>`: 视觉基线目录（页图 p001.png…，与 snapshot.py 同口径 dpi=100 比对）
- `--expected-hash <hash>`: 期望的 docx 文件 SHA256（产件级，只证明字节未变）
- `--source-md <file>`: 源 Markdown（单个 .md 文件），开启正文等价性比对（比 hash 强得多，见下）；其 sha256 进证据
- `--resource-paths <DIR [DIR …]>`: 逐图身份校验的额外源图目录（src 目录及其子目录已自动搜索，
  与 render 的图片搜索同一套口径）
- `--sample-visual`: 视觉比对只比首 / 中 / 尾三页（默认逐页全量）
- `--max-empty <n>`: 允许的最大空白页数（默认：0）
- `--enforce-profile`: 把 profile 里声明的页面/字体/标题/表格/目录编译成硬断言
  （profile 即文档规范；默认只把 profile 当 baseline 选择器，不强制）
- `--acceptance-mode <free|advisory|strict>`: 验收策略模式（policy.py 接入门禁）。
  核心九项不变量与 profile.load 在任何模式都硬门禁（FAIL/ERROR 退 1）；策略只裁决
  profile 契约层：`advisory` 把契约 FAIL 降级为 WARN（亮黄灯，退出码 0，被掩盖的
  失败记进 `metadata.acceptance.observed_failures`）；`strict` 契约层硬失败；`free`
  全部 observe 不拦。缺省（不传）= 一切 FAIL 照旧退 1，行为与 0.9.2 逐字一致
- `--renderer <word|libreoffice|wps>`: PDF 导出渲染器（默认 word；PDF 相关验收随之切换）
- `--config <file>`: 渲染时的 config.json——其 sha256 进证据（provenance：哪份契约）
- `--reference <file>`: 渲染时的 reference docx——其 sha256 进证据（provenance：哪个模板）
- `--require <CHECK [CHECK …]>`: 必须通过的检查项（名字同 report.json 的 `checks` 键，如
  `source_content image_embedding`）。名单内任何一项不是 PASS 即退出 1，SKIP 也算未满足；
  不受 `--acceptance-mode` 影响。写错名字直接报错退出
- `--quiet`: 静默模式
- `--json`: 结论以 JSON 输出到 stdout（`schema` / `status` / `summary` / `checks` / `issues` /
  `artifacts`，字段同 `build.py`），人读报告与日志转到 stderr。`status` 只归纳 report.json
  里的检查结论，不随 `--acceptance-mode` 降级（降级结论在 `acceptance.verdict`）；
  退出码与不带 `--json` 时相同

### 证据包里记了什么（0.9.4）
- `signature`（校验清单，不是密码学签名）：`document_hash`、`report_hash`、`pdf_sha256` /
  `pdf_pages`（验收过的 PDF）、`source_sha256`（给了 `--source-md` 时）、`config_sha256`、
  `reference_sha256`、`pandoc_version`，以及目录内每个文件的 `file[名]: sha256`
- 验收开始时先清掉目录里上一轮的 `page-NNN.png`，旧截图不会混进新清单；删不掉的记进
  `metadata.stale_screenshots`
- 交付前用 `verify_evidence.py` 复核一遍，见下

### 验证项（9 项）

每项返回 `PASS` / `FAIL` / `SKIP` / `ERROR` 之一：

- `SKIP` = 前置条件缺失，这项**没查**，不计入通过数，也不单独让门禁失败。
- 只有 `FAIL` / `ERROR` 会让退出码变成 1。
- 摘要行形如 `Passed: 7/9 (skipped: 2)`，别把 skipped 当通过。

1. ✅ Package integrity - DOCX 包结构完整性
2. ✅ Source content - 给了 `--source-md` 就做 Markdown↔docx 正文比对；只给
   `--expected-hash` 就退化为产件文件级 hash；两者都无 → SKIP
3. ✅ Image embedding - 给了 `--source-md`：逐图 SHA256 身份 + 文档顺序校验（pandoc 原样
   嵌入字节，实测 sha 一致；能抓串位 / 错图 / 重复占位，且含浮动图）。没给：嵌入数 ≥
   引用数的下限计数。无 Markdown 引用 → SKIP
4. ✅ Section count - 分节数合理性
5. ✅ TOC field - OOXML 里是否存在真实 `TOC` 域；文档本就没有目录 → SKIP
6. ✅ Page numbering - 页码连续性；识别不出页脚页码格式 → SKIP
7. ✅ Blank pages - 空白页数量
8. ✅ Renderer acceptance - 渲染器真机验收（随 --renderer：Word / WPS / LibreOffice）
9. ✅ Visual drift - 与基线逐页比对（默认全量；`--sample-visual` 才抽样）；

### Profile 作为可执行契约（`--enforce-profile`）

`--profile` 默认只把 profile 当 baseline 选择器；加 `--enforce-profile` 时，profile 里声明
的字段会被编译成额外断言，命名 `profile.<field>`，独立计入报告与门禁（任一 FAIL → 退出码 1）：

- `profile.page` - 页面尺寸（A4）+ 上下左右边距，与 profile.page 对齐（容差 0.1–0.2cm）
- `profile.body_font` - 正文 Normal 样式的中/西文字体 + 字号（容差 0.5pt）
- `profile.heading` - 标题 1/2/3 的中/西文字体 + 字号 + 加粗
- `profile.table` - 表格是否含可见边框（profile.table.border ≠ none 时）
- `profile.toc` - 文档是否存在 TOC 域（profile.toc 声明时）

这些断言走 OOXML 读取，**不依赖 Word**；只覆盖 profile 真正声明的字段，未声明的不凭空编造。
未传 `--profile` 时这条链路完全不出现，核心 9 项检查不受任何影响。

#### 验收策略模式（`--acceptance-mode`，policy.py 接线）

`--acceptance-mode` 把 `policy.py` 的四级严重度模型接进退出码（0.9.3 起不再只是模型库）。
裁决范围是 **profile 契约层**（`profile.*` 断言）；核心 9 项 + `profile.load` 是物理不变量，
**任何模式都硬门禁**（FAIL/ERROR 退 1），severity 调不松——策略无权把「包坏了」调成绿：

| 模式 | 契约层 FAIL | 核心九项 FAIL | 退出码 |
| --- | --- | --- | --- |
| （缺省，不传） | 退 1（0.9.2 语义） | 退 1 | `failed>0 → 1` |
| `free` | observe（不拦） | 退 1 | 仅核心失败时 1 |
| `advisory` | 降级 WARN（亮黄灯） | 退 1 | 仅核心失败时 1 |
| `strict` | 硬失败 | 退 1 | 任一失败即 1 |

模式运行时：结论行 `Acceptance verdict: PASS/WARN/FAIL (mode: …)` 打到 stdout，
`metadata.acceptance` 记录 `mode` / `verdict` / `renderers_required`（来自 profile 的
`acceptance.renderers`，供编排层跨运行聚合多渲染器矩阵）/ `observed_failures`（被
observe 掩盖但实际 FAIL 的检查名——降级不销毁证据）。

#### 检查语义边界（Known limitations，只记录不实现）

- **`profile.page` 只看 `doc.sections[0]`（first_section）**：多节文档（如 cover=A4、body=A3
  横版）不会逐节比对，只校验主 section。若 profile 合同需要多节，需显式扩展 scope 语义。
- **`profile.table` 是「至少一个表含可见边框」的粗粒度断言**：不逐边（top/left/right/
  bottom/insideH/insideV）校验颜色或粗细；evidence 里 `rule` 固定为 `at_least_one_visible_border`，
  防止误读成「所有表全部符合边框规范」。
- **`profile.<field>` 的 `evidence` 只是观测记录**：report.json 里每个 profile 检查都带
  `evidence`（机器可读的 `expected` / `actual` / `field` / `source`），但它**不参与 status 判定**，
  缺失 evidence 也绝不改变 verdict——仅用于可解释审计与将来的 Build Manifest 直接消费。
- 下列 profile 字段**目前仅声明、未强制验证**（declared-only，非 enforced）：`line_spacing`、
  `first_line_indent`、`space_*`、`caption.*`、`header.*`、`footer.*`。

#### Profile 字段执行状态（声明 ≠ 一定检查）

为避免「JSON 写了就以为 validator 会保护我」，逐项标注每个字段的实际执行状态。**缺失即 FAIL**
指 profile 要求该字段时，文档实际没声明也会判 FAIL（不只是「声明了但不符」才 FAIL）。

| Profile 字段 | 状态 | 说明 |
| --- | --- | --- |
| `page.width` / `page.height` | ✅ enforced | 与 A4（21×29.7cm）等比对，容差 0.1cm |
| `page.margin_*` | ✅ enforced | 与 profile 比对，容差 0.2cm；**缺失或不符都 FAIL** |
| `styles.body.font_eastAsia` / `font_latin` / `size` | ✅ enforced | 缺失或不符都 FAIL（容差 0.5pt） |
| `styles.h1/h2/h3.font_eastAsia` / `font_latin` / `size` / `bold` | ✅ enforced | 缺失或不符都 FAIL |
| `table.border` | ✅ enforced | ≠ `none` 时检查可见边框（真实 OOXML `w:top/w:left/...`） |
| `toc` | ✅ enforced | 声明即检查 TOC 域存在 |
| `styles.body.line_spacing` / `first_line_indent` / `space_*` | ⚠️ declared-only | profile 可声明，目前**未**编译成断言 |
| `styles.h1/h2/h3.page_break_before` / `space_*` | ⚠️ declared-only | profile 可声明，目前**未**编译成断言 |
| `caption.*` / `header.*` / `footer.*` | ⚠️ declared-only | 渲染指令，未编译成断言 |
| `table` 其余键（border_size / border_color / header_shade / zebra / ...） | ⚠️ declared-only | 渲染指令，未编译成断言 |
| `toc.depth` / `toc.title` / ... | ⚠️ declared-only | 只检查 TOC 域存在，不校验深度 / 标题（中文 profile 的 `toc.title` 已与渲染默认 `目　　录`（全角空格）统一，但断言侧不消费它） |
   无基线目录 → SKIP

**关于 `profiles/neutral-en-v1.json` 里的 `font_eastAsia`（宋体/黑体）**：这是 **CJK 回退字体语义**——英文基线文档内混排中文时的回退字体声明，不是「这是中文 profile」的误写。`--enforce-profile` 会逐字断言它，改值会翻转门禁结论，故只补文档不删字段。

#### Profile 可选键（5 个内置 profile 均未使用，合法）

- `baseline_dir`：视觉基线目录。`validate.py` 在未传 `--baseline` 时回退读它，供视觉漂移检查定位 `p*.png` 基线。
- `acceptance.renderers`：多渲染器验收矩阵（如 `["word", "wps"]`，两个环境都要通过）；
  `validate.py --acceptance-mode` 把它如实记进 `metadata.acceptance.renderers_required`
  （单次运行只跑一个渲染器，「多渲染器都通过」由编排层跨运行聚合）。

示例：

```json
{
  "version": "1.0",
  "name": "My Profile",
  "baseline_dir": "baselines/word",
  "acceptance": { "renderers": ["word", "wps"] },
  "page": { "width": 21, "height": 29.7, "unit": "cm" }
}
```

---

## patch.py - 声明式文档编辑 API

### 用法
```bash
python scripts/patch.py <document.docx> <patch.json> [OPTIONS]
```

### 示例
```bash
# Dry run 模拟执行
python scripts/patch.py doc.docx patch.json --dry-run

# 应用 Patch（写回原文件，自动备份 .bak.docx）
python scripts/patch.py doc.docx patch.json --apply

# 应用并验证结果
python scripts/patch.py doc.docx patch.json --apply --validate

# 应用并另存 + 生成证据包
python scripts/patch.py doc.docx patch.json --apply --out result.docx
python scripts/patch.py doc.docx patch.json --apply --out evidence/
```

### 参数说明
- `--dry-run`: 模拟执行不写盘（深拷贝文档跑一遍全部操作）
- `--apply`: 实际执行
- `--validate`: 应用后逐项验证结果
- `--out <路径>`: 另存为文件或证据包输出目录（缺省写回原文件）；证据包含
  patch_report.json（操作序列、before/after sha256、--validate 结论）、
  document_after.patch.docx 与 signature
- `--no-backup`: 写回原文件时不创建 `.bak.docx` 备份

### Patch Schema
```json
{
  "id": "patch-001",
  "description": "修改工期从 90 天到 120 天",
  "preconditions": {
    "must_contain": ["90 日历天"]
  },
  "operations": [
    {
      "op": "replace_text",
      "target": {"paragraph": 42},
      "expected_old_text": "90 日历天",
      "new_text": "120 日历天"
    }
  ]
}
```

### 支持的 Operation
- `replace_text` - 替换文本
- `insert_after` - 在锚点后插入
- `insert_before` - 在锚点前插入
- `delete_paragraph` - 删除段落
- `set_cell` - 设置单元格值
- `add_row` - 添加表格行；`target.after_row`（0 基）指定插在哪一行之后，
  省略或 `-1` 表示追加到表尾。新行克隆该行的边框/底纹/字号，文字清空后按 `values` 写入
- `del_row` - 删除表格行

---

## edit.py - 定点文档编辑

### 用法
```bash
python scripts/edit.py <document.docx> [OPTIONS]
```

### 示例
```bash
# 查看文档结构
python scripts/edit.py 标书.docx --list

# 批量替换文本
python scripts/edit.py 标书.docx \
  --replace "90 日历天=120 日历天" \
  --replace "A 公司=B 公司"

# 在锚点后插入段落
python scripts/edit.py 标书.docx \
  --after "资质要求" \
  --text "新增条款 1\n新增条款 2"

# 修改表格单元格
python scripts/edit.py 标书.docx \
  --cell 0 2 1 "1,060,000"

# 添加表格行
python scripts/edit.py 标书.docx \
  --add-row 0 "接入层" "设备" "320,000"

# 批量加空行（复制模板行的边框/底纹/字号格式，文字清空）
python scripts/edit.py 标书.docx \
  --add-rows 0 3 --template-row 2

# 批量填表（JSON：null 跳过不清空；CSV：空单元格跳过）
python scripts/edit.py 标书.docx --fill data.json
python scripts/edit.py 标书.docx --fill rows.csv

# 修改页眉
python scripts/edit.py 标书.docx \
  --header "新版页眉" \
  --section body

# 验证修改后的文档
python scripts/edit.py 标书.docx \
  --replace "旧=新" \
  --verify
```

### 参数说明
- `--list`: 列出文档结构（章节、表格、段落）
- `--replace "旧=新"`: 文本替换（可多次指定）
- `--scope <范围>`: 替换作用范围（body,tables,header,footer）
- `--after <锚点>`: 在锚点后插入
- `--before <锚点>`: 在锚点前插入
- `--text <内容>`: 配合 insert 操作
- `--style <样式名>`: 新段落样式
- `--delete <文字>`: 删除包含该文字的段落
- `--all-anchors`: 对多个锚点全部生效
- `--cell <表> <行> <列> <值>`: 设置单元格
- `--add-row <表> <值1> <值2> ...`: 添加行并写入值
- `--add-rows <表> <数量> [--template-row <行>]`: 批量加空行，复制模板行的全部格式（默认复制最后一行）
- `--fill <data.json|data.csv>`: 批量填表，可多次指定。JSON 格式：`[{"table":0,"start_row":1,"start_col":0,"values":[[...]]}]`；合并单元格按「写主格、跳过后续坐标」处理；越界只警告
- `--del-row <表> <行>`: 删除行
- `--header <文字>`: 修改页眉
- `--footer <文字>`: 修改页脚
- `--section <范围>`: 页眉页脚作用范围（body/all/序号）
- `--out <文件>`: 另存为（默认写回原文件）
- `--no-backup`: 不创建备份
- `--verify`: 修改后用 Word 打开验证
- `--evidence <文件>`: 把本次编辑的证据写入该 JSON——前后 sha256、操作序列、verify 结论，
  以及 `--review` 时的 `review`
- `--review`: 保存后重新打开输出文件，与编辑前**逐段比对**（正文、表格单元格、页眉、页脚；
  比段落文本与段落样式），打印并记入证据：改动 / 新增 / 删除 / 未变的段落数，以及每处改动的
  位置、前后文本。它证明的是「没点名的地方没被动」——整文件 sha256 只能证明「文件变了」。
  边界：字符级格式变化（某个词的加粗、字号）检测不到

---

## distill.py - 模板蒸馏工具

### 用法
```bash
python scripts/distill.py <template.docx> [OPTIONS]
```

### 示例
```bash
# 打印报告和建议配置
python scripts/distill.py 甲方模板.docx

# 保存建议配置到文件
python scripts/distill.py 甲方模板.docx --out cfg.json
```

### 输出内容
- 页面设置（纸型、页边距、分节数）
- 样式信息（字体、字号，**附本机可用性**：缺失字体标 `[字体缺失]`——渲染时 Word
  会静默回退，版式契约无声失效；能解析的显示规范英文名如 `楷体→KaiTi`，跨机器稳定）
- 页眉页脚内容
- 建议的 config.json
- 需人工确认项提示

---

## finalize.py - Word 验收和 PDF 导出

### 用法
```bash
python scripts/finalize.py <in.docx> [out.pdf]
```

out.pdf 可省略，默认取输入同名 `.pdf`（长中文名不用再手打）。

### 功能
- 调用 `scripts/renderers.py` 里的 `WordRenderer`（实现统一 `RendererAdapter` 契约）
  完成 Word COM 验收 + 导出 PDF；`finalize.py` 现在只是薄 CLI 壳，**行为不变**
- 验收信号：Word 打不开 = OOXML 结构有问题（立即失败）
- 默认**只读验收**：在临时副本上刷新目录域 / 重排 / 导 PDF，绝不写回输入 docx；
  只有 `--save-updated-fields` 才把刷新后的域写回原文件（render --pdf 交付物需要）
- 输出：页数 / 字数 / 表数 / 图数 / 节数

### 退出码
- `0` 验收通过且 PDF 已产出
- `1` 渲染器报错，**或 `res.ok` 为假（PDF 根本没产出）**——后者以前只查 `errors` 列表，
  会打一份没 PDF 的「OK」；`edit.py --verify` 依赖这个退出码
- `2` 参数不合法（argparse）

### 渲染器抽象（Core vs Renderer）
Texere 核心（compile / OOXML / source / image / profile / metadata / evidence）
**不依赖任何 Office**。只有「真机验收 + 出 PDF」需要具体渲染器，这一层就是
`RendererAdapter`：`WordRenderer`（当前默认）/ `LibreOfficeRenderer`（soffice headless，
跨平台 CI 友好）/ `WPSRenderer`（WPS Writer COM）——三者只是不同的「事实渲染器」。
`page_numbering` / `blank_pages` / `visual_drift` 这些 PDF 派生检查只消费 PDF、绝不感知
渲染器——换渲染器不会改变它们的结论，这正是 renderer-agnostic 的护栏
（见 `tests/test_renderer.py`）。

统一入口是 `get_renderer(name)`（name ∈ `word` / `libreoffice` / `wps`），每个渲染器
自带 `available()` 能力探测。`render.py` 与 `validate.py` 都暴露 `--renderer` 选项；
不指定时默认 `word`。`finalize.py` 现在只是 `WordRenderer` 的薄 CLI 壳，仍可单独调用：

```bash
python scripts/finalize.py <doc.docx> <out.pdf> [--save-updated-fields]
```

#### Renderer 已知边界（只记录不实现）

- **COM 渲染器（Word / WPS）的超时是 best-effort**：`WordRenderer` / `WPSRenderer`
  在进程内跑 COM，线程级超时（`validate.export_pdf_once` 的 `ThreadPoolExecutor`）
  能返回结构化错误，但**无法硬杀卡死的 COM 进程**——彻底消 zombie 需要进程级隔离
  （把渲染放进可被 `terminate` 的子进程）。当前 `validate` 走的是 WordRenderer 默认路径，
  单次 `validate` 通常足够；高并发 / 长文档场景若遇僵尸，优先用 LibreOffice 后端
  （子进程，超时会被强杀，见 `renderers._kill_process_tree`）。
- **线程超时不等于「这一轮一定能交出退出码」**（实测，故不给 `render.py` 的
  `wait_timeout` 加线程看门狗）：`ThreadPoolExecutor` 的 worker 是非守护线程，
  `shutdown(wait=False, cancel_futures=True)` 只是主流程不再等它（实测 0.04s 返回），
  解释器退出时仍会 join 这个卡死的 worker（实测进程 wall clock 6.107s ≈ worker 剩余
  睡眠时长）。也就是说：COM 真挂住时，加线程看门狗只会给出「超时了」的错觉，
  终端照样收不到退出码——这是假修复，不做。真的解只有进程级隔离或按 PID 回收
  Word，而后者会误杀用户自己打开的 Word / 未保存文档，属于上一条「只记录不实现」。
  需要硬时限的外部调用（`edit.py --verify` 调 finalize 的子进程、LibreOffice 后端的
  soffice 调用、`--doctor` 与证据里的 pandoc 版本探测）都走 `subprocess` + `timeout=`，
  那条路能真杀子进程，代价只是可能留下 Word 孤儿进程。
- **`LibreOfficeRenderer` 不回写刷新后的域**：`save_updated_fields=True` 仅 Word / WPS
  支持；LO 出 PDF 后会带 warning，交付 docx 请仍走 Word / WPS。
- **跨渲染器视觉一致性未实测**：同一份 docx 经 Word / LO / WPS 出的 PDF 在字体、分页、
  页眉页脚上可能有差异，尚未建立 compatibility corpus（见 roadmap ⑥）。
- **Word / WPS COM 退出期回溯（pythoncom atexit）**：本进程内只要跑过任何 Word / WPS
  渲染，解释器退出期都可能打印一条 COM teardown 访问违规回溯（stderr 噪音）；
  **pytest 退出码仍为 0，不影响判定**，是进程级隔离要根除的目标。并发 render 会更响，
  故 `test_word_concurrent_renders_isolated` 默认跳过，需 `TEXERE_COM_CONCURRENCY=1`
  显式开启才能复现 / 探测。

---

## snapshot.py - 视觉基线比对

### 用法
```bash
python scripts/snapshot.py <document.pdf> [OPTIONS]
```

### 示例
```bash
# 首次记录基线（写入 <PDF 同目录>/baselines/word/）
python scripts/snapshot.py output.pdf --update

# 回归比对（漂移 exit 1）
python scripts/snapshot.py output.pdf

# LibreOffice 渲染的 PDF 单独录基线（跨渲染器像素不可比，目录分开）
python scripts/snapshot.py output.pdf --renderer libreoffice --update

# 更高精度比对（更慢更敏感）
python scripts/snapshot.py output.pdf --dpi 150 --max-diff 0.0005
```

### 参数说明
- `<document.pdf>`: PDF 文件（必需）；基线目录为其同级的 `baselines/<renderer>/`（--renderer 默认 word）
- `--update`: 录制/更新基线图片与 meta.json（meta 含 renderer 标记）
- `--renderer <word|libreoffice|wps>`: 基线归属的渲染器目录（默认 word）；与基线记录不一致时拒绝比对
- `--dpi <n>`: 渲染精度（默认 100；与基线 meta 不一致时拒比对）
- `--max-diff <r>`: 差异比例阈值（默认 0.001 = 0.1%；实测同文档重复导出 0.00%，改一处页眉 0.16%）

参数由 argparse 解析：`--dpi` 缺值、非整数，或未知选项 → usage + **退出码 2**；`--help` 可查全部选项。

---

## make_ref.py - 重建参考模板

### 用法
```bash
python scripts/make_ref.py [OPTIONS]
```

### 示例
```bash
# 使用默认设置重建
python scripts/make_ref.py

# 指定正文字体和字号
python scripts/make_ref.py --body-font 楷体 --body-size 14

# 指定标题字体
python scripts/make_ref.py --heading-font 黑体

# 指定西文字体 / 输入输出模板
python scripts/make_ref.py --latin-font Georgia --src base.docx --dst out_ref.docx
```

### 参数说明
- `--body-font <字体>`: 正文中文字体（默认 宋体）
- `--latin-font <字体>`: 西文字体（默认 Times New Roman）
- `--heading-font <字体>`: 标题中文字体（默认 黑体）
- `--body-size <pt>`: 正文字号（默认 12，小四）
- `--src <docx>`: 基准模板（默认 assets/ref_default.docx，缺失时由 pandoc 生成）
- `--dst <docx>`: 输出模板（默认覆盖 assets/ref.docx）

---

## check_pdf.py - PDF 质量检查

### 用法
```bash
python scripts/check_pdf.py <document.pdf> [OPTIONS]
```

### 功能
- 两道门，都只看没有图片的页，结论永远等于或严于 `validate.py` 的 `blank_pages`：
  1. **空白页**（正文不足 10 字）：判定与 `validate.py` 同一来源（`_verify.find_blank_pages`），
    超过 `--max-empty` 即失败。签字 / 盖章 / 「以下无正文」等有意稀疏页豁免，不计入
  2. **近空白页**（正文不足 60 字）：更严的目视门槛，抓「一页只有一两行」的失控分页。
     非末页的近空白页判失败；有字的短末页只告警（`--strict-last` 可收回）
- 渲染页面为 PNG 截图
- 返回非零退出码如果有问题

### 选项
- `--max-empty N`：允许的空白页 + 非末页近空白页总数（默认 0）
- `--near-empty-chars N`：近空白页的正文阈值（默认 60 字，无图时生效；比空白页更严的目视门槛）
- `--strict-last`：末页近空白也判失败。默认只告警——正文自然收尾的短末页是
  真实文档的常态；0 字的真空末页（失控分页/空段）始终判失败

### 退出码
- `0` 通过
- `1` PDF 无页，或空白页 + 非末页近空白页数超过 `--max-empty`（`--strict-last` 时含短末页）
- `2` 参数不合法（argparse：缺 PDF 路径、页码非整数、未知选项）

---

## align_tables.py - grid table 显示宽度对齐器

### 用法
```bash
python scripts/align_tables.py <files...> [--fix] [--check]
```

### 示例
```bash
# 报告模式：显示哪些 grid table 需要对齐，不写回
python scripts/align_tables.py chapters/*.md

# 就地写回（单元格内容字节不变，仅重排竖线与填充空格）
python scripts/align_tables.py --fix chapters/*.md

# 静默检查：未对齐 exit 1（pre-commit 用）
python scripts/align_tables.py --check chapters/*.md
```

### 功能
- 按 East Asian 显示宽度（W/F=2）重排 `+---+/+===+` grid table 的竖线与填充
- 单元格内容逐字保留（仅首尾空白归一，pandoc 不感知；写回前自校验）
- 跳过代码围栏内内容；pipe table 不碰；保留块内缩进与 `===` 表头分隔行
- 解析失败（列数错乱/单元格内代码围栏）→ 报错退出，绝不猜测性修复

---

## verify_evidence.py - 复核验收证据

### 用法
```bash
python scripts/verify_evidence.py <证据目录> [--docx 交付.docx] [--pdf 交付.pdf] [--json]
```

### 示例
```bash
# 证据包自写出后动过没有
python scripts/verify_evidence.py evidence/

# 交付的这两份就是验过的那两份
python scripts/verify_evidence.py evidence/ --docx bid.docx --pdf bid.pdf

# 给 Agent / CI
python scripts/verify_evidence.py evidence/ --json
```

### 功能
- 重算 `signature` 清单里每个文件的 sha256 并逐项比对（`report.json`、全部截图）
- 核对清单记的 `checks_passed` / `checks_skipped` 与 `report.json` 的 summary 一致
- 清单没盖住的文件（混进来的旧截图等）、清单里有但目录里没有的文件，都算问题
- `--docx` / `--pdf`：核对交付物与清单记录的 hash——「交付的就是验过的」由这一步落实
- 它挡的是事后误改与旧文件混入；清单与文件能被一起重写，挡不了蓄意伪造
- 只复核 `validate.py` 的证据包；`patch.py` 的 `signature` 是另一种格式，会被拒绝

### 退出码
- `0` 清单与文件全部一致
- `1` 有对不上的地方，或目录里没有清单

---

## 常见问题

### Q: 如何添加新的配置字段？
A: 在 `post.py` 的 `S` 字典中添加默认值，在 `apply_style_cfg()` 中解析。

### Q: 如何调试渲染问题？
A: 
1. 先用 `--doctor` 检查环境
2. 用仓库自带的 `examples/tender` 跑一遍最小链路（`--src examples/tender --out test.docx`）
3. 检查 `scripts/` 子进程输出中的警告信息

### Q: 如何扩展验证项？
A: 在 `validate.py` 中添加新的 `check_xxx()` 函数，并在 `generate_evidence_package()` 中注册。

### Q: Patch API 如何设计新的操作？
A:
1. 实现 `xxx_op()` 函数
2. 在 `OPERATIONS` 字典中注册
3. 在 `assess_patch()` 中添加静态检查逻辑
