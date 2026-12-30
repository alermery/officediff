# officediff

把两份 Office 文件（`.docx` / `.pptx` / `.xlsx`）的差异，变成一份**可以直接发给同事看的并排对比报告**。

- **语义级**：不比较 XML 字节，而是对齐段落 / 表格行 / 幻灯片 / 工作表行，逐单元格做词级高亮
- **单文件 HTML**：离线自包含、可打印，自带"仅显示差异"开关；另有终端文本摘要与 JSON 输出
- **快且省**：纯标准库流式解析（运行时零第三方依赖），2 万行表格 1.5 s、3000 段文档 0.14 s，进程峰值内存 20–75 MB
- **可进 CI**：`--fail-on-diff` 有差异返回退出码 1
- **可当加载项用**：`officediff serve` 起一个只有本机能访问的服务，Word / Excel / PowerPoint 任务窗格里直接选两个文件对比
- **像 git 一样主动检查**：任务窗格绑定当前文档后自动记录基线，按 5/10/30 秒轮询发现改动即出差异；确认后“记录为新版本”，随时对比历史版本（sha256 去重、本地存储）

![docx 对比报告](docs/screenshots/report.png)

## 为什么做它

`git` 看 Office 文件只能得到"二进制不同"；多数在线对比工具要把文件上传到别人的服务器；GitHub 上的老工具要么依赖本机 Word，要么只输出难以阅读的 XML 差异。而 docx / pptx / xlsx 恰恰是人与 agent 协作里最常用的交付载体——改了一句、删了一行、挪了一页，现在只能靠肉眼找。

officediff 的做法：把文件结构化成"块流"→ 用 patience diff 锚定未变部分 → 对变化区间做相似度配对 → 输出并排的、带词级高亮的报告。

## 安装

```bash
pip install officediff          # 发布后
# 或从源码安装
pip install -e .
```

要求 Python ≥ 3.10。**运行时零第三方依赖**（docx / pptx / xlsx 全部用标准库 `zipfile` + `xml.etree` 流式解析；本机服务和加载项页面也只用标准库 `http.server` + `ssl`）；只有生成示例和跑测试才需要 `pip install -e ".[dev]"`（python-docx / python-pptx / openpyxl / pytest）。

## 快速开始

```bash
# 生成并排 HTML 报告（按 -o 扩展名自动识别格式）
officediff 旧版.docx 新版.docx -o 对比报告.html

# 生成后直接用浏览器打开
officediff deck_v1.pptx deck_v2.pptx -o deck.html --open

# 大文件：不包含未变更内容，报告更小、浏览器更流畅
officediff 预算_v1.xlsx 预算_v2.xlsx -o budget.html --no-unchanged

# 终端文本摘要（[-旧-]{+新+} 词级标记）
officediff a.docx b.docx

# 输出 JSON 给脚本用
officediff a.docx b.docx -f json > diff.json

# CI 门禁：存在差异时退出码为 1（退出码：0 无差异 / 1 有差异 / 3 输入错误）
officediff a.docx b.docx --fail-on-diff -o report.html

# 本机服务（浏览器模式 / Office 加载项）
officediff serve --open          # http://localhost:8765/
officediff serve --tls           # HTTPS + 自签证书，供 Office 任务窗格加载

# 导出三份加载项清单（Word / Excel / PowerPoint）
officediff addin -o ./officediff-addin
```

| 参数 | 说明 |
| --- | --- |
| `-o, --output FILE` | 输出文件；不指定则打印文本摘要；扩展名推断格式（`.html` / `.json` / `.txt`） |
| `-f, --format` | 强制 `html` / `text` / `json` |
| `--open` | 生成 HTML 后用默认浏览器打开 |
| `--no-unchanged` | HTML 报告不包含未变更内容 |
| `--fail-on-diff` | 有差异时退出码 1 |
| `-V, --version` | 版本 |

## Office / WPS 加载项（任务窗格 + 本机服务）

架构：**任务窗格页面 + 本机 HTTP 服务**。对比引擎零改动复用；文件只在本机浏览器 / Office 与 `127.0.0.1` 之间传输，不经过任何外部服务器；同一个页面在没有 Office 的环境里用浏览器打开就是完整功能（**浏览器模式**）。

![任务窗格（380px 宽）](docs/screenshots/addin_pane_result.png)

```bash
# 1) 启动本机服务（默认 http://127.0.0.1:8765，只监听本机）
officediff serve --tls          # HTTPS 自签证书 → 给 Office 加载项用
officediff serve --open         # 纯 HTTP → 浏览器模式，打开 http://localhost:8765/

# 2) 导出加载项清单（默认把地址写成 https://localhost:8765；端口不同就加 --url）
officediff addin -o ./officediff-addin
officediff addin -o ./officediff-addin --url https://localhost:9443   # 配合 serve --tls --port 9443
```

### 侧载到 Word / Excel / PowerPoint

| 宿主 | 清单文件 | 侧载入口（桌面版 / Microsoft 365） |
| --- | --- | --- |
| Word | `manifest-word.xml` | 插入 → 我的加载项 → 上传我的加载项 |
| Excel | `manifest-excel.xml` | 插入 → 我的加载项（加载项）→ 上传我的加载项 |
| PowerPoint | `manifest-powerpoint.xml` | 开始 / 插入 → 加载项 → 我的加载项 → 上传我的加载项 |

- Office 会要求清单与页面走 **HTTPS**（`localhost` 除外，但不同版本策略不一致，所以默认清单用 HTTPS）。首次使用 `--tls` 会在 `.officediff-certs/` 生成 `cert.pem` / `key.pem`，把 `cert.pem` 加入系统"受信任的根证书颁发机构"（Windows：`certmgr.msc`；macOS：钥匙串访问 → 始终信任），或用 `--cert` / `--key` 换成已有证书（如 mkcert、公司内网证书）。
- 三份清单共用同一套任务窗格页面和同一个本地服务，只是 `Hosts` 和 `?host=word|excel|powerpoint` 不同。地址、端口或图标 URL 需要改时，用 `officediff addin --url ... -o DIR` 重新导出即可，不必手改 XML。
- 侧载成功后点击加载项打开任务窗格：选两个文件（或拖进去）→「开始对比」→ 窗格内预览报告，可「在新窗口打开」或「下载报告」。在 Word / Excel / PowerPoint 里还可以点 **「用当前打开的文档」**，对当前文档与新版本 / 旧版本直接对比（通过 `getFileAsync` 分片读取当前文件，自动作为新版本）。
- 任务窗格只在 `https://localhost:8765` 同源下请求本地接口；自包含（约 27 KB，无外部 CSS / 图片 / 框架）。

### 自动跟踪（像 git 一样主动检查）

任务窗格默认进入「跟踪当前文档」标签，不用再导入任何文件：

1. **自动建基线**：首次检查把当前打开的文档记为 `v1`（通过 `getFileAsync` 分片读取，只读不写，不修改文档）。
2. **主动检查**：默认每 10 秒检查一次（可选 5 / 10 / 30 秒或关闭；面板隐藏时暂停）。内容一变，窗格立刻提示“检测到 N 处改动”并展示 `v1 → 当前文档` 的差异报告；没变化时页面先用 SHA-256 摘要跳过上传，服务端对“同一基线 + 同一内容”复用上次报告，不重复算 diff。
3. **记录为新版本**：点一下把当前内容提交为 `v2`、`v3`…（与基线相同不会产生空版本），提交后当前差异清零、基线前移。
4. **版本记录**：列出每个版本的提交时间、大小、sha256 前缀；每行可「对比当前」或「与上一版」；「清空记录」连点两次确认（不弹系统对话框）。
5. **存哪里**：版本快照按 sha256 内容寻址存到 `--data-dir`（默认 `./.officediff-history`：`blobs/ab/<sha256>` + `docs/<doc_id>.json`），相同内容只存一份，回退到旧内容会复用旧块；每个文档保留最近 `--history-keep` 个版本（默认 20），总大小超 `--history-mb`（默认 500 MB）自动清理最旧版本，孤儿块随之回收。
6. **怎么认文档**：已保存文档用「宿主 + 文档 URL」作键，下次打开同一文件还能接着看历史；新建未保存的文档用临时会话键，只在本次会话 / 服务运行期间保留（重启清理）。

![自动跟踪：检测到改动自动出差异](docs/screenshots/addin_track_diff.png)

自动检查依赖 Office 宿主的 `getFileAsync`，只在 Word / Excel / PowerPoint 任务窗格内可用；纯浏览器模式仍用「手动对比」。每轮检查会读取一遍当前文档（本地内存 + 回环），特别大的文件建议把间隔调到 30 秒或关闭。

### WPS 说明

WPS 的加载项是自有体系（JS 加载项 / `wpsjs` 工程），与 Office Web Add-in 的 manifest XML **并不通用**；不同 WPS 版本对 Office Web Add-in 的支持也不一致。本仓库没有真实 WPS 环境可实测，因此**不假设 manifest 能直接复用**。可行的用法：用 WPS 的网页 / 任务窗格类能力加载 `https://localhost:8765/taskpane.html`（与 Office 共用同一套页面和本地服务），或直接用浏览器模式。若你在某个 WPS 版本里验证通过，欢迎补充版本号和步骤。

### 本机服务

`officediff serve` 参数：`--host`（默认 `127.0.0.1`）、`--port`（默认 8765）、`--tls`、`--cert` / `--key`、`--cert-dir`（默认 `.officediff-certs`）、`--keep`（内存保留最近报告数，默认 6）、`--max-mb`（单文件上限，默认 50）、`--data-dir`（跟踪历史目录，默认 `.officediff-history`）、`--history-keep`（每个文档保留版本数，默认 20）、`--history-mb`（历史总大小上限，默认 500 MB）、`--open`、`--quiet`。

| 方法与路径 | 作用 |
| --- | --- |
| `GET /`、`GET /taskpane.html` | 任务窗格页面（也是浏览器模式页面） |
| `GET /api/info` | 版本、上限、保留数量、是否 HTTPS |
| `POST /api/diff` | `multipart/form-data`：`old`、`new` 两个文件 → 差异统计 + 报告地址 |
| `POST /api/track/check` | 自动检查当前文档（`doc_key` + `doc`）：首次建基线 v1，变化时返回差异统计 + 报告地址 |
| `POST /api/track/commit` | 把当前文档记录为新版本 vN（与基线内容相同则不入库） |
| `POST /api/track/compare` | 对比版本：`old` + `new`（vA↔vB）或 `old` + `doc`（vA↔当前文档） |
| `GET /api/track/history?doc_key=...` | 版本列表（提交时间、大小、sha256 前缀） |
| `POST /api/track/forget` | 清空某文档的跟踪记录并回收块 |
| `GET /report/<token>` | 并排 HTML 报告（流式输出）；`?only=1` 只含差异；`?download=1` 作为附件下载；`?format=json` 返回结构化数据 |
| `GET /assets/<name>`、`GET /healthz` | 加载项图标、健康检查 |

安全与资源控制：

- 默认只监听 `127.0.0.1`；校验 `Host` 必须是本机地址，`POST /api/diff` 还要求 `Origin` 为环回地址（防止网页跨源调用与 DNS rebinding），不返回任何 CORS 响应头
- 报告用随机 token 访问，只在内存保存最近 `--keep` 份，超出自动淘汰，服务重启即清空
- 单文件上限 `--max-mb`（默认 50 MB），请求体超限在读取前就返回 413；同一时刻只执行一个对比任务，避免并发把内存顶高
- 零第三方依赖；自签证书只用系统 `openssl` 命令行生成
- 无遥测、无外发请求；页面只在 `?office=1`（Office 宿主内）才从微软 CDN 加载 `office.js` 用于读取当前文档，加载失败会自动退回手动选文件模式，其余功能完全离线
- 跟踪历史只落本机 `--data-dir`：报告仍只在内存 LRU；版本按 sha256 去重、每文档保留最近 N 版、总大小有上限，最旧版本与孤儿块自动清理；未保存文档的会话记录在服务启动时清除

## 能识别什么

| 格式 | 对齐单位 | 识别内容 |
| --- | --- | --- |
| **docx** | 正文块（段落 / 表格） | 段落文字（词级高亮）、标题级别与样式变化、列表项、表格整表增删与逐行对齐、单元格内高亮 |
| **pptx** | 幻灯片（按标题 + 正文相似度配对） | 幻灯片新增 / 删除 / 修改 / 未变、标题与正文要点、项目符号层级、页内表格 |
| **xlsx** | 工作表 → 行 → 单元格 | 工作表新增 / 删除、行插入 / 删除 / 修改对齐、单元格内高亮、行列坐标（A/B/C + 行号）、日期 / 布尔 / 共享字符串 |

![pptx 对比报告](docs/screenshots/deck.png)

![xlsx 对比报告](docs/screenshots/budget.png)

## 性能与资源

实测环境：Python 3.11，单核，基准采用 `scripts/benchmark.py`（计时进程与 `tracemalloc` 进程分开，RSS 取无 tracemalloc 的计时进程）：

| 场景 | 输入大小 | diff | 写 HTML | 峰值 Python 分配 | 进程峰值 RSS |
| --- | --- | --- | --- | --- | --- |
| docx：3000 段 + 30 张表 | 0.1 MB | **0.14 s** | 0.04 s（1.4 MB） | 7.0 MB | 24.2 MB |
| pptx：120 页 | 0.3 MB | **0.07 s** | 0.02 s（0.3 MB） | 2.2 MB | 19.2 MB |
| xlsx：20,000 行 × 8 列 | 1.7 MB | **1.51 s** | 0.28 s（12.2 MB） | 51.1 MB | 72.9 MB |
| 加载项路径：xlsx 20,000 行经 HTTP 上传（两份共 1.6 MB） | 1.6 MB | **1.66 s**（含上传 + 解析 + 对比） | 0.59 s（11.7 MB 流式输出） | — | 80.7 MB（服务进程峰值） |

对照：只用 python-docx 把同一对 docx 整包加载进对象模型（不做 diff、不写报告）峰值 RSS 已是 43.7 MB。

怎么做到的：

- **流式解析**：docx / pptx / xlsx 都是 `zipfile` + `xml.etree.iterparse`，消费完一个块（段落、幻灯片、表格行）立刻从解析树上摘除并 `clear()`，峰值内存只与"最大单块 + 共享字符串表"成正比，而不是文件大小
- **patience diff**：唯一键锚点 + 二分 LIS，O(n log n)；只有锚点之间的缺口才进入相似度配对
- **低内存 DP**：`array('d')` 滚动行 + `bytearray` 回指矩阵，25 万格封顶，超限缺口退化为线性贪心，避免 O(n·m) 爆炸
- **相似度**：字符 bigram 的 Dice 系数（Latin 按词、数字按 `4,820` / `63.4%` 整 token、CJK 按字做词级高亮），token 集合缓存
- **流式报告**：HTML 逐行产出 chunk，`write_html` 直接写入文件、本机服务直接写入 socket，不会在内存里拼出一份 12 MB 的整页字符串
- **自动检查省开销**：任务窗格先在浏览器算 SHA-256，内容没变就不上传；服务端对同一“基线 + 内容”缓存报告，轮询不会重复算 diff、也不会重复生成报告
- **零依赖启动**：docx / pptx / xlsx 解析各自惰性导入，`--help` 和 docx 对比不加载无关代码；服务端只用标准库

## 已知边界

- 只对比**内容与结构**，不对比字体、颜色、字号、图片、图表样式；页眉页脚、批注、修订痕迹、演讲者备注不参与对比
- docx 文本框内文字并入所在段落；合并单元格按网格展开成空列以保持列对齐
- 表格 / 工作表按**列位置**对齐单元格：在中间插入一列会让该列右侧单元格显示为修改
- 行 / 幻灯片配对是启发式的（Dice 阈值：段落 0.45、表格行 0.4、幻灯片标题/正文加权 0.35）；整段彻底改写会显示为"删除 + 新增"而不是"修改"
- xlsx 公式取**缓存值**（无缓存值时为空）；日期按序列号转为 `YYYY-MM-DD`（支持 1904 历法）；图表、透视表、条件格式忽略
- 同一文件名但扩展名不同（如 `.doc` / `.ppt` / `.xls` 旧二进制格式）不支持，会给出明确错误
- 加载项路径默认单文件上限 50 MB、内存保留最近 6 份报告（均可调）；服务重启后旧报告链接失效
- 任务窗格里的"下载报告"在个别 Office 宿主会被 WebView 拦截，此时用"在新窗口打开"后另存即可
- 自动跟踪只在 Office 宿主内可用（依赖 `getFileAsync`）；浏览器模式只能手动对比
- 未保存文档的跟踪历史只保留在本次会话 / 服务运行期间；已保存文档按 URL 识别，同一文件改名后会视为新文档
- 自动检查默认每 10 秒读取一次当前文档，可在窗格里改成 5 / 10 / 30 秒或关闭
- WPS 未实测（见上文"WPS 说明"）

## Python API

```python
from officediff import diff_files, diff_bytes, iter_html, render_html, render_text, write_html

report = diff_files("old.docx", "new.docx")
print(report.kind, report.stats.changed, report.stats.added, report.stats.removed)

html = render_html(report)                       # 字符串
write_html(report, "report.html")                # 流式写文件（大报告更省内存）
for chunk in iter_html(report, include_unchanged=False):   # 流式 chunk（本机服务用）
    ...
print(render_text(report))                       # 终端摘要
data = report.to_dict()                          # JSON 友好

# 内存里的文件（加载项 / 服务端用）
report = diff_bytes("docx", old_bytes, new_bytes, old_name="旧.docx", new_name="新.docx")
```

## 开发

```bash
pip install -e ".[dev]"
pytest -q                            # 42 个用例：对齐 / docx / pptx / xlsx / CLI / 版本历史 / 本机服务与加载项
python examples/make_demo.py         # 重新生成 examples/files 与 examples/out
python scripts/screenshot_demo.py    # 报告截图 + "仅显示差异" 交互检查
python scripts/screenshot_addin.py   # 加载项端到端校验（真实服务 + Chromium + mock Office 宿主：手动对比 / 自动跟踪 / 提交 / 历史对比）+ 截图
python scripts/benchmark.py          # 重新生成大样例并跑基准（约数十秒）
python scripts/benchmark_addin.py    # 加载项 HTTP 路径基准（含服务进程峰值 RSS）
python scripts/make_icons.py         # 重新生成加载项图标（需要 Pillow，仅开发期）
```

```
src/officediff/
  diffcore.py     对齐（patience + Dice DP）、词级 inline diff
  tables.py       行 / 单元格级 diff（docx 表格与 xlsx 工作表共用）
  blocks.py       正文块级 diff（docx 正文与 pptx 幻灯片共用）
  docx_diff.py    docx 流式提取 + 对比
  pptx_diff.py    pptx 流式提取 + 对比（幻灯片配对）
  xlsx_diff.py    xlsx 流式提取 + 对比（行对齐）
  render_html.py  单文件并排 HTML 报告（流式 chunk）
  render_text.py  终端文本摘要
  history.py      跟踪版本历史（sha256 内容寻址块、版本元数据、裁剪与回收）
  server.py       本机 HTTP 服务（/api/diff、/api/track/*、报告流式输出、TLS 自签证书、清单导出）
  cli.py          命令行入口（含 serve / addin 子命令）
  addin/          任务窗格页面 taskpane.html + 三份 manifest + 图标
```

加载项已在 Chromium 里用真实服务做过端到端验证（手动上传 → 对比 → 预览、`only=1` 下载链接、类型不一致拦截、模拟 Office 宿主走 `getFileAsync` 分片读取“当前文档”；自动跟踪：自动建基线 v1 → 5 秒轮询无点击发现改动并出差异 → 记录 v2 → v1↔v2 / v1↔当前文档 对比 → 清空重建），但**没有真实 Office / WPS 宿主环境**；manifest 能否在你本机版本里顺利侧载、以及 Office 里 `getFileAsync` 的实际轮询开销，需要在你机器上点一次确认。

## License

[MIT](LICENSE)
