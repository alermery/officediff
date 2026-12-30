# 更新日志

## 0.2.0 — 2026-12-30

- **任务窗格加载项**（Word / Excel / PowerPoint 共用一套页面 + 本地服务）：`officediff serve`（HTTPS 自签证书、`/api/diff`、流式报告、Host/Origin 校验、报告 LRU）、`officediff addin` 导出三份 manifest 与图标
- **git 式自动跟踪**：绑定当前文档后自动记录基线 v1，定时轮询（5/10/30 秒或关闭）发现改动即出差异；「记录为新版本」提交 `v2`/`v3`…；版本列表支持「对比当前」「与上一版」；历史按 sha256 内容寻址去重，按 `--history-keep` / `--history-mb` 裁剪回收
- **服务端**：`/api/track/check`、`/api/track/commit`、`/api/track/compare`、`/api/track/history`、`/api/track/forget`；客户端 SHA-256 摘要跳过无变化上传，服务端对同一基线与内容复用报告
- **引擎 / API**：`diff_bytes()` 支持内存字节对比，`iter_html()` 支持流式输出；三个解析器统一支持路径或类文件对象并接受自定义显示名
- **测试 / 文档**：42 个用例（新增版本历史、跟踪接口、TLS、跨重启持久化、CLI 子进程），Chromium 端到端脚本覆盖手动对比与自动跟踪，README 补充加载项、WPS 说明、自动跟踪与已知边界

## 0.1.0 — 2026-12-30

- 首个版本：docx / pptx / xlsx 语义级并排 HTML 报告（零第三方依赖、流式解析、patience diff + Dice 相似度、词级高亮、仅显示差异开关）、终端摘要与 JSON 输出、`--fail-on-diff` 供 CI 使用、CLI 与 Python API
