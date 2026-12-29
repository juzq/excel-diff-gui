# AGENTS.md

## 通用规则

- 使用中文与我沟通。
- 新建文件时必须指定换行符为 CRLF。
- 直接在当前分支上开发，不用开 feat 分支。
- 功能测试产生的脚本、图片等文件统一放到 `tmp` 文件夹，测试完成后删除。
- 任务完成后必须删除临时文件，使工作区干净。
- 任务完成后必须停掉在开发过程中启动的 dev server。
- 不用推送到 remote，由我自己推送。
- 构建新版前，如果本仓库的旧版 `ExcelDiff.exe` 仍在运行，直接终止对应进程，确认退出后再开始构建。

<!-- CODEGRAPH_START -->
## CodeGraph

In repositories indexed by CodeGraph (a `.codegraph/` directory exists at the repo root), reach for it BEFORE grep/find or reading files when you need to understand or locate code:

- **MCP tool** (when available): `codegraph_explore` answers most code questions in one call — the relevant symbols' verbatim source plus the call paths between them, including dynamic-dispatch hops grep can't follow. Name a file or symbol in the query to read its current line-numbered source. If it's listed but deferred, load it by name via tool search.
- **Shell** (always works): `codegraph explore "<symbol names or question>"` prints the same output.

If there is no `.codegraph/` directory, skip CodeGraph entirely — indexing is the user's decision.
<!-- CODEGRAPH_END -->
