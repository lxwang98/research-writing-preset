# 更新日志

## v1.4.0 — 2026-12-29

### 新增

- 新增原创技能 `thesis-format-cn`：中国 985/211 高校（116 所口径）博士论文格式**证据库**与离线查询器，覆盖 11 类写作格式字段。
- 每条记录包含核验状态（`official-current` / `official-historical` / `official-page-only` / `not-publicly-verified`）、适用范围、官方来源、证据摘记与未核实缺口；未查到的字段保持 `null` 并明确提示“未核实”，不编造学校规则，也不在缺少官方正文时套用他校模板。
- 新增 `tools/build-thesis-format-library.py`（严格校验并生成 JSON 与总览索引）和 `tests/test_thesis_format.py`（用 `npm test` 或 `python -m unittest discover -s tests -v` 运行）。
- `research-writing-overview` 总入口在“中文博士毕业论文”路线中首先引导读取 `thesis-format-cn`；该技能按证据状态决定可否套用或只能提示核对官方原文。
- 更新 `tools/build-from-sources.py`：重建上游技能时保留原创的 `thesis-format-cn` 并自动补回总览来源表。

### 数据快照与证据边界

2026-12-29 快照：116 所名单全覆盖；27 所核实到官方现行版、11 所仅核实到官方历史版、12 所仅核实到官方入口（2 所有部分官方通知）、66 所本次未核实到公开官方规范。40 所有至少一条可读格式证据，34 所的 11 个字段均有内容。**名单覆盖不等于格式条款收齐**；使用前查看每条记录的状态与来源，并以学校/学院当年最新通知为准。

### 兼容性与文档

- 收录适配 DSH 0.4 的 `cordis.patch.yml` 调整（移除已下线的 workflow/Ralph 配置、收敛子代理设置）。
- README、总览技能、包描述更新为 83 个技能（随仓库分发 76 个 + 7 个许可受限补充技能）及 v1.4.0 用法。

### 校验

- `npm test`：6 项数据契约/查询测试通过。
- `npm run build:thesis`：由原始调研记录可重复生成与仓库一致的发布数据。
- 在本机 DSH 0.4.0-rc.1 中重新加载并选用了更新后的“科研写作模式”预设；本地安装链接指向本仓库，新增的 `thesis-format-cn` 随包分发。
