# Taxtool 统一开发工作区实施计划

> 日期：2026-09-14
> 目标：把收卡记录、袋鼠报税、对账处理、匹配代理汇率和工具主页的当前源码汇总到一个非破坏性的统一工作区。

## 边界

- 新工作区：`/Users/sw/Desktop/Taxtool统一开发`。
- 原目录 `/Users/sw/Desktop/整理金额及汇率` 与 `/Users/sw/Desktop/报税` 保持原样，不移动、不删除。
- 不修改服务器或线上服务。
- 不复制真实业务文件、运行产物、缓存、备份、二进制安装包或凭据。
- 必须保留当前尚未提交的源码修改，以当前磁盘内容为准。

## 目录布局

统一根目录直接保留各应用现有相对路径，使现有入口无需重构即可运行：

- `card_audit_sync/`、`app_server.py`、`prototype/`：收卡记录同步。
- `report_tax.py`、`webapp.py`、`static/`：袋鼠报税。
- `reconcile_tool/`：对账处理。
- `match_webapp.py`、`match_static/`、`tools/`、`assets/`：匹配代理汇率。
- `portal_server.py`、`portal/`：统一主页。
- `tests/`、`deploy/`、`docs/`：合并两个原项目的测试、部署配置与文档。

## 实施任务

1. 建立目标目录和迁移计划。
2. 按白名单复制当前源码；目录冲突必须不存在或内容相同，不静默覆盖不同文件。
3. 复制必要模板 `袋鼠报税通用模板.xlsx`；不复制其他 `.xlsx`。
4. 生成统一 `README.md`、`.gitignore`、`requirements-all.txt`、`workspace.json`。
5. 提供 `scripts/test-all.sh` 和 `scripts/check-online.sh`。
6. 扫描目标目录，确认不存在 `.env`、真实密钥文件、运行目录、历史业务表格和大型二进制。
7. 在新目录运行全部测试、compileall 和应用导入检查。
8. 对关键源文件进行 SHA-256 对照，确认复制内容与原目录当前版本一致，同时确认原目录未被修改。

## 验收标准

- 五个网页入口源码都位于统一目录且路径清楚。
- 新目录可以一次运行全部测试。
- 原测试基线在合并后不减少：预期约 234 项测试（允许原有 skipped/warnings）。
- 统一目录只含必要模板，不含真实业务工作簿、密钥和缓存。
- 原目录仍存在且关键文件 SHA-256 未变化。
