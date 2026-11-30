# Taxtool 统一开发工作区

本仓库由原“收卡记录同步”和“袋鼠报税”项目整合而成，统一管理财务工具主页、四个业务工具、测试与部署配置。

仓库代码与线上服务器相互独立：请先在本地开发、测试，确认后再单独部署。

## 工具一览

| 工具 | 主要代码 | 本机端口 | 当前线上入口 | systemd 服务 |
|---|---|---:|---|---|
| 财务工具主页 | `portal_server.py`、`portal/` | 8088 | `https://taxtool.top` | `taxtool-portal.service` |
| 收卡记录同步助手 | `app_server.py`、`card_audit_sync/`、`prototype/` | 4173 | `https://card.taxtool.top` | `card-audit-sync.service` |
| 袋鼠报税 | `webapp.py`、`report_tax.py`、`static/` | 8090 | `https://tax.taxtool.top` | `taxtool.service` |
| 对账处理 | `reconcile_tool/` | 8091 | `https://match.taxtool.top` | `reconcile-tool.service` |
| 匹配代理汇率 | `match_webapp.py`、`tools/match_rate.py`、`match_static/` | 8092 | `https://recon.taxtool.top` | `taxtool-match.service` |

> 注意：按照当前业务约定，“对账处理”和“匹配代理汇率”的线上子域名是交叉映射的；本机端口仍按实际服务保持 8091/8092。

## 首次准备

```bash
cd taxtool-unified
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements-all.txt
```

真实功能需要的凭据没有自动复制。请根据示例文件在本目录自行创建：

```text
.env                       # 收卡网站配置
腾讯云 OCR：tencent_ocr.txt
模型兜底：llm_ocr.txt
网页登录：web_users.txt
```

这些文件已经写入 `.gitignore`，不要提交或发送给他人。

## 本机启动

统一入口只负责本机启动，不合并进程，也不会改变鉴权配置。按需在不同终端启动各服务：

```bash
python3 scripts/service.py list
python3 scripts/service.py run portal
python3 scripts/service.py run card
python3 scripts/service.py run tax
python3 scripts/service.py run reconcile
python3 scripts/service.py run match
```

默认只绑定 `127.0.0.1`。用 `--port` 指定本次端口，用 `--dry-run` 只预览命令。原来的 Python/uvicorn 命令和线上 systemd 配置仍然可用。本机主页默认是 `http://127.0.0.1:8088/`。

## 测试与线上检查

```bash
./scripts/test-all.sh
./scripts/check-online.sh
```

- `test-all.sh`：运行统一目录内的全部测试和 Python 编译检查。
- `check-online.sh`：只读检查当前五个线上入口、页面名称和健康接口。

## 目录说明

- `tests/`：两个原项目的测试已合并，文件名没有冲突。
- `scripts/service.py`：本机入口清单及运行器；每个工具仍是独立进程。
- `deploy/`：当前四个工具和主页的 Nginx/systemd 配置示例。
- `docs/superpowers/plans/2026-09-14-unified-taxtool-workspace.md`：本次汇总计划。
- `袋鼠报税通用模板.xlsx`：袋鼠报税运行所需模板，不是业务成品表。

## 未汇总的数据

为了防止泄密、重复和误改，本目录没有复制：

- 真实业务 Excel、银行截图和历史日期文件夹；
- `.env`、`api_key.txt`、`tencent_ocr.txt`、`llm_ocr.txt`、`web_users.txt`；
- `runtime/`、`webdata/`、`reports/`、`backups/`、`outputs/`；
- `.git`、缓存、旧 `.exe`、安装程序和历史 ZIP。
