# 加卡审计数据同步（第一阶段：本地测试副本）

把网站“加卡审计”数据同步到 `收卡记录表_本地测试副本.xlsx` 的 **专加 / 代加** 两个工作表
（表头第 6 行：A 微软账号、F 昨日余额、G 昨日加卡量、H 实时余额、I 平均汇率、J 加卡状态）。
代码按表头文字定位列，不依赖固定行号。

## 绝对边界

- `收卡记录表.xlsx` / `收卡记录表-9.8.xlsx` / `收卡记录表-9.9.xlsx` 只读，CLI 在
  `--apply-local` 时按文件名黑名单强制拒写原始工作簿；
- 本阶段没有任何云端写入代码，不存在 `--apply-cloud`；
- 默认 dry-run，不写任何文件；只有 `--apply-local` 才写本地测试副本；
- 网站凭据只从环境变量 `FINANCE_USERNAME` / `FINANCE_PASSWORD` 读取（见 `.env.example`，
  不要创建含真实密码的 `.env`）；真实网站采集已打通且**全程只读**
  （登录 + GET /card-audits 解析“Xbox 账号汇总”表的 data-* 属性，见
  `card_audit_sync/site_adapter.py` 模块注释），采集失败时报错退出，绝不伪造数据。

## 每日用法（推荐入口，第二阶段）

每天从 WPS 手动导出当天工作簿（命名保持 `收卡记录表-M.D.xlsx`）放到本目录，然后：

```bash
export FINANCE_USERNAME=... FINANCE_PASSWORD=...   # 只存环境变量，别写进任何文件
python3 -m card_audit_sync.daily 收卡记录表-9.10.xlsx            # 干运行，不写文件
python3 -m card_audit_sync.daily 收卡记录表-9.10.xlsx --write    # 产出 收卡记录表-9.10-已同步.xlsx
```

- 业务日期自动取「文件日 −1」（G 列语义是“昨日加卡量”），可 `--date` 覆盖；
- **dry-run 会生成 `reports/` 审计报告（json+md），但不会创建/修改任何工作簿文件**；
- 站点批次导入时间不在 {业务日, 业务日+1} 内（或缺失）时🔴告警并**默认阻断**：
  `--write` 返回非 0、不生成/不替换 `-已同步.xlsx`（dry-run 仍出报告）；
  确认无误后可用 `--allow-batch-mismatch` 显式强制放行（报告会标注）；
- **关键异常默认阻断产出**（审核问题五）：存在账号找不到、同账号多条、
  跨表重复、旧数据无效/非有限等任一“关键异常”时，`--write` 不产出文件
  （连“无差异→输入副本”路径也不产出），避免上传残缺结果；
  确认接受部分结果时用 `--allow-partial` 显式放行（报告列出全部未处理项）；
  正常业务分支（汇率0保留 I、无旧库存、旧 I 为空时按财务成品表重置）不算关键异常，不阻断；
- 写入各阶段均有错误闭锁：表头错误 / 写后校验失败 / 输入并发变化
  （`input_changed_before_apply` / `input_changed_before_replace`）→ 绝不复制输入、
  绝不生成/替换 `-已同步.xlsx`、返回非 0；
- 输入文件全程只读；`-已同步.xlsx` 是纯派生物，重跑直接覆盖，不会累加；
- 确认报告无误后，把 `-已同步.xlsx` 手动传回 WPS 即可（工具不碰云端）。

## 调试/回归用入口（第一/二阶段）

```bash
# 1) 首次创建本地测试副本（从最新的只读快照复制，当前为 9.9）
cp 收卡记录表-9.9.xlsx 收卡记录表_本地测试副本.xlsx

# 2) 干运行（默认，不写文件）
python3 -m card_audit_sync.cli \
  --source-fixture fixtures/card_audit_sample.json \
  --input 收卡记录表_本地测试副本.xlsx \
  --date 2026-09-08 --dry-run

# 3) 显式写入本地测试副本（自动备份到 backups/，写后重读校验）
python3 -m card_audit_sync.cli \
  --source-fixture fixtures/card_audit_sample.json \
  --input 收卡记录表_本地测试副本.xlsx \
  --date 2026-09-08 --apply-local

# 测试
python3 -m pytest tests/ -q
```

注：`--source-site` 与 daily 共用同一批次核对逻辑：批次不属于业务日/次日时，
`--apply-local` 在写入前即被阻断（返回 5，不碰工作簿），
`--allow-batch-mismatch` 才可强制继续；`--allow-partial` 控制关键异常阻断。

## 业务规则（详见 `card_audit_sync/rules.py` 顶部注释）

- R1 旧 G 已有数据（含数字 0）→ 整行跳过，记 `g_already_populated`；
- R2 网站总面额只接受有效非负数字，缺失/文本/负数/布尔值/NaN/±Inf → 跳过，
  不猜测（bool/非有限为整行硬拒绝；NaN/Inf/bool 汇率同样整行拒绝，不留部分写入）；
- R3 每日结转：F=old_H，new_H=old_H+new_G；F 与 old_H 不一致 → `f_h_conflict` 跳过；
- R4 H 原为公式则保留公式、仅更新缓存值，并给 workbook.xml 的 calcPr 加
  `fullCalcOnLoad="1"`，由 WPS/Excel 打开时全量重算；
- R5 网站平均汇率为 0：F/G/H 照写；有旧库存且旧 I 有可信值时，I 生成零汇率批次公式
  （例如 `(185*6.35+540*0)/H305`）；旧 I 为 NaN/Inf/文本/无缓存公式或没有旧库存时不猜测，保留原值
- R6 有旧库存时 `new_I=(old_H*old_I+new_G*source_I)/(old_H+new_G)`；I 列写入新的独立公式，
  并同步缓存值，公式不引用 I 单元格自身；
- 旧 H 有效但旧 I 为空时，按财务成品表重置：清空 F，G 写本批总面额，H 由 F+G 得到，
  I 写网站平均汇率；网站汇率为 0 时，有旧库存则按零汇率批次重算 I，无法可信计算时保留 I；
- R7 无旧库存（old_H 空或 0）→ H=F+G，I 直接取网站汇率（`no_previous_inventory`）；
- R8 I 为公式时只信缓存值；无缓存 → `old_rate_formula_value_unavailable`，不解析不猜测。

所有计算基于**写入前快照**；同账号多条网站记录 → `source_duplicate_account` 跳过；
账号同时出现在两个表 → `target_duplicate_account` 跳过；报告中账号一律脱敏。

## XLSX 保护方案

写盘不使用 openpyxl（它会丢弃 `xl/cellimages.xml` 等 WPS 私有部件）。
`workbook_adapter.WorkbookOOXML` 用正则对 sheet XML 做**单单元格定点替换/插入**，
保存时逐条目复制整个 ZIP，只替换被改的 sheet XML 与 `xl/workbook.xml`。
写入后自动校验：ZIP 可解压只是底线，真正的把关是——条目名与顺序完全一致；
未在替换清单里的条目逐字节比对（含其他工作表/共享字符串/媒体/WPS 部件）；
`workbook.xml` 必须严格等于“原内容+calcPr 强制重算标记”；被改 sheet 把计划内
单元格回退成原片段后必须与原 XML 完全相等（目标表的无关单元格也不许变）；
计划内单元格重读值精确匹配且必须为有限数。写入临界区内：先复查输入
SHA-256（`input_changed_before_apply`），再对整个临界区持输入文件的
flock 独占锁（防协作式并发进程），校验通过后、`os.replace` 之前再核对
一次 SHA-256（`input_changed_before_replace`）。任何一步失败都不产出/
不替换文件。剩余竞态边界：非协作进程若恰好在两次 SHA 核对之后、
替换之前的微秒窗口内改写输入，仍无法感知（文件系统不提供原子
compare-and-swap）；这是尽力而为的防护，不是绝对保证。

表头识别 fail-closed：按文字找不到「微软账号/昨日余额/昨日加卡量/
实时余额/平均汇率」任意一项即报 `target_header_invalid` 中止，绝不回退
固定列。非有限数值（NaN/±Infinity）无论来自网站还是旧单元格缓存，
整行拒绝写入（invalid_source_amount / invalid_source_rate /
old_balance_not_finite / old_rate_not_finite）。

## 当前说明

- 规则 6 下有旧库存且网站汇率非 0 时，I 列保留公式形式，例如
  `=(65*4.6+400*0.5)/H7`，同时写入计算缓存值；旧 I 已是公式时保留历史分子并追加新批次，
  旧 I 为数字且新旧汇率相同则不重复改写 I；
- **WPS 实际视觉验收未完成**：测试全部通过 ≠ WPS 打开后渲染/重算正确，
  仍需人工用 WPS 打开 `-已同步.xlsx` 抽查；本环境无法无头验证 WPS；
- 并发防护为尽力而为（见下），非绝对：flock 只在同样使用 flock 的进程间生效，
  SHA 二次核对只能把竞态窗口缩到微秒级，无法在文件系统层面彻底消除；
  使用方式请保持“同一时刻只有一个同步进程在跑，且不要在写入期间于 WPS 中
  保存同名文件”

## 目录

`card_audit_sync/` 源码 · `tests/` pytest · `fixtures/` 样例数据 ·
`reports/` 生成的报告（json+md） · `backups/` 每次 --apply-local 前的自动备份。

## 状态

- 本地链路完成：fixture 与真实网站只读采集两种数据源 → 规则引擎 → 最小侵入
  写入/派生输出 → 全量差异校验 → 审计报告；
- 每日入口 `python3 -m card_audit_sync.daily` 已可用（2026-09-09 起真实采集
  已打通并端到端验证）；
- WPS 云文档同步：未开始（按阶段要求暂不实现，无任何云端写代码）。

## 对账处理网页工具（充值码前五位与代理整理）

这是从 `对账处理.exe` 的静态分析结果重写的 Python 网页工具，**不运行 Windows
程序，也不需要上传 exe**。它只处理用户主动上传的 `.xlsx` 附件，并把结果保存到
独立任务目录，原始附件不会被覆盖。

处理内容与原程序一致：

1. 删除 `充值状态=失败` 的数据行；
2. 有 `充值时间` 列时按时间升序排列；
3. 将 `充值码国家` 重命名为 `充值码汇率`；
4. 在 `充值码` 右侧插入 `充值码前五位`、`代理`；
5. 从充值码取前五个字符，并按充值人员映射代理；
6. 将工作表单元格设置为水平、垂直居中，并设置自动筛选。

### 本机启动

在项目目录执行：

```bash
python3 -m reconcile_tool.webapp
```

然后打开 `http://127.0.0.1:8091/`，选择原始 `.xlsx` 附件，点击“开始处理”，
最后点击“下载文件”。也可以直接使用部署命令启动：

```bash
uvicorn reconcile_tool.webapp:app --host 127.0.0.1 --port 8091
```

网页服务的独立依赖在 `requirements-reconcile.txt`；它与现有收卡同步工具的依赖
分开，便于后续部署到 Ubuntu。当前实现只完成本机链路，尚未接入 WPS 云文档。
