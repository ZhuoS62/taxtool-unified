# 测试用例（tests）

这里是**测试用例**，和 `dev/`（开发工具与残留）分开：`tests/` 里的东西要进 Git、
每次改代码都必须跑；`dev/` 里的东西只是排查用的辅助脚本和旧产物。

## 怎么跑

```text
mac      python3 -m unittest discover -s tests -v
Windows  build_env\Scripts\python.exe -m unittest discover -s tests -v
```

期望结果：`Ran 68 tests ... OK`。测试用 `import report_tax`，所以必须在项目根目录执行。
`tests/__init__.py` 里有 `os.environ.setdefault("OCR_BACKEND", "local")`：**单测一律走本机 tesseract**，不在测试里烧云端额度也不依赖网络；云端后端的真值验收是 `dev/tools/verify_all.py` 的活。

## 各文件覆盖什么（共 68 项）

| 文件 | 数量 | 覆盖内容 |
|---|---|---|
| `test_report_tax_regression.py` | 16 | 去重、Excel 写入、旧版式小额结构化入金、**双栏新版式**（合成 token 数据，不走 OCR；含「`+` 被读成 `4` 时由餘額列反推补笔」「去重不能吞掉 `[提醒]`」「云端后端只吃双栏版式」） |
| `test_two_column_ocr.py` | 2 | 用 `fixtures/` 里的合成截图跑**真实 OCR 全流程**，能发现 tesseract 版本差异 |
| `test_workflow_state.py` | 3 | GUI 状态机：就绪 → 处理中 → 完成，出错可重试 |
| `test_open_output.py` | 3 | mac / Windows / Linux 三种系统下打开输出文件的命令 |
| `test_gui_startup.py` | 2 | 导入 `gui.py` 不会连带导入 `report_tax`（启动优化）、图片夹扫描 |
| `test_runtime_loading.py` | 24 | 运行时加载与识别后端可用性：**云端就绪而本机无 OCR 时启动不得报错**、两边都没有才退出、云端失败/旧版式在没有本机 OCR 时必须抛 OcrUnavailable 不出表、有本机 OCR 才回退 |
| `test_packaging.py` | 4 | spec 用 onedir + collect、构建脚本引用的 spec 名正确 |
| `test_watch_folder.py` | 8 | 监听器：成功才搬图、失败留图、失败不立刻重试烧额度、摘要/失败说明不互相覆盖 |
| `test_gui_smoke.py` | 1 | GUI 能构建出三步流程与折叠日志面板 |
| `test_gui_visuals.py` | 5 | UI 视觉契约、空状态、版本记录与进度显示 |

## 哪些测试依赖 tesseract

只有 `test_two_column_ocr.py` 依赖，文件上用 `@unittest.skipUnless(READY, ...)` 标记。
如果它显示 `skipped`，说明这台机器缺 tesseract 或缺 `chi_tra` 语言包，**等于这次没验到 OCR**，
要补齐再跑；显示 `FAIL` 说明这台机器的 OCR 把新版式的锚点（`NT$`、`+`/`—`、「餘額」）读错了，
此时不要继续用打包产物，改用 `dev/tools/dump_ocr.py` 取证。

`test_gui_smoke.py` 会先探测 Tk 图形环境；如果当前终端没有可用桌面，测试会明确显示 `skipped`，
不会让 Tk 原生进程的退出码 `134` 中止整个测试套件。

## fixtures 里的两张 PNG

`fixtures/two_column_ok.png`、`two_column_bad_balance.png` 是**脚本合成的假数据**，不含真实交易，
所以特意用 `.gitignore` 里的 `!tests/fixtures/*.png` 放行入库。要重新生成：

```text
python3 tests/fixtures/make_two_column_fixtures.py
```

脚本内预留了 mac / Windows / Linux 三套字体路径，产出的图与 9.6、9.8 真实截图版式一致，
其中故意造了三种情况：`NT$ +10` 配被打烂成 `[/SA]` 的类型标记（验入金判定只看 `+` 号）、
`NT$ —70,000` 提領（验被排除）、餘額对不上（验提醒只落在断链那一笔）。
