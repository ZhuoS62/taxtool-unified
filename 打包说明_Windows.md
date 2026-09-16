# 袋鼠报税 Windows 文件夹版打包说明

Windows 版本使用 PyInstaller `onedir` 模式。程序依赖在打包时已经展开，用户每次启动不需要重复解压，因此比单文件 EXE 更快。

## 一、准备构建目录

将以下文件复制到 Windows 电脑的同一目录，例如 `C:\build\袋鼠报税\`：

```text
gui.py
report_tax.py
generate_spec.py
build_windows.bat
setup_windows.bat
袋鼠报税通用模板.xlsx
tesseract-ocr-w64-setup.exe
```

## 二、准备 Python 和 Tesseract

1. 双击 `setup_windows.bat`。
2. 如果电脑没有 Python，脚本会下载 Python 3.12 安装程序。安装时勾选 `Add Python to PATH`。
3. 安装 Tesseract 时勾选以下语言包：
   - Chinese - Traditional
   - Chinese - Simplified
   - English
4. 脚本会将 `C:\Program Files\Tesseract-OCR` 复制到项目内的 `Tesseract-OCR\`。

构建前确认以下文件存在：

```text
Tesseract-OCR\tesseract.exe
Tesseract-OCR\tessdata\chi_tra.traineddata
Tesseract-OCR\tessdata\chi_sim.traineddata
```

## 三、生成文件夹版程序

双击 `build_windows.bat`。脚本将：

1. 创建独立的 `build_env` Python 环境。
2. 安装 pytesseract、Pillow、openpyxl 和 PyInstaller。
3. 生成 UTF-8 的 `袋鼠报税.spec`。
4. 清理旧的 `build\` 和 `dist\`。
5. 生成 `onedir` 文件夹版程序。

成功后的目录结构：

```text
dist\
└── 袋鼠报税-小卓版\
    ├── 袋鼠报税-小卓版.exe
    └── _internal\
        ├── 袋鼠报税通用模板.xlsx
        ├── Tesseract-OCR\
        ├── tessdata\
        └── 其他 Python 依赖
```

## 四、测试程序

1. 进入 `dist\袋鼠报税-小卓版\`。
2. 在该目录新建图片文件夹，例如 `5.27\`。
3. 将交易截图放入 `5.27\`。
4. 双击 `袋鼠报税-小卓版.exe`。
5. 确认窗口先显示“正在检查 OCR”，随后变成“OCR 就绪”。
6. 选择 `5.27` 并完成识别。
7. 确认同目录生成 `袋鼠报税5.27.xlsx`，并能通过完成页打开。

至少验证以下场景：

- 冷启动和第二次启动都能正常显示窗口。
- OCR 检查期间界面保持响应。
- 没有选择文件夹时不能开始。
- 处理过程中可以取消。
- 日志默认收起，并可以展开。
- 完成后可以打开 Excel 或处理其他文件夹。

## 五、交付给用户

必须复制或压缩整个 `dist\袋鼠报税-小卓版\` 文件夹，不能只发送其中的 EXE。

推荐交付方式：

```text
袋鼠报税-小卓版.zip
└── 袋鼠报税-小卓版\
    ├── 袋鼠报税-小卓版.exe
    └── _internal\
```

用户只需解压一次，以后直接运行文件夹内的 EXE。不要在压缩包内部直接双击程序。

## 常见问题

| 现象 | 原因 | 处理方式 |
|---|---|---|
| 提示找不到 Tesseract | 构建前没有准备 `Tesseract-OCR\` | 重新运行 `setup_windows.bat` 并确认 `tesseract.exe` 存在 |
| 提示缺少中文语言包 | tessdata 不完整 | 补齐 `chi_tra.traineddata` 和 `chi_sim.traineddata` 后重新打包 |
| 只复制 EXE 后无法运行 | `onedir` 依赖 `_internal\` | 复制整个 `袋鼠报税-小卓版\` 文件夹 |
| Excel 无法保存 | 同名文件正在 Excel 中打开 | 关闭旧文件后重新处理 |
| 网络共享盘无法写入 | 用户没有写入权限 | 先复制到本地目录测试，或配置共享盘写权限 |

## 验证边界

Windows 产物必须在 Windows 电脑上构建和验证。macOS 只能检查 Python 代码、spec 内容和批处理文本，不能证明 Windows EXE 可以运行。

## 云端 OCR 凭据（1.2.6 起，打包不再内置 Tesseract）

打包**不要**把密钥打进 EXE。识别用哪条路由由程序自己判断：双栏新版式走腾讯云 `GeneralBasicOCR`，
旧版式或云端失败自动回退内置 tesseract。启用云端只需在 EXE 同级目录放一个 `tencent_ocr.txt`，两行：

```text
AKIDxxxxxxxx                       <- 子用户 SecretId
xxxxxxxxxxxxxxxx                   <- 子用户 SecretKey
```

**1.2.6 起打包版已不含 tesseract**，没有这个文件就没有任何识别后端，程序会在启动时报错并告诉你缺什么（不再像以前那样静默用本机 OCR 兜底）。旧的单栏版式截图需要本机 tesseract，这类图交给开发机处理。程序会打印 `識別後端: 本機 tesseract (未設定 tencent_ocr.txt)`）。
识别结果缓存在同目录 `.ocr_cache\`，重复跑不再消耗额度。额度用尽时云端会返回业务错误，
程序打印 `[錯誤] ... 雲端識別失敗`并退回本机识别，**不会静默跳过图片**。
