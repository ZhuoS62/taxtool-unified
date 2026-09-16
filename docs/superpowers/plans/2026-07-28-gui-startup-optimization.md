# Kangaroo Tax GUI and Startup Optimization Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Replace the current blocking Tkinter window with the approved three-step interface, move OCR initialization behind the first paint, and switch Windows packaging to a fast-starting `onedir` distribution.

**Architecture:** Keep `report_tax.py` as the single business-logic module. Make `gui.py` a lightweight shell that owns a small workflow state model, lazily imports the OCR runtime on a worker thread, and renders one of three step frames. Generate a PyInstaller `onedir` spec with a testable pure renderer and publish only source-safe files to a private GitHub repository.

**Tech Stack:** Python 3.12+, Tkinter/ttk, threading, unittest, Pillow, pytesseract, openpyxl, PyInstaller, GitHub CLI.

---

### Task 1: Establish a source-safe Git baseline

**Files:**
- Create: `.gitignore`
- Track: `gui.py`, `report_tax.py`, `generate_spec.py`, launch/build scripts, `袋鼠报税通用模板.xlsx`, and `docs/`

- [ ] **Step 1: Create the ignore policy before initializing Git**

```gitignore
# Secrets and local configuration
api_key.txt
.env
.env.*
.claude/

# Private transaction inputs and generated reports
*.jpg
*.jpeg
*.png
*.xlsx
!袋鼠报税通用模板.xlsx
5.*/
未命名文件夹/

# OCR installers and bundled runtime
*.exe
Tesseract-OCR/

# Build and local runtime output
build/
dist/
build_env/
*.spec
袋鼠报税-小卓版
__pycache__/
*.py[cod]
.DS_Store
byte_test.txt
nultest.txt

# Local design companion state
.superpowers/

# Isolated feature workspaces
.worktrees/
```

- [ ] **Step 2: Initialize the repository on `main`**

Run:

```bash
git init -b main
git status --short
```

Expected: source files, the generic template, `.gitignore`, and `docs/` appear as untracked; screenshots, `api_key.txt`, generated Excel files, binaries, installers, build output, and `.superpowers/` do not appear.

- [ ] **Step 3: Verify ignored sensitive files explicitly**

Run:

```bash
git check-ignore -v api_key.txt 001.jpg 袋鼠报税5.26.xlsx tesseract-ocr-w64-setup.exe
```

Expected: all four paths are matched by `.gitignore`.

- [ ] **Step 4: Create the protected baseline commit**

Run:

```bash
git add .
git diff --cached --name-only
git commit -m "chore: establish source-safe project baseline"
```

Expected: the staged list contains no transaction image, dated Excel output, API key, executable, installer, or build artifact.

### Task 2: Make GUI imports lightweight

**Files:**
- Create: `tests/__init__.py`
- Create: `tests/test_gui_startup.py`
- Modify: `gui.py`

- [ ] **Step 1: Write failing tests for lazy imports and folder discovery**

```python
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import gui


class GuiStartupTests(unittest.TestCase):
    def test_importing_gui_does_not_import_report_tax(self):
        result = subprocess.run(
            [sys.executable, "-c", "import sys, gui; print('report_tax' in sys.modules)"],
            cwd=Path(__file__).resolve().parents[1],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertEqual(result.stdout.strip(), "False")

    def test_scan_image_folders_returns_only_supported_images(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "5.26").mkdir()
            (root / "5.26" / "a.jpg").touch()
            (root / "5.26" / "b.PNG").touch()
            (root / "empty").mkdir()
            (root / ".hidden").mkdir()
            (root / ".hidden" / "c.jpg").touch()

            self.assertEqual(gui.scan_image_folders(root), [("5.26", 2)])
```

- [ ] **Step 2: Run the tests and verify RED**

Run:

```bash
python3 -m unittest tests.test_gui_startup -v
```

Expected: lazy-import assertion fails because `gui.py` imports `report_tax` at module load, and folder scan fails because `scan_image_folders` does not exist.

- [ ] **Step 3: Add lightweight startup helpers**

Replace the top-level business-module import with standard-library-only helpers:

```python
import importlib
import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

IMAGE_EXTS = frozenset({".jpg", ".jpeg", ".png"})


def get_user_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def scan_image_folders(user_dir: Path) -> list[tuple[str, int]]:
    folders = []
    for path in sorted(user_dir.iterdir()):
        if not path.is_dir() or path.name.startswith("."):
            continue
        count = sum(
            1 for child in path.iterdir()
            if child.is_file() and child.suffix.lower() in IMAGE_EXTS
        )
        if count:
            folders.append((path.name, count))
    return folders


def load_tax_runtime(importer=None):
    if importer is None:
        importer = importlib.import_module
    runtime = importer("report_tax")
    runtime.check_tesseract()
    return runtime
```

Update `TaxApp` to receive `user_dir` and store the loaded runtime instead of using imported globals.

- [ ] **Step 4: Run the tests and verify GREEN**

Run:

```bash
python3 -m unittest tests.test_gui_startup -v
```

Expected: 2 tests pass.

- [ ] **Step 5: Commit the lazy-startup boundary**

```bash
git add gui.py tests/__init__.py tests/test_gui_startup.py
git commit -m "perf: defer OCR runtime imports"
```

### Task 3: Add a testable workflow state model

**Files:**
- Create: `tests/test_workflow_state.py`
- Modify: `gui.py`

- [ ] **Step 1: Write failing workflow-state tests**

```python
import unittest
from pathlib import Path

from gui import WorkflowState


class WorkflowStateTests(unittest.TestCase):
    def test_runtime_must_be_ready_before_processing(self):
        state = WorkflowState()
        state.select_folder("5.26")
        self.assertFalse(state.can_start)

        state.mark_runtime_ready()
        self.assertTrue(state.can_start)

    def test_processing_and_completion_steps(self):
        state = WorkflowState()
        state.mark_runtime_ready()
        state.select_folder("5.26")
        state.start_processing()
        self.assertEqual(state.step, "processing")

        state.complete(output_path=Path("袋鼠报税5.26.xlsx"), count=17, date="2026/05/26", total=8420)
        self.assertEqual(state.step, "complete")
        self.assertEqual(state.total, 8420)

        state.reset()
        self.assertEqual(state.step, "select")
        self.assertIsNone(state.selected_folder)

    def test_runtime_error_can_be_retried(self):
        state = WorkflowState()
        state.mark_runtime_error("缺少 Tesseract")
        self.assertEqual(state.runtime_status, "error")
        self.assertTrue(state.can_retry)
        self.assertFalse(state.can_start)
```

- [ ] **Step 2: Run the tests and verify RED**

Run:

```bash
python3 -m unittest tests.test_workflow_state -v
```

Expected: import fails because `WorkflowState` does not exist.

- [ ] **Step 3: Implement the minimal state model**

```python
from dataclasses import dataclass
from pathlib import Path


@dataclass
class WorkflowState:
    step: str = "select"
    runtime_status: str = "checking"
    runtime_error: str | None = None
    selected_folder: str | None = None
    output_path: Path | None = None
    count: int = 0
    date: str = ""
    total: int = 0

    @property
    def can_start(self) -> bool:
        return self.runtime_status == "ready" and self.selected_folder is not None and self.step == "select"

    @property
    def can_retry(self) -> bool:
        return self.runtime_status == "error"

    def mark_runtime_ready(self) -> None:
        self.runtime_status = "ready"
        self.runtime_error = None

    def mark_runtime_error(self, message: str) -> None:
        self.runtime_status = "error"
        self.runtime_error = message

    def select_folder(self, name: str) -> None:
        self.selected_folder = name

    def start_processing(self) -> None:
        if not self.can_start:
            raise RuntimeError("OCR 未就绪或未选择文件夹")
        self.step = "processing"

    def complete(self, output_path: Path, count: int, date: str, total: int) -> None:
        self.step = "complete"
        self.output_path = output_path
        self.count = count
        self.date = date
        self.total = total

    def reset(self) -> None:
        runtime_status = self.runtime_status
        self.__dict__.update(WorkflowState(runtime_status=runtime_status).__dict__)
```

- [ ] **Step 4: Run the tests and verify GREEN**

Run:

```bash
python3 -m unittest tests.test_workflow_state -v
```

Expected: 3 tests pass.

- [ ] **Step 5: Commit the workflow state**

```bash
git add gui.py tests/test_workflow_state.py
git commit -m "feat: add GUI workflow state model"
```

### Task 4: Build the approved three-step Tkinter interface

**Files:**
- Create: `tests/test_gui_smoke.py`
- Modify: `gui.py`

- [ ] **Step 1: Write the failing GUI smoke test**

```python
import tempfile
import tkinter as tk
import unittest
from pathlib import Path

from gui import TaxApp


class GuiSmokeTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"Tk display unavailable: {exc}")
        self.root.withdraw()

    def tearDown(self):
        if hasattr(self, "root"):
            self.root.destroy()

    def test_three_steps_and_collapsed_log_exist(self):
        with tempfile.TemporaryDirectory() as tmp:
            app = TaxApp(self.root, user_dir=Path(tmp), auto_initialize=False)
            self.assertEqual(set(app.step_frames), {"select", "processing", "complete"})
            self.assertFalse(app.log_visible)
            self.assertEqual(app.state.step, "select")
```

- [ ] **Step 2: Run the smoke test and verify RED**

Run:

```bash
python3 -m unittest tests.test_gui_smoke -v
```

Expected: constructor signature or required step-frame attributes fail.

- [ ] **Step 3: Rebuild `TaxApp` around the approved layout**

Implement these concrete pieces in `gui.py`:

- Set the window to approximately `680x520`, with a minimum size that keeps all controls visible.
- Configure ttk styles for a dark-blue navigation rail, white workspace, blue primary buttons, neutral secondary buttons, green success state, and red error state.
- Create a fixed left rail containing the product name and steps 1-3.
- Create `step_frames` with `select`, `processing`, and `complete` frames.
- Keep the log in a reusable details frame; `log_visible` starts as `False`, and the disclosure button toggles it.
- Populate the folder table from `scan_image_folders(self.user_dir)`.
- Disable “开始识别” while runtime status is checking or no folder is selected.
- Show the current image, progress count, cancel button, and detail disclosure during processing.
- Show count, date, total, output filename, “打开 Excel”, and “处理其他文件夹” on completion.

Use one state-render method so state and widgets do not drift:

```python
def _render_state(self) -> None:
    for frame in self.step_frames.values():
        frame.grid_remove()
    self.step_frames[self.state.step].grid()
    self._render_steps()
    self._render_runtime_status()
    self._render_actions()
```

- [ ] **Step 4: Run the smoke and state tests**

Run:

```bash
python3 -m unittest tests.test_gui_smoke tests.test_workflow_state -v
```

Expected: all tests pass, or the GUI smoke test is explicitly skipped only when no display is available.

- [ ] **Step 5: Commit the interface**

```bash
git add gui.py tests/test_gui_smoke.py
git commit -m "feat: redesign GUI as a guided workflow"
```

### Task 5: Wire asynchronous initialization and processing states

**Files:**
- Create: `tests/test_runtime_loading.py`
- Modify: `gui.py`

- [ ] **Step 1: Write failing runtime-loader tests**

```python
import types
import unittest
from unittest.mock import patch

import gui


class RuntimeLoadingTests(unittest.TestCase):
    def test_load_runtime_checks_tesseract(self):
        runtime = types.SimpleNamespace(check_tesseract=lambda: None)
        with patch("gui.importlib.import_module", return_value=runtime) as importer:
            self.assertIs(gui.load_tax_runtime(), runtime)
        importer.assert_called_once_with("report_tax")

    def test_system_exit_from_tesseract_becomes_visible_error(self):
        with self.assertRaises(gui.RuntimeLoadError):
            gui.load_tax_runtime(importer=lambda _: types.SimpleNamespace(
                check_tesseract=lambda: (_ for _ in ()).throw(SystemExit(1))
            ))
```

- [ ] **Step 2: Run the test and verify RED**

Run:

```bash
python3 -m unittest tests.test_runtime_loading -v
```

Expected: `RuntimeLoadError` or the injectable importer signature does not exist.

- [ ] **Step 3: Implement safe runtime loading and background initialization**

```python
class RuntimeLoadError(RuntimeError):
    pass


def load_tax_runtime(importer=None):
    if importer is None:
        importer = importlib.import_module
    runtime = importer("report_tax")
    try:
        runtime.check_tesseract()
    except SystemExit as exc:
        raise RuntimeLoadError("找不到 Tesseract OCR 或中文语言包") from exc
    return runtime
```

In `TaxApp`, schedule `_begin_runtime_check` with `root.after(50, ...)`, run the loader in a daemon thread, and marshal `_runtime_ready` or `_runtime_failed` back with `self._ui(...)`. “重新检查” must reset state to checking and start one new loader thread; disable the retry button while it runs.

Wire `_process` to the lazily loaded runtime and existing business calls. Preserve duplicate-submit prevention, cancellation checks between images, and all UI updates through `_ui`.

- [ ] **Step 4: Run startup, state, and runtime tests**

Run:

```bash
python3 -m unittest tests.test_gui_startup tests.test_workflow_state tests.test_runtime_loading -v
```

Expected: all tests pass.

- [ ] **Step 5: Commit asynchronous initialization**

```bash
git add gui.py tests/test_runtime_loading.py
git commit -m "perf: initialize OCR runtime in background"
```

### Task 6: Implement completion actions and platform-safe file opening

**Files:**
- Create: `tests/test_open_output.py`
- Modify: `gui.py`

- [ ] **Step 1: Write failing platform-opening tests**

```python
import unittest
from pathlib import Path
from unittest.mock import patch

import gui


class OpenOutputTests(unittest.TestCase):
    @patch("gui.subprocess.Popen")
    def test_macos_uses_open(self, popen):
        gui.open_output_file(Path("report.xlsx"), platform="darwin")
        popen.assert_called_once_with(["open", "report.xlsx"])

    @patch("gui.subprocess.Popen")
    def test_linux_uses_xdg_open(self, popen):
        gui.open_output_file(Path("report.xlsx"), platform="linux")
        popen.assert_called_once_with(["xdg-open", "report.xlsx"])
```

- [ ] **Step 2: Run the test and verify RED**

Run:

```bash
python3 -m unittest tests.test_open_output -v
```

Expected: `open_output_file` does not exist.

- [ ] **Step 3: Implement file opening and reset behavior**

```python
def open_output_file(path: Path, platform: str = sys.platform) -> None:
    path = path.resolve()
    if platform == "win32":
        os.startfile(path)  # type: ignore[attr-defined]
    elif platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])
```

Connect the completion button to the validated output path. Connect “处理其他文件夹” to `state.reset()`, clear progress and log text, refresh folder discovery, and call `_render_state()`.

- [ ] **Step 4: Run tests and verify GREEN**

Run:

```bash
python3 -m unittest tests.test_open_output tests.test_gui_smoke -v
```

Expected: all tests pass or GUI smoke is display-skipped.

- [ ] **Step 5: Commit completion actions**

```bash
git add gui.py tests/test_open_output.py
git commit -m "feat: add completion and file actions"
```

### Task 7: Generate an `onedir` Windows package

**Files:**
- Create: `tests/test_packaging.py`
- Modify: `generate_spec.py`
- Modify: `build_windows.bat`
- Modify: `打包说明_Windows.md`

- [ ] **Step 1: Write failing packaging tests**

```python
import unittest
from pathlib import Path

import generate_spec


class PackagingTests(unittest.TestCase):
    def test_spec_uses_onedir_collect(self):
        spec = generate_spec.render_spec(Path("C:/build"))
        self.assertIn("exclude_binaries=True", spec)
        self.assertIn("COLLECT(", spec)
        self.assertIn("name='袋鼠报税-小卓版'", spec)

    def test_build_script_uses_valid_spec_name(self):
        text = Path("build_windows.bat").read_text(encoding="utf-8-sig")
        self.assertIn('pyinstaller --clean --noconfirm "袋鼠报税.spec"', text)
        self.assertNotIn("è¢", text)
```

- [ ] **Step 2: Run the tests and verify RED**

Run:

```bash
python3 -m unittest tests.test_packaging -v
```

Expected: pure `render_spec` is missing, generated spec has no `COLLECT`, and the batch file contains mojibake.

- [ ] **Step 3: Refactor spec generation and switch to onedir**

Make `render_spec(base: Path) -> str` pure and put file writing under `main()`. The generated PyInstaller tail must use:

```python
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='袋鼠报税-小卓版',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name='袋鼠报税-小卓版',
)
```

Update `build_windows.bat` to run the quoted UTF-8 spec path and report the actual output:

```bat
pyinstaller --clean --noconfirm "袋鼠报税.spec"
echo   DONE! dist\袋鼠报税-小卓版\袋鼠报税-小卓版.exe
echo   Copy the entire dist\袋鼠报税-小卓版 folder
```

Update the Windows guide to describe folder delivery, direct EXE startup inside that folder, and the requirement to copy the whole directory.

- [ ] **Step 4: Run packaging tests and generate the spec**

Run:

```bash
python3 -m unittest tests.test_packaging -v
python3 generate_spec.py
```

Expected: tests pass and `袋鼠报税.spec` contains `COLLECT` with no mojibake.

- [ ] **Step 5: Commit packaging changes**

```bash
git add generate_spec.py build_windows.bat 打包说明_Windows.md tests/test_packaging.py
git commit -m "build: switch Windows package to onedir"
```

### Task 8: Run full verification and publish privately to GitHub

**Files:**
- Modify only if verification reveals a requirement failure.

- [ ] **Step 1: Run the complete automated test suite**

```bash
python3 -m unittest discover -s tests -v
```

Expected: all tests pass; GUI smoke may skip only when Tk has no display.

- [ ] **Step 2: Run syntax and import timing checks**

```bash
python3 -m py_compile gui.py report_tax.py generate_spec.py
/usr/bin/time -p python3 -c 'import gui'
```

Expected: syntax check exits 0, `gui` import does not import OCR dependencies, and import timing is materially below the previous cold pytesseract import measurement of 2.58 seconds.

- [ ] **Step 3: Launch the GUI and verify the accepted workflow**

Run:

```bash
python3 gui.py
```

Verify: first window appears before OCR readiness, no overlap at the target size, details start collapsed, folder selection enables processing only after readiness, and all three states render correctly. Close the app after inspection.

- [ ] **Step 4: Audit exactly what Git will upload**

```bash
git status --short
git ls-files
git grep -n -I -E 'gho_[A-Za-z0-9]{20,}|sk-[A-Za-z0-9]{20,}|@crypt_[A-Za-z0-9_]+' -- . ':!docs/superpowers/plans/*'
```

Expected: no private screenshot, dated workbook, API key, token, installer, executable, build output, or local visual companion file is tracked; secret scan has no credential result.

- [ ] **Step 5: Commit final verified state if needed**

```bash
git add gui.py report_tax.py generate_spec.py build_windows.bat 打包说明_Windows.md tests docs .gitignore
git diff --cached --check
git commit -m "test: verify optimized desktop workflow"
```

If there is nothing new to commit, retain the prior clean commits.

- [ ] **Step 6: Create and push a private GitHub repository**

```bash
gh repo create ZhuoS62/kangaroo-tax-tool \
  --private \
  --source=. \
  --remote=origin \
  --push \
  --description "Local OCR tool for converting transaction screenshots into tax Excel files"
```

Expected: private repository `ZhuoS62/kangaroo-tax-tool` is created and `main` is pushed.

- [ ] **Step 7: Verify remote publication and visibility**

```bash
git status --short --branch
gh repo view ZhuoS62/kangaroo-tax-tool --json nameWithOwner,url,visibility,defaultBranchRef
```

Expected: local `main` tracks `origin/main`, worktree is clean, repository visibility is `PRIVATE`, and default branch is `main`.

- [ ] **Step 8: Report the Windows-only verification boundary**

Report the GitHub URL, commits, tests, local GUI verification, and import timing. Explicitly state that the actual Windows `onedir` build and Windows cold-start measurement remain unverified unless run on a Windows machine.
