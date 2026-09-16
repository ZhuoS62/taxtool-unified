"""对账处理（充值码前五位与代理整理）的核心工作簿处理逻辑。

该模块按现有 Windows 程序 add_code_prefix.py 的静态分析结果实现：
1. 删除“充值状态”为“失败”的数据行；
2. 按“充值时间”升序排列数据行；
3. 将“充值码国家”改名为“充值码汇率”；
4. 在“充值码”右侧插入“充值码前五位”和“代理”；
5. 根据“充值码”和“充值人员”填充新列；
6. 将工作表单元格设置为水平/垂直居中；
7. 将所有输出工作表冻结在第一行。
"""
from __future__ import annotations

import copy
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.worksheet.worksheet import Worksheet

SRC_COL_NAME = "充值码"
NEW_COL_NAME = "充值码前五位"
PREFIX_LEN = 5
STATUS_COL_NAME = "充值状态"
STATUS_DROP_VALUE = "失败"
AGENT_COL_NAME = "代理"
PERSON_COL_NAME = "充值人员"
TIME_COL_NAME = "充值时间"
COLUMN_RENAME = {"充值码国家": "充值码汇率"}

# 与 Windows 程序内置映射保持一致。
PERSON_TO_AGENT = {
    "一粒": "一粒",
    "东东": "零下",
    "东东2": "零下",
    "众远1": "众远",
    "众远2": "众远",
    "众远3": "众远",
    "如意1": "如意",
    "如意2": "如意",
    "如意3": "如意",
    "希锐1": "希锐",
    "希锐2": "希锐",
    "希锐3": "希锐",
    "先锋": "先锋",
    "橙立": "宇宙",
    "Lucky": "Lucky",
    "龙骧": "龙骧",
}


@dataclass
class SheetSummary:
    name: str
    deleted_failed_rows: int = 0
    sorted_by_time: bool = False
    renamed_columns: list[dict[str, str]] = field(default_factory=list)
    inserted_columns: bool = False
    skipped_reason: Optional[str] = None
    prefix_filled: int = 0
    agent_filled: int = 0


@dataclass
class ProcessSummary:
    input_path: Path
    output_path: Path
    sheets: list[SheetSummary] = field(default_factory=list)

    @property
    def total_deleted_failed_rows(self) -> int:
        return sum(item.deleted_failed_rows for item in self.sheets)

    @property
    def total_prefix_filled(self) -> int:
        return sum(item.prefix_filled for item in self.sheets)

    @property
    def total_agent_filled(self) -> int:
        return sum(item.agent_filled for item in self.sheets)

    @property
    def total_sorted_sheets(self) -> int:
        return sum(item.sorted_by_time for item in self.sheets)

    def to_dict(self) -> dict[str, Any]:
        return {
            "inputName": self.input_path.name,
            "outputName": self.output_path.name,
            "sheets": [asdict(item) for item in self.sheets],
            "totals": {
                "deletedFailedRows": self.total_deleted_failed_rows,
                "prefixFilled": self.total_prefix_filled,
                "agentFilled": self.total_agent_filled,
                "sortedSheets": self.total_sorted_sheets,
            },
        }


def parse_recharge_time(value: Any) -> datetime:
    """解析充值时间，无法解析时返回 ``datetime.min``。"""
    if value is None:
        return datetime.min
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    text = str(value).strip()
    parts = text.split()
    # 原程序对形如 ``Sun Jun 21 09:09:39 CST 2026`` 的值忽略时区词。
    candidates = [text]
    if len(parts) == 6:
        candidates.insert(0, " ".join((*parts[:4], parts[5])))
    for candidate in candidates:
        try:
            return datetime.strptime(candidate, "%a %b %d %H:%M:%S %Y")
        except ValueError:
            continue
    return datetime.min


def _copy_cell_style(src, dst) -> None:
    if not src.has_style:
        return
    dst.font = copy.copy(src.font)
    dst.fill = copy.copy(src.fill)
    dst.border = copy.copy(src.border)
    dst.alignment = copy.copy(src.alignment)
    dst.number_format = src.number_format
    dst.protection = copy.copy(src.protection)


def delete_failed_rows(ws: Worksheet) -> int:
    headers = [cell.value for cell in ws[1]]
    if STATUS_COL_NAME not in headers:
        return 0
    col_idx = headers.index(STATUS_COL_NAME) + 1
    to_delete = []
    for row in range(2, ws.max_row + 1):
        value = ws.cell(row, col_idx).value
        if value is not None and str(value).strip() == STATUS_DROP_VALUE:
            to_delete.append(row)
    for row in reversed(to_delete):
        ws.delete_rows(row)
    return len(to_delete)


def sort_rows_by_time(ws: Worksheet) -> bool:
    headers = [cell.value for cell in ws[1]]
    if TIME_COL_NAME not in headers:
        return False
    time_col_idx = headers.index(TIME_COL_NAME) + 1
    rows = []
    for row in range(2, ws.max_row + 1):
        row_cells = []
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row, col)
            row_cells.append((
                cell.value,
                copy.copy(cell.font),
                copy.copy(cell.fill),
                copy.copy(cell.border),
                copy.copy(cell.alignment),
                cell.number_format,
                copy.copy(cell.protection),
            ))
        rows.append(row_cells)
    if not rows:
        return True
    rows.sort(key=lambda row: parse_recharge_time(row[time_col_idx - 1][0]))
    for row in range(ws.max_row, 1, -1):
        ws.delete_rows(row)
    for row_idx, row_cells in enumerate(rows, start=2):
        for col_idx, snapshot in enumerate(row_cells, start=1):
            value, font, fill, border, alignment, number_format, protection = snapshot
            cell = ws.cell(row_idx, col_idx, value=value)
            cell.font = font
            cell.fill = fill
            cell.border = border
            cell.alignment = alignment
            cell.number_format = number_format
            cell.protection = protection
    return True


def center_all_cells(ws: Worksheet) -> None:
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row,
                            min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")


def process_sheet(ws: Worksheet) -> SheetSummary:
    summary = SheetSummary(name=ws.title)
    if ws.max_row < 1:
        summary.skipped_reason = "空工作表"
        return summary

    summary.deleted_failed_rows = delete_failed_rows(ws)
    summary.sorted_by_time = sort_rows_by_time(ws)

    # 重命名列发生在插入新列之前，与原程序顺序一致。
    headers = [cell.value for cell in ws[1]]
    for cell in ws[1]:
        if cell.value in COLUMN_RENAME:
            old = str(cell.value)
            new = COLUMN_RENAME[old]
            cell.value = new
            summary.renamed_columns.append({"from": old, "to": new})
            headers[ cell.column - 1 ] = new

    if SRC_COL_NAME not in headers:
        summary.skipped_reason = "未找到充值码列"
        center_all_cells(ws)
        return summary
    if NEW_COL_NAME in headers:
        summary.skipped_reason = "目标列已存在"
        center_all_cells(ws)
        return summary

    src_col_idx = headers.index(SRC_COL_NAME) + 1
    prefix_col_idx = src_col_idx + 1
    agent_col_idx = src_col_idx + 2
    original_person_idx = headers.index(PERSON_COL_NAME) + 1 if PERSON_COL_NAME in headers else None
    person_col_idx = (original_person_idx + 2
                      if original_person_idx is not None and original_person_idx > src_col_idx
                      else original_person_idx)

    ws.insert_cols(prefix_col_idx, amount=2)
    summary.inserted_columns = True

    src_header = ws.cell(1, src_col_idx)
    prefix_header = ws.cell(1, prefix_col_idx, value=NEW_COL_NAME)
    agent_header = ws.cell(1, agent_col_idx, value=AGENT_COL_NAME)
    _copy_cell_style(src_header, prefix_header)
    _copy_cell_style(src_header, agent_header)

    for row in range(2, ws.max_row + 1):
        src_cell = ws.cell(row, src_col_idx)
        prefix_cell = ws.cell(row, prefix_col_idx)
        agent_cell = ws.cell(row, agent_col_idx)
        _copy_cell_style(src_cell, prefix_cell)
        _copy_cell_style(src_cell, agent_cell)

        code = src_cell.value
        if code is not None:
            code_text = str(code).strip()
            if code_text:
                prefix_cell.value = code_text[:PREFIX_LEN]
                summary.prefix_filled += 1

        if person_col_idx is not None:
            person = ws.cell(row, person_col_idx).value
            if person is not None:
                agent = PERSON_TO_AGENT.get(str(person).strip())
                if agent:
                    agent_cell.value = agent
                    summary.agent_filled += 1

    ws.auto_filter.ref = ws.dimensions
    center_all_cells(ws)
    return summary


def process_workbook(input_path: str | Path, output_path: str | Path | None = None) -> ProcessSummary:
    """处理一个 xlsx，返回摘要；输入文件不会被覆盖，除非显式传入同一路径。"""
    input_path = Path(input_path).expanduser().resolve()
    if not input_path.is_file():
        raise FileNotFoundError(f"输入文件不存在: {input_path}")
    if input_path.suffix.lower() != ".xlsx":
        raise ValueError("只支持 .xlsx 格式的 Excel 文件")
    if output_path is None:
        output_path = input_path.with_name(f"{input_path.stem}_with_prefix{input_path.suffix}")
    output_path = Path(output_path).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.load_workbook(input_path, data_only=False)
    summary = ProcessSummary(input_path=input_path, output_path=output_path)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        summary.sheets.append(process_sheet(ws))
    wb.save(output_path)
    return summary
