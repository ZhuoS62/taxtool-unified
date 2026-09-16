#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按充值码把 bills.xlsx 的「代理」和「充值汇率」匹配到 7.7.xlsx

规则:
  - 用充值码(标准化后25位)做匹配键
  - bills 的代理列是「区块向下继承」结构: 代理名只在区块首行出现,
    下面留空的行都属于同一个代理 -> 脚本自动向下继承
  - 匹配上就覆盖 7.7 的 第8列(代理)、第9列(充值码汇率)
  - 结果另存为新文件, 不改动原始 7.7.xlsx

用法:
  python3 匹配代理汇率.py
      双击/无参数运行会弹窗让你选择两个文件
  python3 匹配代理汇率.py XboxAccount.xlsx bills.xlsx
      命令行直接指定两个文件
"""
import json
import os
import re
import sys

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font
except ImportError:
    # 正常打包后会把这个依赖打进 exe, 不应进入这里。
    # 如果进了, 说明运行的是没打包的 .py 且环境里也没装。
    print("=" * 60)
    print("  缺少依赖 openpyxl")
    print("  解决办法 (二选一):")
    print("    1) 命令行执行:  pip install openpyxl")
    print("    2) 直接使用打包好的 匹配代理汇率.exe")
    print("=" * 60)
    sys.exit(1)

try:
    import tkinter as tk
    from tkinter import filedialog
except ImportError:
    tk = None
    filedialog = None

# 标红样式: Excel 经典"浅红填充深红字"
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(color="9C0006")

HERE = os.path.dirname(os.path.abspath(__file__))

# 列位置 (1-based)
X_CARD_COL   = 6   # 7.7  充值码
X_COUNTRY_COL = 5  # 7.7  Xbox账号国家
X_DAI_COL    = 8   # 7.7  代理
X_RATE_COL   = 9   # 7.7  充值码汇率
X_FACE_COL   = 10  # 7.7  充值码面额
X_ACTUAL_COL = 11  # 7.7  充值码实际面额
B_CARD_COL = 3   # bills 充值码
B_DAI_COL  = 4   # bills 代理
B_RATE_COL = 5   # bills 充值码汇率

# 新 bills 格式: ID | 群组 | 类型 | 美金 | 汇率 | ... | 备注 | ...
# 卡密在「备注」里, 一格可能有多张; 代理从「群组」按子串识别。
# 代理名单与群名映射属于业务数据，放 assets/ 里，不进代码也不进仓库。
_HERE = os.path.dirname(os.path.abspath(__file__))
_ASSETS = os.path.join(os.path.dirname(_HERE), "assets")


def _load_json(name, default):
    path = os.path.join(_ASSETS, name)
    if not os.path.exists(path):
        print(f"❌ 缺少业务数据文件: {path}")
        print("   代理名单/群名映射不放在代码里，请把 assets/ 一起部署。")
        sys.exit(1)
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


AGENTS = _load_json("agents.json", [])
GROUP_AGENT_OVERRIDES = _load_json("group_overrides.json", {})


def normalize_card(c):
    """标准化卡密: 去掉除大写字母数字外的所有字符"""
    return re.sub(r'[^A-Z0-9]', '', str(c).upper()) if c else ''


def is_std_card(n):
    """标准25位卡密, 且含字母(排除纯数字/邮箱/中文备注等脏数据)"""
    return len(n) == 25 and re.search(r'[A-Z]', n) is not None


def mask_card(n):
    """日志里只显示卡密头尾, 避免完整卡密落盘/刷屏。"""
    n = normalize_card(n)
    if len(n) <= 8:
        return n
    return f"{n[:5]}...{n[-3:]}"


CARD_RE = re.compile(
    r'(?<![A-Z0-9])([A-Z0-9]{5}(?:[-\s]*[A-Z0-9]{5}){4})(?![A-Z0-9])',
    re.IGNORECASE,
)


def extract_cards(text):
    """从备注文本里抽取一张或多张 25 位卡密。"""
    if text in (None, ""):
        return []
    cards = []
    seen = set()
    for m in CARD_RE.finditer(str(text)):
        n = normalize_card(m.group(1))
        if is_std_card(n) and n not in seen:
            seen.add(n)
            cards.append(n)
    # 兜底: 有些导出会把最后一段拆成 "JVM\n3Z"。如果整格内容
    # 标准化后正好是一张 25 位卡, 也算有效。
    if not cards:
        n = normalize_card(text)
        if is_std_card(n):
            cards.append(n)
    return cards


def match_agent(group_name):
    """从群名匹配代理简称; 多个命中时取出现位置最靠前的。"""
    if group_name in (None, ""):
        return ""
    g = str(group_name).strip()
    gl = g.lower()
    best_pos = len(gl) + 1
    best_agent = ""
    for agent in AGENTS:
        idx = gl.find(agent.lower())
        if idx >= 0 and idx < best_pos:
            best_pos = idx
            best_agent = agent
    if best_agent:
        return best_agent
    for key, agent in GROUP_AGENT_OVERRIDES.items():
        if key.lower() in gl:
            return agent
    return ""


def header_index(header, name):
    """按表头名找列号(1-based), 找不到返回 None。"""
    for i, h in enumerate(header, 1):
        if str(h or "").strip() == name:
            return i
    return None


def choose_file(prompt, default_dir):
    """弹出文件选择框, 返回所选文件路径; 取消则返回 None
    跨平台: Windows / macOS / Linux 都用 tkinter 自带对话框"""
    if tk is None or filedialog is None:
        print("❌ 缺少 tkinter, 这是 Python 自带模块, 请检查 Python 安装是否完整。")
        return None
    try:
        # 隐藏主窗口
        root = tk.Tk()
        root.withdraw()
        # macOS 上 tkinter 文件框要置顶
        try:
            root.attributes('-topmost', True)
        except Exception:
            pass
        initial = default_dir if os.path.isdir(default_dir) else os.path.expanduser("~")
        path = filedialog.askopenfilename(
            title=prompt,
            initialdir=initial,
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        root.destroy()
        return path if path else None
    except Exception as e:
        print(f"❌ 弹窗失败: {e}")
        return None


def load_bills_old(ws):
    """读旧 bills: 第3列卡密、第4列代理、第5列汇率, 代理向下继承。"""
    mapping = {}
    conflicts = []          # 同一卡密出现多次且值不同
    cur_dai = None
    skipped_dirty = 0
    for r in range(2, ws.max_row + 1):
        dai = ws.cell(row=r, column=B_DAI_COL).value
        if dai not in (None, ''):
            cur_dai = dai   # 更新当前区块代理
        card = ws.cell(row=r, column=B_CARD_COL).value
        rate = ws.cell(row=r, column=B_RATE_COL).value
        if card in (None, ''):
            continue
        n = normalize_card(card)
        if not is_std_card(n):
            skipped_dirty += 1
            continue
        val = (cur_dai, rate)
        if n in mapping and mapping[n] != val:
            conflicts.append((n, mapping[n], val))
            continue  # 保留第一次出现的值
        mapping.setdefault(n, val)
    return mapping, conflicts, skipped_dirty


def load_bills_new(ws, header):
    """读新 bills: 从备注抽卡密, 群组匹配代理, 汇率列取汇率。"""
    col_group = header_index(header, "群组")
    col_remark = header_index(header, "备注")
    col_rate = header_index(header, "汇率")
    if not col_group or not col_remark or not col_rate:
        raise ValueError("新 bills 格式需要包含「群组」「备注」「汇率」三列")

    mapping = {}
    conflicts = []
    skipped_dirty = 0
    rows_without_card = 0
    rows_without_agent = 0
    for r in range(2, ws.max_row + 1):
        group = ws.cell(row=r, column=col_group).value
        rate = ws.cell(row=r, column=col_rate).value
        remark = ws.cell(row=r, column=col_remark).value
        cards = extract_cards(remark)
        if not cards:
            if remark not in (None, ""):
                skipped_dirty += 1
            else:
                rows_without_card += 1
            continue
        dai = match_agent(group)
        if not dai:
            # 不认识的群名也保留下来, 避免匹配到了卡但代理空白。
            dai = str(group).strip() if group not in (None, "") else ""
            rows_without_agent += 1
        for n in cards:
            val = (dai, rate)
            if n in mapping and mapping[n] != val:
                conflicts.append((n, mapping[n], val))
                continue
            mapping.setdefault(n, val)
    if rows_without_agent:
        print(f"  ⚠️ 有 {rows_without_agent} 行群组未命中代理简称, 已临时使用完整群名")
    if rows_without_card:
        print(f"  · 备注为空/无卡密行: {rows_without_card} 行")
    return mapping, conflicts, skipped_dirty


def load_bills(bill_file):
    """读 bills, 自动兼容旧格式和新流水格式, 返回 {卡密: (代理, 汇率)}。"""
    wb = openpyxl.load_workbook(bill_file, data_only=True)
    ws = wb[wb.sheetnames[0]]
    header = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    if header_index(header, "备注") and header_index(header, "群组") and header_index(header, "汇率"):
        print("  识别到账单格式: 新 bills 流水格式(群组/汇率/备注)")
        return load_bills_new(ws, header)
    print("  识别到账单格式: 旧 bills 格式(充值码/代理/充值码汇率)")
    return load_bills_old(ws)


def autofit_sheet(ws, min_w=8, max_w=60, row_height=18):
    """按内容自适应列宽 + 统一行高.
    中文/全角字符按 2 个宽度计, 其余按 1 个"""
    from openpyxl.utils import get_column_letter

    def disp_len(s):
        if s is None:
            return 0
        n = 0
        for ch in str(s):
            n += 2 if ord(ch) > 0x2E80 else 1  # 中日韩/全角字符算 2
        return n

    for col in range(1, ws.max_column + 1):
        widest = 0
        for row in range(1, ws.max_row + 1):
            widest = max(widest, disp_len(ws.cell(row=row, column=col).value))
        # 留一点边距, 并夹在 [min_w, max_w]
        w = min(max(widest + 2, min_w), max_w)
        ws.column_dimensions[get_column_letter(col)].width = w

    for row in range(1, ws.max_row + 1):
        ws.row_dimensions[row].height = row_height


def safe_sheet_title(name, used_titles):
    """把代理名转成合法且唯一的 sheet 标题
    Excel 限制: 不能含 : \\ / ? * [ ], 长度<=31, 不能重名"""
    t = re.sub(r'[:\\/?*\[\]]', '_', str(name)).strip()
    if not t:
        t = "未命名"
    t = t[:31]
    base = t
    i = 2
    while t in used_titles:
        suffix = f"_{i}"
        t = base[:31 - len(suffix)] + suffix
        i += 1
    used_titles.add(t)
    return t


def build_agent_sheets(wb, matched_rows):
    """按代理建汇总 sheet.
    列: Xbox账号国家 | 代理 | 充值码汇率 | 充值码面额 | 充值码总额
    同代理内, 不同国家或不同汇率各占一行; 充值码总额 = 汇率 * 面额合计
    返回生成的 sheet 数量"""
    from collections import defaultdict
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    HEAD_FILL = PatternFill("solid", fgColor="305496")
    HEAD_FONT = Font(name='微软雅黑', size=11, bold=True, color="FFFFFF")
    BODY_FONT = Font(name='微软雅黑', size=10, color="333333")
    SUM_FILL  = PatternFill("solid", fgColor="D9E1F2")
    CENTER = Alignment(horizontal='center', vertical='center')
    thin = Side(style='thin', color='B0B0B0')
    BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

    def tidy_num(x):
        """整数返回 int(不带小数点), 小数保留两位"""
        v = round(float(x), 2)
        return int(v) if v == int(v) else v

    # 分组: 代理 -> {(国家, 汇率): 面额合计}
    agents = defaultdict(lambda: defaultdict(float))
    for country, dai, rate, face in matched_rows:
        try:
            f = float(face)
        except (TypeError, ValueError):
            f = 0.0
        agents[dai][(country, rate)] += f

    headers = ['Xbox账号国家', '代理', '充值码汇率', '充值码面额', '充值码总额']
    used_titles = set(wb.sheetnames)  # 避免和已有 sheet(如"明细")重名
    count = 0
    for dai in sorted(agents, key=lambda x: str(x)):
        title = safe_sheet_title(dai, used_titles)
        ws = wb.create_sheet(title)
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=ci, value=h)
            c.fill = HEAD_FILL; c.font = HEAD_FONT
            c.alignment = CENTER; c.border = BORDER
        ws.row_dimensions[1].height = 24

        ri = 2
        tot_face = 0.0
        tot_amt = 0.0
        for (country, rate), face_sum in sorted(
                agents[dai].items(), key=lambda x: (str(x[0][0]), str(x[0][1]))):
            try:
                amt = float(rate) * face_sum
            except (TypeError, ValueError):
                amt = None
            vals = [country, dai, rate, tidy_num(face_sum),
                    tidy_num(amt) if amt is not None else '']
            for ci, v in enumerate(vals, 1):
                c = ws.cell(row=ri, column=ci, value=v)
                c.font = BODY_FONT; c.alignment = CENTER; c.border = BORDER
            tot_face += face_sum
            if amt is not None:
                tot_amt += amt
            ri += 1

        # 合计行
        c1 = ws.cell(row=ri, column=1, value='合计')
        ws.cell(row=ri, column=4, value=tidy_num(tot_face))
        ws.cell(row=ri, column=5, value=tidy_num(tot_amt))
        for ci in range(1, 6):
            c = ws.cell(row=ri, column=ci)
            c.fill = SUM_FILL
            c.font = Font(name='微软雅黑', size=10, bold=True, color="1F3864")
            c.alignment = CENTER; c.border = BORDER

        widths = [14, 12, 12, 14, 16]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        # 数字格式: 整数用纯整数(不带小数点), 小数保留两位
        for r in range(2, ri + 1):
            for col in (4, 5):
                cell = ws.cell(row=r, column=col)
                if isinstance(cell.value, int):
                    cell.number_format = '#,##0'
                elif isinstance(cell.value, float):
                    cell.number_format = '#,##0.00'
        ws.freeze_panes = 'A2'
        count += 1
    return count


def main():
    print("=" * 60)
    print("  按充值码匹配 代理 + 汇率")
    print("=" * 60)

    # 支持命令行直接传文件; 无参数时保留原来的弹窗选择。
    if len(sys.argv) >= 3:
        xbox_file = sys.argv[1]
        bill_file = sys.argv[2]
        print("\n使用命令行指定的文件:")
        print(f"  XboxAccount: {os.path.basename(xbox_file)}")
        print(f"  账单文件: {os.path.basename(bill_file)}")
    else:
        print("\n请在弹出的窗口里选择【XboxAccount 文件】(如 7.7.xlsx)...")
        xbox_file = choose_file("请选择 XboxAccount 文件 (要写入代理/汇率的那个)", HERE)
        if not xbox_file:
            print("\n已取消, 未选择 XboxAccount 文件。")
            return
        print(f"  已选: {os.path.basename(xbox_file)}")

        print("\n请在弹出的窗口里选择【账单文件】(如 bills.xlsx)...")
        bill_file = choose_file("请选择 账单文件 (提供代理/汇率来源的那个)", os.path.dirname(xbox_file))
        if not bill_file:
            print("\n已取消, 未选择账单文件。")
            return
        print(f"  已选: {os.path.basename(bill_file)}")

    if not xbox_file.lower().endswith(".xlsx"):
        print(f"\n❌ 选的不是 xlsx 文件: {os.path.basename(xbox_file)}, 请重新运行。")
        return
    if not bill_file.lower().endswith(".xlsx"):
        print(f"\n❌ 选的不是 xlsx 文件: {os.path.basename(bill_file)}, 请重新运行。")
        return

    if os.path.abspath(xbox_file) == os.path.abspath(bill_file):
        print("\n❌ 两次选的是同一个文件, 请重新运行并分别选择 XboxAccount 和账单文件。")
        return

    # 输出文件: 在 XboxAccount 同目录, 命名为 "已完成+今日日期.xlsx" (如 已完成7.8.xlsx)
    from datetime import datetime
    today = datetime.now()
    date_str = f"{today.month}.{today.day}"
    out_dir = os.path.dirname(xbox_file)
    out_file = os.path.join(out_dir, f"已完成{date_str}.xlsx")

    bill_map, conflicts, skipped = load_bills(bill_file)
    print(f"\n账单文件: 有效卡密 {len(bill_map)} 张 "
          f"(跳过脏卡密 {skipped} 条, 卡密冲突 {len(conflicts)} 条)")
    if conflicts:
        print("  ⚠️ 以下卡密在账单里出现多次且值不同(取第一次):")
        for n, first, other in conflicts[:10]:
            print(f"     {mask_card(n)}  第一次={first}  又出现={other}")

    # 读 XboxAccount (保留格式, 不用 data_only, 直接改单元格)
    wb = openpyxl.load_workbook(xbox_file)
    ws = wb[wb.sheetnames[0]]

    matched = 0
    unmatched = 0
    face_mismatch = 0
    unmatched_samples = []
    matched_rows = []   # 纳入汇总的行: (国家, 代理, 汇率, 面额)
    jiesuan_kept = 0    # 未匹配但保留的"结算"行
    for r in range(2, ws.max_row + 1):
        card = ws.cell(row=r, column=X_CARD_COL).value
        n = normalize_card(card)
        if n in bill_map:
            dai, rate = bill_map[n]
            # 群名→代理的特殊映射统一查 assets/group_overrides.json，
            # 不再把真实群名硬编码进代码（原来这里是两个 if/elif）。
            dai = GROUP_AGENT_OVERRIDES.get(dai, dai)
            ws.cell(row=r, column=X_DAI_COL, value=dai)
            ws.cell(row=r, column=X_RATE_COL, value=rate)
            matched += 1
            country = ws.cell(row=r, column=X_COUNTRY_COL).value
            face = ws.cell(row=r, column=X_FACE_COL).value
            matched_rows.append((country, dai, rate, face))
        else:
            unmatched += 1
            if len(unmatched_samples) < 10:
                unmatched_samples.append((r, card))
            # 未匹配上账单, 但原代理是"结算"且有汇率的, 按 7.7 原值纳入汇总
            dai0 = ws.cell(row=r, column=X_DAI_COL).value
            rate0 = ws.cell(row=r, column=X_RATE_COL).value
            if dai0 == '结算' and rate0 not in (None, ''):
                country = ws.cell(row=r, column=X_COUNTRY_COL).value
                face = ws.cell(row=r, column=X_FACE_COL).value
                matched_rows.append((country, dai0, rate0, face))
                jiesuan_kept += 1

        # 面额比对: 充值码面额 vs 充值码实际面额, 不一致就两格标红
        face = ws.cell(row=r, column=X_FACE_COL).value
        actual = ws.cell(row=r, column=X_ACTUAL_COL).value
        try:
            if abs(float(face) - float(actual)) > 0.001:
                for col in (X_FACE_COL, X_ACTUAL_COL):
                    cell = ws.cell(row=r, column=col)
                    cell.fill = RED_FILL
                    cell.font = RED_FONT
                face_mismatch += 1
        except (TypeError, ValueError):
            pass  # 有空值或非数字则跳过, 不标红

    total = ws.max_row - 1
    print(f"\nXboxAccount: 共 {total} 行")
    print(f"  ✓ 匹配并写入: {matched} 行")
    print(f"  · 未匹配(保持原样): {unmatched} 行")
    print(f"  · 未匹配但纳入汇总的「结算」行: {jiesuan_kept} 行")
    print(f"  ⚠️ 充值码面额 与 实际面额 不一致(已标红): {face_mismatch} 行")

    # 账单里没被任何一行用到的卡密
    used = set()
    for r in range(2, ws.max_row + 1):
        n = normalize_card(ws.cell(row=r, column=X_CARD_COL).value)
        if n in bill_map:
            used.add(n)
    bill_unused = set(bill_map) - used
    if bill_unused:
        print(f"  · 账单中有 {len(bill_unused)} 张卡密在 XboxAccount 里找不到对应行")

    # 按代理生成汇总工作表
    n_sheets = build_agent_sheets(wb, matched_rows)
    print(f"  ✓ 已按代理生成 {n_sheets} 个汇总工作表")

    # 明细表(sheet1) 自适应列宽 + 行高
    autofit_sheet(ws)
    ws.row_dimensions[1].height = 22  # 表头行略高
    print(f"  ✓ 明细表已自适应列宽/行高")

    wb.save(out_file)
    print(f"\n✓ 已生成: {out_file}")
    print("  (原始文件未改动)")


if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        import traceback
        traceback.print_exc()
        print(f"\n❌ 出错了: {e}")
