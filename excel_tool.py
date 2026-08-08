# -*- coding: utf-8 -*-
"""
============================================================================
  Excel 分类合并 + 厚度计算 通用工具
============================================================================
  功能:
    1. 根据"内容列"数值所属区间，合并"目标列"中连续同区间行的单元格
       （合并后填入该组内容列的平均值，保留3位小数，居中）
    2. 根据合并结果和"深度列"，计算每组厚度填入"厚度列"
       （厚度 = 本组首行深度 - 下一组首行深度，保留3位小数，居中）

  === 使用方法 ===

  A. 交互式（推荐）:
       python excel_tool.py
       按提示依次输入文件路径和各列字母即可

  B. 命令行（快捷/批量）:
       python excel_tool.py 文件路径 内容列 合并列 深度列 厚度列 [工作表名] [起止行]
       例: python excel_tool.py "数据.xlsx" E F C G "Sheet1" 5-1008

  === 四个固定区间 ===
    A: < 0.01
    B: 0.01 ~ 0.029
    C: 0.03 ~ 0.049
    D: >= 0.05
============================================================================
"""

import openpyxl
from openpyxl.styles import Alignment, Font, Border, Side
import os, sys


# ============================================================
# 区间配置（可根据需要修改）
# ============================================================
INTERVALS = [
    ("A", "<0.01",      lambda v: v < 0.01),
    ("B", "0.01-0.029", lambda v: 0.01 <= v <= 0.029),
    ("C", "0.03-0.049", lambda v: 0.03 <= v <= 0.049),
    ("D", ">=0.05",     lambda v: v >= 0.05),
]

# ============================================================
# 样式
# ============================================================
MERGE_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"),  bottom=Side(style="thin"),
)


# ============================================================
# 工具函数
# ============================================================
def col_letter_to_num(letter):
    """A->1, Z->26, AA->27"""
    letter = letter.upper().strip()
    n = 0
    for ch in letter:
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n

def col_num_to_letter(num):
    """1->A, 26->Z, 27->AA"""
    result = ""
    while num > 0:
        num, rem = divmod(num - 1, 26)
        result = chr(rem + ord('A')) + result
    return result

def categorize(value):
    """返回区间标识 A/B/C/D 或 None（空值、0 视为无数据）"""
    if value is None:
        return None
    try:
        v = float(value)
    except (ValueError, TypeError):
        return None
    if v == 0:
        return None
    for key, _label, check in INTERVALS:
        if check(v):
            return key
    return None

def get_label(cat):
    for key, label, _ in INTERVALS:
        if key == cat:
            return label
    return cat

def safe_float(value, default=0.0):
    try:
        return float(value) if value is not None else default
    except (ValueError, TypeError):
        return default


# ============================================================
# 核心逻辑
# ============================================================
def find_groups(ws, content_col, start_row, end_row):
    """遍历内容列，找出连续同区间的行分组"""
    groups = []
    cur_cat = None
    g_start = None
    for r in range(start_row, end_row + 1):
        cat = categorize(ws.cell(row=r, column=content_col).value)
        if cat is None:
            if cur_cat is not None and g_start is not None:
                groups.append((g_start, r - 1, cur_cat))
            cur_cat = None
            g_start = None
            continue
        if cat != cur_cat:
            if cur_cat is not None and g_start is not None:
                groups.append((g_start, r - 1, cur_cat))
            cur_cat = cat
            g_start = r
    if cur_cat is not None and g_start is not None:
        groups.append((g_start, end_row, cur_cat))
    return groups


def process_merge(ws, groups, content_col, target_col):
    """合并目标列单元格，填入内容列平均值"""
    single_count = 0
    merge_count = 0
    tl = col_num_to_letter(target_col)

    for s, e, cat in groups:
        size = e - s + 1
        if size == 1:
            val = ws.cell(row=s, column=content_col).value
            cell = ws.cell(row=s, column=target_col)
            cell.value = round(safe_float(val, 0), 3)
            cell.alignment = MERGE_ALIGN
            single_count += 1
        else:
            total, cnt = 0.0, 0
            for r in range(s, e + 1):
                v = ws.cell(row=r, column=content_col).value
                if v is not None:
                    try:
                        total += float(v)
                        cnt += 1
                    except (ValueError, TypeError):
                        pass
            avg = round(total / cnt, 3) if cnt > 0 else 0

            rng = f"{tl}{s}:{tl}{e}"
            ws.merge_cells(rng)
            cell = ws.cell(row=s, column=target_col)
            cell.value = avg
            cell.alignment = MERGE_ALIGN
            cell.font = Font(bold=True)
            for r in range(s, e + 1):
                ws.cell(row=r, column=target_col).border = THIN_BORDER
            merge_count += 1
            print(f"  {tl}{s}:{tl}{e} ({size}行, 均值={avg}) [{get_label(cat)}]")
    return single_count, merge_count


def process_thickness(ws, groups, depth_col, thick_col):
    """计算每组厚度填入厚度列"""
    tl = col_num_to_letter(thick_col)
    dl = col_num_to_letter(depth_col)

    for s, e, cat in groups:
        # 底部深度：优先下一组首行，否则本组末行
        bottom_depth = None
        used_row = e  # 用于打印
        bv = ws.cell(row=e + 1, column=depth_col).value
        if bv is not None:
            try:
                bottom_depth = float(bv)
                used_row = e + 1
            except (ValueError, TypeError):
                pass
        if bottom_depth is None:
            bottom_depth = safe_float(ws.cell(row=e, column=depth_col).value, 0)

        top_depth = safe_float(ws.cell(row=s, column=depth_col).value, 0)
        thickness = round(top_depth - bottom_depth, 3)

        size = e - s + 1
        if size > 1:
            rng = f"{tl}{s}:{tl}{e}"
            ws.merge_cells(rng)
            for r in range(s, e + 1):
                ws.cell(row=r, column=thick_col).border = THIN_BORDER

        cell = ws.cell(row=s, column=thick_col)
        cell.value = thickness
        cell.alignment = MERGE_ALIGN
        print(f"  {tl}{s}:{tl}{e} = {thickness} ({dl}{s}={top_depth} - {dl}{used_row}={bottom_depth}) [{get_label(cat)}]")


def detect_data_range(ws, content_col):
    """自动检测数据起止行"""
    first = last = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=content_col).value
        if v is not None:
            try:
                if float(v) != 0:
                    if first is None:
                        first = r
                    last = r
            except (ValueError, TypeError):
                pass
    return first, last


def preview_sheet(ws, max_rows=8):
    """打印前几行预览"""
    print(f"\n{'='*70}")
    print(f"  数据预览（前 {max_rows} 行）")
    print(f"{'='*70}")
    mc = min(ws.max_column + 1, 12)
    header = f"{'Row':>5} "
    header += "".join(f"| {col_num_to_letter(c):<14} " for c in range(1, mc))
    print(header)
    print("-" * len(header))
    for r in range(1, min(max_rows + 1, ws.max_row + 1)):
        line = f"{r:>5} "
        for c in range(1, mc):
            line += f"| {str(ws.cell(row=r, column=c).value)[:14]:<14} "
        print(line)
    print()


# ============================================================
# 交互式模式
# ============================================================
def run_interactive():
    print("=" * 70)
    print("  Excel 分类合并 + 厚度计算 通用工具")
    print("=" * 70)

    # Step 1: 文件路径
    print("\n请输入 Excel 文件路径（可直接拖拽文件到此处）:")
    fp = input("> ").strip().strip('"').strip("'")
    if not os.path.exists(fp):
        print(f"[错误] 文件不存在: {fp}")
        return

    # Step 2: 加载
    print(f"\n正在读取: {fp}")
    wb = openpyxl.load_workbook(fp, data_only=True)
    ws = _choose_sheet(wb)

    # Step 3: 预览
    preview_sheet(ws)

    # Step 4: 指定列
    print("请指定各列字母（如 A, B, C... 不区分大小写）:\n")
    cont_let = input("  内容区间列 (判断区间): ").strip().upper()
    cont_col = col_letter_to_num(cont_let)
    merg_let = input("  合并目标列 (要合并): ").strip().upper()
    merg_col = col_letter_to_num(merg_let)
    dept_let = input("  深度列 (孔深数据): ").strip().upper()
    dept_col = col_letter_to_num(dept_let)
    thik_let = input("  厚度输出列 (结果写入): ").strip().upper()
    thik_col = col_letter_to_num(thik_let)

    # Step 5: 区间确认
    print("\n当前区间配置:")
    for key, label, _ in INTERVALS:
        print(f"  {key}: {label}")
    cf = input("\n直接回车确认, 输入 n 退出修改: ").strip().lower()
    if cf == 'n':
        print("请编辑脚本顶部 INTERVALS 变量后重新运行。")
        return

    # Step 6: 数据范围
    first, last = detect_data_range(ws, cont_col)
    print(f"\n自动检测: 行 {first} ~ {last}")
    man = input("直接回车确认, 或输入如 5-1008: ").strip()
    if man and '-' in man:
        parts = man.split('-')
        first = int(parts[0].strip())
        last = int(parts[1].strip())

    _run(wb, ws, fp, cont_col, merg_col, dept_col, thik_col, first, last)


def _choose_sheet(wb):
    if len(wb.sheetnames) == 1:
        print(f"工作表: {wb.sheetnames[0]}（唯一）")
        return wb[wb.sheetnames[0]]
    print("可用工作表:")
    for i, n in enumerate(wb.sheetnames, 1):
        print(f"  [{i}] {n}")
    ch = input(f"选择 (1-{len(wb.sheetnames)}): ").strip()
    try:
        return wb[wb.sheetnames[int(ch) - 1]]
    except (IndexError, ValueError):
        print("[错误] 无效选择")
        sys.exit(1)


# ============================================================
# 命令行模式
# ============================================================
def run_cmd(fp, cont_let, merg_let, dept_let, thik_let, sheet_name=None, row_range=None):
    if not os.path.exists(fp):
        print(f"[错误] 文件不存在: {fp}")
        return
    print(f"读取: {fp}")
    wb = openpyxl.load_workbook(fp, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]
    print(f"工作表: {ws.title}  (行={ws.max_row}, 列={ws.max_column})")

    cont_col = col_letter_to_num(cont_let)
    merg_col = col_letter_to_num(merg_let)
    dept_col = col_letter_to_num(dept_let)
    thik_col = col_letter_to_num(thik_let)

    if row_range:
        parts = row_range.split('-')
        first, last = int(parts[0]), int(parts[1])
    else:
        first, last = detect_data_range(ws, cont_col)
        print(f"自动检测: 行 {first} ~ {last}")

    _run(wb, ws, fp, cont_col, merg_col, dept_col, thik_col, first, last)


# ============================================================
# 公共执行
# ============================================================
def _run(wb, ws, fp, cont_col, merg_col, dept_col, thik_col, first, last):
    print(f"\n配置: 内容={col_num_to_letter(cont_col)} 合并={col_num_to_letter(merg_col)} "
          f"深度={col_num_to_letter(dept_col)} 厚度={col_num_to_letter(thik_col)} "
          f"行{first}~{last}")

    # 分组
    print("\n[1/3] 分组...")
    groups = find_groups(ws, cont_col, first, last)
    print(f"  共 {len(groups)} 组")

    # 合并
    print(f"\n[2/3] 合并 {col_num_to_letter(merg_col)} 列...")
    sc, mc = process_merge(ws, groups, cont_col, merg_col)
    print(f"  单行: {sc}, 合并组: {mc}")

    # 厚度
    print(f"\n[3/3] 计算 {col_num_to_letter(thik_col)} 列厚度...")
    process_thickness(ws, groups, dept_col, thik_col)

    # 保存
    d = os.path.dirname(fp)
    b = os.path.splitext(os.path.basename(fp))[0]
    out = os.path.join(d, f"{b}_已处理.xlsx")
    i = 1
    while os.path.exists(out):
        out = os.path.join(d, f"{b}_已处理_{i}.xlsx")
        i += 1
    print(f"\n保存: {out}")
    wb.save(out)
    print("=" * 70)
    print(f"  完成! {out}")
    print("=" * 70)


# ============================================================
# 入口
# ============================================================
if __name__ == "__main__":
    args = sys.argv[1:]
    if len(args) >= 5:
        # 命令行模式: 文件 内容列 合并列 深度列 厚度列 [工作表] [起止行]
        run_cmd(
            fp=args[0],
            cont_let=args[1],
            merg_let=args[2],
            dept_let=args[3],
            thik_let=args[4],
            sheet_name=args[5] if len(args) >= 6 and args[5] else None,
            row_range=args[6] if len(args) >= 7 else None,
        )
    else:
        run_interactive()
