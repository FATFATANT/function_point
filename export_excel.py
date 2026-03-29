from pathlib import Path
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


OUTPUT_FILE = "功能点汇总.xlsx"

# 表头
HEADERS = [
    "业务功能组",     # A
    "功能",         # B
    "功能描述",     # C
    "功能类型（初始值）", # D
    "修改类型系数",   # E
    "难度系数",      # F
    "复用程度",      # G
    "附加值",        # H
    "隐藏列1",       # I
    "隐藏列2",       # J
    "隐藏列3",       # K
    "隐藏列4",       # L
    "功能点值",      # M
    "关联系统（多个用逗号隔开）"  # N
]

D_OPTIONS = ["查询类1", "维护类1.5", "非账务交易1.5", "账务交易2", "批量类2.5"]
E_OPTIONS = ["新增*1", "修改*0.8", "删除*0.2"]
F_OPTIONS = ["普通*1", "复杂*2", "困难*3"]
G_OPTIONS = ["低*1", "中*0.5", "高*0.2"]


def dfs_find_txt_files(root_dir: Path):
    """
    深度优先遍历目录，返回所有 txt 文件路径
    为保证顺序稳定，这里按名称排序。
    """
    txt_files = []

    def _dfs(current: Path):
        try:
            entries = sorted(current.iterdir(), key=lambda p: (not p.is_dir(), p.name.lower()))
        except PermissionError:
            return

        # 先遍历子目录（深度优先）
        for entry in entries:
            if entry.is_dir():
                _dfs(entry)

        # 再处理当前目录下的 txt 文件
        for entry in entries:
            if entry.is_file() and entry.suffix.lower() == ".txt":
                txt_files.append(entry)

    _dfs(root_dir)
    return txt_files


def build_a_value(root_dir: Path, txt_file: Path):
    """
    A列：仅拼接相对路径中的文件夹名。
    例如：
    root/模块A/子模块B/用户.txt
    => 模块A子模块B
    """
    relative_path = txt_file.relative_to(root_dir)
    folder_parts = list(relative_path.parts[:-1])
    return "".join(folder_parts)


def read_txt_lines(txt_file: Path):
    """
    读取 txt 内容，按行处理。
    默认会去掉首尾空白，并忽略空行。
    如果你希望空行也保留，把 if line.strip() 相关逻辑改掉即可。
    """
    encodings = ["utf-8", "utf-8-sig", "gbk", "gb2312"]

    for encoding in encodings:
        try:
            with open(txt_file, "r", encoding=encoding) as f:
                lines = [line.strip() for line in f.readlines()]
                lines = [line for line in lines if line != ""]
                return lines
        except UnicodeDecodeError:
            continue

    raise UnicodeDecodeError("unknown", b"", 0, 1, f"无法解码文件: {txt_file}")


def get_default_d_value(a_value: str):
    """
    D列默认值：
    - A列包含“查询” => 查询类1
    - 否则 => 维护类1.5
    """
    return "查询类1" if "查询" in a_value else "维护类1.5"


def add_dropdown_validation(ws, column: str, options, start_row: int, end_row: int):
    """
    为指定列添加 Excel 下拉框。
    """
    if end_row < start_row:
        return

    formula = '"' + ",".join(options) + '"'
    validation = DataValidation(type="list", formula1=formula, allow_blank=True)
    validation.prompt = "请选择预设值"
    validation.error = "请输入下拉列表中的有效值"
    ws.add_data_validation(validation)
    validation.add(f"{column}{start_row}:{column}{end_row}")


def auto_adjust_width(ws):
    """
    自动调整列宽
    """
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_length = 0
        col_letter = get_column_letter(col_idx)
        for cell in col_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        ws.column_dimensions[col_letter].width = min(max_length + 4, 50)


def main():
    root_dir = Path.cwd()
    txt_files = dfs_find_txt_files(root_dir)

    wb = Workbook()
    ws = wb.active
    ws.title = "功能点汇总"

    # 写表头
    ws.append(HEADERS)

    # 表头样式
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    current_row = 2

    for txt_file in txt_files:
        lines = read_txt_lines(txt_file)

        # 至少要有1行，最后1行用于N列
        if not lines:
            print(f"跳过空文件: {txt_file}")
            continue

        a_value = build_a_value(root_dir, txt_file)

        # 前 N-1 行用于 B/C，最后 1 行用于 N
        if len(lines) == 1:
            # 只有1行时，没有 B/C 明细行，不生成记录
            # 你也可以改成生成一行，B/C 为空，N 为该行
            print(f"文件只有1行，无法生成B/C明细，跳过: {txt_file}")
            continue

        n_value = lines[-1]
        bc_lines = lines[:-1]

        for line in bc_lines:
            d_value = get_default_d_value(a_value)
            e_value = "新增*1"
            f_value = "普通*1"
            g_value = "低*1"

            row_data = [
                a_value,     # A
                line,        # B
                line,        # C
                d_value,     # D
                e_value,     # E
                f_value,     # F
                g_value,     # G
                "",          # H
                f'=IF(D{current_row}="查询类1",1,IF(D{current_row}="维护类1.5",1.5,IF(D{current_row}="非账务交易1.5",1.5,IF(D{current_row}="账务交易2",2,IF(D{current_row}="批量类2.5",2.5,"")))))',  # I
                f'=IF(E{current_row}="新增*1",1,IF(E{current_row}="修改*0.8",0.8,IF(E{current_row}="删除*0.2",0.2,"")))',  # J
                f'=IF(F{current_row}="普通*1",1,IF(F{current_row}="复杂*2",2,IF(F{current_row}="困难*3",3,"")))',  # K
                f'=IF(G{current_row}="低*1",1,IF(G{current_row}="中*0.5",0.5,IF(G{current_row}="高*0.2",0.2,"")))',  # L
                f"=I{current_row}*J{current_row}*K{current_row}*L{current_row}",  # M
                n_value      # N
            ]
            ws.append(row_data)
            current_row += 1

    # 冻结首行
    ws.freeze_panes = "A2"

    max_row = ws.max_row
    add_dropdown_validation(ws, "D", D_OPTIONS, 2, max_row)
    add_dropdown_validation(ws, "E", E_OPTIONS, 2, max_row)
    add_dropdown_validation(ws, "F", F_OPTIONS, 2, max_row)
    add_dropdown_validation(ws, "G", G_OPTIONS, 2, max_row)

    # 可选：隐藏 I~L 列
    for col in ["I", "J", "K", "L"]:
        ws.column_dimensions[col].hidden = True

    auto_adjust_width(ws)

    wb.save(OUTPUT_FILE)
    print(f"Excel 已生成：{OUTPUT_FILE}")
    print(f"共处理 txt 文件数：{len(txt_files)}")


if __name__ == "__main__":
    main()
