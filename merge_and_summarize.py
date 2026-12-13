from pathlib import Path   # 路径管家，用来找文件夹和拼路径
import pandas as pd        # 表格算账神器 pandas
# 从 openpyxl.styles 请出“表格装修四件套”：字体、背景色、对齐方式、边框线条
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# 1. 设置输入与输出目录
raw_dir = Path("excel_practice/raw_data")
output_dir = Path("excel_practice/output")
output_dir.mkdir(parents=True, exist_ok=True)
output_file = output_dir / "202612_外业费用汇总总表.xlsx"

# 2. 扫描 raw_data 里的所有 .xlsx 和 .csv 文件并装进篮子
all_tables = []
for file_path in sorted(raw_dir.iterdir()):
    if file_path.name.startswith("~$"):   # 跳过 Excel 临时锁文件
        continue

    suffix = file_path.suffix.lower()
    if suffix in [".xlsx", ".xls"]:
        df = pd.read_excel(file_path)
    elif suffix == ".csv":
        df = pd.read_csv(file_path)
    else:
        continue

    df["来源文件"] = file_path.name   # 贴上“来源文件”标签方便查账
    all_tables.append(df)

# 3. 合并数据并生成 3 张统计表
if not all_tables:
    print("没有找到任何 .xlsx 或 .csv 表格！")
else:
    merged_df = pd.concat(all_tables, ignore_index=True)

    # 统计表 A：按区域汇总
    by_region = (
        merged_df.groupby("区域", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )

    # 统计表 B：按费用类别汇总（注意：这里直接保留小数 0.4393，不拼 "%" 文字，等会儿让 Excel 自己显示成百分比）
    by_category = (
        merged_df.groupby("费用类别", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )
    total_amount = by_category["总金额_元"].sum()
    by_category["占比"] = by_category["总金额_元"] / total_amount

    # 统计表 C（新增！）：按经办人汇总，方便核对报销
    by_person = (
        merged_df.groupby("经办人", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )

    # 4. 写入 4 个 Sheet 页签，并用 openpyxl 自动精装修
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        merged_df.to_excel(writer, sheet_name="合并明细总表", index=False)
        by_region.to_excel(writer, sheet_name="按区域汇总", index=False)
        by_category.to_excel(writer, sheet_name="按类别汇总", index=False)
        by_person.to_excel(writer, sheet_name="按经办人汇总", index=False)

        # 拿到整个 Excel 工作簿对象，准备挨个页签美化
        workbook = writer.book

        # 提前调好装修材料：深蓝表头底色、白字粗体、普通正文、浅灰细边框
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="微软雅黑", size=10)
        thin_side = Side(style="thin", color="D9D9D9")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        # 遍历 4 个 Sheet 页签，每个都统一装修
        for ws in workbook.worksheets:
            ws.freeze_panes = "A2"           # 冻结第一行表头，往下翻数据时表头不乱跑
            ws.row_dimensions[1].height = 24 # 表头行高调高一点更大气

            for row_idx in range(2, ws.max_row + 1):
                ws.row_dimensions[row_idx].height = 20

            # 给每个格子刷样式
            for row in ws.iter_rows():
                for cell in row:
                    cell.border = cell_border
                    if cell.row == 1:
                        # 第 1 行表头：深蓝底 + 白粗字 + 居中
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        # 数据区：统一字体与垂直居中
                        cell.font = body_font
                        cell.alignment = Alignment(vertical="center")
                        # 看看这一列第 1 行的标题叫啥，按标题自动套格式
                        header_text = str(ws.cell(row=1, column=cell.column).value or "")
                        if header_text == "占比":
                            cell.number_format = "0.0%"    # 真百分比格式，彻底干掉绿色小三角
                        elif "金额" in header_text:
                            cell.number_format = "#,##0"   # 金额加上千分位逗号（如 3,800）

            # 自动计算每一列最宽的内容，撑开列宽（中文按 2 个宽度算，英文数字按 1 个算）
            for col in ws.columns:
                max_width = 0
                col_letter = col[0].column_letter
                for cell in col:
                    text = str(cell.value or "")
                    width = sum(2 if ord(ch) > 127 else 1 for ch in text)
                    max_width = max(max_width, width)
                ws.column_dimensions[col_letter].width = max(max_width + 4, 10)

    print(f"精美报表已生成！总金额：{total_amount} 元")
    print("文件位置:", output_file.resolve())