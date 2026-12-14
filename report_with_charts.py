from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
# 新朋友！从 openpyxl.chart 请出画图工具：柱状图、饼图、数据区域选框、百分比标签
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList

# 1. 设置输入与输出路径（换一个新输出文件名，防止和昨天打开的 Excel 冲突）
raw_dir = Path("excel_practice/raw_data")
output_dir = Path("excel_practice/output")
output_dir.mkdir(parents=True, exist_ok=True)
output_file = output_dir / "202612_外业费用可视化报告.xlsx"

# 2. 读取 raw_data 里的所有 .xlsx 和 .csv 文件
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
    df["来源文件"] = file_path.name
    all_tables.append(df)

if not all_tables:
    print("没找到原始表格，请先运行一次 make_sample_tables.py！")
else:
    # 3. 合并总表 & 算出 3 张汇总表
    merged_df = pd.concat(all_tables, ignore_index=True)

    by_region = (
        merged_df.groupby("区域", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )

    by_category = (
        merged_df.groupby("费用类别", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )
    total_amount = by_category["总金额_元"].sum()
    by_category["占比"] = by_category["总金额_元"] / total_amount

    by_person = (
        merged_df.groupby("经办人", as_index=False)
        .agg(笔数=("金额_元", "count"), 总金额_元=("金额_元", "sum"))
        .sort_values("总金额_元", ascending=False)
    )

    # 4. 写入 4 个 Sheet，再加公式、加图表、做精装修
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        merged_df.to_excel(writer, sheet_name="合并明细总表", index=False)
        by_region.to_excel(writer, sheet_name="按区域汇总", index=False)
        by_category.to_excel(writer, sheet_name="按类别汇总", index=False)
        by_person.to_excel(writer, sheet_name="按经办人汇总", index=False)

        workbook = writer.book

        # 先记下每张汇总表“纯数据到第几行结束”（加合计行之前先记下来，画图时才不会把合计也当成一根柱子）
        summary_sheets = ["按区域汇总", "按类别汇总", "按经办人汇总"]
        for sheet_name in summary_sheets:
            ws = workbook[sheet_name]
            data_end_row = ws.max_row       # 例如有3个区域，表头第1行+数据2~4行，这里就是 4
            sum_row = data_end_row + 1      # 下一行（第 5 行）用来放“合计”

            ws.cell(row=sum_row, column=1, value="合计")
            # 往 B 列（笔数）和 C 列（总金额_元）写入真正的 Excel 活公式 "=SUM(...)"
            ws.cell(row=sum_row, column=2, value=f"=SUM(B2:B{data_end_row})")
            ws.cell(row=sum_row, column=3, value=f"=SUM(C2:C{data_end_row})")
            # 如果是“按类别汇总”，第 4 列“占比”也加上 =SUM(...) 活公式（合起来正好 100.0%）
            if sheet_name == "按类别汇总":
                ws.cell(row=sum_row, column=4, value=f"=SUM(D2:D{data_end_row})")

        # 5. 在“按区域汇总”右边（E2位置）自动插一张柱状图
        ws_region = workbook["按区域汇总"]
        region_end_row = 1 + len(by_region)   # 只框选真实区域数据，不框进“合计”行
        bar_chart = BarChart()
        bar_chart.type = "col"
        bar_chart.title = "各区域外业费用对比（元）"
        bar_chart.y_axis.title = "总金额（元）"
        bar_chart.x_axis.title = "区域"
        bar_chart.legend = None               # 只有一组柱子，隐藏多余图例更清爽
        # Reference(表对象, 起始列, 起始行, 结束行)：框出 C1:C4 金额数字 和 A2:A4 区域名字
        bar_data = Reference(ws_region, min_col=3, min_row=1, max_row=region_end_row)
        bar_cats = Reference(ws_region, min_col=1, min_row=2, max_row=region_end_row)
        bar_chart.add_data(bar_data, titles_from_data=True)
        bar_chart.set_categories(bar_cats)
        bar_chart.x_axis.delete = False
        bar_chart.y_axis.delete = False
        bar_chart.dataLabels = DataLabelList()
        bar_chart.dataLabels.showVal = True
        bar_chart.dataLabels.showSerName = False
        bar_chart.dataLabels.showCatName = False
        bar_chart.dataLabels.showPercent = False
        bar_chart.dataLabels.showLegendKey = False
        bar_chart.width = 14
        bar_chart.height = 8
        ws_region.add_chart(bar_chart, "E2")   # 把柱状图摆在 E2 单元格左上角

        # 6. 在“按类别汇总”右边（F2位置）自动插一张饼图
        ws_cat = workbook["按类别汇总"]
        cat_end_row = 1 + len(by_category)
        pie_chart = PieChart()
        pie_chart.title = "各类费用支出占比"
        pie_data = Reference(ws_cat, min_col=3, min_row=1, max_row=cat_end_row)
        pie_cats = Reference(ws_cat, min_col=1, min_row=2, max_row=cat_end_row)
        pie_chart.add_data(pie_data, titles_from_data=True)
        pie_chart.set_categories(pie_cats)
        pie_chart.dataLabels = DataLabelList()
        pie_chart.dataLabels.showSerName = False
        pie_chart.dataLabels.showVal = False
        pie_chart.dataLabels.showCatName = False
        pie_chart.dataLabels.showLegendKey = False
        pie_chart.dataLabels.showPercent = True
        pie_chart.width = 14
        pie_chart.height = 9
        ws_cat.add_chart(pie_chart, "F2")

        # 7. 全表统一精装修（含昨天学的样式 + 今天新增的“合计行浅蓝加粗底色”）
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
        total_font = Font(name="微软雅黑", size=10, bold=True)
        body_font = Font(name="微软雅黑", size=10)
        thin_side = Side(style="thin", color="D9D9D9")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        for ws in workbook.worksheets:
            ws.freeze_panes = "A2"
            ws.row_dimensions[1].height = 24
            for row_idx in range(2, ws.max_row + 1):
                ws.row_dimensions[row_idx].height = 20

            for row in ws.iter_rows():
                is_total_row = (ws.cell(row=row[0].row, column=1).value == "合计")
                for cell in row:
                    cell.border = cell_border
                    if cell.row == 1:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        cell.font = total_font if is_total_row else body_font
                        if is_total_row:
                            cell.fill = total_fill   # 给“合计”整行铺上浅蓝底色并加粗
                        cell.alignment = Alignment(vertical="center")
                        header_text = str(ws.cell(row=1, column=cell.column).value or "")
                        if header_text == "占比":
                            cell.number_format = "0.0%"
                        elif "金额" in header_text:
                            cell.number_format = "#,##0"

            for col in ws.columns:
                max_width = 0
                col_letter = col[0].column_letter
                for cell in col:
                    text = str(cell.value or "")
                    # 如果格子里是 "=SUM(...)" 公式字符串，不按公式长度撑列宽，按常规数字宽度算
                    if text.startswith("="):
                        width = 10
                    else:
                        width = sum(2 if ord(ch) > 127 else 1 for ch in text)
                    max_width = max(max_width, width)
                ws.column_dimensions[col_letter].width = max(max_width + 4, 10)

    print("带图表与合计公式的报告已生成:", output_file.resolve())