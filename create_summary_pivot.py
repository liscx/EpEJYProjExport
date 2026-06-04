import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


def main():
    master_file = "ejyExport.xlsx"
    summary_file = "数据透视表总表.xlsx"

    if not __import__('os').path.exists(master_file):
        print(f"文件 {master_file} 不存在")
        return

    wb = load_workbook(master_file)
    sheet_names = wb.sheetnames

    # 筛选出数据透视表sheet（同时识别"-数据透视"和被截断的"-数据透"）
    pivot_sheets = [s for s in sheet_names if s.endswith('-数据透视') or s.endswith('-数据透')]
    print(f"共找到 {len(pivot_sheets)} 个数据透视表")

    # 收集所有项目的数据
    summary_data = []

    for pivot_sheet_name in pivot_sheets:
        # 项目名称去掉后缀（兼容"-数据透视"和"-数据透"）
        if pivot_sheet_name.endswith('-数据透视'):
            project_name = pivot_sheet_name[:-5]
        else:
            project_name = pivot_sheet_name[:-3]

        try:
            df = pd.read_excel(master_file, sheet_name=pivot_sheet_name, header=None)

            if df.empty:
                print(f"  {project_name}: 数据为空，跳过")
                continue

            # 找到"总计"列的索引（最后一列）
            # 第一行是表头，第二行是列名
            headers = df.iloc[1].tolist()
            total_col_idx = None
            for idx, h in enumerate(headers):
                if h == '总计':
                    total_col_idx = idx
                    break

            if total_col_idx is None:
                print(f"  {project_name}: 未找到'总计'列，跳过")
                continue

            # 读取各任务类型的值（从第三行开始）
            dev_value = 0      # 代码编写
            test_value = 0     # 测试
            deliver_value = 0  # 空白 + 视觉设计
            total_value = 0    # 总计

            for r_idx in range(2, len(df)):
                task_type = df.iloc[r_idx, 0]  # 第一列是任务类型
                value = df.iloc[r_idx, total_col_idx]

                if pd.isna(task_type):
                    continue

                task_type = str(task_type).strip()
                value = float(value) if pd.notna(value) else 0

                if task_type == '代码编写':
                    dev_value = value
                elif task_type == '测试':
                    test_value = value
                elif task_type == '(空白)' or task_type == '视觉设计':
                    deliver_value += value
                elif task_type == '总计':
                    total_value = value

            summary_data.append({
                '项目名称': project_name,
                '开发': dev_value,
                '测试': test_value,
                '交付': deliver_value,
                '汇总': total_value
            })

            print(f"  {project_name}: 开发={dev_value}, 测试={test_value}, 交付={deliver_value}, 汇总={total_value}")

        except Exception as e:
            print(f"  {project_name}: 处理失败 - {e}")

    # 创建汇总表
    if not summary_data:
        print("没有数据可生成汇总表")
        return

    # 创建新的工作簿
    new_wb = Workbook()
    ws = new_wb.active
    ws.title = "数据透视表总表"

    # 定义样式
    header_font = Font(bold=True, size=12)
    header_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
    header_alignment = Alignment(horizontal='center', vertical='center')
    cell_alignment = Alignment(horizontal='right', vertical='center')
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # 写入标题行
    headers = ['项目名称', '开发', '测试', '交付', '汇总']
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # 写入数据
    for row_idx, data in enumerate(summary_data, 2):
        for col_idx, header in enumerate(headers, 1):
            value = data[header]
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if col_idx == 1:
                cell.alignment = Alignment(horizontal='left', vertical='center')
            else:
                cell.alignment = cell_alignment
                # 设置数字格式，保留2位小数
                cell.number_format = '#,##0.00'

    # 添加合计行
    total_row = len(summary_data) + 2
    ws.cell(row=total_row, column=1, value='合计').font = Font(bold=True)
    ws.cell(row=total_row, column=1).border = thin_border

    for col_idx in range(2, 6):
        col_letter = chr(64 + col_idx)
        formula = f'=SUM({col_letter}2:{col_letter}{total_row-1})'
        cell = ws.cell(row=total_row, column=col_idx, value=formula)
        cell.font = Font(bold=True)
        cell.border = thin_border
        cell.alignment = cell_alignment
        cell.number_format = '#,##0.00'

    # 设置列宽
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 15

    # 保存文件
    new_wb.save(summary_file)
    print(f"\n汇总表已生成: {summary_file}")
    print(f"共 {len(summary_data)} 个项目")

    # 与 projList 比对，找出未能生成的项目
    check_missing_projects(summary_data)


def check_missing_projects(summary_data):
    """与 projList 比对，找出未能生成的项目"""
    import os

    proj_list_file = "projList.xlsx"
    if not os.path.exists(proj_list_file):
        print(f"文件 {proj_list_file} 不存在，跳过比对")
        return

    # 读取 projList 中的项目
    df_proj = pd.read_excel(proj_list_file)
    proj_list = [str(name).strip() for name in df_proj.iloc[:, 0].tolist() if pd.notna(name)]

    # 获取已生成的项目名称（截断为31字符，与 sheet 名称一致）
    generated_projects = set()
    for item in summary_data:
        name = item['项目名称']
        # 截断为31字符，与 auto_search.py 中的逻辑一致
        generated_projects.add(name[:31])

    # 找出缺失的项目和被截断的项目
    missing_projects = []
    truncated_projects = []

    for proj in proj_list:
        # 截断为31字符进行比对
        truncated_name = proj[:31]
        if truncated_name not in generated_projects:
            # 进一步检查是否有部分匹配（处理截断问题）
            found = False
            for generated in generated_projects:
                if proj.startswith(generated) or generated.startswith(proj):
                    found = True
                    break
            if not found:
                missing_projects.append(proj)
            else:
                # 匹配到了，但名称被截断
                if len(proj) > 31:
                    truncated_projects.append(proj)
        else:
            # 匹配到了，但名称被截断
            if len(proj) > 31:
                truncated_projects.append(proj)

    # 记录到日志文件
    log_file = os.path.join(os.getcwd(), "logs.txt")

    if missing_projects:
        print(f"\n未能生成数据透视表的项目 ({len(missing_projects)} 个):")
        for proj in missing_projects:
            print(f"  - {proj}")

        with open(log_file, 'a', encoding='utf-8') as f:
            f.write(f"\n未能生成数据透视表的项目 ({len(missing_projects)} 个):\n")
            for proj in missing_projects:
                f.write(f"- {proj}\n")
        print(f"已记录到: {log_file}")
    else:
        print("\n所有项目都已生成数据透视表")

    if truncated_projects:
        print(f"\n因名称超过31字符被截断的项目 ({len(truncated_projects)} 个):")
        for proj in truncated_projects:
            print(f"  - {proj}")
            print(f"    截断后: {proj[:31]}")

        with open(log_file, 'a', encoding='utf-8') as f:
            f.write(f"\n因名称超过31字符被截断的项目 ({len(truncated_projects)} 个):\n")
            for proj in truncated_projects:
                f.write(f"- {proj}\n")
                f.write(f"  截断后: {proj[:31]}\n")
        print(f"已记录到: {log_file}")


if __name__ == "__main__":
    main()
