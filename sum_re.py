import pandas as pd

def main():
    # 读取 ejyExport.xlsx 中所有 sheet 的任务预算使用求和
    print("读取 ejyExport.xlsx...")
    xls = pd.ExcelFile('D:/projectExport/ejyExport.xlsx')

    budget_sums = {}
    for sheet_name in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet_name)
        if '任务预算使用' in df.columns and '合同编号' in df.columns:
            # 只筛选当前合同的数据
            df_filtered = df[df['合同编号'] == sheet_name]
            total = df_filtered['任务预算使用'].sum()
            budget_sums[sheet_name] = total
            print(f"  {sheet_name}: {total:.2f} (原始: {len(df)} 行, 筛选后: {len(df_filtered)} 行)")

    print(f"\n共处理 {len(budget_sums)} 个合同")

    # 读取 25年专区.xlsx
    print("\n读取 25年专区.xlsx...")
    df_main = pd.read_excel('D:/projectExport/source_data/25年专区.xlsx')

    # 处理包含多个合同号的情况（用换行分隔）
    def get_budget_sum(contract_str):
        if pd.isna(contract_str):
            return None
        contracts = [c.strip() for c in str(contract_str).split('\n') if c.strip()]
        total = 0
        found = False
        for c in contracts:
            if c in budget_sums:
                total += budget_sums[c]
                found = True
        return total if found else None

    # 添加新列
    df_main['任务预算使用合计'] = df_main['合同号'].apply(get_budget_sum)

    # 保存
    output_file = 'D:/projectExport/source_data/25年专区_更新.xlsx'
    df_main.to_excel(output_file, index=False)
    print(f"\n已保存到: {output_file}")

    # 统计
    filled_count = df_main['任务预算使用合计'].notna().sum()
    print(f"成功匹配: {filled_count}/{len(df_main)} 行")


if __name__ == "__main__":
    main()
