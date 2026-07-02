import pandas as pd

def main():
    input_file = 'D:/projectExport/ejyExport.xlsx'
    output_file = 'D:/projectExport/ejyExport_filtered.xlsx'

    print(f"读取 {input_file}...")
    xls = pd.ExcelFile(input_file)

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name)
            original_count = len(df)

            # 筛选只属于当前合同的数据
            if '合同编号' in df.columns:
                df_filtered = df[df['合同编号'] == sheet_name]
            else:
                df_filtered = df

            filtered_count = len(df_filtered)
            df_filtered.to_excel(writer, sheet_name=sheet_name, index=False)

            if original_count != filtered_count:
                print(f"  {sheet_name}: {original_count} -> {filtered_count} 行")

    print(f"\n已保存到: {output_file}")


if __name__ == "__main__":
    main()
