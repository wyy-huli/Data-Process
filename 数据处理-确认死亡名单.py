from openpyxl import load_workbook

#
def process_excel_file(file_path, source_sheet_name, check_column, target_sheet_name="处理结果"):
    """
    完整处理流程：读取源Sheet数据，处理后写入到同一文件的新Sheet

    参数:
    file_path: Excel文件路径
    source_sheet_name: 源Sheet名称
    check_column: 需要检查的列字母
    target_sheet_name: 目标Sheet名称，默认为"处理结果"
    """
    try:
        # 1. 读取数据并构建字典
        def read_and_build_dict():
            wb = load_workbook(file_path)

            if source_sheet_name not in wb.sheetnames:
                print(f"错误: Sheet '{source_sheet_name}' 不存在!")
                print(f"可用的Sheet: {wb.sheetnames}")
                return None, None

            sheet = wb[source_sheet_name]
            all_data = []
            for row in sheet.iter_rows(values_only=True):
                all_data.append(row)

            if not all_data:
                print("警告: Sheet中没有数据!")
                return None, None

            result_dict = {}
            check_col_index = ord(check_column.upper()) - ord('A')

            for i, row in enumerate(all_data[1:], start=2):
                if len(row) <= max(1, check_col_index):
                    continue

                if row[check_col_index] is not None and str(row[check_col_index]).strip():
                    key = row[1]
                    tmp=row[check_col_index]
                    value = [row[0],tmp[:4] ]
                    result_dict[key] = value

            print(f"从 {source_sheet_name} 读取完成，共构建 {len(result_dict)} 个键值对")
            return wb, result_dict

        # 2. 写入数据到新Sheet
        def write_to_new_sheet(wb, data_dict):
            if target_sheet_name in wb.sheetnames:
                wb.remove(wb[target_sheet_name])
                print(f"已删除已存在的Sheet: {target_sheet_name}")

            new_sheet = wb.create_sheet(target_sheet_name)
            new_sheet['A1'] = "姓名"
            new_sheet['B1'] = "身份证号码"
            new_sheet['C1'] = "死亡年份"

            row_index = 2
            for key, value_list in data_dict.items():
                if len(value_list) >= 2:
                    new_sheet[f'A{row_index}'] = value_list[0]
                    new_sheet[f'B{row_index}'] = key
                    new_sheet[f'C{row_index}'] = value_list[1]
                    row_index += 1

            wb.save(file_path)
            print(f"数据已成功写入到 {target_sheet_name} Sheet中")
            print(f"共写入 {len(data_dict)} 行数据")

        # 执行完整流程
        wb, data_dict = read_and_build_dict()
        if wb and data_dict:
            write_to_new_sheet(wb, data_dict)
        else:
            print("处理失败")

    except Exception as e:
        print(f"处理Excel文件时出错: {e}")


# 使用示例
if __name__ == "__main__":
    # 指定文件参数
    file_path = "D:\PycharmProjects\数据处理工作\公安排查名单.xlsx"  # 替换为您的Excel文件路径
    source_sheet = "总表"  # 替换为源Sheet名称
    check_column = "D"  # 替换为检查列字母
    target_sheet = "死亡名单和领取"  # 目标Sheet名称

    # 执行完整处理流程
    process_excel_file(file_path, source_sheet, check_column, target_sheet)