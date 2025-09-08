from openpyxl import load_workbook


def optimized_process_death_list_and_update(file_path):
    """
    优化版本：预先加载年度数据到内存中
    """
    try:
        # 加载工作簿
        wb = load_workbook(file_path)

        # 检查必要的Sheet是否存在
        required_sheets = ["死亡名单和领取"] + [str(year) for year in range(2017, 2026)]
        for sheet in required_sheets:
            if sheet not in wb.sheetnames:
                print(f"错误: Sheet '{sheet}' 不存在!")
                print(f"可用的Sheet: {wb.sheetnames}")
                return False

        # 预先加载所有年度Sheet的数据到集合中
        year_data = {}
        for year in range(2017, 2026):
            year_sheet = wb[str(year)]
            year_set = set()

            for row in year_sheet.iter_rows(values_only=True):
                for cell in row:
                    if cell is not None:
                        year_set.add(str(cell).strip())

            year_data[year] = year_set
            print(f"已加载 {year} 年数据，共 {len(year_set)} 个唯一值")

        # 获取死亡名单Sheet
        death_sheet = wb["死亡名单和领取"]

        # 读取死亡名单Sheet的第二列值作为key
        keys_to_check = []
        key_row_map = {}  # 记录key对应的行号

        for row_idx, row in enumerate(death_sheet.iter_rows(min_row=2, values_only=True), start=2):
            if len(row) >= 2 and row[1] is not None:  # 第二列不为空
                key = str(row[1]).strip()
                if key:  # 确保key不为空字符串
                    keys_to_check.append(key)
                    key_row_map[key] = row_idx

        print(f"从死亡名单Sheet中找到 {len(keys_to_check)} 个有效键")

        # 检查每个key在各个年度Sheet中的存在情况
        updated_count = 0
        for key in keys_to_check:
            latest_year = None

            # 从最新年份开始检查(2025到2018)
            for year in range(2025, 2016, -1):
                if key in year_data[year]:
                    latest_year = year
                    break

            # 如果找到最新年份，写入第四列
            if latest_year is not None:
                row_idx = key_row_map[key]
                death_sheet.cell(row=row_idx, column=4, value=latest_year)
                updated_count += 1

        # 保存工作簿
        wb.save(file_path)
        print(f"处理完成，共更新了 {updated_count} 行数据")
        return True

    except Exception as e:
        print(f"处理Excel文件时出错: {e}")
        return False


# 使用优化版本
if __name__ == "__main__":
    excel_file = "D:\PycharmProjects\数据处理工作\公安排查名单.xlsx"  # 替换为您的Excel文件路径
    success = optimized_process_death_list_and_update(excel_file)

    if success:
        print("处理成功完成!")
    else:
        print("处理失败!")