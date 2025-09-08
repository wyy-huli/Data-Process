from openpyxl import load_workbook


def compare_columns_and_write_results(file_path, sheet_name):
    """
    对比Excel表中指定Sheet的C列和D列值，生成字典，并将结果写入E列

    参数:
    file_path: Excel文件路径
    sheet_name: 要处理的Sheet名称
    """
    try:
        # 加载工作簿
        wb = load_workbook(file_path)

        # 检查Sheet是否存在
        if sheet_name not in wb.sheetnames:
            print(f"错误: Sheet '{sheet_name}' 不存在!")
            print(f"可用的Sheet: {wb.sheetnames}")
            return False

        # 获取指定的Sheet
        sheet = wb[sheet_name]

        # 创建结果字典
        result_dict = {}

        # 从第二行开始处理(假设第一行是标题)
        for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            # 确保行有足够的列
            if len(row) < 4:  # 至少需要B、C、D列
                print(f"警告: 第{row_idx}行数据列数不足，跳过")
                continue

            # 获取B、C、D列的值
            b_value = row[1]  # B列是第二列，索引为1
            c_value = row[2]  # C列是第三列，索引为2
            d_value = row[3]  # D列是第四列，索引为3

            # 检查B列值是否为空
            if b_value is None:
                print(f"警告: 第{row_idx}行B列值为空，跳过")
                continue

            # 检查C列和D列值是否为数字
            try:
                c_num = float(c_value) if c_value is not None else 0
                d_num = float(d_value) if d_value is not None else 0
            except (ValueError, TypeError):
                print(f"警告: 第{row_idx}行C列或D列值不是有效数字，跳过")
                continue

            # 根据比较结果设置字典值
            if d_num > c_num:
                result_dict[b_value] = "否"
            else:
                result_dict[b_value] = "待定"

        print(f"处理完成，共生成 {len(result_dict)} 个键值对")

        # 将结果写入E列
        # 先添加列标题
        if sheet.max_column < 5:  # 如果E列不存在
            sheet.cell(row=1, column=5, value="是否符合预期")
        else:
            # 检查E列第一行是否有标题，如果没有则添加
            if sheet.cell(row=1, column=5).value is None:
                sheet.cell(row=1, column=5, value="是否符合预期")

        # 从第二行开始写入结果
        updated_count = 0
        for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            # 确保行有足够的列
            if len(row) < 1:  # 至少需要B列
                continue

            # 获取B列的值
            b_value = row[1] if len(row) > 1 else None

            # 如果B列值在结果字典中，写入E列
            if b_value is not None and b_value in result_dict:
                sheet.cell(row=row_idx, column=5, value=result_dict[b_value])
                updated_count += 1

        # 保存工作簿
        wb.save(file_path)
        print(f"已将结果写入E列，共更新{updated_count}行")
        return True

    except Exception as e:
        print(f"处理Excel文件时出错: {e}")
        return False


# 使用示例
if __name__ == "__main__":
    # 指定Excel文件路径和Sheet名称
    excel_file = "D:\PycharmProjects\数据处理工作\公安排查名单.xlsx"  # 替换为您的Excel文件路径
    sheet_name = "死亡名单和领取"  # 替换为您的Sheet名称

    # 对比列值并写入结果
    success = compare_columns_and_write_results(excel_file, sheet_name)

    if success:
        print("处理成功完成!")
    else:
        print("处理失败!")