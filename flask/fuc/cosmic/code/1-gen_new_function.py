import openpyxl
import random
import re
from openpyxl.styles import Font
import os
import time

start_time = time.time()

new_filename = 'new_function.xlsx'

# 打开Excel文件
# 获取当前脚本所在目录的绝对路径
script_dir = os.path.dirname(os.path.abspath(__file__))

# 1. 修正function.xlsx路径（正确路径：fuc/cosmic/sourcefile/function.xlsx）
# 从code目录向上一级到cosmic，再进入sourcefile
function_path = os.path.join(script_dir, "..", "sourcefile", "function.xlsx")
workbook = openpyxl.load_workbook(os.path.normpath(function_path))
print("1" + os.path.normpath(function_path))
# 2. 修正property.xlsx路径（同目录）
property_path = os.path.join(script_dir, "..", "sourcefile", "property.xlsx")
property_workbook = openpyxl.load_workbook(os.path.normpath(property_path))

# 3. 修正suffix.xlsx路径（原路径错误，应为fuc/cosmic/sourcefile/suffix.xlsx）
suffix_path = os.path.join(script_dir, "..", "sourcefile", "suffix.xlsx")
suffix_workbook = openpyxl.load_workbook(os.path.normpath(suffix_path))

# 选择工作表
sheet = workbook['Sheet1']  # 替换成你的工作表名

# 获取工作表的行数
num_rows = sheet.max_row

# 指定分隔符
delimiter = ';'  # 分隔符是分号

# 正则表达式匹配数字
# number_pattern = re.compile(r'\d+')

number_pattern = re.compile(r'-(\d+)')  # 用于匹配A列中的减号后的数字

# 循环截取单元格中的数字并处理F列的值
for cell_row in range(2, num_rows + 1):  # 从第2行到最大行数
    a_cell_column = 1  # 列A对应的列号为1
    e_cell_column = 5  # 列E对应的列号为5
    f_cell_column = 6  # 列F对应的列号为6

    # 获取指定单元格的值
    a_cell_value = sheet.cell(row=cell_row, column=a_cell_column).value
    e_cell_value = sheet.cell(row=cell_row, column=e_cell_column).value
    f_cell_value = sheet.cell(row=cell_row, column=f_cell_column).value

    # 从A单元格中提取数字
    match = number_pattern.search(a_cell_value)
    if match:
        a_number = int(match.group(1))
    else:
        a_number = 0

    # 计算F列中的元素个数
    f_elements = f_cell_value.split(delimiter) if f_cell_value else []

    # 计算差值
    diff = a_number - len(f_elements)

    # 如果差值大于0，从property.xlsx中随机取不重复的元素
    if diff > 0:
        property_sheet = property_workbook.active
        property_data = [cell.value for cell in property_sheet['A'][1:]]

        # 从property_data中移除已经存在于F列的元素
        property_data = [item for item in property_data if item not in f_elements]

        # 确保随机取的元素不重复
        selected_values = random.sample(property_data, min(diff, len(property_data)))

        # 将随机取的元素添加到F列中的元素后面
        f_elements.extend(selected_values)

        # 更新F列的值
        f_cell = sheet.cell(row=cell_row, column=f_cell_column)
        f_cell.value = delimiter.join(f_elements)

    # 判断E列的单元格是否有内容
    # if e_cell_value is None or e_cell_value.strip() == "":
    #     # 从suffix.xls中随机取一个后缀，确保不与已存在的E列值重复
    #     suffix_sheet = suffix_workbook.active
    #     suffix_data = [cell.value for cell in suffix_sheet['A'][1:]]
    #     existing_e_values = [sheet.cell(row=i, column=e_cell_column).value for i in range(2, cell_row)]
    #
    #     available_suffixes = list(set(suffix_data) - set(existing_e_values))
    #     if available_suffixes:
    #         selected_suffix = random.choice(available_suffixes)
    #         e_cell = sheet.cell(row=cell_row, column=e_cell_column)
    #         e_cell.value = selected_suffix

    for cell_row in range(2, num_rows + 1):
        e_cell_column = 5  # 列E对应的列号为5

        e_cell_value = sheet.cell(row=cell_row, column=e_cell_column).value

        if e_cell_value is None or e_cell_value.strip() == "":
            suffix_sheet = suffix_workbook.active
            suffix_data = [cell.value for cell in suffix_sheet['A'][1:]]

            selected_suffix = random.choice(suffix_data)
            e_cell = sheet.cell(row=cell_row, column=e_cell_column)
            e_cell.value = selected_suffix

# 创建一个字体对象
font = Font(name='微软雅黑', size=10)

# 循环遍历所有单元格，并设置字体
for row in sheet.iter_rows():
    for cell in row:
        cell.font = font

# 保存修改后的Excel文件

savepath = os.path.join(script_dir, "..", "outputfile", "new_function.xlsx")
workbook.save(savepath)
print("成功生成功能文件->" + new_filename + ".")

end_time = time.time()
run_time = end_time - start_time
print(f"运行时间: {run_time:.4f} 秒")