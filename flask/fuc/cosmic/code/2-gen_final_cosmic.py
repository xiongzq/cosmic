import copy
import re
import openpyxl
from openpyxl.utils import get_column_letter
import time
import os
start_time = time.time()

script_dir = os.path.dirname(os.path.abspath(__file__))

function_path = os.path.join(script_dir, "..", "outputfile", "new_function.xlsx")
new_function_workbook = openpyxl.load_workbook(os.path.normpath(function_path))

new_function_sheet = new_function_workbook.active

# 打开 template.xlsx 文件
# template_workbook = openpyxl.load_workbook('../sourcefile/template.xlsx')

# print(template_workbook.sheetnames)

# 创建新的 Excel 文件,创建一个新的sheet页名字为"Merge"
output_workbook = openpyxl.Workbook()
merge_sheet = output_workbook.create_sheet("Merge")

si = 0
pattern = r'\d+'

# 遍历 new_function.xlsx 中的 A 列数据
for row in new_function_sheet.iter_rows(min_row=2, values_only=True):
    function_path2 = os.path.join(script_dir, "..", "sourcefile", "template.xlsx")
    template_workbook = openpyxl.load_workbook(os.path.normpath(function_path2))

    new_function_template_name = row[0]

    # print(new_function_template_name)

    # 获取new_function工作表中的数据
    data = []

    data.append(row)

    # 如果 template.xlsx 中有相同的工作表名
    if new_function_template_name in template_workbook.sheetnames:
        # print(new_function_template_name)

        template_sheet = template_workbook[new_function_template_name]

        ###################################################################

        for row_data in data:
            sheet_name = row_data[0]

            # if sheet_name in template_workbook.sheetnames:
            #     template_sheet = template_workbook[sheet_name]

            # 获取要替换的占位符列号
            module_column = 2  # 第二列，对应的列号为2
            description_column = 3  # 第三列，对应的列号为3
            subject_column = 4  # 第四列，对应的列号为4
            suffix_column = 5  # 第五列，对应的列号为5
            properties_column = 6  # 第六列，对应的列号为6

            # 获取要替换的值
            module_value = row_data[1]
            description_value = row_data[2]
            subject_value = row_data[3]
            suffix_value = row_data[4]
            properties_value = row_data[5]

            # 解析属性和值
            properties = properties_value.split(';')

            # 遍历template中的每一行
            for row_index, template_row in enumerate(template_sheet.iter_rows(values_only=True), start=1):
                # 复制新的一行
                new_row = list(template_row)

                # 替换属性占位符
                for index, prop in enumerate(properties, start=1):
                    placeholder = f"{{属性{index}}}"
                    new_value = prop.strip()
                    new_row = [cell.replace(placeholder, new_value) if isinstance(cell, str) else cell for cell in
                               new_row]

                # 替换其他占位符
                new_row = [cell.replace("{模块}", module_value)
                               .replace("{主语描述}", description_value)
                               .replace("{主语}", subject_value)
                               .replace("{主语后缀}", suffix_value)
                           if isinstance(cell, str) else cell
                           for cell in new_row]

                # 更新template中的对应行
                for column_index, value in enumerate(new_row, start=1):
                    template_sheet.cell(row=row_index, column=column_index, value=value)

        #####################################################################3

    #   获取单元格样式
        wm = list(template_sheet.merged_cells)

        if len(wm) > 0:
            for i in range(0, len(wm)):
                cell2 = str(wm[i]).replace('(<CellRange ', '').replace('>,)', '')
                mcell = re.sub(pattern, lambda x: str(int(x.group()) + si), cell2)
                merge_sheet.merge_cells(mcell)
                # print(cell2 + " -> " + mcell)

        for i, row in enumerate(template_sheet.iter_rows()):
            merge_sheet.row_dimensions[si + 1].height = template_sheet.row_dimensions[i + 1].height
            for j, cell in enumerate(row):
                merge_sheet.column_dimensions[get_column_letter(j + 1)].width = template_sheet.column_dimensions[
                    get_column_letter(j + 1)].width
                merge_sheet.cell(row=si + 1, column=j + 1, value=cell.value)

                # 设置单元格格式
                source_cell = template_sheet.cell(i + 1, j + 1)
                target_cell = merge_sheet.cell(si + 1, j + 1)
                target_cell.fill = copy.copy(source_cell.fill)

                if source_cell.has_style:
                    target_cell._style = copy.copy(source_cell._style)
                    target_cell.font = copy.copy(source_cell.font)
                    target_cell.border = copy.copy(source_cell.border)
                    target_cell.fill = copy.copy(source_cell.fill)
                    target_cell.number_format = copy.copy(source_cell.number_format)
                    target_cell.protection = copy.copy(source_cell.protection)
                    target_cell.alignment = copy.copy(source_cell.alignment)

            si = si + 1
            template_workbook.close()

if 'Sheet' in output_workbook.sheetnames:
    del output_workbook['Sheet']

output_workbook.save('fuc/cosmic/outputfile/final_cosmic.xlsx')

print("模板文件替换成功。")

end_time = time.time()
run_time = end_time - start_time
print(f"运行时间: {run_time:.4f} 秒")