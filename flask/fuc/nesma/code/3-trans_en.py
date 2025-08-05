import openpyxl
from googletrans import Translator
import re
import time

start_time = time.time()

# google的免费翻译需要梯子

template_workbook = openpyxl.load_workbook('../outputfile/template_result.xlsx')

def to_camel_case(text):
    words = text.split()
    camel_case_words = []
    for i, word in enumerate(words):
        if i == 0:
            camel_case_words.append(word.lower())
        else:
            if len(word) > 6:
                camel_case_words.append(word[:4].capitalize())
            else:
                camel_case_words.append(word.capitalize())
    return ''.join(camel_case_words)

def translate_and_format(text):
    matches = re.findall(r'<(.*?)>', text)
    for match in matches:
        translated_text = translator.translate(match, src='zh-CN', dest='en').text
        camel_case_text = to_camel_case(translated_text)
        text = text.replace(f'<{match}>', camel_case_text, 1)  # Replace only the first occurrence
    return text

translator = Translator()

# 遍历所有 sheet 页
for sheet_name in template_workbook.sheetnames:
    sheet = template_workbook[sheet_name]

    # 循环遍历工作表的所有单元格
    for row in sheet.iter_rows():
        for cell in row:
            cell_value = cell.value
            if cell_value:
                new_cell_value = translate_and_format(cell_value)
                if new_cell_value != cell_value:
                    cell.value = new_cell_value

template_workbook.save('../outputfile/final_nesma_en.xlsx')

print("属性翻译成英文处理成功。")

end_time = time.time()
run_time = end_time - start_time
print(f"运行时间: {run_time:.4f} 秒")