from openpyxl import load_workbook
from pypinyin import lazy_pinyin
import time

start_time = time.time()

def translate_chinese_to_custom_pinyin(text):
    pinyin_list = lazy_pinyin(text)
    custom_pinyin = pinyin_list[0].lower() + ''.join(word.capitalize() for word in pinyin_list[1:])
    return custom_pinyin


def process_cell_value(cell_value):
    parts = cell_value.split('<')
    translated_parts = []
    for part in parts:
        if '>' in part:
            chinese_text = part.split('>', 1)[0]
            custom_pinyin = translate_chinese_to_custom_pinyin(chinese_text)

            # Limit the length of custom_pinyin to 15 characters
            if len(custom_pinyin) > 15:
                custom_pinyin = custom_pinyin[:15]

            translated_parts.append(custom_pinyin)
            translated_parts.append(part.split('>', 1)[-1])
        else:
            translated_parts.append(part)
    return ''.join(translated_parts)


def process_excel(input_file, output_file):
    workbook = load_workbook(input_file)
    sheet = workbook.active

    for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row, min_col=1, max_col=sheet.max_column):
        for cell in row:
            if isinstance(cell.value, str) and '<' in cell.value and '>' in cell.value:
                cell.value = process_cell_value(cell.value)

    workbook.save(output_file)

if __name__ == "__main__":
    input_excel_file = "../outputfile/template_result.xlsx"
    output_excel_file = "../outputfile/final_nesma_py.xlsx"
    process_excel(input_excel_file, output_excel_file)

end_time = time.time()
run_time = end_time - start_time
print(f"运行时间: {run_time:.4f} 秒")