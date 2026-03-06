import openpyxl
from openpyxl import Workbook


def convert_to_rmb_upper(num):
    units = ["元", "角", "分"]
    num_pinyin = ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"]
    higher_units = ["", "拾", "佰", "仟", "万", "拾", "佰", "仟", "亿", "拾", "佰", "仟"]

    num_str = "{:.2f}".format(float(num))
    integer_part, decimal_part = num_str.split('.')
    integer_part = int(integer_part)

    result = []

    if integer_part == 0:
        result.append(num_pinyin[0])
    else:
        integer_str = str(integer_part)
        length = len(integer_str)
        zero_count = 0

        for i in range(length):
            n = int(integer_str[i])
            if n == 0:
                zero_count += 1
            else:
                if zero_count > 0:
                    result.append(num_pinyin[0])
                    zero_count = 0
                result.append(num_pinyin[n] + higher_units[length - i - 1])

    result.append(units[0])

    if decimal_part == '00':
        result.append('整')
    else:
        jiao = int(decimal_part[0])
        fen = int(decimal_part[1])
        if jiao > 0:
            result.append(num_pinyin[jiao] + units[1])
        if fen > 0:
            result.append(num_pinyin[fen] + units[2])

    return ''.join(result)


def create_sample_excel(filename="示例金额.xlsx"):
    """创建一个示例Excel表格，包含金额数据"""
    wb = Workbook()
    ws = wb.active
    ws.title = "金额转换"

    ws.append(["金额（数字）", "金额（大写）"])

    sample_amounts = [1234.56, 100.00, 9999.99, 0.50, 10000.00, 88888.88]
    for amount in sample_amounts:
        rmb_upper = convert_to_rmb_upper(amount)
        ws.append([amount, rmb_upper])

    wb.save(filename)
    print(f"示例Excel表格已创建：{filename}")
    return filename


def open_and_process_excel(filename):
    """打开Excel表格，对数字金额列进行大写转换并保存"""
    try:
        wb = openpyxl.load_workbook(filename)
    except FileNotFoundError:
        print(f"文件未找到：{filename}")
        return

    ws = wb.active
    print(f"\n已打开文件：{filename}")
    print(f"工作表名称：{ws.title}")
    print(f"数据行数：{ws.max_row}，列数：{ws.max_column}")
    print("\n表格内容：")

    for row in ws.iter_rows(values_only=True):
        print(row)

    wb.close()


if __name__ == "__main__":
    sample_file = create_sample_excel()
    open_and_process_excel(sample_file)
