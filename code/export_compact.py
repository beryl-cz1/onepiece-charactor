import os
from openpyxl import load_workbook

input_file = "../result.txt"
output_file = "../result_compact.txt"

excel_file = "../人物出场话数-总.xlsx"
sheet_name = "人物-话数"
write_col = 4   # 第 4 列（D）

def compress_numbers(nums):
    nums = sorted(nums)
    ranges = []
    start = prev = nums[0]

    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append((start, prev))
            start = prev = n
    ranges.append((start, prev))

    result = []
    for s, e in ranges:
        if s == e:
            result.append(str(s))
        else:
            result.append(f"{s}-{e}")
    return "，".join(result)

# ===== 打开 Excel =====
wb = load_workbook(excel_file)
ws = wb[sheet_name]

with open(input_file, encoding="utf-8") as fin, \
     open(output_file, "w", encoding="utf-8") as fout:

    for line in fin:
        line = line.strip()
        if not line or "：" not in line:
            fout.write(line + "\n")
            continue

        left, right = line.split("：", 1)

        # 解析编号（支持 "0001 名字" 或仅 "0001"）
        parts = left.split(" ", 1)
        cid = parts[0]

        chapters = [int(x) for x in right.split("，") if x.isdigit()]
        if not chapters:
            fout.write(line + "\n")
            continue

        compact = compress_numbers(chapters)

        # ===== 写 txt =====
        fout.write(f"{left}：{compact}\n")

        # ===== 写 Excel =====
        row = 2 + int(cid)   # 0001 -> 第 3 行
        ws.cell(row=row, column=write_col).value = compact

# ===== 保存 Excel =====
wb.save(excel_file)

print("完成 ✅ 已生成压缩后 txt，并同步写入 Excel test sheet")