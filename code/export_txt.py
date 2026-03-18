from openpyxl import load_workbook

# ===== 配置 =====
excel_path = "../人物出场话数-总.xlsx"
output_txt = "../result.txt"
 
#VALID_THEME = {2, 5, 7}
VALID_COLORS = {
    "FFFFF2CC",  
    "FFF8CBAD", 
    "FFD0CECE", 
    "FFE2EFDA", 
}

#正文#fff2cc FFFFF2CC			回忆#f8cbad	FFF8CBAD		阴影#d0cece	FFD0CECE		画像#e2efda	FFE2EFDA		封面#d9e1f2	FFD9E1F2		声音#F5C9FA	FFF5C9FA	


# ===== 读取 Excel =====
wb = load_workbook(excel_path)
ws = wb["明细表"]

# cell = ws.cell(row=12, column=63) 
# fill = cell.fill
# color = fill.start_color.rgb
# print(f"单元格 {cell.coordinate} 的填充颜色: {color}")

# headers = [cell.value for cell in ws[4]]
# for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
#     for idx in range(3, len(headers)):
#         cell = row[idx]
#         fill = cell.fill
        
#         if fill and fill.fill_type == "solid":
#             sc = fill.start_color
            
#             if sc.type == "theme":
#                 print(cell.coordinate)

# 表头在第 4 行
headers = [cell.value for cell in ws[4]]

with open(output_txt, "w", encoding="utf-8") as f:

    # 从第 5 行开始遍历到最后一行
    for row in ws.iter_rows(min_row=5, max_row=ws.max_row):

        num = row[0].value
        cnname = row[1].value
        enname = row[2].value

        # 编号或名字为空，直接跳过（防止空行）
        if not num or not cnname:
            continue

        matched_columns = []

        # 从第 4 列开始（下标 3）
        for idx in range(3, len(headers)):
            cell = row[idx]
            header_name = headers[idx]
            
            fill = cell.fill
            color = fill.start_color.rgb

            if color in VALID_COLORS:
                matched_columns.append(str(header_name))

            # sc = cell.fill.start_color

            # if sc.type == "theme" and sc.theme in VALID_THEME:
            #     matched_columns.append(str(header_name))

        # 👉 只有匹配到才写
        if matched_columns:
            f.write(f"{num} {cnname} {enname}：" + "，".join(matched_columns) + "\n")

print("完成，结果已写入", output_txt)