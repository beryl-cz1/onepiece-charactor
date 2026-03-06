from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.comments import Comment

# ===== Excel 配置 =====
excel_file = "1/人物出场话数东海篇.xlsx"
sheet_name = "东海篇"

start_row = 4          # 0001 -> 第 5 行
start_col = 4          # 909  -> 第 4 列
start_chapter = 1

# ===== 颜色定义 =====
COLORS = {
    "character": "FFF2CC",
    "image": "E2EFDA",
    "flashback": "F8CBAD",
    "silhouette": "D0CECE",
    "cover": "D9E1F2"
}

priority = ["character", "flashback", "silhouette", "image", "cover"]

files = {
    "character": "1/data/characters.txt",
    "image": "1/data/image.txt",
    "flashback": "1/data/flashback.txt",
    "silhouette": "1/data/silhouette.txt",
    "cover": "1/data/cover.txt"
}

# ===== 收集 (row, col) -> set(tags) =====
cell_tags = {}

for tag, filepath in files.items():
    with open(filepath, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue

            cid, rest = line.split(" ", 1)
            chapter_part = rest.split("：", 1)[1]
            chapters = chapter_part.split("，")

            row = start_row + int(cid)

            for ch in chapters:
                col = start_col + (int(ch) - start_chapter)
                cell_tags.setdefault((row, col), set()).add(tag)

# ===== 打开 Excel =====
wb = load_workbook(excel_file)
ws = wb[sheet_name]

# ===== 着色 + 注释 =====
for (row, col), tags in cell_tags.items():
    cell = ws.cell(row=row, column=col)

    # 主类型填充
    for p in priority:
        if p in tags:
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor=COLORS[p]
            )
            break

    # 多类型 → Comment
    if len(tags) > 1:
        cell.comment = Comment(
            "; ".join(sorted(tags)),
            "auto"
        )

wb.save(excel_file)
print("test sheet 着色完成 ✅")