from collections import defaultdict
from openpyxl import load_workbook
import re

# ===== 文件路径 =====
input_file = "1/onepiece_characters_raw.txt"
# character_list_file = "vivre_cards.txt"

out_main = "1/data/characters.txt"
out_cover = "1/data/cover.txt"
out_image = "1/data/image.txt"
out_flashback = "1/data/flashback.txt"
out_silhouette = "1/data/silhouette.txt"

out_main_extra = "1/data/characters_extra.txt"
out_cover_extra = "1/data/cover_extra.txt"
out_image_extra = "1/data/image_extra.txt"
out_flashback_extra = "1/data/flashback_extra.txt"
out_silhouette_extra = "1/data/silhouette_extra.txt"

# # ===== 读取人物总表 =====
# # name -> id
name_to_id = {}

excel_path = "1/人物出场话数东海篇.xlsx"
sheet_name = "人物-话数东海篇"

wb = load_workbook(excel_path, data_only=True)
ws = wb[sheet_name]

# 从第 3 行开始
for row in ws.iter_rows(min_row=3):
    cid = row[0].value      # 第 1 列：编号
    name = row[2].value     # 第 4 列：英文名称

    if cid and name:
        name = str(name).strip()
        cid = str(cid).strip()
        name_to_id[name] = cid

# ===== 数据结构 =====
characters = defaultdict(set)
cover = defaultdict(set)
image = defaultdict(set)
flashback = defaultdict(set)
silhouette = defaultdict(set)

characters_extra = defaultdict(set)
cover_extra = defaultdict(set)
image_extra = defaultdict(set)
flashback_extra = defaultdict(set)
silhouette_extra = defaultdict(set)

current_chapter = None

with open(input_file, "r", encoding="utf-8") as f:
    for line in f:
        line = line.strip()
        if not line:
            continue

        # 章节号
        if line.isdigit():
            current_chapter = line
            continue

        if current_chapter is None:
            continue

        # 拆括号
        if "(" in line and ")" in line:
            name = line[:line.index("(")].strip()
            tag_str = line[line.index("(")+1:line.index(")")]
            tags = [t.strip() for t in re.split(r"[;,]", tag_str) if t.strip()]
        else:
            name = line
            tags = []

        is_whitelist = name in name_to_id

        # 选择写入目标
        def add(target, target_extra):
            if is_whitelist:
                target[name].add(current_chapter)
            else:
                target_extra[name].add(current_chapter)

        if not tags:
            add(characters, characters_extra)
        else:
            for tag in tags:
                if tag == "cover":
                    add(cover, cover_extra)
                elif tag == "image":
                    add(image, image_extra)
                elif tag == "flashback":
                    add(flashback, flashback_extra)
                elif tag == "silhouette":
                    add(silhouette, silhouette_extra)
                else:
                    add(characters, characters_extra)

# ===== 写文件 =====
def write_file(filename, data):
    with open(filename, "w", encoding="utf-8") as f:
        for name in sorted(data, key=lambda x: name_to_id[x]):
            cid = name_to_id[name]
            chapters = "，".join(sorted(data[name], key=int))
            f.write(f"{cid} {name}：{chapters}\n")

def write_extra(filename, data):
    with open(filename, "w", encoding="utf-8") as f:
        for name in sorted(data):
            chapters = "，".join(sorted(data[name], key=int))
            f.write(f"{name}：{chapters}\n")

# 白名单
write_file(out_main, characters)
write_file(out_cover, cover)
write_file(out_image, image)
write_file(out_flashback, flashback)
write_file(out_silhouette, silhouette)

# 非白名单
write_extra(out_main_extra, characters_extra)
write_extra(out_cover_extra, cover_extra)
write_extra(out_image_extra, image_extra)
write_extra(out_flashback_extra, flashback_extra)
write_extra(out_silhouette_extra, silhouette_extra)