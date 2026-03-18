import pandas as pd
import re

# ===== 配置 =====
EXCEL_FILE = "../人物出场话数-总.xlsx"
SHEET_NAME = "人物-话数"
TXT_FILE = "../final_output.txt"
OUTPUT_FILE = "../diff_result.txt"


def parse_compact_chapters(compact_str):
    """将紧凑格式的话数字符串展开为单个话数集合，如 '1-3, 5' -> {1, 2, 3, 5}"""
    if not compact_str or not isinstance(compact_str, str):
        return set()
    
    chapters = set()
    # 移除所有空白字符
    compact_str = compact_str.replace(' ', '').replace('，', ',')
    
    parts = compact_str.split(',')
    for part in parts:
        if not part:
            continue
        if '-' in part:
            # 处理区间，如 "1-30"
            try:
                start, end = part.split('-', 1)
                start = int(start)
                end = int(end)
                chapters.update(range(start, end + 1))
            except ValueError:
                continue
        else:
            # 处理单个数字
            try:
                chapters.add(int(part))
            except ValueError:
                continue
    
    return chapters


def compact_chapters(chapters):
    """将话数集合压缩为紧凑格式字符串，如 {1, 2, 3, 5} -> '1-3, 5'"""
    if not chapters:
        return ""
    
    chapters = sorted(chapters)
    ranges = []
    start = prev = chapters[0]
    
    for num in chapters[1:]:
        if num == prev + 1:
            prev = num
        else:
            if start == prev:
                ranges.append(str(start))
            else:
                ranges.append(f"{start}-{prev}")
            start = prev = num
    
    if start == prev:
        ranges.append(str(start))
    else:
        ranges.append(f"{start}-{prev}")
    
    return ", ".join(ranges)


# ===== 读取 Excel =====
print("读取 Excel 文件...")
df = pd.read_excel(
    EXCEL_FILE,
    sheet_name=SHEET_NAME,
    header=None,
    skiprows=2,
    dtype=str
)

# Excel 数据结构：第0列=id, 第1列=中文名, 第2列=英文名, 第3列=话数
excel_data = {}
for _, row in df.iterrows():
    char_id = str(row[0]).strip() if pd.notna(row[0]) else ""
    if not char_id:
        continue
    
    cn_name = str(row[1]) if pd.notna(row[1]) else ""
    en_name = str(row[2]) if pd.notna(row[2]) else ""
    chapters_str = str(row[3]) if pd.notna(row[3]) else ""
    
    chapters = parse_compact_chapters(chapters_str)
    excel_data[char_id] = {
        'cn_name': cn_name,
        'en_name': en_name,
        'chapters': chapters
    }

print(f"Excel 中读取了 {len(excel_data)} 个人物")

# ===== 读取 TXT =====
print("读取 TXT 文件...")
txt_data = {}
with open(TXT_FILE, "r", encoding="utf-8") as f:
    for line in f:
        line = line.strip()
        if not line or "：" not in line:
            continue
        
        # 格式: "0001 蒙奇·D·路飞 Monkey D. Luffy：1-30, 34"
        left, right = line.rsplit("：", 1)
        parts = left.split(" ", 2)
        
        if len(parts) < 2:
            continue
        
        char_id = parts[0].strip()
        cn_name = parts[1].strip() if len(parts) > 1 else ""
        en_name = parts[2].strip() if len(parts) > 2 else ""
        
        chapters = parse_compact_chapters(right)
        txt_data[char_id] = {
            'cn_name': cn_name,
            'en_name': en_name,
            'chapters': chapters
        }

print(f"TXT 中读取了 {len(txt_data)} 个人物")

# ===== 比较差异 =====
print("比较差异...")
diff_results = []

for char_id, txt_info in txt_data.items():
    if char_id not in excel_data:
        # TXT 中有但 Excel 中没有的人物
        diff_results.append({
            'char_id': char_id,
            'cn_name': txt_info['cn_name'],
            'en_name': txt_info['en_name'],
            'diff_chapters': compact_chapters(txt_info['chapters']),
            'note': 'Excel 中无此人物'
        })
        continue
    
    excel_info = excel_data[char_id]
    txt_chapters = txt_info['chapters']
    excel_chapters = excel_info['chapters']
    
    # 找出 TXT 中有但 Excel 中没有的话数
    diff_chapters = txt_chapters - excel_chapters
    
    if diff_chapters:
        diff_results.append({
            'char_id': char_id,
            'cn_name': txt_info['cn_name'],
            'en_name': txt_info['en_name'],
            'diff_chapters': compact_chapters(diff_chapters),
        })

# ===== 输出结果 =====
print(f"发现 {len(diff_results)} 个人物有差异")

with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
    for item in diff_results:
        f.write(f"{item['char_id']} {item['cn_name']} {item['en_name']}\n")
        f.write(f"  差异话数: {item['diff_chapters']}\n")
        
print(f"结果已保存到: {OUTPUT_FILE}")


