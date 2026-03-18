# import re
# import requests
# import pandas as pd

# # ========== 1) 调用 MediaWiki API 获取 wikitext ==========
# url = "https://onepiece.fandom.com/api.php"

# params = {
#     "action": "query",
#     "titles": "Tsunokkov",
#     "prop": "revisions",
#     "rvprop": "content",
#     "format": "json",
#     "formatversion": 2
# }

# headers = {
#     "User-Agent": "Mozilla/5.0"
# }

# resp = requests.get(url, params=params, headers=headers, timeout=10)
# resp.raise_for_status()

# data = resp.json()

# wikitext = data["query"]["pages"][0]["revisions"][0]["content"]

# # ========== 2) 提取 Chapter 数字 ==========
# chapters = set()
# # 匹配 chap=数字（忽略大小写）
# matches = re.findall(r"\bchap\s*=\s*(\d+)", wikitext, re.IGNORECASE)

# for m in matches:
#     chapters.add(int(m))

# sorted_chaps = sorted(chapters)

# print("Found chapters:", sorted_chaps)

# ========== 3) 读取 Excel 匹配编号和名字 ==========
# df = pd.read_excel("names.xlsx", header=None, dtype=str)
# name_to_id = dict(zip(df.iloc[:, 1], df.iloc[:, 0]))

# # ========== 4) 输出 txt ==========
# with open("output.txt", "w", encoding="utf-8") as f:
#     for chap in sorted_chaps:
#         # 用 Excel 的名字匹配，如果没有匹配就用默认
#         chap_key = str(chap)
#         name = name_to_id.get(chap_key, f"Unknown_{chap}")
#         f.write(f"{name}：Chapter {chap}\n")

# print("Saved to output.txt")

import re
import requests
import pandas as pd
import time
import os
from tqdm import tqdm

API_URL = "https://onepiece.fandom.com/api.php"
HEADERS = {"User-Agent": "Mozilla/5.0"}

EXCEL_FILE = "../人物出场话数-总.xlsx"
SHEET_NAME = "人物-话数"
OUTPUT_FILE = "../final_output.txt"
NOT_FOUND_FILE = "../not_found_names.txt"


# ================= 检查页面是否存在 =================
def check_page_exists(title):
    """检查页面是否存在，返回 (exists, wikitext)"""
    params = {
        "action": "query",
        "titles": title,
        "prop": "revisions",
        "rvprop": "content",
        "format": "json",
        "formatversion": 2
    }

    for _ in range(3):  # 自动重试3次
        try:
            resp = requests.get(API_URL, params=params, headers=HEADERS, timeout=10)
            resp.raise_for_status()
            data = resp.json()

            pages = data.get("query", {}).get("pages", [])
            if not pages:
                return False, ""

            page = pages[0]
            # 检查页面是否存在（不存在的页面会有 "missing" 字段）
            if "missing" in page:
                return False, ""

            if "revisions" not in page:
                return False, ""

            return True, page["revisions"][0]["content"]

        except:
            time.sleep(1)

    return False, ""


# ================= 获取页面 wikitext =================
def fetch_wikitext(title):
    exists, wikitext = check_page_exists(title)
    return wikitext


# ================= 获取所有子页面 =================
def fetch_subpages(title):
    subpages = []
    apcontinue = None

    while True:
        params = {
            "action": "query",
            "list": "allpages",
            "apprefix": f"{title}/",
            "aplimit": "max",
            "format": "json"
        }

        if apcontinue:
            params["apcontinue"] = apcontinue

        resp = requests.get(API_URL, params=params, headers=HEADERS, timeout=10)
        resp.raise_for_status()
        data = resp.json()

        pages = data.get("query", {}).get("allpages", [])
        for p in pages:
            subpages.append(p["title"])

        if "continue" in data:
            apcontinue = data["continue"]["apcontinue"]
        else:
            break

    return subpages


# ================= 提取章节 =================
def extract_chapters(wikitext):
    chapters = set()
    # 匹配 chap=数字|chap2=数字 或 chapter=数字|chapter2=数字 格式
    range_pattern = r"\b(?:chap|chapter)(\d*)\s*=\s*(\d+)\|(?:chap|chapter)(\d*)\s*=\s*(\d+)"
    range_matches = re.findall(range_pattern, wikitext, re.IGNORECASE)
    for m in range_matches:
        # m[0] 是第一个 chap 的后缀（空或数字），m[1] 是第一个数字
        # m[2] 是第二个 chap 的后缀（空或数字），m[3] 是第二个数字
        start = int(m[1])
        end = int(m[3])
        # 确保 start <= end
        if start > end:
            start, end = end, start
        chapters.update(range(start, end + 1))
    
    # 匹配单个 chap=数字 或 chapter=数字
    single_pattern = r"\b(?:chap|chapter)\s*=\s*(\d+)"
    single_matches = re.findall(single_pattern, wikitext, re.IGNORECASE)
    for m in single_matches:
        chapters.add(int(m))
    
    return chapters


# ================= 合并连续区间 =================
def compact_chapters(chapters):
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


# ================= 读取 Excel =================
df = pd.read_excel(
    EXCEL_FILE,
    sheet_name=SHEET_NAME,
    header=None,
    skiprows=2,
    dtype=str
)


# ================= 读取已完成ID（断点续跑） =================
finished_ids = set()

if os.path.exists(OUTPUT_FILE):
    with open(OUTPUT_FILE, "r", encoding="utf-8") as f:
        for line in f:
            if line.strip():
                finished_ids.add(line.split()[0])  # 取每行第一个字段（id）

print("Already finished:", len(finished_ids))


# ================= 读取已记录的不存在名字（断点续跑） =================
not_found_names = set()

if os.path.exists(NOT_FOUND_FILE):
    with open(NOT_FOUND_FILE, "r", encoding="utf-8") as f:
        for line in f:
            if line.strip():
                not_found_names.add(line.strip())

print("Already recorded not found:", len(not_found_names))


# ================= 开始全量遍历 =================
with open(OUTPUT_FILE, "a", encoding="utf-8") as f, \
     open(NOT_FOUND_FILE, "a", encoding="utf-8") as nf:

    for _, row in tqdm(df.iterrows(), total=len(df)):

        char_id = str(row[0]).strip()
        cn_name = str(row[1]) if pd.notna(row[1]) else ""
        en_name = str(row[2]) if pd.notna(row[2]) else ""

        # 跳过已完成
        if char_id in finished_ids:
            continue

        # 跳过英文名称为空的行
        if not en_name:
            continue

        all_chapters = set()

        # 检查主页面是否存在
        main_exists, main_text = check_page_exists(en_name)

        if not main_exists:
            # 记录找不到网页的名字
            if en_name not in not_found_names:
                nf.write(en_name + "\n")
                nf.flush()
                not_found_names.add(en_name)
            continue

        all_chapters |= extract_chapters(main_text)

        # 子页面
        subpages = fetch_subpages(en_name)

        for sub in subpages:
            text = fetch_wikitext(sub)
            all_chapters |= extract_chapters(text)
            time.sleep(0.2)

        compact = compact_chapters(all_chapters)

        line = f"{char_id} {cn_name} {en_name}：{compact}"

        f.write(line + "\n")
        f.flush()

        time.sleep(0.5)

print("All Done.")
print(f"Not found names saved to: {NOT_FOUND_FILE}")