import requests
import re
import time

START_CHAPTER = 1
END_CHAPTER = 100

API_URL = "https://onepiece.fandom.com/api.php"
OUTPUT_FILE = "1/onepiece_characters_raw.txt"

session = requests.Session()
session.headers.update({
    "User-Agent": "Mozilla/5.0 (compatible; OnePieceBot/1.0)"
})


def fetch_wikitext(title, retries=5):
    """
    使用 action=query + revisions 拉 wikitext（比 parse 稳得多）
    """
    params = {
        "action": "query",
        "titles": title,
        "prop": "revisions",
        "rvprop": "content",
        "rvslots": "main",
        "format": "json",
    }

    for i in range(retries):
        try:
            resp = session.get(
                API_URL,
                params=params,
                timeout=(5, 20)  # (connect timeout, read timeout)
            )
            resp.raise_for_status()

            pages = resp.json()["query"]["pages"]
            page = next(iter(pages.values()))

            if "revisions" not in page:
                return None

            return page["revisions"][0]["slots"]["main"]["*"]

        except Exception as e:
            print(f"    retry {i+1}/{retries} failed:", e)
            time.sleep(3 + i * 2)

    return None


def extract_characters(wikitext):
    """
    从 == Characters == 区块提取人物
    """
    m = re.search(
        r"==\s*Characters\s*==(.+?)(\n==|\Z)",
        wikitext,
        flags=re.S,
    )
    if not m:
        return []

    block = m.group(1)
    names = []

    for line in block.splitlines():
        line = line.strip()
        if not line.startswith("*"):
            continue

        line = line.lstrip("*").strip()

        # [[Name]] / [[Name|alias]] + 注释
        m2 = re.match(r"\[\[([^|\]]+)(?:\|[^\]]+)?\]\](.*)", line)
        if m2:
            name = m2.group(1).strip()
            note = m2.group(2).strip()
            names.append(f"{name}{note}".strip())
        else:
            names.append(line)

    return names


with open(OUTPUT_FILE, "w", encoding="utf-8") as out:
    for ch in range(START_CHAPTER, END_CHAPTER + 1):
        title = f"Chapter_{ch}"
        print(f"Fetching {title} ...")

        wikitext = fetch_wikitext(title)
        if not wikitext:
            print(f"  ⚠️ failed or empty: {title}")
            continue

        characters = extract_characters(wikitext)
        if not characters:
            print(f"  ⚠️ no Characters section: {ch}")
            continue

        # === 保存格式：与你后面爬虫脚本完全一致 ===
        out.write(f"{ch}\n")
        for name in characters:
            out.write(name + "\n")
        out.write("\n")

        # 给 fandom 留点活路
        time.sleep(1)

print("完成 ✅ Characters 已按章节保存")
