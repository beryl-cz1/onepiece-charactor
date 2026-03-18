import requests
from bs4 import BeautifulSoup
import pandas as pd

URL = "https://onepiece.fandom.com/wiki/Vivre_Card_-_One_Piece_Visual_Dictionary/Chart"

headers = {
    "User-Agent": "Mozilla/5.0"
}

html = requests.get(URL, headers=headers).text
soup = BeautifulSoup(html, "html.parser")

results = []

# 关键：每个角色卡就是一个 td
for td in soup.find_all("td"):
    # 找编号（第一个 <b>）
    b_tags = td.find_all("b")
    if not b_tags:
        continue

    number = b_tags[0].get_text(strip=True)

    # 编号必须是 4 位数字
    if not number.isdigit() or len(number) != 4:
        continue

    # 找名字（可能不存在）
    name = ""
    small = td.find("small")
    if small:
        a = small.find("a")
        if a:
            name = a.get_text(strip=True)

    results.append((number, name))

print(f"抓到 {len(results)} 条记录")


with open("vivre_cards.txt", "w", encoding="utf-8") as f:
    for num, name in results:
        if name:
            f.write(f"{num} {name}\n")
        else:
            f.write(f"{num}\n")

df = pd.DataFrame(results, columns=["编号", "名字"])
df.to_excel("vivre_cards.xlsx", index=False)
