import os
import re
from collections import defaultdict

# ===== 配置 =====
base_dirs = [str(i) for i in range(10, 12)]   # 1 ~ 11
input_name = "result_compact.txt"           # 或 result.txt
output_file = "final_result.txt"

# ===== 工具函数 =====
def expand_part(part):
    """把 910-924 或 926 转成数字列表"""
    if "-" in part:
        s, e = map(int, part.split("-"))
        return list(range(s, e + 1))
    return [int(part)]

def compress_numbers(nums):
    nums = sorted(set(nums))
    if not nums:
        return ""

    ranges = []
    start = prev = nums[0]

    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append((start, prev))
            start = prev = n
    ranges.append((start, prev))

    out = []
    for s, e in ranges:
        out.append(str(s) if s == e else f"{s}-{e}")
    return "，".join(out)

# ===== 主逻辑 =====
data = defaultdict(list)

for d in base_dirs:
    path = os.path.join(d, input_name)
    if not os.path.exists(path):
        continue

    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or "：" not in line:
                continue

            left, right = line.split("：", 1)
            parts = re.split(r"[，,]", right)

            nums = []
            for p in parts:
                p = p.strip()
                if not p:
                    continue
                nums.extend(expand_part(p))

            data[left].extend(nums)

# ===== 输出 =====
with open(output_file, "w", encoding="utf-8") as fout:
    for left in sorted(data.keys()):
        compact = compress_numbers(data[left])
        fout.write(f"{left}：{compact}\n")

print("✅ 合并完成，已生成 final_result.txt")