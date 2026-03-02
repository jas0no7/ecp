import json
import pandas as pd


def flatten_json(y, parent_key='', sep='_'):
    """
    递归展开嵌套 JSON
    字典自动展开
    列表转为 | 拼接字符串
    """
    items = []
    for k, v in y.items():
        new_key = f"{parent_key}{sep}{k}" if parent_key else k

        if isinstance(v, dict):
            items.extend(flatten_json(v, new_key, sep=sep).items())

        elif isinstance(v, list):
            # 如果是字符串列表，直接拼接
            if all(isinstance(i, str) for i in v):
                items.append((new_key, " | ".join(v)))
            else:
                # 如果是复杂对象列表，转为json字符串
                items.append((new_key, json.dumps(v, ensure_ascii=False)))

        else:
            items.append((new_key, v))

    return dict(items)


# ===== 读取 JSON 文件 =====
with open("招标情报分析结果.json", "r", encoding="utf-8") as f:
    data = json.load(f)

# ===== 展开每一条 =====
flat_data = [flatten_json(item) for item in data]

# ===== 转为 DataFrame =====
df = pd.DataFrame(flat_data)

# ===== 输出 CSV =====
df.to_csv("output.csv", index=False, encoding="utf-8-sig")

print("转换完成：output.csv")