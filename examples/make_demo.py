# -*- coding: utf-8 -*-
"""生成演示数据：python examples/make_demo.py"""
import random
from pathlib import Path

import pandas as pd

random.seed(20261206)
OUT = Path(__file__).resolve().parent / "demo"
OUT.mkdir(parents=True, exist_ok=True)

cities = ["北京", "上海", "广州", "深圳", "杭州", "成都"]
names = ["张三", "李四", "王五", "赵六", "钱七", "孙八", "周九", "吴十"]
products = ["标准版", "专业版", "旗舰版"]


def orders(month: str, n: int) -> pd.DataFrame:
    rows = []
    for i in range(n):
        rows.append({
            "订单号": f"{month}-{i + 1:04d}",
            "客户": random.choice(names),
            "城市": random.choice(cities),
            "产品": random.choice(products),
            "金额": f"{random.randint(100, 9999):,}.00",  # 故意带千分位
            "下单日期": f"2026-{month}-{random.randint(1, 28):02d}",
        })
    df = pd.DataFrame(rows)
    # 故意留两行空行和重复行，用来演示清洗/去重
    df = pd.concat([df, df.iloc[:2]], ignore_index=True)
    df.loc[len(df)] = [None] * len(df.columns)
    return df


customers = pd.DataFrame({
    "客户": names,
    "城市": [random.choice(cities) for _ in names],
    "等级": [random.choice(["A", "B", "C"]) for _ in names],
    "累计消费": [random.randint(1000, 50000) for _ in names],
})

orders("10", 30).to_excel(OUT / "订单_2026-10.xlsx", index=False)
orders("11", 25).to_excel(OUT / "订单_2026-11.xlsx", index=False)
customers.to_excel(OUT / "客户名单.xlsx", index=False)
print("演示数据已生成：", *[p.name for p in OUT.glob("*.xlsx")])
