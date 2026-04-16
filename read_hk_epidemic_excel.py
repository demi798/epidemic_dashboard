# -*- coding: utf-8 -*-
"""
读取「香港各区疫情数据_20250322.xlsx」前 20 行，并访问各列数据。
依赖：pandas、openpyxl（pip install pandas openpyxl）
"""

from pathlib import Path

import pandas as pd

# Excel 文件与脚本同目录
EXCEL_PATH = Path(__file__).resolve().parent / "香港各区疫情数据_20250322.xlsx"
# 只读前 20 行（不含表头之上的多余行；首行为列名）
N_ROWS = 20


def main() -> None:
    df = pd.read_excel(EXCEL_PATH, nrows=N_ROWS, engine="openpyxl")

    print(f"形状: {df.shape[0]} 行 × {df.shape[1]} 列")
    print(f"列名: {list(df.columns)}\n")

    # 方式一：按列名取整列（Series，长度 20）
    for col in df.columns:
        series = df[col]
        print(f"【列】{col} -> 类型: {series.dtype}")
        print(series.to_list())
        print()

    # 方式二：按列索引取列（0 为第一列）
    # first_col = df.iloc[:, 0]

    # 方式三：整表逐行查看（每行是一条记录）
    # for idx, row in df.iterrows():
    #     print(row.to_dict())


if __name__ == "__main__":
    main()
