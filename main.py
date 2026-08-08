import pandas as pd
import sys

input_file_name = "sample_input.csv"
output_file_name = "sample_output.xlsx"

try:
    df = pd.read_csv(input_file_name)
except FileNotFoundError:
    print("ファイルが見つかりません")
    sys.exit(1)

required_columns = [
    "商品名", "カテゴリ", "単価", "数量", "日付"
]
missing_columns = [
    column for column in required_columns
    if column not in df.columns
]
if missing_columns:
    print(f"必要な列が見つかりません: {missing_columns}")
    sys.exit(2)

df["売上"] = df["単価"] * df["数量"]
# print(df)

#指定した売上金額以上の商品だけを抽出する
print("指定した売上金額以上の商品だけを抽出する")
try:
    n = int(input("抽出する最低売上金額を入力してください: "))
except ValueError:
    print("数値を入力してください")
    sys.exit(3)

if n < 0:
    print("0以上の数値を入力してください")
    sys.exit(3)
filtered_df = df[df["売上"] >= n]
print(filtered_df)

#抽出した商品を「売上が高い順」に並べ替える
print("抽出した商品を「売上が高い順」に並べ替える")
sorted_df = filtered_df.sort_values("売上", ascending=False)
print(sorted_df)

#カテゴリごとの売上合計を計算する
print("カテゴリごとの売上合計を計算する")
total_cate_df = (
    df
    .groupby("カテゴリ")["売上"]
    .sum()
    .reset_index()
)
print(total_cate_df)

#Excel出力
try:
    with pd.ExcelWriter(output_file_name) as writer:
        df.to_excel(
            writer,sheet_name="全データ",index=False
        )
        sorted_df.to_excel(
            writer,sheet_name=f"売上{n}円以上",index=False
        )
        total_cate_df.to_excel(
            writer,sheet_name="カテゴリ別売上",index=False
        )
except PermissionError:
    print("ファイルに書き込めませんでした")
    sys.exit(4)

#print(filtered_df)
sys.exit(0)