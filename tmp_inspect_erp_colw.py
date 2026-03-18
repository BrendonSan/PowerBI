import pandas as pd


def main() -> None:
    path = r"data\Inkooporders\Dump inkooporders 04-03-2026.xlsx"
    df = pd.read_excel(path, sheet_name=0, nrows=10)
    print("ncols", len(df.columns))
    if len(df.columns) <= 22:
        print("No column W (index 22) available.")
        return
    col_w = df.columns[22]
    print("colW_header", repr(col_w))
    print(df[[col_w]].head(10).to_string(index=False))


if __name__ == "__main__":
    main()

