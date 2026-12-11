import json
from pathlib import Path

import pandas as pd
from time import perf_counter


# ==========================================
# 設定
# ==========================================

# 出力先フォルダ
OUTPUT_DIR = Path(r"C:\work\search_data")

# 出力ファイル名の先頭部分
FILE_PREFIX = "search_data"

# ファイルパス列の名称
PATH_COL = "ファイルパス"

# 重複を排除する列
DICT_COLS = [
    "最終更新者",
    "作成者",
    "ライブラリ名",
    "拡張子"
]

# 基本の分割行数
ROWS_PER_FILE = 100000

# 1ファイルの最大容量（45MB）
MAX_BYTES = 45 * 1000 * 1000


# ==========================================
# 重複排除型JSONへの変換
# ==========================================

def convert_to_json(data):

    # CSVと同様、値を文字列として保持
    data = data.astype("string").fillna("")

    columns = data.columns.tolist()

    path_index = columns.index(PATH_COL)

    # 実際に存在する列だけを重複排除対象とする
    dict_cols = [
        c for c in DICT_COLS
        if c in columns and c != PATH_COL
    ]

    dict_indexes = {
        columns.index(c): c
        for c in dict_cols
    }

    # フォルダマスタ
    folders = []
    folder_map = {}

    # その他の列のマスタ
    dictionaries = {
        c: [] for c in dict_cols
    }

    dictionary_maps = {
        c: {} for c in dict_cols
    }

    rows = []

    # マスタへの登録とID取得
    def get_id(value, values, mapping):

        if value not in mapping:
            mapping[value] = len(values)
            values.append(value)

        return mapping[value]

    # 各行を変換
    for values in data.itertuples(
        index=False, name=None
    ):

        row = list(values)

        # ファイルパスをフォルダとファイル名に分解
        full_path = row[path_index]

        folder, sep, filename = full_path.rpartition("/")

        folder = folder + sep

        folder_id = get_id(
            folder,
            folders,
            folder_map
        )

        row[path_index] = [folder_id, filename]

        # 更新者名などをIDに変換
        for index, col in dict_indexes.items():

            row[index] = get_id(
                row[index],
                dictionaries[col],
                dictionary_maps[col]
            )

        rows.append(row)

    # JSONの構造
    result = {
        "version": 1,
        "columns": columns,
        "path_column": PATH_COL,
        "folders": folders,
        "dictionaries": dictionaries,
        "rows": rows
    }

    # 余分な空白を入れずUTF-8で変換
    return json.dumps(
        result,
        ensure_ascii=False,
        separators=(",", ":")
    ).encode("utf-8")


# ==========================================
# ファイル出力
# ==========================================

def export_search_data(df):

    if PATH_COL not in df.columns:
        raise ValueError(
            f"{PATH_COL}列が存在しません"
        )

    if not df.columns.is_unique:
        raise ValueError("列名が重複しています")

    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    file_number = 1
    total_bytes = 0
    start_time = perf_counter()

    def write_part(data):

        nonlocal file_number, total_bytes

        content = convert_to_json(data)

        # 容量上限を超えたらさらに分割
        if len(content) > MAX_BYTES:

            if len(data) <= 1:
                raise ValueError(
                    "1行だけで容量上限を超えています"
                )

            middle = len(data) // 2

            del content

            write_part(data.iloc[:middle])
            write_part(data.iloc[middle:])

            return

        # JSONの内容をtxt形式で保存
        output_path = OUTPUT_DIR / (
            f"{FILE_PREFIX}_{file_number:03d}.txt"
        )

        output_path.write_bytes(content)

        size_mb = len(content) / 1000000

        total_bytes += len(content)

        elapsed = perf_counter() - start_time

        print(
            f"{output_path.name} | "
            f"{len(data):,}行 | "
            f"{size_mb:.2f} MB | "
            f"経過 {elapsed:.1f}秒"
        )

        file_number += 1

    # 指定行数ごとに処理
    for start in range(
        0, len(df), ROWS_PER_FILE
    ):

        part = df.iloc[
            start:start + ROWS_PER_FILE
        ]

        write_part(part)

    print("-" * 50)
    print(f"総行数：{len(df):,}行")
    print(f"出力ファイル数：{file_number - 1}")
    print(f"合計容量：{total_bytes / 1000000:.2f} MB")
    print(f"総処理時間：{perf_counter() - start_time:.1f}秒")


# ==========================================
# 実行
# ==========================================

export_search_data(df)
