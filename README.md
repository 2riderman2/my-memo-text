import json
import re
from pathlib import Path
from time import perf_counter

import pandas as pd


# ==========================================
# 設定
# ==========================================

# 出力先フォルダ
OUTPUT_DIR = Path(r"C:\work\search_data")

# ライブラリ名の列
LIBRARY_COL = "ライブラリ名"

# ファイルパスの列
PATH_COL = "ファイルパス"

# 重複排除する列
DICT_COLS = [
    "最終更新者",
    "作成者",
    "ライブラリ名",
    "拡張子"
]

# 1ファイル当たりの最大行数
ROWS_PER_FILE = 150000

# 1ファイル当たりの最大容量（45MB）
MAX_BYTES = 45 * 1000 * 1000


# ==========================================
# ファイル名の安全化
# ==========================================

def safe_filename(name):

    name = str(name)

    # Windowsで使用できない文字を置換
    name = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        name
    )

    name = name.strip(" .")

    # 長すぎるファイル名を防止
    name = name[:80]

    return name or "未設定"


# ==========================================
# 重複排除型JSONへの変換
# ==========================================

def convert_to_json(data):

    # 文字列として保持
    data = data.astype("string").fillna("")

    columns = data.columns.tolist()

    path_index = columns.index(PATH_COL)

    # 存在する列だけを重複排除対象とする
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

    # マスタに登録しIDを返す
    def get_id(value, values, mapping):

        if value not in mapping:

            mapping[value] = len(values)
            values.append(value)

        return mapping[value]

    # 各行を変換
    for values in data.itertuples(
        index=False,
        name=None
    ):

        row = list(values)

        # ファイルパスを分解
        full_path = row[path_index]

        folder, sep, filename = (
            full_path.rpartition("/")
        )

        folder = folder + sep

        folder_id = get_id(
            folder,
            folders,
            folder_map
        )

        row[path_index] = [
            folder_id,
            filename
        ]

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

    # UTF-8・余分な空白なし
    return json.dumps(
        result,
        ensure_ascii=False,
        separators=(",", ":")
    ).encode("utf-8")


# ==========================================
# ライブラリごとに分割して出力
# ==========================================

def export_search_data(df):

    # 必須列の確認
    for col in [LIBRARY_COL, PATH_COL]:

        if col not in df.columns:

            raise ValueError(
                f"{col}列が存在しません"
            )

    if not df.columns.is_unique:

        raise ValueError(
            "列名が重複しています"
        )

    # ライブラリ名の取得
    library_keys = (
        df[LIBRARY_COL]
        .astype("string")
        .fillna("")
    )

    # ライブラリ名が空欄の行を確認
    if library_keys.str.strip().eq("").any():

        raise ValueError(
            "ライブラリ名が空欄の行があります"
        )

    # 出力ファイル名の重複を事前確認
    used_names = set()

    for library_name in library_keys.unique():

        name = safe_filename(library_name)

        if name.casefold() in used_names:

            raise ValueError(
                f"出力ファイル名が重複します：{name}"
            )

        used_names.add(name.casefold())

    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    start_time = perf_counter()

    total_bytes = 0
    total_files = 0
    total_rows = 0
    total_libraries = 0

    # ライブラリ名ごとに分割
    for library_name, group in df.groupby(
        library_keys,
        sort=False
    ):

        total_libraries += 1

        library_filename = safe_filename(
            library_name
        )

        file_number = 1
        library_bytes = 0

        print()
        print("=" * 60)
        print(f"ライブラリ名：{library_name}")
        print(f"対象行数：{len(group):,}行")
        print("=" * 60)

        # ----------------------------------
        # 分割ファイルの書き出し
        # ----------------------------------

        def write_part(data):

            nonlocal file_number
            nonlocal total_bytes
            nonlocal total_files
            nonlocal total_rows
            nonlocal library_bytes

            content = convert_to_json(data)

            # 45MBを超えた場合は再分割
            if len(content) > MAX_BYTES:

                if len(data) <= 1:

                    raise ValueError(
                        "1行で容量上限を超えています"
                    )

                middle = len(data) // 2

                del content

                write_part(data.iloc[:middle])
                write_part(data.iloc[middle:])

                return

            # ライブラリ名＋連番
            output_path = OUTPUT_DIR / (
                f"{library_filename}_"
                f"{file_number:03d}.txt"
            )

            # ファイル出力
            output_path.write_bytes(content)

            size_bytes = len(content)
            size_mb = size_bytes / 1000000

            total_bytes += size_bytes
            library_bytes += size_bytes

            total_files += 1
            total_rows += len(data)

            elapsed = (
                perf_counter() - start_time
            )

            print(
                f"{output_path.name} | "
                f"{len(data):,}行 | "
                f"{size_mb:.2f} MB | "
                f"経過 {elapsed:.1f}秒"
            )

            file_number += 1

        # ----------------------------------
        # 15万行ごとに分割
        # ----------------------------------

        for start in range(
            0,
            len(group),
            ROWS_PER_FILE
        ):

            part = group.iloc[
                start:start + ROWS_PER_FILE
            ]

            write_part(part)

        print(
            f"ライブラリ合計："
            f"{len(group):,}行 / "
            f"{file_number - 1}ファイル / "
            f"{library_bytes / 1000000:.2f} MB"
        )

    # ======================================
    # 全体の処理結果
    # ======================================

    print()
    print("=" * 60)
    print("全ライブラリの出力完了")
    print("=" * 60)

    print(f"ライブラリ数：{total_libraries:,}")
    print(f"総行数：{total_rows:,}行")
    print(f"出力ファイル数：{total_files:,}")
    print(f"合計容量：{total_bytes / 1000000:.2f} MB")

    print(
        f"総処理時間："
        f"{perf_counter() - start_time:.1f}秒"
    )

    # 入出力件数の照合
    if total_rows == len(df):

        print("件数照合：OK")

    else:

        print("件数照合：不一致")


# ==========================================
# 実行
# ==========================================

export_search_data(df)
