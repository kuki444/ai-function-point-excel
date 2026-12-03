"""IFPUG法の計測ルール(定数)と計算関数。build_excel.py と compare.py から使う。

Excelの数式はこの定数をパラメータシートの初期値として書き出し、
同じ計算をPythonでも行えるようにしてある(検証用)。
"""
from bisect import bisect_right

TYPES = ["ILF", "EIF", "EI", "EO", "EQ"]
LEVELS = ["低", "中", "高"]

# 重み(低/中/高)
WEIGHTS = {"ILF": (7, 10, 15), "EIF": (5, 7, 10),
           "EI": (3, 4, 6), "EO": (4, 5, 7), "EQ": (3, 4, 6)}
# 概算法(NESMA概算法)の重み。データは低、トランザクションは中
APPROX_WEIGHTS = {"ILF": 7, "EIF": 5, "EI": 4, "EO": 5, "EQ": 4}

# 複雑度の境界値(帯1/2/3の下限)。(DETの下限, RET/FTRの下限)
_DATA = ((1, 20, 51), (1, 2, 6))
BOUNDS = {"ILF": _DATA, "EIF": _DATA,
          "EI": ((1, 5, 16), (0, 2, 3)),
          "EO": ((1, 6, 20), (0, 2, 4)),
          "EQ": ((1, 6, 20), (0, 2, 4))}
# 複雑度マトリクス(行=RET/FTRの帯、列=DETの帯)
MATRIX = [["低", "低", "中"], ["低", "中", "高"], ["中", "高", "高"]]

# トランザクションのDETに一律で加える数(アクションとメッセージ)
ACTION_MESSAGE_DET = 2

# 工数・金額の係数
PRODUCTIVITY = 10.6        # 人時/FP(IPA分析データ集2022 表A2-2-4 の中央値 0.094 FP/人時の逆数)
ADJUST = 1.0               # 補正係数
HOURS_PER_MONTH = 160      # 人月換算(時間)
UNIT_PRICE = 1_000_000     # 人月単価(円)
REQ_RATE = 0.10            # 要件定義(開発5工程に対する外数)
ESTIMATE_ILF, ESTIMATE_EIF = 35, 15   # 試算法(ILF件数×35 + EIF件数×15)
PROCESSES = [("基本設計", 0.165), ("詳細設計", 0.157), ("製作", 0.316),
             ("結合テスト", 0.201), ("総合テスト", 0.119)]


def band(value, lows):
    """値が属する帯の番号(0始まり)。最初の下限に満たなければ None。"""
    i = bisect_right(lows, value) - 1
    return i if i >= 0 else None


def complexity(kind, det, ref):
    """複雑度(低/中/高)。ref は RET または FTR。範囲外なら None。"""
    d = band(det, BOUNDS[kind][0])
    r = band(ref, BOUNDS[kind][1])
    return None if d is None or r is None else MATRIX[r][d]


def fp(kind, det, ref):
    c = complexity(kind, det, ref)
    return WEIGHTS[kind][LEVELS.index(c)] if c else 0


def approx_fp(kind):
    return APPROX_WEIGHTS[kind]


def total_hours(total_fp):
    """開発5工程の総工数(人時)。"""
    return total_fp * PRODUCTIVITY * ADJUST


def process_hours(total_fp):
    """工程ごとの人時。工程比率は合計で割って正規化する。"""
    s = sum(r for _, r in PROCESSES)
    return [(n, total_hours(total_fp) * r / s) for n, r in PROCESSES]


def _row(f, ref_key, extra=0):
    ref = f[ref_key]
    return {"name": f["name"], "type": f["type"],
            "det": len(f["det_items"]) + extra, "ref": len(ref),
            "det_items": f["det_items"], "ref_items": ref,
            "evidence": f.get("evidence", ""), "note": f.get("note", "")}


def data_rows(js):
    """抽出JSON → データファンクションの行(DET=項目数、RET=サブグループ数)。"""
    return [_row(f, "ret_items") for f in js["data_functions"]]


def trans_rows(js):
    """抽出JSON → トランザクションの行(DET=項目数+2、FTR=ファイル数)。"""
    return [_row(f, "ftr_items", ACTION_MESSAGE_DET) for f in js["transaction_functions"]]
