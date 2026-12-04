"""FP見積Excelを生成する。

使い方: python tools/build_excel.py [--input 抽出結果.json] --output 出力.xlsx
--input を省略すると、空のテンプレートを出力する。
"""
import argparse
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

import fp_rules as R

N_DATA, N_TRANS = 50, 200      # 明細シートの行数
FIRST = 4                      # 明細の開始行(1行目タイトル、3行目見出し)
P = "パラメータ!"
DF, TF = "データファンクション", "トランザクション"

# ---------- 書式 ----------
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL_IN = PatternFill("solid", fgColor="FFF2CC")     # 入力セル: 薄い黄色
FILL_HEAD = PatternFill("solid", fgColor="D9E1F2")   # 見出し


def put(ws, row, col, value, kind="calc", fmt=None):
    """セルに値を書く。kind: in=入力(青字+黄色) calc=数式/固定(黒字) head=見出し text=枠なし title=表題"""
    c = ws.cell(row, col, value)
    c.font = Font(name="Meiryo UI", size=14 if kind == "title" else 10,
                  bold=kind in ("head", "title"), color="0000FF" if kind == "in" else "000000")
    if kind == "in":
        c.fill = FILL_IN
    if kind == "head":
        c.fill = FILL_HEAD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if kind in ("in", "calc", "head"):
        c.border = BORDER
    if fmt:
        c.number_format = fmt
    return c


def widths(ws, ws_widths):
    for letter, w in ws_widths.items():
        ws.column_dimensions[letter].width = w


def add_list(ws, cells, items):
    dv = DataValidation(type="list", formula1=f'"{",".join(items)}"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(cells)


# ---------- パラメータ ----------
def build_params(ws):
    put(ws, 1, 1, "パラメータ(青字・黄色のセルを自社の値に書き換える)", "title")
    # 1. 重み表 A3:F8
    put(ws, 2, 1, "1. 重み表", "text")
    for i, h in enumerate(["種別", *R.LEVELS, "概算法の重み", "出典メモ"]):
        put(ws, 3, 1 + i, h, "head")
    for i, t in enumerate(R.TYPES):
        r = 4 + i
        put(ws, r, 1, t)
        for j, w in enumerate(R.WEIGHTS[t]):
            put(ws, r, 2 + j, w, "in")
        put(ws, r, 5, R.APPROX_WEIGHTS[t], "in")
        put(ws, r, 6, "IFPUG法の標準の重み。概算法はNESMA概算法(データは低、トランザクションは中)", "in")
    # 2. 境界値 A11:G16 (B:D=DETの下限、E:G=RET/FTRの下限)
    put(ws, 10, 1, "2. 複雑度の境界値(帯1/2/3の下限。MATCH(…,1)で帯に変換する)", "text")
    heads = ["種別"] + [f"DET 帯{i}" for i in (1, 2, 3)] + [f"RET/FTR 帯{i}" for i in (1, 2, 3)] + ["出典メモ"]
    for i, h in enumerate(heads):
        put(ws, 11, 1 + i, h, "head")
    for i, t in enumerate(R.TYPES):
        r = 12 + i
        put(ws, r, 1, t)
        for j, v in enumerate(R.BOUNDS[t][0] + R.BOUNDS[t][1]):
            put(ws, r, 2 + j, v, "in")
        put(ws, r, 8, "IFPUG法の標準の境界値(データはRET、トランザクションはFTR)", "in")
    # 3. マトリクス A19:D22 (行=RET/FTRの帯、列=DETの帯)
    put(ws, 18, 1, "3. 複雑度マトリクス(行=RET/FTRの帯、列=DETの帯)", "text")
    for i, h in enumerate(["RET/FTRの帯 \\ DETの帯", "帯1", "帯2", "帯3"]):
        put(ws, 19, 1 + i, h, "head")
    for i, row in enumerate(R.MATRIX):
        put(ws, 20 + i, 1, f"帯{i + 1}")
        for j, v in enumerate(row):
            put(ws, 20 + i, 2 + j, v, "in")
    # 4. 係数 A25:C31
    put(ws, 24, 1, "4. 工数・金額の係数", "text")
    src_prod = ("IPA ソフトウェア開発分析データ集2022 表A2-2-4(p.118、新規開発・全年度、N=672)の"
                "中央値 0.094 FP/人時の逆数。開発5工程の工数が対象")
    src = "IPA ソフトウェア開発分析データ集2022 表A3-3-8(p.167、新規開発、N=270)の中央値"
    temp = "仮値。自社の値に置き換える"
    coef = [("生産性(人時/FP)", R.PRODUCTIVITY, "0.0", src_prod),
            ("補正係数", R.ADJUST, "0.00", "1.0 = 補正なし。難易度などで調整する"),
            ("人月換算(時間/人月)", R.HOURS_PER_MONTH, "0", temp),
            ("人月単価(円)", R.UNIT_PRICE, "#,##0", temp),
            ("要件定義の率(開発5工程に対する外数)", R.REQ_RATE, "0.0%", temp),
            ("試算法のILF係数(FP/件)", R.ESTIMATE_ILF, "0", "参考値。試算法 = ILF件数×35 + EIF件数×15"),
            ("試算法のEIF係数(FP/件)", R.ESTIMATE_EIF, "0", "同上")]
    for i, (label, v, fmt, memo) in enumerate(coef):
        put(ws, 25 + i, 1, label)
        put(ws, 25 + i, 2, v, "in", fmt)
        put(ws, 25 + i, 3, memo, "in")
    # 5. 工程比率 A34:C40
    put(ws, 33, 1, "5. 工程比率(合計が100%にならないため、工程別工数シートで合計に対する比率へ正規化して使う)", "text")
    for i, h in enumerate(["工程", "比率", "出典メモ"]):
        put(ws, 34, 1 + i, h, "head")
    for i, (name, rate) in enumerate(R.PROCESSES):
        put(ws, 35 + i, 1, name, "in")
        put(ws, 35 + i, 2, rate, "in", "0.0%")
        put(ws, 35 + i, 3, src, "in")
    put(ws, 40, 1, "合計")
    put(ws, 40, 2, "=SUM(B35:B39)", "calc", "0.0%")
    widths(ws, {"A": 36, "B": 14, "C": 12, "D": 12, "E": 14, "F": 14, "G": 14, "H": 14})


# ---------- 明細(データファンクション / トランザクション) ----------
def build_detail(ws, title, kinds, n, ref, rows):
    """ref は 'RET' または 'FTR'。rows は fp_rules.data_rows / trans_rows の結果。"""
    put(ws, 1, 1, title, "title")
    heads = ["No", "名称", "種別", "DET", ref, "複雑度", "FP", "概算FP",
             "DET項目", f"{ref}項目", "根拠", "メモ", "レビュー"]
    for i, h in enumerate(heads):
        put(ws, 3, 1 + i, h, "head")
    for k in range(n):
        r = FIRST + k
        x = rows[k] if k < len(rows) else {}
        t, d, f = f"C{r}", f"D{r}", f"E{r}"
        put(ws, r, 1, k + 1)
        for col, val in [(2, x.get("name")), (3, x.get("type")), (4, x.get("det")), (5, x.get("ref")),
                         (9, "、".join(x["det_items"]) if x else None),
                         (10, "、".join(x["ref_items"]) if x else None),
                         (11, x.get("evidence")), (12, x.get("note")),
                         (13, "未確認" if x else None)]:
            put(ws, r, col, val, "in")
        tm = f"MATCH({t},{P}$A$12:$A$16,0)"      # 種別の位置
        put(ws, r, 6, f'=IF(OR({t}="",{d}="",{f}=""),"",INDEX({P}$B$20:$D$22,'
                      f'MATCH({f},INDEX({P}$E$12:$G$16,{tm},0),1),'
                      f'MATCH({d},INDEX({P}$B$12:$D$16,{tm},0),1)))')
        put(ws, r, 7, f'=IF(F{r}="","",INDEX({P}$B$4:$D$8,MATCH({t},{P}$A$4:$A$8,0),'
                      f'MATCH(F{r},{P}$B$3:$D$3,0)))')
        put(ws, r, 8, f'=IF({t}="","",INDEX({P}$E$4:$E$8,MATCH({t},{P}$A$4:$A$8,0)))')
    last = FIRST + n - 1
    add_list(ws, f"C{FIRST}:C{last}", kinds)
    add_list(ws, f"M{FIRST}:M{last}", ["未確認", "確認済", "要修正"])
    ws.freeze_panes = f"C{FIRST}"
    widths(ws, {"A": 6, "B": 28, "C": 8, "D": 7, "E": 7, "F": 8, "G": 6, "H": 8,
                "I": 40, "J": 30, "K": 28, "L": 30, "M": 10})


# ---------- FP集計 ----------
def build_summary(ws):
    put(ws, 1, 1, "FP集計(未調整FP)", "title")
    put(ws, 3, 2, "件数", "text")
    put(ws, 3, 6, "FP", "text")
    for i, h in enumerate(["種別", *R.LEVELS, "件数計", *R.LEVELS, "FP計", "概算FP"]):
        put(ws, 4, 1 + i, h, "head")
    for i, t in enumerate(R.TYPES):
        r = 5 + i
        sh, n = (DF, FIRST + N_DATA - 1) if t in ("ILF", "EIF") else (TF, FIRST + N_TRANS - 1)
        rng = lambda col: f"{sh}!${col}${FIRST}:${col}${n}"
        put(ws, r, 1, t)
        for j in range(3):
            cnt, fpc = "BCD"[j], "FGH"[j]
            put(ws, r, 2 + j, f"=COUNTIFS({rng('C')},$A{r},{rng('F')},{cnt}$4)")
            put(ws, r, 6 + j, f"=SUMIFS({rng('G')},{rng('C')},$A{r},{rng('F')},{fpc}$4)")
        put(ws, r, 5, f"=SUM(B{r}:D{r})")
        put(ws, r, 9, f"=SUM(F{r}:H{r})")
        put(ws, r, 10, f"=SUMIFS({rng('H')},{rng('C')},$A{r})")
    for r, label, a, b in [(10, "データファンクション計", 5, 6), (11, "トランザクション計", 7, 9)]:
        put(ws, r, 1, label)
        for c in range(2, 11):
            L = ws.cell(1, c).column_letter
            put(ws, r, c, f"=SUM({L}{a}:{L}{b})")
    put(ws, 12, 1, "合計")
    for c in range(2, 11):
        L = ws.cell(1, c).column_letter
        put(ws, 12, c, f"={L}10+{L}11")
    put(ws, 14, 1, "未調整FP合計(詳細法)")
    put(ws, 14, 2, "=I12")
    put(ws, 15, 1, "概算法の合計")
    put(ws, 15, 2, "=J12")
    put(ws, 16, 1, "参考:試算法(ILF件数×35 + EIF件数×15)")
    put(ws, 16, 2, f"=E5*{P}B30+E6*{P}B31")
    widths(ws, {"A": 42, **{c: 9 for c in "BCDEFGHIJ"}})


# ---------- 工数算出 ----------
def build_effort(ws):
    put(ws, 1, 1, "工数算出(開発5工程)", "title")
    items = [("詳細法FP", "=FP集計!B14", "0", "FP集計シートの詳細法の合計"),
             ("概算法FP", "=FP集計!B15", "0", "FP集計シートの概算法の合計"),
             ("採用方式", "詳細法", None, "リストから選ぶ(詳細法/概算法)"),
             ("採用FP", '=IF(B5="概算法",B4,B3)', "0", ""),
             ("生産性(人時/FP)", f"={P}B25", "0.0", "パラメータシートの値"),
             ("補正係数", f"={P}B26", "0.00", "パラメータシートの値"),
             ("開発5工程の総工数(人時)", "=B6*B7*B8", "#,##0.0", "採用FP × 生産性 × 補正係数"),
             ("人月", f"=B9/{P}B27", "0.00", "総工数 ÷ 人月換算時間")]
    for i, (label, v, fmt, memo) in enumerate(items):
        put(ws, 3 + i, 1, label)
        put(ws, 3 + i, 2, v, "in" if label == "採用方式" else "calc", fmt)
        put(ws, 3 + i, 3, memo, "text")
    add_list(ws, "B5", ["詳細法", "概算法"])
    widths(ws, {"A": 28, "B": 14, "C": 40})


# ---------- 工程別工数 ----------
def build_process(ws):
    put(ws, 1, 1, "工程別工数", "title")
    for i, h in enumerate(["工程", "比率", "正規化比率", "人時", "人月", "金額(円)"]):
        put(ws, 3, 1 + i, h, "head")
    for i in range(5):
        r, pr = 4 + i, 35 + i
        put(ws, r, 1, f"={P}A{pr}")
        put(ws, r, 2, f"={P}B{pr}", "calc", "0.0%")
        put(ws, r, 3, f"=B{r}/{P}$B$40", "calc", "0.0%")          # 比率 ÷ 比率合計
        put(ws, r, 4, f"=C{r}*工数算出!$B$9", "calc", "#,##0.0")
        put(ws, r, 5, f"=D{r}/{P}$B$27", "calc", "0.00")
        put(ws, r, 6, f"=E{r}*{P}$B$28", "calc", "#,##0")
    for r, label in [(9, "開発5工程 小計"), (10, "要件定義(外数)"), (11, "総合計")]:
        put(ws, r, 1, label)
    for c, fmt in [(2, "0.0%"), (3, "0.0%"), (4, "#,##0.0"), (5, "0.00"), (6, "#,##0")]:
        L = ws.cell(1, c).column_letter
        put(ws, 9, c, f"=SUM({L}4:{L}8)", "calc", fmt)
    # 要件定義は開発5工程に対する外数(率はパラメータシート)
    put(ws, 10, 2, f"={P}B29", "calc", "0.0%")
    put(ws, 10, 3, None)
    put(ws, 10, 4, "=D9*B10", "calc", "#,##0.0")
    put(ws, 10, 5, f"=D10/{P}$B$27", "calc", "0.00")
    put(ws, 10, 6, f"=E10*{P}$B$28", "calc", "#,##0")
    put(ws, 11, 2, None)
    put(ws, 11, 3, None)
    for c, fmt in [(4, "#,##0.0"), (5, "0.00"), (6, "#,##0")]:
        L = ws.cell(1, c).column_letter
        put(ws, 11, c, f"={L}9+{L}10", "calc", fmt)
    widths(ws, {"A": 22, "B": 10, "C": 12, "D": 12, "E": 10, "F": 16})


# ---------- 使い方 ----------
def build_howto(ws):
    put(ws, 1, 1, "FP見積テンプレートの使い方", "title")
    steps = ["【手順】",
             "1. 要件定義書をAIに渡し、prompts/fp_extraction_prompt.md のプロンプトで抽出結果(JSON)を得る。",
             "2. python tools/build_excel.py --input 抽出結果.json --output 出力.xlsx でExcelを作る。手入力する場合はこのテンプレートに直接記入する。",
             "3. レビュー: 根拠とメモを見ながら種別・DET・RET/FTRを確認し、レビュー列を更新する(未確認/確認済/要修正)。",
             "4. パラメータシートの重み・生産性・工程比率・単価を自社の値に調整する。",
             "5. FP集計・工数算出・工程別工数シートで結果を確認する。"]
    for i, s in enumerate(steps):
        put(ws, 3 + i, 1, s, "text")
    put(ws, 10, 1, "【入力セルの凡例】", "text")
    put(ws, 11, 2, "入力セル(青字・黄色)", "in")
    put(ws, 11, 3, "ここに入力する。値の変更が可能", "text")
    put(ws, 12, 2, "数式セル(黒字)", "calc")
    put(ws, 12, 3, "自動計算。上書きしない", "text")
    put(ws, 14, 1, "【記入例(トランザクションシートの1行分。例示のため明細シートには入れていない)】", "text")
    heads = ["No", "名称", "種別", "DET", "FTR", "複雑度", "FP", "概算FP", "DET項目", "FTR項目", "根拠", "メモ", "レビュー"]
    ex = [1, "顧客登録", "EI", "8", "1", "低(自動)", "3(自動)", "4(自動)",
          "顧客名、住所、電話番号、メールアドレス、担当者ID、顧客ID", "顧客", "機能一覧 F-01", "", "未確認"]
    for i, (h, v) in enumerate(zip(heads, ex)):
        put(ws, 15, 1 + i, h, "head")
        put(ws, 16, 1 + i, str(v))
    put(ws, 17, 1, "DET 8 = 項目6 + アクションとメッセージ2。複雑度・FP・概算FPは数式で求まる。データファンクションも同様に記入する(DET=項目数、RET=サブグループ数)。", "text")
    widths(ws, {"A": 6, "B": 28, "C": 12, "D": 7, "E": 7, "F": 10, "G": 8, "H": 10,
                "I": 44, "J": 14, "K": 16, "L": 10, "M": 10})


def build(js=None):
    js = js or {"data_functions": [], "transaction_functions": []}
    drows, trows = R.data_rows(js), R.trans_rows(js)
    if len(drows) > N_DATA or len(trows) > N_TRANS:
        raise SystemExit(f"行数オーバー: データ{len(drows)}/{N_DATA}、トランザクション{len(trows)}/{N_TRANS}")
    wb = Workbook()
    ws = wb.active
    ws.title = "使い方"
    build_howto(ws)
    build_params(wb.create_sheet("パラメータ"))
    build_detail(wb.create_sheet(DF), "データファンクション(ILF/EIF)", ["ILF", "EIF"], N_DATA, "RET", drows)
    build_detail(wb.create_sheet(TF), "トランザクション(EI/EO/EQ)", ["EI", "EO", "EQ"], N_TRANS, "FTR", trows)
    build_summary(wb.create_sheet("FP集計"))
    build_effort(wb.create_sheet("工数算出"))
    build_process(wb.create_sheet("工程別工数"))
    wb.calculation.fullCalcOnLoad = True
    return wb


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="FP見積Excelを生成する")
    ap.add_argument("--input", help="抽出結果JSON(省略時は空のテンプレート)")
    ap.add_argument("--output", required=True, help="出力xlsx")
    a = ap.parse_args()
    data = json.loads(Path(a.input).read_text(encoding="utf-8")) if a.input else None
    build(data).save(a.output)
    # Windowsで出力を他のプログラムが受け取る場合(Claude Codeなど)、既定の文字コードでは文字化けするためUTF-8にする
    if not sys.stdout.isatty():
        sys.stdout.reconfigure(encoding="utf-8")
    print(f"出力: {a.output}")
