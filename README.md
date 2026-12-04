# 生成AIによるFP抽出と工程別工数Excel

要件定義書から生成AI(Claude)でファンクションポイント(FP、IFPUG法)の計測項目を抽出し、Excelで未調整FP、総工数、工程別工数、概算金額までを求めるためのプロンプト、スクリプト、Excelテンプレート、検証データです。

AIには項目名のリストと根拠だけを出力させ、DET・RET・FTRの個数はスクリプト、複雑度・FP・工数はExcelの数式で求めます。解説記事はQiitaにあります。

- Claude Codeへの指示の出し方: https://qiita.com/kukid444/items/9a1630c4fde4c4edeb61
- FP見積もりの手順とExcel: <2本目のURL>

## ディレクトリ構成

```
requirements/   サンプル要件定義書(架空、3件)
prompts/        FP抽出プロンプト(fp_extraction_prompt.md)
tools/          build_excel.py(JSON→Excel)、fp_rules.py(計測ルールの定数)、
                compare.py(参照値との比較)、recalc.ps1(Excel COMで再計算)
reference/      参照値(3件)
ai_output/      AIの抽出結果
  *.json          1回目の検証(3件 × Opus/Sonnet × 2回、2026-12-03)
  demo/           2回目の検証(同じ12回をCLIから実行、2026-12-04)
  01_sonnet_cli.json    ヘッドレス実行(claude -p)の結果
  screenshot_runs/      記事の画面を撮るために実行した結果
excel/          Excelテンプレートと、3件の計算結果(1回目のOpus 1回目の抽出から生成)
verification/   参照値と抽出結果の比較表(compare_0X.md が1回目、compare_0X_round2.md が2回目)
```

## 使い方

1. `prompts/fp_extraction_prompt.md` のプロンプトの末尾に要件定義書を貼り付けてAIに渡し、出力されたJSONを保存します。
2. Excelを生成します(Python 3 と openpyxl が必要。リポジトリのルートで実行)。

```bash
pip install -r requirements.txt
python tools/build_excel.py --input ai_output/01_opus_run1.json --output excel/01_equipment_lending.xlsx
python tools/compare.py reference/01_equipment_lending.json ai_output/01_opus_run1.json ai_output/01_sonnet_run1.json
```

`--input` を省略すると空のテンプレートを出力します。生成したExcelはExcelで開くと再計算されます。Excelを開かずに値を確定させたい場合は、`tools/recalc.ps1 -Path <xlsxの絶対パス>` で再計算できます(Windows、Excelが必要)。

3. Excelのレビュー列を使って抽出結果を確認し、パラメータシートの係数を自社の値に置き換えます。

## 検証結果の要約

架空の要件定義書3件を、Claude の Opus と Sonnet で各2回、独立したセッションで抽出しました(2026年12月)。値は未調整FPです。

| 題材 | 機能数 | 参照値 | Opus 1回目 | Opus 2回目 | Sonnet 1回目 | Sonnet 2回目 |
|---|---|---|---|---|---|---|
| 備品貸出管理 | 19 | 85 | 85 | 85 | 85 | 85 |
| 勤怠・休暇申請 | 25 | 120 | 122 | 122 | 120 | 120 |
| 通販バックオフィス | 36 | 168 | 168 | 168 | 168 | 168 |

翌日、同じ12回をClaude CodeのCLIからもう一度実行したところ、未調整FPは上の表とまったく同じでした。ただし2回目は参照値のファイルがあるフォルダで実行しており、独立性は1回目より弱い条件です。

機能単位の比較は `verification/` を参照してください。

## 注意

- 参照値はFP計測の有資格者ではなく、AIが計測ルールに沿って作成したものです。一致はルールを明文化したときの再現性を示すもので、IFPUG法として正しいことの証明ではありません。
- 要件定義書は検証用に整えて書いた架空のものです。実案件の文書での精度は未検証です。
- プロンプトには、IFPUGの公式ルールと異なる可能性のある規約(アクションとメッセージで一律DET+2、範囲指定は2項目など)を含みます。調整係数(VAF)は扱いません。
- 生産性(10.6人時/FP)と工程比率は、IPA「ソフトウェア開発分析データ集2022」の中央値です。要件定義の率(10%)、人月単価(100万円)、人月換算時間(160時間)は仮値です。自社の実績で置き換えてください。

## ライセンス

MIT License です。[LICENSE](LICENSE) を参照してください。サンプルの要件定義書、プロンプト、スクリプト、Excelテンプレートは、自由に利用・改変できます。
