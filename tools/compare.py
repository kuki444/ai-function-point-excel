"""参照値と各実行の抽出結果を比較し、Markdownを標準出力に出す。

使い方: python tools/compare.py 参照.json 実行1.json 実行2.json ...
トランザクションの突き合わせキーは evidence 中の最初の F-数字、データファンクションは名称。
"""
import json
import re
import sys
from pathlib import Path

import fp_rules as R


def load(path):
    js = json.loads(Path(path).read_text(encoding="utf-8"))
    return R.data_rows(js), R.trans_rows(js)


def keyed(rows, use_fid):
    """キー → 行。同じキーが重複したら #2, #3 を付ける。"""
    out, seen = {}, {}
    for r in rows:
        m = re.search(r"F-\d+", r["evidence"]) if use_fid else None
        k = m.group() if m else r["name"]
        seen[k] = seen.get(k, 0) + 1
        out[k if seen[k] == 1 else f"{k}#{seen[k]}"] = r
    return out


def fp_of(r):
    return R.fp(r["type"], r["det"], r["ref"])


def cell(r):
    """種別/DET/RETまたはFTR/複雑度/FP"""
    c = R.complexity(r["type"], r["det"], r["ref"]) or "-"
    return f"{r['type']}/{r['det']}/{r['ref']}/{c}/{fp_of(r)}"


def summary_table(labels, runs):
    head = ["種別"] + [f"{lb} {x}" for lb in labels for x in ("件数", "FP")]
    print("### (a) 種別ごとの件数とFP\n")
    print("| " + " | ".join(head) + " |")
    print("|" + "---|" * len(head))
    stats = [{t: (sum(r["type"] == t for r in rows), sum(fp_of(r) for r in rows if r["type"] == t))
              for t in R.TYPES} for rows in runs]
    for t in R.TYPES:
        print(f"| {t} | " + " | ".join(f"{s[t][0]} | {s[t][1]}" for s in stats) + " |")
    tot = [(sum(v[0] for v in s.values()), sum(v[1] for v in s.values())) for s in stats]
    print("| 合計 | " + " | ".join(f"{n} | {f}" for n, f in tot) + " |")
    ref = tot[0][1]
    diff = ["", "-"] + [x for _, f in tot[1:] for x in ("", f"{f - ref:+d}")]
    pct = ["", "-"] + [x for _, f in tot[1:] for x in ("", f"{(f - ref) / ref * 100:+.1f}%" if ref else "-")]
    print("| 参照との差(FP) | " + " | ".join(diff) + " |")
    print("| 参照との差(%) | " + " | ".join(pct) + " |")


def diff_table(title, labels, tables, show_key):
    print(f"\n### {title}\n")
    head = ["キー", "名称"] if show_key else ["名称"]
    head += labels
    print("| " + " | ".join(head) + " |")
    print("|" + "---|" * len(head))
    for k in dict.fromkeys(k for t in tables for k in t):   # 参照の順 → 各実行にだけある順
        cells = [cell(t[k]) if k in t else "-" for t in tables]
        cells[1:] = [c + (" ※" if c != cells[0] else "") for c in cells[1:]]
        name = next(t[k]["name"] for t in tables if k in t).replace("|", "\\|")
        lead = [k, name] if show_key else [name]
        print("| " + " | ".join(lead + cells) + " |")


def main(paths):
    sys.stdout.reconfigure(encoding="utf-8")
    labels = ["参照"] + [Path(p).stem for p in paths[1:]]
    loaded = [load(p) for p in paths]
    summary_table(labels, [d + t for d, t in loaded])
    print("\n### (b) 機能ごとの対比\n\n各セルは 種別/DET/RETまたはFTR/複雑度/FP。※は参照値と異なるセル、- は該当なし。")
    diff_table("データファンクション", labels, [keyed(d, False) for d, _ in loaded], False)
    diff_table("トランザクション", labels, [keyed(t, True) for _, t in loaded], True)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    main(sys.argv[1:])
