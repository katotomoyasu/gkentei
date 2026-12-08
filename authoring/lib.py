"""G検定 問題作成の共通ライブラリ。

各バッチ（authoring/bNN_*.py）は META と QUESTIONS を定義し、lib.run(META, QUESTIONS) を呼ぶ。
- 正解位置は、バッチごとに A〜D が均等になるよう乱数（固定シード）で割り当てる
- 自動チェック（重複・選択肢の偏り・難易度配分・否定問題の比率など）を通してから Excel を出力する
- Excel は nihongoapp の既存3シート（問題／詳細解説／管理データ）＋ 「評価」シート
  （評価シートは変換スクリプトの対象外。アプリには影響しない）
"""
import difflib
import glob
import json
import os
import random
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "questions-source")
MASTER = os.path.join(ROOT, "category-master.json")
DATE = "20261205"
STAR = {1: "★", 2: "★★", 3: "★★★"}
LET = "ABCD"
SYLLABUS = "G検定シラバス2024 第1.4版（2026/5/11）"
NEG_WORDS = ("適切でない", "誤っている", "誤り", "含まれない", "当てはまらない", "ない」もの")


def Q(diff, src, text, ans, why, w1, e1, w2, e2, w3, e3, review=None):
    """1問を定義する。review は評価パスで付与する dict。"""
    return dict(diff=diff, src=src, text=text, ans=ans, why=why,
                wrongs=[(w1, e1), (w2, e2), (w3, e3)], review=review or {})


def assign_letters(n, seed):
    base = [LET[i % 4] for i in range(n)]
    rng = random.Random(seed)
    for _ in range(1000):
        rng.shuffle(base)
        if all(not (base[i] == base[i + 1] == base[i + 2]) for i in range(n - 2)):
            return base
    return base


def load_existing_texts(exclude_prefix):
    texts = []
    for f in glob.glob(os.path.join(OUT, "**", "current", "*.xlsx"), recursive=True):
        if os.path.basename(f).startswith(exclude_prefix):
            continue
        try:
            ws = openpyxl.load_workbook(f, read_only=True)["問題"]
        except Exception:
            continue
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r and isinstance(r[0], (int, float)) and r[2]:
                texts.append(str(r[2]))
    return texts


STEM_TAILS = ("として、最も適切なものはどれか。", "として最も適切なものはどれか。", "最も適切なものはどれか。",
              "を何と呼ぶか。", "はどれか。", "どれか。", "の説明として、")


def core(text):
    t = text
    for w in STEM_TAILS:
        t = t.replace(w, "")
    return t


def final_diff(q):
    """評価パスで見直した難易度があれば、それを最終的な難易度として使う。"""
    return q["review"].get("diff2", q["diff"])


def check(meta, qs, letters):
    """自動チェック。(errors, warnings, stats) を返す。"""
    errors, warnings = [], []
    n = len(qs)
    texts = [q["text"] for q in qs]
    for i, q in enumerate(qs, 1):
        ch = [q["ans"]] + [w for w, _ in q["wrongs"]]
        if len(set(ch)) != 4:
            errors.append(f"No.{i}: 選択肢が重複しています")
        if not all(ch):
            errors.append(f"No.{i}: 空の選択肢があります")
        if q["diff"] not in (1, 2, 3):
            errors.append(f"No.{i}: 難易度が不正です")
        if not q["why"] or any(not e for _, e in q["wrongs"]):
            errors.append(f"No.{i}: 解説が不足しています")
        if "_" in q["text"] and False:
            pass
        if q["text"].count("（") != q["text"].count("）"):
            warnings.append(f"No.{i}: 括弧の対応を確認してください")
    # バッチ内の重複
    for i in range(n):
        for j in range(i + 1, n):
            r = difflib.SequenceMatcher(None, core(texts[i]), core(texts[j])).ratio()
            if r > 0.75:
                warnings.append(f"No.{i+1} と No.{j+1}: 問題文が類似（{r:.2f}）")
    # 既存問題との重複
    prefix = f"{meta['subject']}_{meta['category']}_{meta['sub']}_"
    existing = load_existing_texts(prefix)
    for i, t in enumerate(texts, 1):
        for e in existing:
            if difflib.SequenceMatcher(None, core(t), core(e)).ratio() > 0.8:
                warnings.append(f"No.{i}: 既存問題と類似: {e[:30]}…")
                break
    # 正解が最長になる割合（長い選択肢＝正解の偏り）
    longest = 0
    for q in qs:
        ch = [q["ans"]] + [w for w, _ in q["wrongs"]]
        if len(q["ans"]) == max(len(c) for c in ch) and len(q["ans"]) > min(len(c) for c in ch):
            longest += 1
    ratio_longest = longest / n
    clearly = sum(1 for q in qs if len(q["ans"]) >= 20 and len(q["ans"]) > 1.15 * max(len(w) for w, _ in q["wrongs"]))
    if ratio_longest > 0.5:
        warnings.append(f"正解が最長の選択肢になる割合が高い: {ratio_longest:.0%}")
    if clearly / n > 0.15:
        warnings.append(f"正解が明らかに長い（最長の誤答の1.15倍超）問題が多い: {clearly}/{n}")
    neg = sum(1 for q in qs if any(w in q["text"] for w in NEG_WORDS))
    if neg / n > 0.15:
        warnings.append(f"否定形の問題が多い: {neg}/{n}")
    dist = {d: sum(1 for q in qs if final_diff(q) == d) for d in (1, 2, 3)}
    cnt = {l: letters.count(l) for l in LET}
    stats = dict(n=n, 難易度=dist, 正解位置=cnt, 正解が最長=f"{ratio_longest:.0%}", 明らかに長い=clearly, 否定形=neg)
    return errors, warnings, stats


def apply_ov(questions, ov, min_ratio=0.25):
    """選択肢の書き換え（長さの調整）を適用する。番号のずれを防ぐため、
    元の選択肢と似ていない書き換え（別の問題向けの内容）はエラーにする。"""
    for i, (a, w1, w2, w3) in ov.items():
        q = questions[i - 1]
        olds = [q["ans"]] + [w for w, _ in q["wrongs"]]
        for k, (o, n) in enumerate(zip(olds, [a, w1, w2, w3])):
            r = difflib.SequenceMatcher(None, o, n).ratio()
            if r < min_ratio:
                raise SystemExit(f"番号のずれの疑い: No.{i} 選択肢{k}: {o[:20]}… → {n[:20]}…（類似度 {r:.2f}）")
        q["ans"] = a
        q["wrongs"] = [(w, e) for w, (_, e) in zip([w1, w2, w3], q["wrongs"])]


def register_category(meta):
    m = json.load(open(MASTER, encoding="utf-8"))
    key = meta["subject"]
    entry = m.setdefault(key, dict(exam="G検定", category=meta["category"],
                                   categorySlug=key.lower(), subcategories={}))
    assert entry["category"] == meta["category"], (key, entry["category"], meta["category"])
    entry["subcategories"][meta["sub"]] = meta["slug"]
    json.dump(m, open(MASTER, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    open(MASTER, "a").write("\n")


HDR = PatternFill("solid", fgColor="DDEBF7")
WRAP = Alignment(wrap_text=True, vertical="top")


def _style(ws, widths, header=True):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    for row in ws.iter_rows():
        for c in row:
            c.alignment = WRAP
    if header:
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = HDR


def write_excel(meta, qs, letters):
    subject, cat, sub = meta["subject"], meta["category"], meta["sub"]
    title = f"{DATE}_{subject}_{cat}_{sub}_問題_v{meta.get('ver', 1)}"
    wb = openpyxl.Workbook()
    wm = wb.active
    wm.title = "問題"
    wd = wb.create_sheet("詳細解説")
    wk = wb.create_sheet("管理データ")
    wr = wb.create_sheet("評価")
    wm.append(["No", "難易度", "問題文", "選択肢A", "選択肢B", "選択肢C", "選択肢D", "回答", "結果", "解説（選択後に表示）", "出典"])
    wd.append(["No", "難易度", "問題文", "正解", "選択肢A", "選択肢B", "選択肢C", "選択肢D", "なぜ正解か", "各選択肢の解説（A〜D全て）", "出典"])
    wr.append(["No", "判定", "シラバス項目", "事実確認", "難易度（作成時）", "難易度（評価）", "誤答の質", "最新性", "評価メモ・根拠"])
    answers, counts, included = [], {1: 0, 2: 0, 3: 0}, 0
    for i, (q, letter) in enumerate(zip(qs, letters), 1):
        rv = q["review"]
        status = rv.get("status", "未評価")
        wr.append([i, status, q["src"], rv.get("fact", ""), STAR[q["diff"]],
                   STAR[final_diff(q)], rv.get("distractor", ""),
                   rv.get("fresh", ""), rv.get("note", "")])
        if status == "要確認":
            continue  # アプリの問題集には入れない
        pos = LET.index(letter)
        choices, exps = [None] * 4, [None] * 4
        wi = iter(q["wrongs"])
        for k in range(4):
            if k == pos:
                choices[k], exps[k] = q["ans"], "（正解）" + q["why"]
            else:
                choices[k], exps[k] = next(wi)
        detail = "\n".join(f"{LET[k]}：{exps[k]}" for k in range(4))
        src = f"{SYLLABUS} {q['src']}"
        r = wm.max_row + 1
        wm.append([i, STAR[final_diff(q)], q["text"], *choices, None,
                   f'=IF(H{r}="","",IF(H{r}="{letter}","〇","×"))', q["why"], src])
        wd.append([i, STAR[final_diff(q)], q["text"], letter, *choices, q["why"], detail, src])
        answers.append((i, letter))
        counts[final_diff(q)] += 1
        included += 1
    wk.append(["タイトル", title])
    wk.append(["総問題数", included])
    wk.append(["★ 初級", counts[1]])
    wk.append(["★★ 中級", counts[2]])
    wk.append(["★★★ 上級", counts[3]])
    wk.append([])
    wk.append(["No", "正解"])
    for a in answers:
        wk.append(list(a))
    _style(wm, [5, 8, 50, 30, 30, 30, 30, 6, 6, 60, 36])
    _style(wd, [5, 8, 50, 6, 28, 28, 28, 28, 60, 90, 36])
    _style(wk, [14, 50], header=False)
    _style(wr, [5, 8, 28, 10, 10, 10, 10, 10, 80])
    folder = os.path.join(OUT, f"{subject}_{cat}", sub, "current")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, f"{subject}_{cat}_{sub}_v{meta.get('ver', 1):02d}_{DATE}.xlsx")
    wb.save(path)
    return path, included


def run(meta, qs, write=True):
    letters = assign_letters(len(qs), meta.get("seed", 1))
    errors, warnings, stats = check(meta, qs, letters)
    print(f"[{meta['subject']} {meta['sub']}] 統計: {stats}")
    for w in warnings:
        print("  警告:", w)
    for e in errors:
        print("  エラー:", e)
    if errors:
        sys.exit(1)
    if not write:
        return
    path, included = write_excel(meta, qs, letters)
    register_category(meta)
    unrev = sum(1 for q in qs if q["review"].get("status", "未評価") == "未評価")
    print(f"出力: {path}\n  取り込み対象 {included}問 / 作成 {len(qs)}問 / 未評価 {unrev}問")
