"""gkentei の Excel と category-master を nihongoapp に同期し、変換して検証する。
使い方: python3 -I authoring/sync_to_app.py   （nihongoapp は /home/user/nihongoapp にある前提）
検証: 変換前後で、G検定以外の問題とG検定の既存問題が変わっていないこと（新規追加のみ）を確認する。
"""
import json, os, shutil, subprocess, sys, glob

G = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
A = os.environ.get("NIHONGOAPP", "/home/user/nihongoapp")
QJ = os.path.join(A, "site/src/data/questions.json")

before = {q["id"]: q for q in json.load(open(QJ, encoding="utf-8"))["questions"]}

# 1) Excel をコピー（G検定の current/ 配下のみ。古い版は archive へ退避しない＝バージョン運用は別途）
for f in glob.glob(os.path.join(G, "questions-source/G*/**/current/*.xlsx"), recursive=True):
    rel = os.path.relpath(f, os.path.join(G, "questions-source"))
    dst = os.path.join(A, "questions-source", rel)
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(f, dst)

# 2) category-master をマージ（G検定のキーだけ上書き）
gm = json.load(open(os.path.join(G, "category-master.json"), encoding="utf-8"))
mp = os.path.join(A, "site/src/data/category-master.json")
am = json.load(open(mp, encoding="utf-8"))
am.update(gm)
json.dump(am, open(mp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
open(mp, "a").write("\n")

# 3) 変換
r = subprocess.run(["node", "convert-questions.mjs"], cwd=os.path.join(A, "scripts"), capture_output=True, text=True)
out = (r.stdout + r.stderr)
print("\n".join(l for l in out.splitlines() if "[NG]" in l or "エラー" in l or "警告" in l or "全" in l))
if r.returncode != 0:
    print(out); sys.exit(1)

# 4) 検証
after = {q["id"]: q for q in json.load(open(QJ, encoding="utf-8"))["questions"]}
changed = [i for i in before if before[i] != after.get(i)]
removed = [i for i in before if i not in after]
new = [i for i in after if i not in before]
print(f"既存 {len(before)}問: 変更 {len(changed)} / 削除 {len(removed)} / 新規 {len(new)} → 合計 {len(after)}問")
if changed or removed:
    print("変更・削除された ID（要確認）:", (changed + removed)[:10]); sys.exit(2)
