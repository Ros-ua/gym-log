"""Переводит лист «План» из gym_plan.xlsx в plan.json и раскладывает картинки по id упражнений."""
import sys, json, re, os, shutil, hashlib
import openpyxl

xlsx, imgs_dir, out_dir = sys.argv[1], sys.argv[2], sys.argv[3]
ws = openpyxl.load_workbook(xlsx).worksheets[0]
os.makedirs(os.path.join(out_dir, "img"), exist_ok=True)

days, cur = [], None
by_hash = {}
for r in range(4, ws.max_row + 1):
    a = ws.cell(r, 1).value
    if not a:
        continue
    if ws.cell(r, 2).value is None:  # строка-заголовок дня
        m = re.search(r"ДЕНЬ (\d+)\s*—\s*(.+)", a)
        block = re.search(r"БЛОК ([AB])", a)
        n = int(m.group(1))
        title = m.group(2).strip()
        rest = "ОТДЫХ" in title
        code = "REST" if rest else f"{block.group(1)}{(n - 1) % 4 + 1}"
        cur = {"n": n, "code": code, "title": title.split(",")[0].capitalize() if rest else title.title().replace(" + ", " + "),
               "rest": rest, "exercises": []}
        days.append(cur)
        continue
    sets, reps = ws.cell(r, 3).value.split("×", 1)
    ex_id = f"d{cur['n']}e{len(cur['exercises']) + 1}"
    ex = {"id": ex_id, "name": a, "muscle": ws.cell(r, 2).value, "sets": int(sets),
          "reps": reps.strip(), "how": ws.cell(r, 7).value}
    for kind in ("tech", "where"):
        src = os.path.join(imgs_dir, f"r{r:02d}_{kind}.jpg")
        if os.path.exists(src):
            data = open(src, "rb").read()
            h = hashlib.sha256(data).hexdigest()[:10]
            name = by_hash.setdefault(h, f"{kind}_{h}.jpg")
            shutil.copyfile(src, os.path.join(out_dir, "img", name))
            ex[kind] = "img/" + name
    cur["exercises"].append(ex)

plan = {"title": ws.cell(1, 1).value, "note": ws.cell(2, 1).value, "days": days}
with open(os.path.join(out_dir, "plan.json"), "w", encoding="utf-8") as f:
    json.dump(plan, f, ensure_ascii=False, indent=1)
for d in days:
    print(d["n"], d["code"], d["title"], len(d["exercises"]))
print("images:", len(by_hash))
