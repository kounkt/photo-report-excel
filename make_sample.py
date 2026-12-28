"""架空の写真とテンプレートを作る。使い方: python make_sample.py <置き場> <物件の数>"""
import csv, random, sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from PIL import Image, ImageDraw
from photo_report import CATEGORIES, SHEET_AFTER, SHEET_BOTH


def template(path: Path) -> None:
    wb = Workbook(); wb.remove(wb.active)
    line = Border(*[Side(style="thin")] * 4)
    for name, states, cols in ((SHEET_AFTER, ["後"], 3), (SHEET_BOTH, ["前", "後"], 2)):
        ws = wb.create_sheet(name)
        ws["A1"] = f"清掃作業 報告書（{name}）"; ws["A1"].font = Font(size=16, bold=True)
        for c in "ABC"[:cols]:
            ws.column_dimensions[c].width = 32
        cells = [(c, s) for c in CATEGORIES for s in states]
        for i, (cat, st) in enumerate(cells):
            r, c = 3 + (i // cols) * 2, 1 + i % cols
            ws.cell(r, c, f"{cat}（作業{st}）").alignment = Alignment(horizontal="center")
            ws.cell(r + 1, c, f"[[{cat}/{st}]]").border = line
            ws.row_dimensions[r + 1].height = 130
    wb.save(path)


def photo(path: Path, text: str, seed: int, size=(4000, 3000)) -> None:
    rnd = random.Random(seed)
    im = Image.effect_noise((size[0] // 8, size[1] // 8), 60).resize(size).convert("RGB")
    d = ImageDraw.Draw(im)
    for _ in range(12):
        x, y = rnd.randrange(size[0]), rnd.randrange(size[1])
        d.rectangle([x, y, x + 700, y + 500], fill=tuple(rnd.randrange(60, 220) for _ in range(3)))
    d.text((200, 200), text, fill="white", font_size=200)
    im.save(path, quality=88)


def main(root: Path, n: int) -> None:
    root.mkdir(parents=True, exist_ok=True)
    template(root.parent / "template.xlsx")
    pool = []
    for i in range(12):
        p = root.parent / f"pool{i:02}.jpg"
        photo(p, f"SAMPLE {i + 1}", i); pool.append(p.read_bytes()); p.unlink()
    for k in range(n):
        d = root / f"物件{k + 1:03}"; d.mkdir(exist_ok=True)
        both = k % 4 == 3
        labels = [(c, s) for c in CATEGORIES[:6 if both else 12] for s in (["前", "後"] if both else ["後"])]
        rows = []
        for i, (c, s) in enumerate(labels):
            name = f"IMG_{i + 1:04}.jpg"
            (d / name).write_bytes(pool[i])
            rows.append([name, c, s, "0.95"])
        with open(d / "labels.csv", "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows(rows)


if __name__ == "__main__":
    main(Path(sys.argv[1]), int(sys.argv[2]))
