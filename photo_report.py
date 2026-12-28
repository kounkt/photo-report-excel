"""作業写真を、Excel の報告書テンプレートの枠へ自動で貼る。

写真の分類そのもの（画像 AI の呼び出し）は classify 関数として外から渡す。
この見本では、分類の結果を CSV（labels.csv）から読む。
"""
from __future__ import annotations

import argparse
import csv
import io
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XlImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image, ImageOps

CATEGORIES = ["共用通路", "階段", "手すり", "ゴミ置き場", "エントランス", "共用灯",
              "エレベーター", "集合郵便受", "メーター類", "排水口・ドレン", "駐車場・駐輪場", "建物周り他"]
SHEET_AFTER, SHEET_BOTH = "作業後のみ", "作業前後"
EXTS = {".jpg", ".jpeg", ".png"}
OTHER_PHOTOS = {".heic", ".heif", ".webp", ".bmp", ".tif", ".tiff", ".gif"}   # 開けないので一覧に出す
OUT_NAME = "報告書"
MIN_CONFIDENCE = 0.7


@dataclass(frozen=True)
class Label:
    category: str       # CATEGORIES のどれか。分からない時は空
    state: str          # 「前」か「後」
    confidence: float


@dataclass(frozen=True)
class Slot:
    row: int            # 枠の左上のセル（結合セルの左上）
    col: int


Classify = Callable[[Path], Label]


def find_slots(ws) -> dict[tuple[str, str], Slot]:
    """テンプレートに書かれた目印「[[階段/後]]」を探す。枠の位置をプログラムに書かない。"""
    slots = {}
    for row in ws.iter_rows():
        for cell in row:
            v = cell.value
            if isinstance(v, str) and v.startswith("[[") and v.endswith("]]"):
                category, _, state = v[2:-2].partition("/")
                slots[(category, state or "後")] = Slot(cell.row, cell.column)
    return slots


def box_pixels(ws, slot: Slot) -> tuple[int, int]:
    """枠（結合セル）の大きさを画素で返す。"""
    r1 = r2 = slot.row
    c1 = c2 = slot.col
    for m in ws.merged_cells.ranges:
        if m.min_row == slot.row and m.min_col == slot.col:
            r2, c2 = m.max_row, m.max_col
            break
    width = sum(int((ws.column_dimensions[get_column_letter(c)].width or 8.43) * 7 + 5) for c in range(c1, c2 + 1))
    height = sum(int((ws.row_dimensions[r].height or 15) * 96 / 72) for r in range(r1, r2 + 1))
    return width, height


def fit(size: tuple[int, int], box: tuple[int, int], pad: int = 4) -> tuple[int, int]:
    """縦横の比を保ったまま、枠からはみ出さない最大の大きさ。"""
    w, h = size
    k = min((box[0] - pad * 2) / w, (box[1] - pad * 2) / h)
    return max(1, int(w * k)), max(1, int(h * k))


def shrink(path: Path, box: tuple[int, int]) -> tuple[io.BytesIO, tuple[int, int]]:
    """写真の向きを直し、枠の2倍の細かさまで縮める（印刷でも粗く見えず、ファイルは軽い）。"""
    with Image.open(path) as im:
        im.draft("RGB", (box[0] * 2, box[1] * 2))
        im = ImageOps.exif_transpose(im).convert("RGB")
        shown = fit(im.size, box)
        im.thumbnail((shown[0] * 2, shown[1] * 2), Image.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=82)
    buf.seek(0)
    return buf, shown


def place(ws, slot: Slot, path: Path) -> None:
    box = box_pixels(ws, slot)
    buf, (w, h) = shrink(path, box)
    img = XlImage(buf)
    marker = AnchorMarker(col=slot.col - 1, row=slot.row - 1,
                          colOff=pixels_to_EMU((box[0] - w) // 2 if slot_is_single_col(ws, slot) else 4),
                          rowOff=pixels_to_EMU(4))
    img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(pixels_to_EMU(w), pixels_to_EMU(h)))
    ws.add_image(img)


def slot_is_single_col(ws, slot: Slot) -> bool:
    return not any(m.min_row == slot.row and m.min_col == slot.col and m.max_col > m.min_col
                   for m in ws.merged_cells.ranges)


def make_report(folder: Path, template: Path, out: Path, classify: Classify) -> list[list[str]]:
    """1物件ぶんの報告書を作り、人が見るべき点の一覧を返す。元の写真とテンプレートは書き換えない。"""
    notes: list[list[str]] = []
    best: dict[tuple[str, str], tuple[float, Path]] = {}
    photos = sorted(p for p in folder.iterdir() if p.suffix.lower() in EXTS)
    notes += [[folder.name, p.name, "対応していない形式の写真", p.suffix]
              for p in sorted(folder.iterdir()) if p.suffix.lower() in OTHER_PHOTOS]
    for p in photos:
        try:
            with Image.open(p) as im:
                im.verify()
            lab = classify(p)
        except Exception as e:  # 1枚の失敗で全体を止めない
            notes.append([folder.name, p.name, "読み込めない写真", type(e).__name__])
            continue
        if lab.category not in CATEGORIES or lab.confidence < MIN_CONFIDENCE:
            notes.append([folder.name, p.name, "判別できない写真", f"{lab.category or '分類なし'} {lab.confidence:.2f}"])
            continue
        key = (lab.category, lab.state)
        if key in best:
            keep, drop = (best[key][1], p) if best[key][0] >= lab.confidence else (p, best[key][1])
            notes.append([folder.name, drop.name, "同じ枠に2枚目", f"{lab.category}/{lab.state}・使った写真 {keep.name}"])
        if key not in best or lab.confidence > best[key][0]:
            best[key] = (lab.confidence, p)

    wb = load_workbook(template)
    use = SHEET_BOTH if any(state == "前" for _, state in best) else SHEET_AFTER
    ws = wb[use]
    for key, slot in find_slots(ws).items():
        ws.cell(slot.row, slot.col).value = None
        if key in best:
            place(ws, slot, best[key][1])
        else:
            notes.append([folder.name, "", "写真が足りない", "/".join(key)])
    for name in (SHEET_AFTER, SHEET_BOTH):
        if name != use:
            del wb[name]
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return notes


def labels_from_csv(folder: Path) -> Classify:
    """見本用の分類。labels.csv（写真, 分類, 前後, 確からしさ）を読む。"""
    with open(folder / "labels.csv", encoding="utf-8-sig", newline="") as f:
        table = {r[0]: Label(r[1], r[2], float(r[3])) for r in csv.reader(f)}
    return lambda p: table.get(p.name, Label("", "後", 0.0))


def property_folders(root: Path, out: Path) -> list[Path]:
    """物件のフォルダを並べる。出力先は除く。物件のフォルダが無ければ、選んだ所を1物件とする。"""
    subs = sorted(d for d in root.iterdir() if d.is_dir() and d.resolve() != out.resolve())
    return subs or ([root] if loose_photos(root) else [])


def loose_photos(root: Path) -> list[Path]:
    return sorted(p for p in root.iterdir() if p.suffix.lower() in EXTS | OTHER_PHOTOS)


def run(root: Path, template: Path, out: Path) -> tuple[int, int]:
    """作れた報告書の数と、確認する所の数を返す。"""
    folders = property_folders(root, out)
    made = 0
    notes = [] if folders == [root] else [["", p.name, "物件のフォルダに入っていない写真", ""] for p in loose_photos(root)]
    for d in folders:
        try:
            notes += make_report(d, template, out / f"{d.name}.xlsx", labels_from_csv(d))
            made += 1
        except Exception as e:
            notes.append([d.name, "", "報告書を作れなかった", f"{type(e).__name__}: {e}"])
    out.mkdir(parents=True, exist_ok=True)
    with open(out / "確認リスト.csv", "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows([["物件", "写真", "内容", "詳しく"], *notes])
    return made, len(notes)


def gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox
    base = Path(sys.executable if getattr(sys, "frozen", False) else __file__).parent
    win = tk.Tk()
    win.title("作業報告書をつくる")

    def go():
        d = filedialog.askdirectory(title="写真のフォルダを選ぶ")
        if d:
            n, k = run(Path(d), base / "template.xlsx", Path(d) / OUT_NAME)
            messagebox.showinfo("できました", f"報告書 {n}件を作りました。\n確かめる所 {k}件は「確認リスト.csv」にあります。")
    tk.Button(win, text="写真のフォルダを選んで、報告書をつくる", command=go, padx=30, pady=20).pack(padx=30, pady=30)
    win.mainloop()


def main() -> None:
    a = argparse.ArgumentParser()
    a.add_argument("root", nargs="?", type=Path)
    a.add_argument("--template", type=Path, default=Path("template.xlsx"))
    a.add_argument("--out", type=Path, default=Path("out"))
    o = a.parse_args()
    if o.root is None:
        return gui()
    t = time.perf_counter()
    n, k = run(o.root, o.template, o.out)
    print(f"reports={n} notes={k} seconds={time.perf_counter() - t:.1f}")


if __name__ == "__main__":
    main()
