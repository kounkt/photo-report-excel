import csv, hashlib, io, sys
from pathlib import Path
import pytest
from openpyxl import load_workbook
from PIL import Image
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import make_sample, photo_report as pr


@pytest.fixture
def work(tmp_path):
    make_sample.template(tmp_path / "template.xlsx")
    d = tmp_path / "photos" / "物件A"; d.mkdir(parents=True)
    def add(name, cat, st="後", conf=0.95, size=(400, 300), exif=None):
        kw = {"exif": exif} if exif else {}
        Image.new("RGB", size, "gray").save(d / name, **kw)
        with open(d / "labels.csv", "a", encoding="utf-8", newline="") as f:
            csv.writer(f).writerow([name, cat, st, conf])
    return tmp_path, d, add


def build(tmp, d):
    notes = pr.make_report(d, tmp / "template.xlsx", tmp / "o.xlsx", pr.labels_from_csv(d))
    return load_workbook(tmp / "o.xlsx"), notes


def test_after_only_sheet_and_position(work):
    tmp, d, add = work
    for i, c in enumerate(pr.CATEGORIES): add(f"{i:02}.jpg", c)
    slots = pr.find_slots(load_workbook(tmp / "template.xlsx")[pr.SHEET_AFTER])
    wb, notes = build(tmp, d)
    assert wb.sheetnames == [pr.SHEET_AFTER] and notes == []
    got = {(i.anchor._from.row + 1, i.anchor._from.col + 1) for i in wb.active._images}
    assert got == {(s.row, s.col) for s in slots.values()} and len(got) == 12


def test_before_after_uses_other_sheet(work):
    tmp, d, add = work
    add("a.jpg", "階段", "前"); add("b.jpg", "階段", "後")
    wb, notes = build(tmp, d)
    assert wb.sheetnames == [pr.SHEET_BOTH] and len(wb.active._images) == 2
    assert sum(n[2] == "写真が足りない" for n in notes) == 22


@pytest.mark.parametrize("size", [(4000, 3000), (3000, 4000), (5000, 500), (100, 80)])
def test_never_overflows_and_keeps_ratio(work, size):
    tmp, d, add = work
    ws = load_workbook(tmp / "template.xlsx")[pr.SHEET_AFTER]
    box = pr.box_pixels(ws, pr.find_slots(ws)[("階段", "後")])
    w, h = pr.fit(size, box)
    assert w <= box[0] and h <= box[1] and abs(w / h - size[0] / size[1]) / (size[0] / size[1]) < 0.05


def test_rotated_photo_is_upright(work):
    tmp, d, add = work
    ex = Image.Exif(); ex[0x0112] = 6
    add("r.jpg", "階段", size=(400, 300), exif=ex)
    wb, _ = build(tmp, d)
    im = Image.open(io.BytesIO(wb.active._images[0]._data()))
    assert im.height > im.width


def test_unclear_broken_and_duplicate_go_to_list(work):
    tmp, d, add = work
    add("ok.jpg", "階段", conf=0.8); add("better.jpg", "階段", conf=0.9); add("low.jpg", "手すり", conf=0.3)
    (d / "broken.jpg").write_bytes(b"not a photo")
    wb, notes = build(tmp, d)
    kinds = {(n[1], n[2]) for n in notes}
    assert {("ok.jpg", "同じ枠に2枚目"), ("low.jpg", "判別できない写真"), ("broken.jpg", "読み込めない写真")} <= kinds
    assert len(wb.active._images) == 1


def test_originals_untouched_and_one_bad_folder_does_not_stop(work):
    tmp, d, add = work
    add("a.jpg", "階段")
    (tmp / "photos" / "物件B").mkdir()   # labels.csv が無い
    h = lambda: [hashlib.sha256(p.read_bytes()).hexdigest() for p in (d / "a.jpg", tmp / "template.xlsx")]
    before = h()
    n, k = pr.run(tmp / "photos", tmp / "template.xlsx", tmp / "out")
    assert h() == before and (tmp / "out" / "物件A.xlsx").exists()
    assert "報告書を作れなかった" in (tmp / "out" / "確認リスト.csv").read_text("utf-8-sig")


def test_unsupported_format_is_listed(work):
    tmp, d, add = work
    add("a.jpg", "階段"); (d / "IMG_1.HEIC").write_bytes(b"x")
    _, notes = build(tmp, d)
    assert [d.name, "IMG_1.HEIC", "対応していない形式の写真", ".HEIC"] in notes


def test_second_run_same_count_and_failures_not_counted(work):
    tmp, d, add = work
    add("a.jpg", "階段")
    (tmp / "photos" / "物件B").mkdir()
    out = tmp / "photos" / pr.OUT_NAME
    first = pr.run(tmp / "photos", tmp / "template.xlsx", out)
    assert first == pr.run(tmp / "photos", tmp / "template.xlsx", out) and first[0] == 1


def test_choosing_photo_folder_directly(work):
    tmp, d, add = work
    add("a.jpg", "階段")
    assert pr.run(d, tmp / "template.xlsx", d / pr.OUT_NAME)[0] == 1
    assert pr.run(d, tmp / "template.xlsx", d / pr.OUT_NAME)[0] == 1


def test_loose_photo_beside_property_folders(work):
    tmp, d, add = work
    add("a.jpg", "階段")
    Image.new("RGB", (40, 30)).save(tmp / "photos" / "loose.jpg")
    out = tmp / "out"
    assert pr.run(tmp / "photos", tmp / "template.xlsx", out)[0] == 1
    assert "loose.jpg,物件のフォルダに入っていない写真" in (out / "確認リスト.csv").read_text("utf-8-sig")
