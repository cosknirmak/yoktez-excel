#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
YÖKTEZ JSON -> Excel donusturucu
=================================
Tarayici konsol kodunun urettigi JSON dosyalarini, iki sayfali
(Tezler + Ozet) bicimli bir Excel dosyasina cevirir.

Kullanim:
    python yoktez_to_excel.py dosya.json
    python yoktez_to_excel.py dosya1.json dosya2.json ...
    python yoktez_to_excel.py            # bulundugu klasordeki tum *.json

Her JSON icin, ayni adi tasiyan bir .xlsx olusur (orn. tez_tam.json -> tez_tam.xlsx).

Gereksinim:
    pip install openpyxl
"""

import json
import re
import sys
from pathlib import Path
from collections import Counter

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("HATA: 'openpyxl' kurulu degil. Once sunu calistirin:\n    pip install openpyxl")
    sys.exit(1)

NAVY = "1F3864"


def clean(s):
    """HTML etiketlerini ve fazla bosluklari temizler."""
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", s or "")).strip()


def parse_kw(s):
    """'Anahtar Kelime: TR = EN ; ...' bicimini TR ve EN listelerine ayirir."""
    s = re.sub(r"^Anahtar Kelime\s*:\s*", "", clean(s))
    if not s:
        return "", ""
    tr, en = [], []
    for part in s.split(";"):
        if "=" in part:
            left, right = part.split("=", 1)
            if left.strip():
                tr.append(left.strip())
            if right.strip():
                en.append(right.strip())
        elif part.strip():
            tr.append(part.strip())
    return "; ".join(tr), "; ".join(en)


def load_rows(infile):
    """JSON'u okuyup standart satir sozlukleri uretir."""
    data = json.load(open(infile, encoding="utf-8"))
    rows = []
    for d in data:
        yer = clean(d.get("yer", ""))
        parts = [p.strip() for p in yer.split("/") if p.strip()]
        kt, ke = parse_kw(d.get("anahtarKelimeTr", "") or d.get("anahtarKelimeEn", ""))
        rows.append({
            "Tez No": d.get("tezNo", ""),
            "Yazar": clean(d.get("yazar", "")),
            "Yıl": d.get("yil", ""),
            "Tür": clean(d.get("tur", "")),
            "Dil": clean(d.get("dil", "")),
            "Konu": clean(d.get("konu", "")).replace(";", "; "),
            "Üniversite": parts[0] if len(parts) > 0 else "",
            "Enstitü": parts[1] if len(parts) > 1 else "",
            "Dal": parts[2] if len(parts) > 2 else "",
            "Danışman": re.sub(r"^Danışman:\s*", "", clean(d.get("danisman", ""))).strip(),
            "KW_TR": kt,
            "KW_EN": ke,
            "Başlık (TR)": clean(d.get("baslikTr", "")),
            "Başlık (EN)": clean(d.get("baslikEn", "")),
            "Türkçe Özet": clean(d.get("trOzet", "")) or "(Özet kaydı bulunmuyor)",
            "İngilizce Özet": clean(d.get("enOzet", "")) or "(No abstract available)",
            "Erişim": clean(d.get("erisim", "")) or "Erişime açık",
        })
    rows.sort(key=lambda r: (str(r["Yıl"]), r["Yazar"]))
    return rows


def build(infile, outfile, title_label):
    rows = load_rows(infile)
    if not rows:
        print(f"  ! {infile}: kayit bulunamadi, atlandi.")
        return 0

    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hf = PatternFill("solid", start_color=NAVY)

    wb = Workbook()
    ws = wb.active
    ws.title = "Tezler"
    cols = ["No", "Tez No", "Yazar", "Yıl", "Tür", "Dil", "Konu", "Üniversite",
            "Enstitü", "Anasanat/Anabilim Dalı", "Danışman",
            "Anahtar Kelimeler (TR)", "Anahtar Kelimeler (EN)",
            "Başlık (TR)", "Başlık (EN)", "Türkçe Özet", "İngilizce Özet",
            "Erişim Durumu"]
    ws.append(cols)
    for c in range(1, len(cols) + 1):
        x = ws.cell(1, c)
        x.fill = hf
        x.border = border
        x.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for i, r in enumerate(rows, 1):
        ws.append([i, r["Tez No"], r["Yazar"], r["Yıl"], r["Tür"], r["Dil"], r["Konu"],
                   r["Üniversite"], r["Enstitü"], r["Dal"], r["Danışman"],
                   r["KW_TR"], r["KW_EN"], r["Başlık (TR)"], r["Başlık (EN)"],
                   r["Türkçe Özet"], r["İngilizce Özet"], r["Erişim"]])

    for row in ws.iter_rows(min_row=2, max_row=len(rows) + 1):
        for cell in row:
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
        row[1].number_format = "@"
        row[3].number_format = "@"
        row[3].alignment = Alignment(horizontal="center", vertical="top")

    for i, w in enumerate([4, 8, 20, 6, 11, 8, 22, 18, 20, 22, 26, 30, 30,
                           40, 40, 70, 70, 22], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(rows) + 1}"
    last = len(rows) + 1

    # ---- Ozet sayfasi ----
    s = wb.create_sheet("Özet")

    def T(cell, txt, sz=12):
        s[cell] = txt
        s[cell].font = Font(bold=True, size=sz, color=NAVY)

    def H(r, c, labels):
        for j, l in enumerate(labels):
            x = s.cell(r, c + j)
            x.value = l
            x.fill = hf
            x.border = border
            x.font = Font(bold=True, color="FFFFFF", size=10)
            x.alignment = Alignment(horizontal="center")

    def Bc(r, c, v, bold=False):
        x = s.cell(r, c, v)
        x.border = border
        if bold:
            x.font = Font(bold=True)
        return x

    T("A1", title_label, 13)
    Bc(2, 1, "Toplam tez sayısı", True)
    s["B2"] = f"=COUNTA(Tezler!C2:C{last})"

    years = sorted({str(r["Yıl"]) for r in rows},
                   key=lambda y: int(y) if y.isdigit() else 0)
    T("A4", "Yıllara Göre Dağılım")
    H(5, 1, ["Yıl", "Adet"])
    rr = 6
    for y in years:
        Bc(rr, 1, y).number_format = "@"
        s.cell(rr, 2).value = f"=COUNTIF(Tezler!$D$2:$D${last},A{rr})"
        s.cell(rr, 2).border = border
        rr += 1
    Bc(rr, 1, "Toplam", True)
    s.cell(rr, 2).value = f"=SUM(B6:B{rr - 1})"
    s.cell(rr, 2).font = Font(bold=True)
    s.cell(rr, 2).border = border

    unis = [u for u, _ in Counter(r["Üniversite"] for r in rows).most_common()]
    T("D4", "Üniversitelere Göre")
    H(5, 4, ["Üniversite", "Adet"])
    rr2 = 6
    for u in unis:
        Bc(rr2, 4, u)
        s.cell(rr2, 5).value = f"=COUNTIF(Tezler!$H$2:$H${last},D{rr2})"
        s.cell(rr2, 5).border = border
        rr2 += 1
    Bc(rr2, 4, "Toplam", True)
    s.cell(rr2, 5).value = f"=SUM(E6:E{rr2 - 1})"
    s.cell(rr2, 5).font = Font(bold=True)
    s.cell(rr2, 5).border = border

    adv = Counter(r["Danışman"] for r in rows if r["Danışman"])
    T("D" + str(rr2 + 2), "En Çok Tez Yöneten Danışmanlar (≥2)")
    H(rr2 + 3, 4, ["Danışman", "Adet"])
    rd = rr2 + 4
    for name, cnt in adv.most_common():
        if cnt < 2:
            break
        Bc(rd, 4, name)
        s.cell(rd, 5).value = f"=COUNTIF(Tezler!$K$2:$K${last},D{rd})"
        s.cell(rd, 5).border = border
        rd += 1

    T("A" + str(rr + 2), "Erişim Durumu")
    H(rr + 3, 1, ["Durum", "Adet"])
    Bc(rr + 4, 1, "Erişime açık")
    s.cell(rr + 4, 2).value = f'=COUNTIF(Tezler!$R$2:$R${last},"Erişime açık")'
    s.cell(rr + 4, 2).border = border
    Bc(rr + 5, 1, "Kısıtlı")
    s.cell(rr + 5, 2).value = f'=COUNTIF(Tezler!$R$2:$R${last},"Kısıtlı*")'
    s.cell(rr + 5, 2).border = border

    kws = Counter()
    for r in rows:
        for k in r["KW_TR"].split(";"):
            k = k.strip()
            if k:
                kws[k] += 1
    T("A" + str(rr + 8), "En Sık Anahtar Kelimeler (Türkçe)")
    s["A" + str(rr + 9)] = "Not: Anahtar kelime listelerinden hesaplanmıştır."
    s["A" + str(rr + 9)].font = Font(italic=True, size=9, color="808080")
    H(rr + 10, 1, ["Anahtar Kelime", "Sıklık"])
    rk = rr + 11
    for k, c in kws.most_common(25):
        Bc(rk, 1, k)
        Bc(rk, 2, c)
        rk += 1

    for col, w in {"A": 30, "B": 10, "C": 3, "D": 42, "E": 10}.items():
        s.column_dimensions[col].width = w

    wb.save(outfile)
    return len(rows)


def title_from_name(stem):
    t = stem.replace("_", " ").strip()
    return f"{t} | Bibliyometrik Özet" if t else "Tez Listesi | Bibliyometrik Özet"


def main():
    args = sys.argv[1:]
    if args:
        files = []
        for a in args:
            p = Path(a)
            if p.is_dir():
                files += sorted(p.glob("*.json"))
            elif p.suffix.lower() == ".json":
                files.append(p)
    else:
        files = sorted(Path(".").glob("*.json"))

    if not files:
        print("Islenecek JSON bulunamadi. Kullanim: python yoktez_to_excel.py dosya.json")
        return

    for f in files:
        out = f.with_suffix(".xlsx")
        n = build(str(f), str(out), title_from_name(f.stem))
        if n:
            print(f"  OK  {f.name} -> {out.name}  ({n} tez)")
    print("Bitti.")


if __name__ == "__main__":
    main()
