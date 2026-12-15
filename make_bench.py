"""Generate messy Excel files + clean gold CSVs. Seeded, reproducible.

dev (seed 1, 20 files) is for prompt work; holdout (seed 2, 30 files) is frozen.
"""
import json, random, sys
from datetime import date, timedelta
from pathlib import Path
import pandas as pd
from openpyxl import Workbook

AY = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz",
      "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]

# name, type, generator
COLS = {
    "satis": [("Bölge", "text", lambda r: r.choice(["Ege", "Marmara", "İç Anadolu", "Akdeniz", "Karadeniz"])),
              ("Tarih", "date", lambda r: date(2026, 1, 1) + timedelta(days=r.randint(0, 330))),
              ("Adet", "number", lambda r: r.randint(1, 4000)),
              ("Tutar", "number", lambda r: round(r.uniform(100, 250000), 2)),
              ("İndirim", "percent", lambda r: round(r.uniform(0, 30), 1))],
    "personel": [("Sicil No", "text", lambda r: f"P{r.randint(1000, 9999)}"),
                 ("Birim", "text", lambda r: r.choice(["Muhasebe", "Bilgi İşlem", "İnsan Kaynakları", "Satın Alma"])),
                 ("İşe Giriş", "date", lambda r: date(2010, 1, 1) + timedelta(days=r.randint(0, 5800))),
                 ("Brüt Maaş", "number", lambda r: round(r.uniform(30000, 140000), 2))],
    "butce": [("Kalem", "text", lambda r: r.choice(["Kira", "Enerji", "Yazılım", "Eğitim", "Seyahat", "Bakım"])),
              ("Planlanan", "number", lambda r: round(r.uniform(5000, 900000), 2)),
              ("Gerçekleşen", "number", lambda r: round(r.uniform(5000, 900000), 2)),
              ("Sapma", "percent", lambda r: round(r.uniform(-40, 40), 1))],
    "yillik": [("Gider Kalemi", "text", lambda r: r.choice(["Kira", "Enerji", "Yazılım", "Eğitim", "Seyahat", "Bakım"])),
               (2025, "number", lambda r: round(r.uniform(5000, 900000), 2)),
               (2026, "number", lambda r: round(r.uniform(5000, 900000), 2))],
    "ogrenci": [("Öğrenci", "text", lambda r: f"{r.choice(['Ayşe','Mehmet','Zeynep','Can','Elif','Mert'])} {r.choice('ABCDEKMSTY')}."),
                ("Sınav Tarihi", "date", lambda r: date(2026, 1, 5) + timedelta(days=r.randint(0, 300))),
                ("Vize", "number", lambda r: r.randint(0, 100)),
                ("Final", "number", lambda r: r.randint(0, 100))],
}
TITLES = {"satis": "Bölgesel Satış Raporu", "personel": "Personel Listesi",
          "butce": "Bütçe Gerçekleşme Tablosu", "ogrenci": "Sınav Sonuçları", "yillik": "Yıllara Göre Giderler"}
UNITS = {"number": "(TL)", "percent": "(%)", "date": "(gg.aa.yyyy)", "text": ""}


def tr_num(x, r, decimals):
    s = f"{x:,.{decimals}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s + r.choice(["", " TL", " ₺"]) if decimals else s


def fmt(val, typ, style, r):
    if typ == "date":
        return {"excel": val, "dotted": val.strftime("%d.%m.%Y"),
                "long": f"{val.day} {AY[val.month - 1]} {val.year}"}[style["date"]]
    if typ == "number":
        if style["num"] == "excel":
            return val
        return tr_num(val, r, 2 if isinstance(val, float) else 0)
    if typ == "percent":
        return f"%{str(val).replace('.', ',')}" if style["num"] == "tr" else val
    return val


def make(r, kind):
    cols = COLS[kind]
    n = r.randint(6, 25)
    rows = [[g(r) for _, _, g in cols] for _ in range(n)]
    style = {"date": r.choice(["excel", "dotted", "long"]), "num": r.choice(["excel", "tr", "tr"])}
    mess = {k: r.random() < p for k, p in [("title", .8), ("blank_after_title", .6), ("group_header", .3),
                                          ("offset", .5), ("total", .6), ("footnote", .6), ("mid_blank", .3),
                                          ("units_row", .3), ("split_header", .3), ("missing", .4)]}
    wb = Workbook(); ws = wb.active
    out, c0 = [], (r.randint(2, 3) if mess["offset"] else 1)
    if mess["title"]:
        out.append([f"ABC A.Ş. — {TITLES[kind]}"])
        if r.random() < .5:
            out.append([f"Rapor tarihi: {r.randint(1, 28)}.{r.randint(1, 12)}.2026"])
    if mess["blank_after_title"]:
        out.append([])
    if mess["group_header"]:
        out.append(["", "Bilgiler"] + [""] * (len(cols) - 2))
    names = [c for c, _, _ in cols]
    if mess["split_header"] and any(" " in str(c) for c in names):
        out.append([str(c).split(" ", 1)[0] if " " in str(c) else "" for c in names])
        out.append([str(c).split(" ", 1)[1] if " " in str(c) else c for c in names])
    else:
        out.append(names)
    if mess["units_row"]:
        out.append([UNITS[t] for _, t, _ in cols])
    if mess["missing"]:  # some numbers unknown: written as "-" in the sheet, empty in gold
        for row in rows:
            for j, (_, t, _) in enumerate(cols):
                if t == "number" and r.random() < .1:
                    row[j] = None
    mid = r.randint(1, n - 1) if mess["mid_blank"] else None
    for i, row in enumerate(rows):
        if i == mid:
            out.append([])
        out.append(["-" if v is None else fmt(v, t, style, r) for v, (_, t, _) in zip(row, cols)])
    if mess["total"]:
        tot = ["TOPLAM"] + [""] * (len(cols) - 1)
        for j, (_, t, _) in enumerate(cols):
            if t == "number" and j:
                tot[j] = fmt(round(sum(rw[j] or 0 for rw in rows), 2), t, style, r)
        out.append(tot)
    if mess["footnote"]:
        out.append([]); out.append([r.choice(["Kaynak: Muhasebe birimi", "* Veriler geçicidir.", "Not: Tutarlar KDV hariçtir."])])
    for i, line in enumerate(out, 1):
        for j, v in enumerate(line):
            if v != "" and v is not None:
                ws.cell(i, c0 + j, v)
    gold = pd.DataFrame(rows, columns=[str(c) for c, _, _ in cols])
    for c, t, _ in cols:
        if t == "date":
            gold[c] = gold[c].map(lambda d: d.isoformat())
    return wb, gold, {"style": style, "mess": mess}


def build(split, seed, n, root=Path("bench")):
    r = random.Random(seed); d = root / split; d.mkdir(parents=True, exist_ok=True)
    meta = {}
    for i in range(n):
        kind = r.choice(list(COLS))
        wb, gold, m = make(r, kind)
        name = f"{split}_{i:02d}_{kind}"
        wb.save(d / f"{name}.xlsx"); gold.to_csv(d / f"{name}.gold.csv", index=False)
        meta[name] = m
    (d / "meta.json").write_text(json.dumps(meta, indent=1, ensure_ascii=False))


if __name__ == "__main__":
    build("dev", 1, 20); build("holdout", 2, 30)
    print("ok")
