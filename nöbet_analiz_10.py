#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
AKÜ Koruma ve Güvenlik - aylık nöbet analizi (Kasım 2026 yöntemi)

Kullanım:
    python nobet_analiz.py YERLESKE.pdf ISIM_LISTESI.pdf [cikti.xlsx]

Gerekli kurulum (bir kez):
    pip install pdfplumber openpyxl

Ne yapar:
  * İsim listesi PDF'inden kod -> ad soyad tablosunu okur.
  * Nöbet PDF'inde sütunları elle numaralamaz; tablonun BAŞLIK hücrelerinden
    hangi sütunun hangi nöbet noktası / vardiya olduğunu kendisi bulur
    (bu yüzden ay ay sütun sayısı değişse de çalışır).
  * Her hücreyi karakter konumlarından okur; alt alta yazılmış iki kodu
    ayrı ayrı sayar.
  * Excel üretir: Genel Özet + her nokta için bir sayfa + Kontrol Notları.
"""
import bisect
import re
import sys
from collections import Counter, defaultdict

import warnings
warnings.filterwarnings("ignore")
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Yardımcılar
# --------------------------------------------------------------------------
_TR = str.maketrans("İIıŞşĞğÜüÖöÇç", "iiissgguuoocc")


def fold(s):
    """küçük harf, Türkçe karakterleri sadeleştir, boşluk/işaret at."""
    s = (s or "").translate(_TR).lower()
    return re.sub(r"[^a-z0-9()/:.]", "", s)


def merge_edges(vals, tol=0.8):
    vals = sorted(vals)
    out = [vals[0]]
    for v in vals[1:]:
        if v - out[-1] > tol:
            out.append(v)
    return out


def locate(v, edges):
    i = bisect.bisect_right(edges, v) - 1
    return i if 0 <= i < len(edges) - 1 else -1


def lines_from_chars(chs, tol=1.5):
    """Aynı hücredeki karakterleri satırlara, satırları da boşluğa göre kodlara ayır."""
    chs = sorted(chs, key=lambda c: (c["top"], c["x0"]))
    lines, cur = [], [chs[0]]
    for c in chs[1:]:
        if abs(c["top"] - cur[-1]["top"]) > tol:
            lines.append(cur)
            cur = [c]
        else:
            cur.append(c)
    lines.append(cur)
    out = []
    for ln in lines:
        ln.sort(key=lambda c: c["x0"])
        tok, prev = "", None
        for c in ln:
            if prev is not None and c["x0"] - prev["x1"] > 0.3:
                out.append(tok)
                tok = ""
            tok += c["text"]
            prev = c
        out.append(tok)
    return out


def vertical_text(chs, tol=1.2):
    """Dikey (döndürülmüş) başlık metni: aynı x hizası = bir satır,
    aşağıdan yukarı okunur. Üst üste binen iki etiket karışmaz."""
    chs = sorted(chs, key=lambda c: c["x0"])
    groups, cur = [], []
    for c in chs:
        if cur and c["x0"] - cur[-1]["x0"] > tol:
            groups.append(cur)
            cur = []
        cur.append(c)
    if cur:
        groups.append(cur)
    out = []
    for g in groups:
        g.sort(key=lambda c: -c["top"])
        out.append("".join(c["text"] for c in g))
    return " ".join(out)


# --------------------------------------------------------------------------
# İsim listesi
# --------------------------------------------------------------------------
def load_names(path):
    pdf = pdfplumber.open(path)
    data = pdf.pages[0].find_tables()[0].extract()
    names = {}
    for r in data:
        for g in range(0, len(r) - 2, 4):
            kod = (r[g] or "").strip()
            if not kod.isdigit():
                continue
            ad = re.sub(r"\s+", " ", (r[g + 1] or "").replace("\n", " ")).strip()
            soy = re.sub(r"\(.*?\)", "", r[g + 2] or "", flags=re.S)
            soy = re.sub(r"\s+", "", soy.replace("\n", ""))
            if ad in ("", "*") or soy in ("", "*"):
                continue
            names[int(kod)] = f"{ad} {soy}"
    return names


# --------------------------------------------------------------------------
# Başlık metninden nöbet noktası adı
# --------------------------------------------------------------------------
FAMILIES = [  # (anahtar, görünen ad, kod)
    ("ziraat", "Ziraat Çiftlik Kapısı", "27"),
    ("kultur", "Kültür Yaya Kapısı", "29"),
    ("kuzeydogu", "Kuzeydoğu Yaya Kapısı", "30"),
    ("acil", "Acil Sürgülü", "32"),
]
SIMPLE = [  # (anahtar, ad)
    ("vardiya", "Vardiya Şefi (12)"),
    ("koordinasyon", "Koordinasyon Sorumlusu (13)"),
    ("kamera", "Kamera İzleme Merkezi"),
    ("1207", "1207 Spor Salonu"),
    ("meltem", "Meltem (Doğu) Kapısı (24)"),
    ("toros", "Toros (Güney) Kapısı (25)"),
    ("uncali", "Uncalı (Batı) Kapısı (26)"),
    ("teknokent", "Teknokent (Kuzey) Kapısı (28)"),
    ("tekokent", "Teknokent (Kuzey) Kapısı (28)"),
    ("morfoloji", "Morfoloji Otopark (31)"),
    ("saglik", "İler Sağlık Araştırma Merkezi (65)"),
    ("genclik", "Gençlik ve Spor Kapısı 10-18"),
    ("kutuphane", "Kütüphane (38)"),
]
ORDER = [
    "Vardiya Şefi (12)", "Koordinasyon Sorumlusu (13)", "Kamera İzleme Merkezi",
    "Rektörlük (21)", "Rektörlük 08.00-17.30 (20)", "1207 Spor Salonu",
    "Meltem (Doğu) Kapısı (24)", "Toros (Güney) Kapısı (25)", "Uncalı (Batı) Kapısı (26)",
    "Teknokent (Kuzey) Kapısı (28)", "Morfoloji Otopark (31)", "İler Sağlık Araştırma Merkezi (65)",
    "Motorize Devriye (22)", "Motorize Devriye (23)", "Gençlik ve Spor Kapısı 10-18",
    "Kütüphane (38)", "Rektörlük Kavşağı (34)",
]


def point_name(text, shift):
    t = fold(text)
    if not t:
        return None
    if "kavsag" in t:
        return "Rektörlük Kavşağı (34)"
    if "rektorluk" in t:
        return "Rektörlük 08.00-17.30 (20)" if ("(20)" in t or "17.30" in t or "17:30" in t) else "Rektörlük (21)"
    if "motorize" in t:
        return "Motorize Devriye (23)" if "(23)" in t else "Motorize Devriye (22)"
    for key, ad in SIMPLE:
        if key in t:
            return ad
    for key, ad, kod in FAMILIES:
        if key in t:
            sfx = "07-15" if shift == "08-16" else "15-23"
            if key == "acil" and shift == "08-16" and "11.00/19.00" in t:
                return f"Acil Sürgülü 07-15 ve 11-19 ({kod})"
            return f"{ad} {sfx} ({kod})"
    return "? " + text.strip()[:30]


# --------------------------------------------------------------------------
# Nöbet PDF'ini oku
# --------------------------------------------------------------------------
def read_roster(path):
    pdf = pdfplumber.open(path)
    page = pdf.pages[0]
    tbl = page.find_tables()[0]
    cells = tbl.cells
    xe = merge_edges([v for c in cells for v in (c[0], c[2])])
    ye = merge_edges([v for c in cells for v in (c[1], c[3])])
    ncol = len(xe) - 1

    # karakterleri (satır aralığı, sütun) kovalarına dağıt
    buck = defaultdict(list)
    for ch in page.chars:
        if not ch["text"].strip():
            continue
        xc, yc = (ch["x0"] + ch["x1"]) / 2, (ch["top"] + ch["bottom"]) / 2
        c, r = locate(xc, xe), locate(yc, ye)
        if c >= 0 and r >= 0:
            buck[(r, c)].append(ch)

    # gün satırları: 1. sütun rakam, 2. sütun ay adı
    day_rows, month = [], None
    for r in range(len(ye) - 1):
        a = "".join(c["text"] for c in sorted(buck.get((r, 0), []), key=lambda c: c["x0"]))
        b = "".join(c["text"] for c in sorted(buck.get((r, 1), []), key=lambda c: c["x0"]))
        if a.isdigit() and b.isalpha() and len(b) >= 3:
            day_rows.append((r, int(a)))
            month = month or b
    if not day_rows:
        raise SystemExit("Gün satırları bulunamadı - PDF biçimi farklı.")
    first_top = ye[day_rows[0][0]]

    # --- başlık hücreleri (uzun/dikey) ve vardiya hücreleri ---
    def cell_chars(c):
        return [ch for ch in page.chars
                if ch["text"].strip() and ch["x0"] >= c[0] - .5 and ch["x1"] <= c[2] + .5
                and ch["top"] >= c[1] - .5 and ch["bottom"] <= c[3] + .5]

    hdr = [c for c in cells if abs(c[3] - first_top) < 1 and (c[3] - c[1]) > 25]
    hdr_top = min(c[1] for c in hdr)
    shift_cells = {}
    for c in cells:
        if abs(c[3] - hdr_top) < 1 and (c[3] - c[1]) < 20:
            t = "".join(ch["text"] for ch in sorted(cell_chars(c), key=lambda ch: ch["x0"]))
            m = re.search(r"(\d\d)[.:]\d\d/(\d\d)[.:]\d\d", t)
            if m:
                shift_cells[{"00": "00-08", "08": "08-16", "16": "16-24"}.get(m.group(1), m.group(1))] = (c[0], c[2])

    # sütun -> vardiya
    def shift_of_x(x):
        for s, (a, b) in shift_cells.items():
            if a - .5 <= x <= b + .5:
                return s
        return None

    groups = defaultdict(list)           # nokta adı -> sütunlar
    for s in ("00-08", "08-16", "16-24"):
        seq = []                         # (sütunlar, ad|None)
        for c in sorted(hdr, key=lambda c: c[0]):
            xc = (c[0] + c[2]) / 2
            if shift_of_x(xc) != s:
                continue
            cols = [j for j in range(ncol) if c[0] - .5 <= (xe[j] + xe[j + 1]) / 2 <= c[2] + .5]
            seq.append((cols, point_name(vertical_text(cell_chars(c)), s)))
        # başlığı boş sütun -> sonraki başlıklı gruba bağlanır
        pending = []
        for cols, ad in seq:
            if ad is None:
                pending += cols
            else:
                groups[ad] += pending + cols
                pending = []
        if pending and seq:
            last = [ad for _, ad in seq if ad][-1]
            groups[last] += pending

    # hücre değerleri
    cell = {}
    for di, (r, _g) in enumerate(day_rows):
        for c in range(ncol):
            chs = buck.get((r, c))
            if chs and c >= 3:
                cell[(di, c)] = lines_from_chars(chs)
    return {"month": month, "days": len(day_rows), "groups": dict(groups), "cell": cell,
            "ncol": ncol, "title": page.extract_text() or ""}


# --------------------------------------------------------------------------
# Sayım
# --------------------------------------------------------------------------
def analyse(rost, names):
    groups, cell, ndays = rost["groups"], rost["cell"], rost["days"]
    col2pt = {c: p for p, cs in groups.items() for c in cs}
    stats = defaultdict(Counter)
    seen = defaultdict(set)
    notes = []
    valid_total = 0
    for d in range(ndays):
        per_shift = defaultdict(lambda: defaultdict(set))
        for c in sorted(col2pt):
            toks = [t for t in cell.get((d, c), []) if t.lower() != "x"]
            pt = col2pt[c]
            for t in toks:
                if not (t.isdigit() and int(t) in names):
                    notes.append((d + 1, pt, f"'{t}' kodu isim listesinde yok - sayıma KATILMADI, PDF'den kontrol edin"))
                    continue
                valid_total += 1
                k = int(t)
                key = (pt, d)
                if k in seen[key] and False:
                    pass
                per_shift[k][pt].add(c)
                if (pt, d, k, _shift(c, rost)) in seen:
                    notes.append((d + 1, pt, f"{k} {names[k]} aynı noktada, aynı vardiyada 2 kez yazılmış - 1 gün sayıldı"))
                    continue
                seen.add((pt, d, k, _shift(c, rost))) if isinstance(seen, set) else None
                stats[pt][k] += 1
            if len(toks) > 1:
                notes.append((d + 1, pt, f"Hücrede 2 kod: {' + '.join(toks)} - ikisi de sayıldı"))
    return stats, notes, valid_total


def _shift(c, rost):
    return rost.get("_shift_of", {}).get(c)


# --------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------
def bf(c): return PatternFill("solid", fgColor=c)
def ft(b=False, s=10, c="1E293B"): return Font(name="Arial", bold=b, size=s, color=c)
def al(h="center", w=False): return Alignment(horizontal=h, vertical="center", wrap_text=w)
_thin = Side(style="thin", color="CBD5E1")
def bd(): return Border(top=_thin, right=_thin, bottom=_thin, left=_thin)
def bh(): return Border(top=Side(style="medium", color="1E40AF"), bottom=Side(style="medium", color="1E40AF"), left=_thin, right=_thin)


def sheet_name(adi, used):
    s = adi
    for a, b in (("Araştırma Merkezi", "Araşt. Merkezi"), (" Kapısı", ""), ("Sürgülü", "Sürg."), ("Sorumlusu", "Sor.")):
        if len(s) <= 31:
            break
        s = s.replace(a, b)
    s = re.sub(r"[\\/*?:\[\]]", "-", s)[:31]
    base, i = s, 2
    while s in used:
        s = f"{base[:28]}~{i}"
        i += 1
    used.add(s)
    return s


def write_excel(res, notes, ay_yil, out, baslik="AKDENİZ ÜNİVERSİTESİ YERLEŞKESİ KORUMA VE GÜVENLİK"):
    wb = Workbook()
    wb.remove(wb.active)
    ws0 = wb.create_sheet("Genel Özet")
    ws0.sheet_properties.tabColor = "1E40AF"
    ws0.merge_cells("A1:E1")
    ws0["A1"] = baslik
    ws0["A1"].font, ws0["A1"].fill, ws0["A1"].alignment = ft(True, 13, "FFFFFF"), bf("0F1B2D"), al()
    ws0.row_dimensions[1].height = 30
    ws0.merge_cells("A2:E2")
    ws0["A2"] = f"{ay_yil} - Tüm Nöbet Noktaları Personel Özeti"
    ws0["A2"].font, ws0["A2"].fill, ws0["A2"].alignment = ft(True, 11, "FCD34D"), bf("1E40AF"), al()
    for ci, (h, w) in enumerate(zip(["NÖBET NOKTASI", "PERSONEL", "TOPLAM VARDİYA", "EN YÜKSEK", "EN ÇOK ÇALIŞAN"], [40, 12, 15, 12, 32]), 1):
        c = ws0.cell(3, ci, h)
        c.font, c.fill, c.alignment, c.border = ft(True, 9, "FFFFFF"), bf("2563EB"), al(w=True), bh()
        ws0.column_dimensions[get_column_letter(ci)].width = w
    for i, (adi, pers) in enumerate(res):
        r, f = i + 4, bf("F1F5F9" if i % 2 == 0 else "FFFFFF")
        ws0.cell(r, 1, adi).alignment = al("left")
        ws0.cell(r, 2, len(pers)).font = ft(True, 10, "1D4ED8")
        ws0.cell(r, 3, sum(p["days"] for p in pers))
        ws0.cell(r, 4, pers[0]["days"]).font = ft(True, 10, "D97706")
        ws0.cell(r, 5, pers[0]["name"]).alignment = al("left")
        for ci in range(1, 6):
            c = ws0.cell(r, ci)
            c.fill, c.border = f, bd()
            if ci not in (1, 5):
                c.alignment = al()
    ws0.freeze_panes = "A4"

    used = {"Genel Özet", "Kontrol Notları"}
    for adi, pers in res:
        ws = wb.create_sheet(sheet_name(adi, used))
        ws.merge_cells("A1:C1")
        ws["A1"] = f"{adi} - {ay_yil}"
        ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = ft(True, 12, "FFFFFF"), bf("0F1B2D"), al()
        ws.row_dimensions[1].height = 26
        for ci, (h, w) in enumerate(zip(["KOD", "AD SOYAD", "TOPLAM GÜN"], [7, 34, 13]), 1):
            c = ws.cell(2, ci, h)
            c.font, c.fill, c.alignment, c.border = ft(True, 9, "FFFFFF"), bf("2563EB"), al(), bh()
            ws.column_dimensions[get_column_letter(ci)].width = w
        for i, p in enumerate(pers):
            r, d = i + 3, p["days"]
            if d >= 25: rf, tf = bf("FEE2E2"), ft(True, 11, "991B1B")
            elif d >= 15: rf, tf = bf("FEF3C7"), ft(True, 11, "92400E")
            elif d >= 5: rf, tf = bf("DCFCE7"), ft(True, 11, "166534")
            else: rf, tf = bf("F8FAFC" if i % 2 == 0 else "FFFFFF"), ft(False, 11, "64748B")
            ws.cell(r, 1, p["code"]).font = ft(True, 10, "1D4ED8")
            ws.cell(r, 2, p["name"]).font = ft()
            ws.cell(r, 3, d).font = tf
            for ci in range(1, 4):
                c = ws.cell(r, ci)
                c.fill, c.border = rf, bd()
                c.alignment = al("left") if ci == 2 else al()
        tr = len(pers) + 3
        ws.merge_cells(f"A{tr}:B{tr}")
        ws.cell(tr, 1, f"TOPLAM - {len(pers)} personel").font = ft(True, 10, "FFFFFF")
        ws.cell(tr, 1).fill, ws.cell(tr, 1).alignment, ws.cell(tr, 2).fill = bf("0F1B2D"), al(), bf("0F1B2D")
        ws.cell(tr, 3, sum(p["days"] for p in pers)).font = ft(True, 11, "FCD34D")
        ws.cell(tr, 3).fill, ws.cell(tr, 3).alignment = bf("0F1B2D"), al()
        ws.freeze_panes = "A3"

    wn = wb.create_sheet("Kontrol Notları")
    wn.sheet_properties.tabColor = "DC2626"
    wn.merge_cells("A1:C1")
    wn["A1"] = f"PDF'de kontrol edilmesi gereken hücreler - {ay_yil}"
    wn["A1"].font, wn["A1"].fill, wn["A1"].alignment = ft(True, 12, "FFFFFF"), bf("991B1B"), al()
    for ci, (h, w) in enumerate(zip(["GÜN", "NÖBET NOKTASI", "NOT"], [7, 44, 80]), 1):
        c = wn.cell(2, ci, h)
        c.font, c.fill, c.alignment, c.border = ft(True, 9, "FFFFFF"), bf("DC2626"), al(), bh()
        wn.column_dimensions[get_column_letter(ci)].width = w
    for i, (g, p, n) in enumerate(sorted(notes, key=lambda x: x[0])):
        for ci, v in enumerate((g, p, n), 1):
            c = wn.cell(i + 3, ci, v)
            c.font, c.border, c.alignment = ft(), bd(), al("left" if ci > 1 else "center", True)
            c.fill = bf("FEF2F2" if ("yok" in n or "1 gün sayıldı" in n or "farklı noktalarda" in n) else "FFFFFF")
    wn.freeze_panes = "A3"
    wb.save(out)


# --------------------------------------------------------------------------
# Ana akış
# --------------------------------------------------------------------------
def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    roster_pdf, names_pdf = sys.argv[1], sys.argv[2]
    names = load_names(names_pdf)
    rost = read_roster(roster_pdf)
    _m = re.search(r"([A-ZÇĞİÖŞÜ]+)\s+(20\d\d)\s+G[ÜU]NL[ÜU]K", rost["title"]) or re.search(r"()(20\d\d)", rost["title"])
    year = _m.group(2) if _m else ""
    ay_yil = f"{rost['month'].upper()} {year}".strip()
    out = sys.argv[3] if len(sys.argv) > 3 else f"{rost['month']}_{year}_Nobet_Analiz.xlsx"

    print(f"{ay_yil}: {rost['days']} gün, {rost['ncol']} sütun, {len(names)} isim")
    unknown = [p for p in rost["groups"] if p.startswith("?")]
    if unknown:
        print("UYARI - tanınmayan başlıklar:", unknown)

    # vardiya bilgisi (aynı vardiyada tekrar kontrolü için sütun -> vardiya)
    # başlık okumasında vardiya sınırları zaten kullanıldı; burada sütun
    # aralıklarından yeniden hesapla (00-08 < 08-16 < 16-24 sırayla).
    cols_sorted = sorted(c for cs in rost["groups"].values() for c in cs)
    # vardiya sınırları: grupların sütunları kesintisizdir, ayraç sütunlar boşluk bırakır
    shift_of, sh, prev = {}, 0, None
    names_sh = ["00-08", "08-16", "16-24"]
    for c in cols_sorted:
        if prev is not None and c - prev > 1:
            sh = min(sh + 1, 2)
        shift_of[c] = names_sh[sh]
        prev = c
    rost["_shift_of"] = shift_of

    stats, notes, valid_total = analyse_v2(rost, names)
    res = []
    for adi, cnt in stats.items():
        pers = [{"code": k, "name": names[k], "days": v} for k, v in sorted(cnt.items(), key=lambda x: (-x[1], x[0]))]
        if pers:
            res.append((adi, pers))
    res.sort(key=lambda x: ORDER.index(x[0]) if x[0] in ORDER else 99)
    dagitilan = sum(p["days"] for _, pers in res for p in pers)
    print(f"Okunan geçerli kod: {valid_total} | sayıma giren: {dagitilan} "
          f"(fark = aynı noktada tekrar yazılanlar)")
    for adi, pers in res:
        print(f"  {adi:<38}{len(pers):>3} kişi {sum(p['days'] for p in pers):>4} vardiya | {pers[0]['name']} ({pers[0]['days']})")
    write_excel(res, notes, ay_yil, out)
    print("Kaydedildi:", out)


def analyse_v2(rost, names):
    """Sayım: aynı gün + aynı vardiya + aynı noktada tekrar yazılan kod 1 kez sayılır."""
    groups, cell, ndays, shift_of = rost["groups"], rost["cell"], rost["days"], rost["_shift_of"]
    col2pt = {c: p for p, cs in groups.items() for c in cs}
    stats = defaultdict(Counter)
    seen, notes, valid_total = set(), [], 0
    for d in range(ndays):
        by_shift = defaultdict(lambda: defaultdict(set))   # vardiya -> kod -> {nokta}
        for c in sorted(col2pt):
            pt, sh = col2pt[c], shift_of.get(c)
            toks = [t for t in cell.get((d, c), []) if t.lower() != "x"]
            for t in toks:
                if not (t.isdigit() and int(t) in names):
                    notes.append((d + 1, pt, f"'{t}' kodu isim listesinde yok - sayıma KATILMADI, PDF'den kontrol edin"))
                    continue
                k = int(t)
                valid_total += 1
                by_shift[sh][k].add(pt)
                if (pt, d, sh, k) in seen:
                    notes.append((d + 1, pt, f"{k} {names[k]} aynı noktada, aynı vardiyada ({sh}) 2 kez yazılmış - 1 gün sayıldı"))
                    continue
                seen.add((pt, d, sh, k))
                stats[pt][k] += 1
            if len(toks) > 1:
                notes.append((d + 1, pt, f"Hücrede 2 kod: {' + '.join(toks)} - ikisi de sayıldı"))
        for sh, kodlar in by_shift.items():
            for k, pts in kodlar.items():
                if len(pts) > 1:
                    notes.append((d + 1, " + ".join(sorted(pts)),
                                  f"{k} {names[k]} aynı vardiyada ({sh}) farklı noktalarda yazılmış - her noktada sayıldı"))
    return stats, notes, valid_total


if __name__ == "__main__":
    main()
