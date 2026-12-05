#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Akdeniz Üniversitesi Koruma ve Güvenlik - aylık nöbet listesi çözümleyici (sürüm 10)

SÜRÜM 9 FARKI: PDF'in sayfa düzeni her ay değişse de çalışır. Artık sabit x/y
koordinatı, COL_FIX ve NAME_FIX tablosu yok; sütunlar ve isimler tablonun
çizgilerinden ve başlık hücrelerinden kendiliğinden bulunur.

KURULUM (bir kez):   pip install pdfplumber openpyxl reportlab
KULLANIM:            python nobet_pipeline.py [yerleske|hastane|fakulte] GOREV_LISTESI.pdf ISIM_LISTESI.pdf [cikti_klasoru]
                     (liste türü yazılmazsa yerleşke varsayılır)

ÜRETİLEN 3 DOSYA:
  - <Ay>_<Yıl>_Gorev_Listesi.xlsx   (her gün ayrı sayfa + Özet + Meltem-Uncalı)
  - <Ay>_<Yıl>_Gorev_Listesi.pdf    (baskıya uygun, renk kodlu)
  - <ay>_nobet_takvimi.html          (kod/isim yaz -> tüm ayın takvimi)
"""
import sys, os, re, json, collections, datetime, bisect
import warnings
warnings.filterwarnings("ignore")
import pdfplumber

# ------------------------------------------------------------------ AYARLAR
SHIFTS = ['00:00 – 08:00 (Gece)', '08:00 – 16:00 (Gündüz)', '16:00 – 24:00 (Akşam)']
SHIFT_SHORT = ['00:00/08:00', '08:00/16:00', '16:00/24:00']
DAYNAMES = ['Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi', 'Pazar']
MONTHS = {'OCAK': 'Ocak', 'ŞUBAT': 'Şubat', 'MART': 'Mart', 'NİSAN': 'Nisan', 'MAYIS': 'Mayıs', 'HAZİRAN': 'Haziran',
          'TEMMUZ': 'Temmuz', 'AĞUSTOS': 'Ağustos', 'EYLÜL': 'Eylül', 'EKİM': 'Ekim', 'KASIM': 'Kasım', 'ARALIK': 'Aralık'}
MONTH_LIST = list(MONTHS.values())

_TR = str.maketrans("İIıŞşĞğÜüÖöÇç", "iiissgguuoocc")


def fold(s):
    """küçük harf, Türkçe karakterleri sadeleştir, boşluk ve işaretleri at."""
    s = (s or '').translate(_TR).lower()
    return re.sub(r'[^a-z0-9()/:.]', '', s)


def merge_edges(vals, tol=0.8):
    vals = sorted(vals)
    out = [vals[0]]
    for v in vals[1:]:
        if v - out[-1] > tol: out.append(v)
    return out


def locate(v, edges):
    i = bisect.bisect_right(edges, v) - 1
    return i if 0 <= i < len(edges) - 1 else -1


def lines_from_chars(chs, tol=1.5):
    chs = sorted(chs, key=lambda c: (c['top'], c['x0']))
    lines, cur = [], [chs[0]]
    for c in chs[1:]:
        if abs(c['top'] - cur[-1]['top']) > tol:
            lines.append(cur); cur = [c]
        else:
            cur.append(c)
    lines.append(cur)
    return [''.join(c['text'] for c in sorted(l, key=lambda c: c['x0'])) for l in lines]


def vertical_text(chs, tol=1.2):
    """Dikey başlık: aynı x hizası = bir satır, aşağıdan yukarı okunur."""
    chs = sorted(chs, key=lambda c: c['x0'])
    groups, cur = [], []
    for c in chs:
        if cur and c['x0'] - cur[-1]['x0'] > tol:
            groups.append(cur); cur = []
        cur.append(c)
    if cur: groups.append(cur)
    out = []
    for g in groups:
        g.sort(key=lambda c: -c['top'])
        out.append(''.join(c['text'] for c in g))
    return ' '.join(out)


# ------------------------------------------------------------------ İSİM LİSTESİ
def parse_people(path):
    """Tablo çizgilerinden: KOD / AD / SOYAD(+görev) / HAFTA TATİLİ, 4'lü gruplar halinde."""
    page = pdfplumber.open(path).pages[0]
    tbl = max(page.find_tables(), key=lambda t: len(t.cells))
    data = tbl.extract()
    tops = [r.bbox[1] for r in tbl.rows]
    calli = [w for w in page.extract_words() if w['text'].startswith('Çal')]
    calli_y = calli[0]['top'] - 2 if calli else 10 ** 6
    people = {}
    for ri, r in enumerate(data):
        for g in range(0, len(r) - 3, 4):
            kod = (r[g] or '').strip()
            if not kod.isdigit(): continue
            ad = re.sub(r'\s+', ' ', (r[g + 1] or '').replace('\n', ' ')).strip()
            sraw = (r[g + 2] or '').replace('\n', ' ')
            m = re.search(r'\((.*?)\)', sraw, flags=re.S)
            gorev = re.sub(r'\s+', ' ', m.group(1)).strip() if m else ''
            soy = re.sub(r'\(.*?\)', '', sraw, flags=re.S).strip()
            soy = re.sub(r'\s+', ' ', soy)
            ht = re.sub(r'\s+', '', (r[g + 3] or '').replace('\n', ''))
            if ad in ('', '*') or soy in ('', '*'): continue
            toks = soy.split()
            if len(toks) >= 3 and sum(len(t) == 1 for t in toks) >= 0.6 * len(toks): soy = ''.join(toks)
            birim = 'Çallı Sosyal Bilimler MYO' if (g == len(r) - 4 and tops[ri] > calli_y) else ''
            people[kod] = {'isim': f'{ad} {soy}'.strip(), 'ht': ht, 'birim': birim, 'gorev': gorev}
    return people


# ------------------------------------------------------------------ GÖREV LİSTESİ
def pretty(raw, s):
    """Başlık metninden okunaklı nöbet noktası adı. s: vardiya (0,1,2)."""
    t = fold(raw)
    if not t: return None
    hrs = '15/23' if (s == 2 or '15/23' in t) else '07/15'
    if 'vardiya' in t: return 'Vardiya Şefi (12)'
    if 'koordinasyon' in t: return 'Koordinasyon Sor. (13)'
    if 'kamera' in t: return 'Kamera İzleme Merkezi'
    if 'kavsag' in t: return 'Rektörlük Kavşağı (34)'
    if 'rektorlukgiris' in t:
        return 'Rektörlük Giriş 08:00/17:30' if ('17:30' in t or '17.30' in t) else 'Rektörlük Giriş (21)'
    if 'rektorluk' in t:
        return 'Rektörlük 08.00/17.30 (20)' if ('(20)' in t or '17.30' in t) else 'Rektörlük (21)'
    if '1207' in t: return '1207 Spor Salonu'
    if 'motorize' in t: return 'Motorize Devriye (23)' if '(23)' in t else 'Motorize Devriye (22)'
    if 'genclik' in t: return 'Gençlik ve Spor Kapısı 10/18'
    if 'kutuphane' in t: return 'Kütüphane (38)'
    for key, name, code in (('meltem', 'Meltem (Doğu)', '24'), ('toros', 'Toros (Güney)', '25'), ('uncali', 'Uncalı (Batı)', '26')):
        if key in t:
            if 'kapisor' in t: return f'{name} Kapı Sor.' + (' 08.00/17.30' if '17.30' in t else '')
            return f'{name} Kapısı ({code})'
    if 'ziraat' in t: return f'Ziraat Çiftlik Kapısı {hrs} (27)'
    if 'kultur' in t: return f'Kültür Yaya Kapısı {hrs} (29)'
    if 'kuzeydogu' in t: return f'Kuzeydoğu Yaya Kapısı {hrs} (30)'
    if 'teknokent' in t or 'tekokent' in t: return 'Teknokent (Kuzey) Kapısı (28)'
    if 'morfoloji' in t: return 'Morfoloji Otopark (31)'
    if 'acil' in t:
        if s == 2: return 'Acil Sürgülü Kapısı 15:00/23:00, hafta sonu 13:00/21:00 (32)'
        return 'Acil Sürgülü Kapısı ' + ('07:00/15:00 ve 11:00/19:00' if '11.00/19.00' in t else '07:00/15:00') + ' (32)'
    if 'saglik' in t: return 'İleri Sağlık Araştırma Merkezi (65)'
    m = re.match(r'\s*(\d+)\s*kodlu', raw.lower()) or re.search(r'(\d+)\s*kodlu', raw.lower())
    if m: return f'{m.group(1)} kodlu görevli'
    return None


def parse_roster(path):
    page = pdfplumber.open(path).pages[0]
    tbl = max(page.find_tables(), key=lambda t: len(t.cells))
    cells = tbl.cells
    xe = merge_edges([v for c in cells for v in (c[0], c[2])])
    ye = merge_edges([v for c in cells for v in (c[1], c[3])])
    ncol = len(xe) - 1
    buck = collections.defaultdict(list)
    for ch in page.chars:
        if not ch['text'].strip(): continue
        xc, yc = (ch['x0'] + ch['x1']) / 2, (ch['top'] + ch['bottom']) / 2
        c, r = locate(xc, xe), locate(yc, ye)
        if c >= 0 and r >= 0: buck[(r, c)].append(ch)

    day_rows, month = [], None
    for r in range(len(ye) - 1):
        a = ''.join(c['text'] for c in sorted(buck.get((r, 0), []), key=lambda c: c['x0']))
        b = ''.join(c['text'] for c in sorted(buck.get((r, 1), []), key=lambda c: c['x0']))
        if a.isdigit() and b.isalpha() and len(b) >= 3:
            day_rows.append((r, int(a)))
            month = month or b
    if not day_rows: raise SystemExit('Gün satırları bulunamadı - PDF biçimi farklı.')
    first_top = ye[day_rows[0][0]]

    def cell_chars(c):
        return [ch for ch in page.chars if ch['text'].strip() and ch['x0'] >= c[0] - .5 and ch['x1'] <= c[2] + .5
                and ch['top'] >= c[1] - .5 and ch['bottom'] <= c[3] + .5]

    hdr = [c for c in cells if abs(c[3] - first_top) < 1 and (c[3] - c[1]) > 25]
    if not hdr: raise SystemExit('Başlık hücreleri bulunamadı - PDF biçimi farklı.')
    hdr_top = min(c[1] for c in hdr)
    shift_cells = {}
    for c in cells:
        if abs(c[3] - hdr_top) < 1 and (c[3] - c[1]) < 20:
            t = ''.join(ch['text'] for ch in sorted(cell_chars(c), key=lambda ch: ch['x0']))
            m = re.search(r'(\d\d)[.:]\d\d/(\d\d)[.:]\d\d', t)
            if m and m.group(1) in ('00', '08', '16'):
                shift_cells[{'00': 0, '08': 1, '16': 2}[m.group(1)]] = (c[0], c[2])
    if len(shift_cells) < 3: raise SystemExit('Vardiya başlıkları (00-08, 08-16, 16-24) bulunamadı.')

    def shift_of_x(x):
        for s, (a, b) in shift_cells.items():
            if a - .5 <= x <= b + .5: return s
        return None

    def cell_tokens(di, c):
        chs = [ch for ch in buck.get((day_rows[di][0], c), []) if ch['text'].strip()]
        if not chs: return []
        chs.sort(key=lambda ch: (ch['top'], ch['x0']))
        lines, cur = [], [chs[0]]
        for ch in chs[1:]:
            if abs(ch['top'] - cur[-1]['top']) > 1.5:
                lines.append(cur); cur = [ch]
            else:
                cur.append(ch)
        lines.append(cur)
        out = []
        for ln in lines:
            ln.sort(key=lambda ch: ch['x0'])
            tok, prev = '', None
            for ch in ln:
                if prev is not None and ch['x0'] - prev['x1'] > 0.3:
                    out.append(tok); tok = ''
                tok += ch['text']; prev = ch
            out.append(tok)
        return [t for t in out if t.isdigit()]

    # sütun etiketleri (her sütun kendi dikey başlık satırından; başlıksız sütun bir sonrakine bakar)
    order = [[], [], []]            # her vardiya: [(etiket, [sütunlar])]
    notes = []
    for s in range(3):
        percol = []                 # (sütun, etiket|None)
        for c in sorted(hdr, key=lambda c: c[0]):
            if shift_of_x((c[0] + c[2]) / 2) != s: continue
            chars = cell_chars(c)
            txt = vertical_text(chars) if chars else ''
            whole = pretty(txt, s) if chars else None
            cols = [j for j in range(ncol) if c[0] - .5 <= (xe[j] + xe[j + 1]) / 2 <= c[2] + .5]
            labs = [whole] * len(cols)
            if whole and len(cols) >= 2:
                times = re.findall(r'(\d\d)[.:](\d\d)/(\d\d)[.:](\d\d)', txt)
                km = re.search(r'(\d+)\s*kodlu', txt.lower())
                if 'Acil' in whole and s == 1 and len(times) >= 2:
                    labs = [f'Acil Sürgülü Kapısı {t[0]}:{t[1]}/{t[2]}:{t[3]} (32)' for t in times[:len(cols)]]
                    labs += [labs[-1]] * (len(cols) - len(labs))
                elif km and 'kodlu' not in whole:
                    labs = [whole] + [f'{km.group(1)} kodlu görevli'] * (len(cols) - 1)
            for j, lab in zip(cols, labs):
                percol.append((j, lab))
        # başlıksız sütunlar: bir sonraki başlıklı sütunun etiketine bağla
        for i, (j, lab) in enumerate(percol):
            if lab is None:
                has = any(cell_tokens(d, j) for d in range(len(day_rows)))
                if not has: continue
                nxt = next((l for _, l in percol[i + 1:] if l), None)
                if nxt and 'Kapısı (' in nxt:
                    lab = re.sub(r'Kapısı \(\d+\)', 'Kapı Sor.', nxt) + ' (başlıksız sütun)'
                else:
                    lab = f'Başlıksız sütun (x={xe[j]:.0f})'
                notes.append(f'Başlıksız ama veri içeren sütun bulundu: {lab} (vardiya {SHIFT_SHORT[s]}) - PDF\'den kontrol edin.')
                percol[i] = (j, lab)
        seen = {}
        for j, lab in percol:
            if lab is None: continue
            if lab not in seen:
                seen[lab] = []
                order[s].append((lab, seen[lab]))
            seen[lab].append(j)
    print('--- SÜTUN ETİKETLERİ (kontrol edin) ---')
    for s in range(3):
        for lab, cols in order[s]:
            print(f'  vardiya{s}  {len(cols):2d} sütun  {lab}')
            if lab.startswith('?'): notes.append(f'KONTROL: tanınmayan başlık: {lab} (vardiya {SHIFT_SHORT[s]})')

    # günler
    mno = next((i + 1 for i, m in enumerate(MONTH_LIST) if fold(m) == fold(month)), None)
    txt = page.extract_text() or ''
    ym = re.search(r'([A-ZÇĞİÖŞÜ]+)\s+(20\d\d)\s+G[ÜU]NL[ÜU]K', txt)
    year = int(ym.group(2)) if ym else None
    if ym and mno is None:
        mno = next((i + 1 for i, k in enumerate(MONTHS) if fold(k) == fold(ym.group(1))), None)
    daynames = []
    for di, (r, d) in enumerate(day_rows):
        nm = None
        if year and mno:
            try: nm = DAYNAMES[datetime.date(year, mno, d).weekday()]
            except ValueError: nm = None
        if nm is None:
            tx = ''.join(c['text'] for c in sorted(buck.get((r, 2), []), key=lambda c: c['x0']))
            nm = next((n for n in DAYNAMES if fold(n) == fold(tx)), DAYNAMES[di % 7])
        daynames.append(nm)
    cell = {}
    for di in range(len(day_rows)):
        for lab_s in range(3):
            for lab, cols in order[lab_s]:
                toks = []
                for c in cols: toks += cell_tokens(di, c)
                cell[(di, lab_s, lab)] = toks
    return {'order': order, 'cell': cell, 'days': len(day_rows), 'daynames': daynames, 'notes': notes,
            'titles': list(SHIFTS), 'shorts': list(SHIFT_SHORT),
            'month': month, 'year': year, 'title': txt}


# ------------------------------------------------------------------ BİRLEŞTİR
def build(R, people):
    DATA, FLAGS = {}, []
    def person(k):
        r = people.get(k)
        if not r or not r['isim'].strip('* '): return f'Kod {k} (isim listede yok)', True
        return f"{r['isim']} ({k})" + (' [Çallı MYO]' if r.get('birim') else ''), False
    for d in range(1, R['days'] + 1):
        dn = R['daynames'][d - 1]
        shifts = []
        for s in range(len(R['order'])):
            seen = collections.defaultdict(list)
            for lab, _cols in R['order'][s]:
                for t in R['cell'].get((d - 1, s, lab), []): seen[t].append(lab)
            dup = {k for k, v in seen.items() if len(v) > 1}
            rows = []
            for lab, _cols in R['order'][s]:
                toks = R['cell'].get((d - 1, s, lab), [])
                ppl, fl = [], []
                for t in toks:
                    n, unk = person(t)
                    if unk: fl.append(f'{t} kodu isim listesinde yok')
                    if t in dup: fl.append(f'{t} kodu aynı vardiyada birden fazla noktada/yerde geçiyor')
                    ppl.append(n)
                fl = list(dict.fromkeys(fl))
                for f in fl: FLAGS.append((d, dn, R['titles'][s], lab, f))
                rows.append((lab, ppl, toks, fl))
            shifts.append(rows)
        DATA[d] = {'dayname': dn, 'shifts': shifts, 'titles': R['titles'], 'shorts': R['shorts']}
    return DATA, FLAGS, R['daynames']


# ------------------------------------------------------------------ EXCEL
def make_xlsx(path, DATA, FLAGS, NOTES, month, year, site='yerleske', kurum=''):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook(); ws = wb.active; ws.title = 'Özet'
    thin = Side(style='thin', color='BBBBBB'); B = Border(left=thin, right=thin, top=thin, bottom=thin)
    fn = lambda **k: Font(name='Arial', **k)
    COL = ['1F2A5C', '2F6DB5', '7A4B2A']
    ws['A1'] = f'Akdeniz Üniversitesi Koruma ve Güvenlik{kurum} – {month} {year} Günlük Görev Listesi (çözümlenmiş)'; ws['A1'].font = fn(bold=True, size=13)
    ws['A3'] = 'Notlar / kontrol edilmesi gerekenler'; ws['A3'].font = fn(bold=True)
    r = 4
    for n in NOTES:
        ws.cell(r, 1, '• ' + n).font = fn(size=10); ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical='top')
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5); ws.row_dimensions[r].height = 42; r += 1
    r += 1
    for i, h in enumerate(['Gün', 'Gün adı', 'Vardiya', 'Nöbet noktası', 'Kontrol notu']):
        c = ws.cell(r, i + 1, h); c.font = fn(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='444444')
    for d, dn, s, l, f in FLAGS:
        r += 1
        for i, v in enumerate([f'{d} {month}', dn, s, l, f]):
            c = ws.cell(r, i + 1, v); c.font = fn(size=10, italic=True, color='C00000'); c.alignment = Alignment(wrap_text=True, vertical='top')
    for col, w in zip('ABCDE', [12, 12, 24, 38, 60]): ws.column_dimensions[col].width = w
    if site == 'yerleske':
        wm = wb.create_sheet('Meltem-Uncalı')
        for i, h in enumerate(['Gün', 'Gün adı', 'Vardiya', 'Meltem (Doğu) Kapı Sor.', 'Meltem (Doğu) Kapısı (24)', 'Uncalı Kapı Sor.', 'Uncalı (Batı) Kapısı (26)']):
            c = wm.cell(1, i + 1, h); c.font = fn(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='444444'); c.alignment = Alignment(wrap_text=True)
        r = 1
        for d in sorted(DATA):
            D = DATA[d]
            for s in range(3):
                m = u = ms = us = ''
                for lab, ppl, t, fl in D['shifts'][s]:
                    txt = '\n'.join(ppl) or '— Boş —'
                    if lab.startswith('Meltem (Doğu) Kapısı (24)'): m = txt
                    elif lab.startswith('Uncalı (Batı) Kapısı (26)'): u = txt
                    elif lab.startswith('Meltem (Doğu) Kapı Sor'): ms = (ms + '\n' if ms else '') + txt
                    elif lab.startswith('Uncalı') and 'Kapı Sor' in lab: us = txt
                r += 1
                for i, v in enumerate([f'{d} {month}', D['dayname'], SHIFTS[s], ms, m, us, u]):
                    c = wm.cell(r, i + 1, v); c.font = fn(size=10); c.alignment = Alignment(wrap_text=True, vertical='top'); c.border = B
                    if i == 2: c.fill = PatternFill('solid', fgColor=COL[s]); c.font = fn(size=10, color='FFFFFF', bold=True)
        for col, w in zip('ABCDEFG', [10, 12, 24, 34, 48, 30, 48]): wm.column_dimensions[col].width = w
        wm.freeze_panes = 'A2'
    for d in sorted(DATA):
        D = DATA[d]; w = wb.create_sheet(f'{d:02d} {month} {D["dayname"]}'[:31])
        w['A1'] = f'{d} {month} {year} {D["dayname"]}'; w['A1'].font = fn(bold=True, size=14)
        r = 2
        for s in range(len(D['shifts'])):
            r += 1
            w.cell(r, 1, D['titles'][s]); w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
            c = w.cell(r, 1); c.font = fn(bold=True, color='FFFFFF', size=11); c.fill = PatternFill('solid', fgColor=COL[s % 3])
            r += 1
            for i, h in enumerate(['Nöbet noktası', 'Görevli(ler) – isim (kod)', 'Kontrol']):
                c = w.cell(r, i + 1, h); c.font = fn(bold=True); c.fill = PatternFill('solid', fgColor='E7E7E7'); c.border = B
            for lab, ppl, t, fl in D['shifts'][s]:
                r += 1
                for i, v in enumerate([lab, '\n'.join(ppl) if ppl else '— Boş —', '; '.join(fl)]):
                    c = w.cell(r, i + 1, v); c.border = B; c.alignment = Alignment(wrap_text=True, vertical='top'); c.font = fn(size=10)
                    if i == 1 and not ppl: c.font = fn(size=10, color='888888', italic=True)
                    if fl and i > 0: c.font = fn(size=10, italic=True, color='C00000')
                if len(ppl) > 1: w.row_dimensions[r].height = 13 * len(ppl)
            r += 1
        for col, wd in zip('ABC', [46, 46, 44]): w.column_dimensions[col].width = wd
    wb.save(path)


# ------------------------------------------------------------------ PDF
def find_font_dir():
    for d in ['/usr/share/fonts/truetype/dejavu/', '/usr/share/fonts/dejavu/', '/data/data/com.termux/files/usr/share/fonts/TTF/',
              '/Library/Fonts/', 'C:/Windows/Fonts/', os.path.dirname(os.path.abspath(__file__)) + '/']:
        if os.path.exists(d + 'DejaVuSans.ttf'): return d
    raise SystemExit('DejaVuSans.ttf bulunamadı: DejaVuSans.ttf, DejaVuSans-Bold.ttf, DejaVuSans-Oblique.ttf dosyalarını bu script ile aynı klasöre koyun.')


def make_pdf(path, DATA, FLAGS, NOTES, month, year, kurum=''):
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak, KeepTogether
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    D_ = find_font_dir()
    pdfmetrics.registerFont(TTFont('DV', D_ + 'DejaVuSans.ttf')); pdfmetrics.registerFont(TTFont('DVB', D_ + 'DejaVuSans-Bold.ttf')); pdfmetrics.registerFont(TTFont('DVI', D_ + 'DejaVuSans-Oblique.ttf'))
    COL = [colors.HexColor(c) for c in ('#1F2A5C', '#2F6DB5', '#7A4B2A')]
    LIGHT = [colors.HexColor(c) for c in ('#E6E9F5', '#E6F0FA', '#F3EBE4')]
    nm = ParagraphStyle('n', fontName='DV', fontSize=7.5, leading=9.2)
    gr = ParagraphStyle('g', parent=nm, fontName='DVI', textColor=colors.HexColor('#888888'))
    rd = ParagraphStyle('r', parent=nm, fontName='DVI', textColor=colors.HexColor('#C00000'))
    lb = ParagraphStyle('l', parent=nm, fontName='DVB')
    ti = ParagraphStyle('t', fontName='DVB', fontSize=14, spaceAfter=4)
    esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;')

    def foot(c, doc):
        c.saveState(); c.setFont('DV', 7); c.setFillColor(colors.grey)
        c.drawString(28, 16, f'Akdeniz Üniversitesi Koruma ve Güvenlik{kurum} – {month} {year} Günlük Görev Listesi'); c.drawRightString(A4[0] - 28, 16, f'Sayfa {doc.page}'); c.restoreState()

    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=28, rightMargin=28, topMargin=28, bottomMargin=30, title=f'{month} {year}{kurum} Günlük Görev Listesi')
    st = [Paragraph(f'{month} {year}{kurum} Günlük Görev Listesi', ti), Paragraph('Akdeniz Üniversitesi Koruma ve Güvenlik – çözümlenmiş görünüm', nm), Spacer(1, 8),
          Paragraph('<b>Kontrol edilmesi gerekenler</b>', nm), Spacer(1, 3)]
    for n in NOTES: st += [Paragraph('• ' + esc(n), nm), Spacer(1, 2)]
    rows = [[Paragraph(f'<b>{h}</b>', nm) for h in ('Gün', 'Vardiya', 'Nöbet noktası', 'Not')]]
    for d, dn, s, l, f in FLAGS: rows.append([Paragraph(f'{d} {month}', rd), Paragraph(esc(s), rd), Paragraph(esc(l), rd), Paragraph(esc(f), rd)])
    t = Table(rows, colWidths=[45, 95, 150, 245], repeatRows=1)
    t.setStyle(TableStyle([('GRID', (0, 0), (-1, -1), 0.3, colors.lightgrey), ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#DDDDDD')), ('VALIGN', (0, 0), (-1, -1), 'TOP')]))
    st += [Spacer(1, 4), t, PageBreak()]
    for d in sorted(DATA):
        X = DATA[d]
        st.append(Paragraph(f'{d} {month} {year} – {X["dayname"]}', ti))
        for s in range(len(X['shifts'])):
            data = [[Paragraph(f'<font color="white"><b>{esc(X["titles"][s])}</b></font>', nm), '']]
            sty = [('SPAN', (0, 0), (1, 0)), ('BACKGROUND', (0, 0), (1, 0), COL[s % 3]), ('GRID', (0, 1), (-1, -1), 0.3, colors.lightgrey), ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                   ('TOPPADDING', (0, 0), (-1, -1), 1.5), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.5)]
            for i, (lab, ppl, t_, fl) in enumerate(X['shifts'][s]):
                if ppl: txt = '<br/>'.join(esc(p) for p in ppl); sty_ = rd if fl else nm
                else: txt = '— Boş —'; sty_ = gr
                if fl: txt += '<br/>⚠ ' + esc('; '.join(fl))
                data.append([Paragraph(esc(lab), lb), Paragraph(txt, sty_)])
                if i % 2 == 0: sty.append(('BACKGROUND', (0, i + 1), (1, i + 1), LIGHT[s % 3]))
            tb = Table(data, colWidths=[190, 350]); tb.setStyle(TableStyle(sty))
            st.append(KeepTogether([tb, Spacer(1, 5)]))
        st.append(PageBreak())
    doc.build(st[:-1], onFirstPage=foot, onLaterPages=foot)


# ------------------------------------------------------------------ HTML (kişi takvimi)
HTML = '''<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8"><title>__MONTH__ __YEAR____KURUM__ – Kişi Nöbet Takvimi</title>
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<style>
:root{--bg:#f6f7fb;--card:#fff;--ink:#16203a;--mut:#6a7390;--line:#dde1ee;--hd:#12295a;--hdink:#fff;--s0:#1f2a5c;--s1:#2f6db5;--s2:#7a4b2a;--on:#fff4e6;--onb:#e8962e;--empty:#f0f1f6;box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
@media (prefers-color-scheme:dark){:root{--bg:#0f1424;--card:#171e35;--ink:#e8ebf6;--mut:#98a1c0;--line:#2b3556;--hd:#0b1a3d;--on:#2a2216;--onb:#c9812a;--empty:#141a2e;color-scheme:dark}}
*{box-sizing:border-box}html,body{margin:0}body{background:var(--bg);color:var(--ink);font:15px/1.4 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
header{background:var(--hd);color:var(--hdink);padding:16px 16px 18px}h1{font-size:20px;margin:0 0 4px}header p{margin:0;font-size:13px;opacity:.85}
main{max-width:760px;margin:0 auto;padding:14px}.search{display:flex;gap:8px}
input{flex:1;min-width:0;font:inherit;font-size:17px;padding:12px;border:1px solid var(--line);border-radius:10px;background:var(--card);color:var(--ink)}
button{font:inherit;padding:12px 16px;border:0;border-radius:10px;background:var(--onb);color:#fff;font-weight:600}
h2{font-size:18px;margin:18px 0 4px}.sub{color:var(--mut);font-size:13px;margin:0 0 10px}
.cal{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:4px}.dn{text-align:center;color:var(--mut);font-size:12px;padding:4px 0}
.c{min-height:74px;border:1px solid var(--line);border-radius:8px;padding:4px;background:var(--empty);font-size:10px;line-height:1.2;overflow:hidden;word-break:break-word}
.c b{display:block;font-size:13px;margin-bottom:2px}.c.on{background:var(--on);border-color:var(--onb)}.c.pad{background:none;border:0}.c.off{color:var(--mut)}
.c i{display:block;font-style:normal;color:var(--mut);margin-top:1px}.c i.s0{color:var(--s0)}.c i.s1{color:var(--s1)}.c i.s2{color:var(--s2)}
@media (prefers-color-scheme:dark){.c i.s0{color:#9aa8ff}.c i.s1{color:#7db4f2}.c i.s2{color:#d9a67b}}
.chips{display:flex;flex-wrap:wrap;gap:6px;margin:8px 0}.chip{border:1px solid var(--line);background:var(--card);border-radius:999px;padding:4px 10px;font-size:13px}
ul{list-style:none;margin:0;padding:0}li{padding:9px 0;border-bottom:1px solid var(--line)}li.w{color:var(--mut)}
li .t{display:inline-block;padding:1px 8px;border-radius:6px;color:#fff;font-size:12px;margin-left:6px}.t0{background:var(--s0)}.t1{background:var(--s1)}.t2{background:var(--s2)}.msg{color:var(--mut);padding:20px 0}
</style></head><body><header><h1>__MONTH__ __YEAR____KURUM__ – Kişi nöbet takvimi</h1><p>Kodu veya ismi yaz, tüm ayın nöbet noktaları tek sayfada görünsün.</p></header>
<main><div class="search"><input id="q" list="dl" inputmode="search" placeholder="Kod veya isim" autocomplete="off"><button id="go">Göster</button></div><datalist id="dl"></datalist><div id="res"><p class="msg">Bir kod yazıp “Göster”e bas.</p></div></main>
<script>
const D=__DATA__,SH=__SH__,GN=__GN__,ND=__ND__,PAD=__PAD__,MON="__MONTH__";
const $=id=>document.getElementById(id),esc=s=>String(s).replace(/[&<>]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;"}[c]));
$("dl").innerHTML=Object.keys(D).sort((a,b)=>a-b).map(k=>`<option value="${k}">${esc(D[k].n)}</option>`).join("");
function find(v){v=v.trim().toLocaleLowerCase("tr");if(!v)return null;if(D[v])return v;const m=Object.keys(D).filter(k=>D[k].n.toLocaleLowerCase("tr").includes(v));return m.length==1?m[0]:(m.length?m:null)}
function show(){const f=find($("q").value),r=$("res");
 if(!f){r.innerHTML='<p class="msg">Bu kod veya isim listede bulunamadı.</p>';return}
 if(Array.isArray(f)){r.innerHTML='<p class="msg">Birden fazla eşleşme: '+f.slice(0,12).map(k=>`<a href="#" data-k="${k}">${esc(D[k].n)} (${k})</a>`).join(", ")+'</p>';r.querySelectorAll("a").forEach(a=>a.onclick=e=>{e.preventDefault();$("q").value=a.dataset.k;show()});return}
 const p=D[f],days=Object.keys(p.d).map(Number).sort((a,b)=>a-b),cnt={};
 days.forEach(d=>p.d[d].forEach(x=>cnt[x[0]]=(cnt[x[0]]||0)+1));
 let h=`<h2>#${f} ${esc(p.n)} — ${days.length} gün</h2><p class="sub">${p.ht?"Hafta tatili: "+esc(p.ht):""}</p><div class="chips">`+Object.entries(cnt).sort((a,b)=>b[1]-a[1]).map(([k,v])=>`<span class="chip">${esc(k)}: ${v} gün</span>`).join("")+`</div><div class="cal">`+["Pzt","Sal","Çar","Per","Cum","Cmt","Paz"].map(n=>`<div class="dn">${n}</div>`).join("");
 for(let i=0;i<PAD;i++)h+='<div class="c pad"></div>';
 for(let d=1;d<=ND;d++){const w=p.d[d];h+=w?`<div class="c on"><b>${d}</b>`+w.map(x=>`${esc(x[0])}<i class="s${x[1]%3}">${SH[x[1]]}</i>`).join("")+"</div>":`<div class="c off"><b>${d}</b></div>`}
 h+='</div><h2>Gün detayları</h2><ul>';
 for(let d=1;d<=ND;d++){const w=p.d[d],gn=GN[d-1];h+=w?w.map(x=>`<li>${d} ${MON} ${gn} — ${esc(x[0])}<span class="t t${x[1]%3}">${SH[x[1]]}</span></li>`).join(""):`<li class="w">${d} ${MON} ${gn} — nöbet yok</li>`}
 r.innerHTML=h+"</ul>"}
$("go").onclick=show;$("q").addEventListener("keydown",e=>{if(e.key==="Enter")show()});
</script></body></html>'''


def make_html(path, DATA, people, names, month, year, kurum=''):
    sched = collections.defaultdict(lambda: collections.defaultdict(list))
    for d in sorted(DATA):
        for s in range(len(DATA[d]['shifts'])):
            for lab, ppl, toks, fl in DATA[d]['shifts'][s]:
                short = re.sub(r'\s*\(\d+\)\s*$', '', lab.replace('(başlıksız sütun)', '').strip()).replace('İleri Sağlık Araştırma Merkezi', 'İleri Sağlık Arş. Mrk.')
                for t in toks: sched[t][d].append([short, s])
    out = {}
    for k, v in sched.items():
        r = people.get(k, {})
        out[k] = {'n': (r.get('isim') or '').strip('* ') or 'İsim listede yok', 'ht': r.get('ht', ''), 'd': {str(d): x for d, x in v.items()}}
    pad = DAYNAMES.index(names[0])
    h = (HTML.replace('__DATA__', json.dumps(out, ensure_ascii=False)).replace('__GN__', json.dumps(names, ensure_ascii=False))
         .replace('__ND__', str(len(names))).replace('__PAD__', str(pad)).replace('__MONTH__', month).replace('__YEAR__', str(year)).replace('__KURUM__', kurum).replace('__SH__', json.dumps(DATA[min(DATA)]['shorts'], ensure_ascii=False)))
    open(path, 'w', encoding='utf-8').write(h)
    return len(out)


# ------------------------------------------------------------------ LİSTE TÜRLERİ
SITES = {
    'yerleske': {'ad': 'Yerleşke', 'kurum': '', 'dosya': '', 'baslik': 'AKDENİZ ÜNİVERSİTESİ YERLEŞKESİ KORUMA VE GÜVENLİK'},
    'hastane': {'ad': 'Hastane', 'kurum': ' – Hastane', 'dosya': 'Hastane_', 'baslik': 'AKDENİZ ÜNİVERSİTESİ HASTANESİ KORUMA VE GÜVENLİK'},
    'fakulte': {'ad': 'Fakülte', 'kurum': ' – Fakülteler', 'dosya': 'Fakulte_', 'baslik': 'AKDENİZ ÜNİVERSİTESİ FAKÜLTELER KORUMA VE GÜVENLİK'},
}


def ascii_ad(s):
    for a, b in (('ı', 'i'), ('ş', 's'), ('ü', 'u'), ('ğ', 'g'), ('ö', 'o'), ('İ', 'I'), ('ç', 'c'), ('Ş', 'S'), ('Ü', 'U'), ('Ö', 'O'), ('Ç', 'C'), ('Ğ', 'G')):
        s = s.replace(a, b)
    return s


def _cell_tokens(buck, r, c):
    chs = [ch for ch in buck.get((r, c), []) if ch['text'].strip()]
    if not chs: return []
    chs.sort(key=lambda ch: (ch['top'], ch['x0']))
    lines, cur = [], [chs[0]]
    for ch in chs[1:]:
        if abs(ch['top'] - cur[-1]['top']) > 1.5:
            lines.append(cur); cur = [ch]
        else:
            cur.append(ch)
    lines.append(cur)
    out = []
    for ln in lines:
        ln.sort(key=lambda ch: ch['x0'])
        tok, prev = '', None
        for ch in ln:
            if prev is not None and ch['x0'] - prev['x1'] > 0.3:
                out.append(tok); tok = ''
            tok += ch['text']; prev = ch
        out.append(tok)
    return [t for t in out if t.isdigit()]


def _hdr_lines(chars, tol=1.2):
    """Dikey başlığın satırları (soldan sağa); sözcük boşlukları korunur."""
    chs = sorted(chars, key=lambda c: c['x0'])
    groups, cur = [], []
    for c in chs:
        if cur and c['x0'] - cur[-1]['x0'] > tol:
            groups.append(cur); cur = []
        cur.append(c)
    if cur: groups.append(cur)
    out = []
    for g in groups:
        g.sort(key=lambda c: -c['top'])
        t = re.sub(r'\s+', ' ', ''.join(c['text'] for c in g)).strip()
        if t: out.append(t)
    return out


def parse_roster_generic(path, site):
    """Hastane ve Fakülte listeleri: nöbet noktası adı PDF başlığında yazdığı gibi alınır.
    Vardiya bloklarını boş (ayraç) başlık hücreleri belirler."""
    page = pdfplumber.open(path).pages[0]
    tbl = max(page.find_tables(), key=lambda t: len(t.cells))
    cells = tbl.cells
    xe = merge_edges([v for c in cells for v in (c[0], c[2])])
    ye = merge_edges([v for c in cells for v in (c[1], c[3])])
    ncol = len(xe) - 1
    buck = collections.defaultdict(list)
    for ch in page.chars:
        if not ch['text'].strip(): continue
        xc, yc = (ch['x0'] + ch['x1']) / 2, (ch['top'] + ch['bottom']) / 2
        c, r = locate(xc, xe), locate(yc, ye)
        if c >= 0 and r >= 0: buck[(r, c)].append(ch)
    day_rows, month = [], None
    for r in range(len(ye) - 1):
        a = ''.join(c['text'] for c in sorted(buck.get((r, 0), []), key=lambda c: c['x0']))
        b = ''.join(c['text'] for c in sorted(buck.get((r, 1), []), key=lambda c: c['x0']))
        if a.isdigit() and b.isalpha() and len(b) >= 3:
            day_rows.append((r, int(a)))
            month = month or b
    if not day_rows: raise SystemExit('Gün satırları bulunamadı - PDF biçimi farklı.')
    first_top = ye[day_rows[0][0]]
    hdr = sorted([c for c in cells if abs(c[3] - first_top) < 1 and (c[3] - c[1]) > 25], key=lambda c: c[0])
    if not hdr: raise SystemExit('Başlık hücreleri bulunamadı - PDF biçimi farklı.')

    def chars_in(c):
        return [ch for ch in page.chars if ch['x0'] >= c[0] - .5 and ch['x1'] <= c[2] + .5
                and ch['top'] >= c[1] - .5 and ch['bottom'] <= c[3] + .5]

    blocks, cur = [], []
    for c in hdr:
        lines = _hdr_lines(chars_in(c))
        cols = [j for j in range(ncol) if c[0] - .5 <= (xe[j] + xe[j + 1]) / 2 <= c[2] + .5]
        if not lines:
            if cur: blocks.append(cur); cur = []
            continue
        cur.append((c, cols, lines))
    if cur: blocks.append(cur)

    sections = []   # (başlık, kısa, hücreler, etiket öneki)
    if site == 'hastane':
        if len(blocks) != 3:
            raise SystemExit(f'Hastane listesinde 3 vardiya bloğu bekleniyordu, {len(blocks)} bulundu - PDF biçimi farklı.')
        for i, b in enumerate(blocks): sections.append((SHIFTS[i], SHIFT_SHORT[i], b, ''))
    else:
        sections.append(('Fakülteler (her noktanın nöbet saati adının yanında yazılı)', '', blocks[0], ''))
        for b in blocks[1:]:
            for i, ci in enumerate(b[:3]):
                sections.append((f'Çallı Sosyal Bilimler MYO – {SHIFTS[i]}', SHIFT_SHORT[i], [ci], 'Çallı MYO – '))

    order, notes = [], []
    for title, short, cinfos, prefix in sections:
        percol = []
        for c, cols, lines in cinfos:
            labs = lines if (len(cols) > 1 and len(lines) == len(cols)) else [' '.join(lines)] * len(cols)
            percol += list(zip(cols, labs))
        seen, rows = {}, []
        for j, lab in percol:
            lab = lab.strip()
            if len(re.sub(r'\W', '', lab)) <= 1:      # 'x' gibi işaret: sütunda veri yoksa yok say
                if not any(_cell_tokens(buck, r, j) for r, _ in day_rows): continue
                lab = f'Başlıksız sütun (x={xe[j]:.0f})'
                notes.append(f'Başlıksız ama veri içeren sütun bulundu ({title}) - PDF\'den kontrol edin.')
            lab = prefix + lab
            if lab not in seen:
                seen[lab] = []
                rows.append((lab, seen[lab]))
            seen[lab].append(j)
        order.append(rows)
    print('--- SÜTUN ETİKETLERİ (kontrol edin) ---')
    for si, rows in enumerate(order):
        for lab, cols in rows: print(f'  bölüm{si}  {len(cols):2d} sütun  {lab}')

    txt = page.extract_text() or ''
    ym = re.search(r'([A-ZÇĞİÖŞÜ]+)\s+(20\d\d)\s+G[ÜU]NL[ÜU]K', txt)
    year = int(ym.group(2)) if ym else None
    mno = next((i + 1 for i, m in enumerate(MONTH_LIST) if fold(m) == fold(month)), None)
    daynames = []
    for di, (r, d) in enumerate(day_rows):
        nm = None
        if year and mno:
            try: nm = DAYNAMES[datetime.date(year, mno, d).weekday()]
            except ValueError: nm = None
        if nm is None:
            tx = ''.join(c['text'] for c in sorted(buck.get((r, 2), []), key=lambda c: c['x0']))
            nm = next((n for n in DAYNAMES if fold(n) == fold(tx)), DAYNAMES[di % 7])
        daynames.append(nm)
    cell = {}
    for di, (r, _d) in enumerate(day_rows):
        for si, rows in enumerate(order):
            for lab, cols in rows:
                toks = []
                for c in cols: toks += _cell_tokens(buck, r, c)
                cell[(di, si, lab)] = toks
    return {'order': order, 'cell': cell, 'days': len(day_rows), 'daynames': daynames, 'notes': notes,
            'titles': [s[0] for s in sections], 'shorts': [s[1] for s in sections], 'month': month, 'year': year, 'title': txt}


# ------------------------------------------------------------------ BİR LİSTEYİ İŞLE
def _load_analiz():
    try:
        import nobet_analiz as A
        return A
    except ImportError:
        pass
    import glob, importlib.util
    here = os.path.dirname(os.path.abspath(__file__))
    c = sorted(glob.glob(os.path.join(here, 'n*analiz*.py')))
    if not c: return None
    sp = importlib.util.spec_from_file_location('nobet_analiz_yuklu', c[-1])
    m = importlib.util.module_from_spec(sp); sp.loader.exec_module(m)
    return m


def analysis_generic(site, DATA, people, month, year, out):
    """Hastane / Fakülte için, yerleşke analiziyle aynı biçimde Excel (nokta başına kişi sayıları)."""
    A = _load_analiz()
    if A is None: return None
    stats, notes = collections.defaultdict(collections.Counter), []
    for d in sorted(DATA):
        for rows in DATA[d]['shifts']:
            seen, by = set(), collections.defaultdict(set)
            for lab, ppl, toks, fl in rows:
                for t in toks:
                    if t not in people:
                        notes.append((d, lab, f"'{t}' kodu isim listesinde yok - sayıma KATILMADI, PDF'den kontrol edin")); continue
                    by[t].add(lab)
                    if (lab, t) in seen:
                        notes.append((d, lab, f"{t} {people[t]['isim']} aynı noktada, aynı vardiyada 2 kez yazılmış - 1 gün sayıldı")); continue
                    seen.add((lab, t)); stats[lab][t] += 1
                if len(toks) > 1: notes.append((d, lab, f"Hücrede 2 kod: {' + '.join(toks)} - ikisi de sayıldı"))
            for t, labs in by.items():
                if len(labs) > 1:
                    notes.append((d, ' + '.join(sorted(labs)), f"{t} {people[t]['isim']} aynı vardiyada farklı noktalarda yazılmış - her noktada sayıldı"))
    res = []
    for lab, cnt in stats.items():
        pers = [{'code': int(k), 'name': people[k]['isim'], 'days': v} for k, v in sorted(cnt.items(), key=lambda x: (-x[1], int(x[0])))]
        if pers: res.append((lab, pers))
    ay_yil = f'{month.upper()} {year}'.strip()
    try:
        A.write_excel(res, notes, ay_yil, out, baslik=SITES[site]['baslik'])
    except TypeError:
        A.write_excel(res, notes, ay_yil, out)
    return len(res)


def export_site(DATA, month, year, names, R):
    days = {}
    for d in sorted(DATA):
        days[str(d)] = [[[lab, toks] for lab, ppl, toks, fl in rows if toks] for rows in DATA[d]['shifts']]
    return {'month': month, 'year': year, 'ndays': len(names), 'daynames': names,
            'titles': R['titles'], 'shorts': R['shorts'], 'days': days}


def run_site(site, roster_pdf, people, outdir):
    """Bir liste türü için 3 dosya (Excel, PDF, takvim) + Hastane/Fakülte için analiz Excel'i üretir."""
    cfg = SITES[site]
    os.makedirs(outdir, exist_ok=True)
    R = parse_roster(roster_pdf) if site == 'yerleske' else parse_roster_generic(roster_pdf, site)
    month = R['month']
    if month and fold(month) in [fold(m) for m in MONTH_LIST]:
        month = next(m for m in MONTH_LIST if fold(m) == fold(month))
    year = R['year'] or ''
    print(f"{cfg['ad']}: {month} {year} | {R['days']} gün")
    DATA, FLAGS, names = build(R, people)
    NOTES = list(R['notes'])
    if site != 'fakulte' or any('Çallı' in t for t in R['titles']):
        NOTES.append('Çallı Sosyal Bilimler MYO listesindeki kodlar [Çallı MYO] diye etiketlendi.')
    base = cfg['dosya'] + ascii_ad(f'{month}_{year}_Gorev_Listesi')
    files = []
    make_xlsx(os.path.join(outdir, base + '.xlsx'), DATA, FLAGS, NOTES, month, year, site=site, kurum=cfg['kurum'])
    make_pdf(os.path.join(outdir, base + '.pdf'), DATA, FLAGS, NOTES, month, year, kurum=cfg['kurum'])
    hname = (cfg['dosya'].lower() + ascii_ad(month).lower()) if site != 'yerleske' else ascii_ad(month).lower()
    n = make_html(os.path.join(outdir, hname + '_nobet_takvimi.html'), DATA, people, names, month, year, kurum=cfg['kurum'])
    files += [os.path.join(outdir, hname + '_nobet_takvimi.html'), os.path.join(outdir, base + '.pdf'), os.path.join(outdir, base + '.xlsx')]
    if site != 'yerleske':
        an = os.path.join(outdir, cfg['dosya'] + ascii_ad(f'{month}_{year}_Nobet_Analiz.xlsx'))
        if analysis_generic(site, DATA, people, month, year, an): files.append(an)
    print(f'{len(names)} gün, {n} farklı kod')
    print('--- KONTROL EDİLECEKLER ---')
    for d, dn, s, l, f in FLAGS: print(f'  {d} {month} {dn} {s} | {l} | {f}')
    for x in R['notes']: print('  *', x)
    return {'site': site, 'files': files, 'month': month, 'year': year,
            'data': export_site(DATA, month, year, names, R)}


# ------------------------------------------------------------------ "BUGÜN" ekranı: kayıt, gün görünümü, paylaşım
def save_data(datadir, new_sites, people):
    os.makedirs(datadir, exist_ok=True)
    p = os.path.join(datadir, 'veri.json')
    try:
        old = json.load(open(p, encoding='utf-8'))
    except Exception:
        old = {}
    sites = old.get('sites', {}); sites.update(new_sites)
    ppl = old.get('people', {}); ppl.update({k: {'n': v['isim'], 'ht': v['ht'], 'b': v['birim']} for k, v in people.items()})
    json.dump({'sites': sites, 'people': ppl}, open(p, 'w', encoding='utf-8'), ensure_ascii=False)


def day_view(datadir, site, date_iso):
    cfg = SITES[site]
    try:
        V = json.load(open(os.path.join(datadir, 'veri.json'), encoding='utf-8'))
    except Exception:
        return {'ok': False, 'msg': 'Kayıtlı liste yok. Önce PDF\'leri seçip Hazırla\'ya bas.'}
    S = V.get('sites', {}).get(site)
    if not S: return {'ok': False, 'msg': f"{cfg['ad']} listesi henüz yüklenmemiş."}
    y, m, d = (int(x) for x in date_iso.split('-'))
    mname = MONTH_LIST[m - 1]
    if int(S['year'] or 0) != y or fold(S['month']) != fold(mname):
        return {'ok': False, 'msg': f"{cfg['ad']} için kayıtlı liste {S['month']} {S['year']} ayına ait; {d} {mname} {y} için liste yok."}
    day = S['days'].get(str(d))
    if day is None: return {'ok': False, 'msg': f'{d} {mname} listede yok.'}
    ppl = V.get('people', {})
    sections = []
    for si, rows in enumerate(day):
        rr = []
        for lab, toks in rows:
            rr.append([lab, [(f"{ppl[k]['n']} ({k})" if k in ppl else f'Kod {k} (isim listede yok)') for k in toks]])
        if rr: sections.append({'title': S['titles'][si], 'rows': rr})
    dn = S['daynames'][d - 1]
    title = f"{cfg['ad']} – {d} {mname} {y} {dn}"
    lines = [title]
    for sec in sections:
        lines += ['', sec['title']]
        for lab, ppl_ in sec['rows']: lines.append(f"• {lab}: " + ', '.join(ppl_))
    if not sections: lines += ['', 'Bu gün için nöbet kaydı yok.']
    return {'ok': True, 'title': title, 'sections': sections, 'text': '\n'.join(lines)}


def _png(V, path):
    from PIL import Image, ImageDraw, ImageFont
    fd = find_font_dir()
    F = lambda n, s: ImageFont.truetype(fd + n, s)
    ft, fh, fb, fn = F('DejaVuSans-Bold.ttf', 40), F('DejaVuSans-Bold.ttf', 30), F('DejaVuSans-Bold.ttf', 26), F('DejaVuSans.ttf', 26)
    W, M = 1080, 36
    colors_ = ['#1F2A5C', '#2F6DB5', '#7A4B2A']
    lights = ['#E6E9F5', '#E6F0FA', '#F3EBE4']
    meas = ImageDraw.Draw(Image.new('RGB', (10, 10)))

    def wrap(text, font, maxw):
        out, cur = [], ''
        for w in text.split(' '):
            t = (cur + ' ' + w).strip()
            if meas.textlength(t, font=font) <= maxw or not cur: cur = t
            else: out.append(cur); cur = w
        if cur: out.append(cur)
        return out
    blocks = []   # (tür, renk idx, satırlar)
    for si, sec in enumerate(V['sections']):
        blocks.append(('h', si, wrap(sec['title'], fh, W - 2 * M - 30)))
        for ri, (lab, ppl) in enumerate(sec['rows']):
            blocks.append(('r', si, (wrap(lab, fb, W - 2 * M - 30), wrap(', '.join(ppl), fn, W - 2 * M - 60), ri)))
    h = M + 60 + 20
    for t, si, c in blocks: h += (len(c) * 38 + 22) if t == 'h' else (len(c[0]) * 34 + len(c[1]) * 34 + 18)
    if not V['sections']: h += 60
    h += M
    img = Image.new('RGB', (W, h), 'white'); dr = ImageDraw.Draw(img)
    dr.text((M, M), V['title'], font=ft, fill='#12295A')
    y = M + 60 + 20
    for t, si, c in blocks:
        if t == 'h':
            bh_ = len(c) * 38 + 22
            dr.rectangle([M, y, W - M, y + bh_ - 6], fill=colors_[si % 3])
            for i, ln in enumerate(c): dr.text((M + 15, y + 8 + i * 38), ln, font=fh, fill='white')
            y += bh_
        else:
            labs, ppl, ri = c
            bh_ = len(labs) * 34 + len(ppl) * 34 + 18
            if ri % 2 == 0: dr.rectangle([M, y, W - M, y + bh_ - 4], fill=lights[si % 3])
            yy = y + 6
            for ln in labs: dr.text((M + 15, yy), ln, font=fb, fill='#16203A'); yy += 34
            for ln in ppl: dr.text((M + 45, yy), ln, font=fn, fill='#222222'); yy += 34
            y += bh_
    if not V['sections']: dr.text((M, y), 'Bu gün için nöbet kaydı yok.', font=fn, fill='#555555')
    img.save(path, 'PNG')


def _pdf(V, path):
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, KeepTogether
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib import colors
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    fd = find_font_dir()
    for n, f in (('DV', 'DejaVuSans.ttf'), ('DVB', 'DejaVuSans-Bold.ttf')):
        try: pdfmetrics.getFont(n)
        except KeyError: pdfmetrics.registerFont(TTFont(n, fd + f))
    COL = [colors.HexColor(c) for c in ('#1F2A5C', '#2F6DB5', '#7A4B2A')]
    LIGHT = [colors.HexColor(c) for c in ('#E6E9F5', '#E6F0FA', '#F3EBE4')]
    nm = ParagraphStyle('n', fontName='DV', fontSize=8, leading=10)
    lb = ParagraphStyle('l', parent=nm, fontName='DVB')
    ti = ParagraphStyle('t', fontName='DVB', fontSize=14, spaceAfter=6)
    esc = lambda s: s.replace('&', '&amp;').replace('<', '&lt;')
    st = [Paragraph(esc(V['title']), ti)]
    if not V['sections']: st.append(Paragraph('Bu gün için nöbet kaydı yok.', nm))
    for si, sec in enumerate(V['sections']):
        data = [[Paragraph(f'<font color="white"><b>{esc(sec["title"])}</b></font>', nm), '']]
        sty = [('SPAN', (0, 0), (1, 0)), ('BACKGROUND', (0, 0), (1, 0), COL[si % 3]), ('GRID', (0, 1), (-1, -1), 0.3, colors.lightgrey),
               ('VALIGN', (0, 0), (-1, -1), 'TOP'), ('TOPPADDING', (0, 0), (-1, -1), 1.5), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.5)]
        for i, (lab, ppl) in enumerate(sec['rows']):
            data.append([Paragraph(esc(lab), lb), Paragraph('<br/>'.join(esc(p) for p in ppl), nm)])
            if i % 2 == 0: sty.append(('BACKGROUND', (0, i + 1), (1, i + 1), LIGHT[si % 3]))
        tb = Table(data, colWidths=[190, 350]); tb.setStyle(TableStyle(sty))
        st += [tb, Spacer(1, 6)]
    SimpleDocTemplate(path, pagesize=A4, leftMargin=28, rightMargin=28, topMargin=28, bottomMargin=28, title=V['title']).build(st)


def make_share(kind, datadir, site, date_iso, outdir):
    """kind: 'png' | 'pdf'. Dosya yolunu döndürür ('' = liste yok)."""
    V = day_view(datadir, site, date_iso)
    if not V['ok']: return ''
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, ascii_ad(f"{SITES[site]['ad']}_{date_iso}_nobet") + ('.png' if kind == 'png' else '.pdf'))
    (_png if kind == 'png' else _pdf)(V, path)
    return path


# ------------------------------------------------------------------ ANA
def main():
    args = sys.argv[1:]
    site = 'yerleske'
    if args and args[0] in SITES: site, args = args[0], args[1:]
    if len(args) < 2: raise SystemExit(__doc__)
    roster_pdf, names_pdf = args[0], args[1]
    outdir = args[2] if len(args) > 2 else 'cikti'
    people = parse_people(names_pdf)
    print('İsim sayısı:', len(people))
    r = run_site(site, roster_pdf, people, outdir)
    save_data(os.path.join(outdir, 'veri'), {site: r['data']}, people)
    print('Dosyalar:', outdir)


if __name__ == '__main__':
    main()
