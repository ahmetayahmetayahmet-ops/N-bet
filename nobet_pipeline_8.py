#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Akdeniz Üniversitesi Koruma ve Güvenlik - aylık nöbet listesi çözümleyici

KURULUM (bir kez):   pip install pdfplumber openpyxl reportlab
KULLANIM:            python nobet_pipeline.py GOREV_LISTESI.pdf ISIM_LISTESI.pdf [cikti_klasoru]

  1. argüman: "yerleşke ... Günlük Görev Listesi" PDF'i (geniş, yatay tablo)
  2. argüman: "Kod - Ad Soyad ve H.T. Listesi" PDF'i
  3. argüman: çıktı klasörü (yoksa ./cikti)

ÜRETİLEN 3 DOSYA:
  - <Ay>_<Yıl>_Gorev_Listesi.xlsx   (her gün ayrı sayfa + Özet + Meltem-Uncalı)
  - <Ay>_<Yıl>_Gorev_Listesi.pdf    (baskıya uygun, renk kodlu)
  - <ay>_nobet_takvimi.html          (kod/isim yaz -> tüm ayın takvimi; telefonda tarayıcıyla açılır)

NOT: Her ay PDF'ler biraz değişebilir. Çalışınca ekrana sütun etiketleri ve
"KONTROL" notları yazılır; bozuk/başlıksız sütunlar için aşağıdaki COL_FIX ve
NAME_FIX sözlüklerini düzenleyin.
"""
import sys, os, re, json, collections
import pdfplumber

# ------------------------------------------------------------------ AYARLAR
SHIFTS = ['00:00 – 08:00 (Gece)', '08:00 – 16:00 (Gündüz)', '16:00 – 24:00 (Akşam)']
SHIFT_SHORT = ['00:00/08:00', '08:00/16:00', '16:00/24:00']
DAYNAMES = ['Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi', 'Pazar']
MONTHS = {'OCAK': 'Ocak', 'ŞUBAT': 'Şubat', 'MART': 'Mart', 'NİSAN': 'Nisan', 'MAYIS': 'Mayıs', 'HAZİRAN': 'Haziran',
          'TEMMUZ': 'Temmuz', 'AĞUSTOS': 'Ağustos', 'EYLÜL': 'Eylül', 'EKİM': 'Ekim', 'KASIM': 'Kasım', 'ARALIK': 'Aralık'}

# Başlık hücresi bozuk/birleşik çıkan sütunlar: {yaklaşık x0 : [(etiket, genişlik), ...]}
# Birden fazla etiket = o hücre aslında yan yana birkaç ayrı sütun (hepsi 7.2 pt genişliğinde).
# (Kasım 2026 için doğrulanmış değerler. Başka ay çıkan bozuk hücreleri buraya ekleyin.)
COL_FIX = {
    474.0: ['Kültür Yaya Kapısı 07/15 (29)', '49 kodlu görevli 08:00/16:00'],
    502.8: ['Acil Sürgülü Kapısı 07:00/15:00 (32)', 'Acil Sürgülü Kapısı 11:00/19:00 (32)'],
    762.0: ['Acil Sürgülü Kapısı 15:00/23:00, hafta sonu 13:00/21:00 (32)'],
    # Başlığı hiç olmayan ama veri içeren sütunlar (Meltem'in hemen solu):
    301.2: ['Meltem (Doğu) Kapı Sor. (başlıksız sütun)'],
    596.4: ['Meltem (Doğu) Kapı Sor. (başlıksız sütun)'],
}
# İsim listesinde elle düzeltme: {kod: (ad, soyad, görev)}
NAME_FIX = {
    1: ('Süleyman', 'YILMAZ', 'Kor. ve Güv. Müdürü'), 24: ('Ahmet Volkan', 'FIŞKIN', ''),
    108: ('Hira', 'ÖKTEM', 'Koordinasyon Sor.'), 237: ('Mustafa', 'SAYIN', 'Koordinasyon Sor.'),
    254: ('Hamza', 'TAŞ', 'Koordinasyon Sor.'), 248: ('Emre', 'TAŞ', 'Koordinasyon Sor.'),
    236: ('Murat', 'ÖZKARTAL', ''), 243: ('Erdinç', 'MÜNÜSOĞLU', ''), 253: ('Muhammed Kerim', 'HAMAMCIOĞLU', ''),
    225: ('Yakup Akman', 'ŞİMŞEK', ''), 75: ('Fahrettin Burak', 'ULUSOY', ''), 150: ('Muhammet Kasım', 'KOÇAR', ''),
    91: ('Halil İbrahim', 'BAKAY', ''), 92: ('Halil İbrahim', 'GÜL', ''), 32: ('Ayşe', 'ARSLAN', ''),
    90: ('Halil', 'HEKİMOĞLU', ''), 170: ('Onur', 'NACAROĞLU', ''), 187: ('Rüstem', 'AYKUTOĞLU', ''),
}

# Hafta tatili bitişik çıkan kayıtlar: {kod: 'H.T.'}
HT_FIX = {236: 'P.tesi/Salı', 243: 'P.tesi/Salı', 253: 'Çarş./Perş.', 225: 'Cuma', 75: 'Cuma'}


# ------------------------------------------------------------------ İSİM LİSTESİ
def parse_names(path):
    page = pdfplumber.open(path).pages[0]
    W = [w for w in page.extract_words(x_tolerance=1.5) if w['top'] > 100]
    hdr = sorted([w for w in W if w['text'] in ('KOD',) and w['top'] < 100 and w['top'] > 80], key=lambda w: w['x0'])
    G = [w['x0'] - 0.2 for w in hdr][:4] or [72.0, 156.5, 241.0, 325.3]
    calli = [w for w in W if w['text'].startswith('Çal') and w['x0'] > 300]
    CALLI_Y = calli[0]['top'] - 4 if calli else 10 ** 6

    def parse_block(words, g0):
        kods = sorted([w for w in words if g0 - 2 <= w['x0'] < g0 + 18 and re.fullmatch(r'\d{1,3}', w['text'])], key=lambda w: w['top'])
        rows = {}
        for k in kods:
            rows[k['text'] + '@' + str(round(k['top'], 1))] = {'kod': int(k['text']), 'yc': (k['top'] + k['bottom']) / 2, 'ad': [], 'soyad': [], 'ht': []}
        keys = list(rows)
        for w in words:
            if g0 - 2 <= w['x0'] < g0 + 18 and re.fullmatch(r'\d{1,3}', w['text']): continue
            if not (g0 - 2 <= w['x0'] < g0 + 84) or not keys: continue
            yc = (w['top'] + w['bottom']) / 2
            k = min(keys, key=lambda k: abs(rows[k]['yc'] - yc))
            x = w['x0'] - g0
            if x < 20: continue
            col = 'ad' if x < 41 else 'soyad' if x < 62 else 'ht'
            rows[k][col].append((w['top'], w['x0'], w['text']))
        out = []
        for k in keys:
            r = rows[k]
            f = lambda L: ' '.join(t for _, _, t in sorted(L, key=lambda a: (round(a[0] / 3), a[1])))
            out.append({'kod': r['kod'], 'ad': f(r['ad']), 'soyad': f(r['soyad']), 'ht': f(r['ht'])})
        return out

    blank = lambda x: (not x['ad'].strip('* ')) and (not x['soyad'].strip('* '))
    people = {}
    for gi, g in enumerate(G):
        words = [w for w in W if (w['top'] < CALLI_Y or gi < 3)]
        for r in parse_block(words, g):
            r['birim'] = ''
            old = people.get(r['kod'])
            if old is None or blank(old): people[r['kod']] = r
    if calli:
        for r in parse_block([w for w in W if w['top'] >= CALLI_Y], G[3]):
            r['birim'] = 'Çallı Sosyal Bilimler MYO'
            people[r['kod']] = r

    def collapse(s):
        t = s.split()
        return ''.join(t) if len(t) >= 3 and sum(len(x) == 1 for x in t) >= 0.6 * len(t) else s

    for k, r in people.items():
        r['gorev'] = ''
        s = r['soyad']
        if '(' in s:
            r['gorev'] = s[s.index('('):]
            r['soyad'] = s[:s.index('(')].strip()
        for c in ('ad', 'soyad', 'ht', 'gorev'): r[c] = collapse(r[c].strip())
        r['gorev'] = r['gorev'].strip('() ').replace('Koordinasyo n', 'Koordinasyon').replace('KoordinasyonSor.', 'Koordinasyon Sor.')
    for k, (a, s, g) in NAME_FIX.items():
        if k in people:
            people[k].update(ad=a, soyad=s, gorev=g or people[k]['gorev'])
    for k, h in HT_FIX.items():
        if k in people: people[k]['ht'] = h
    out = {}
    for k, r in people.items():
        name = (r['ad'] + ' ' + r['soyad']).replace('*', '').strip()
        name = re.sub(r'([a-zçğıöşü])([A-ZÇĞİÖŞÜ][a-zçğıöşü])', r'\1 \2', name)
        out[str(k)] = {'isim': name, 'ht': r['ht'].replace(' ', ''), 'birim': r['birim'], 'gorev': r['gorev']}
    return out


# ------------------------------------------------------------------ GÖREV LİSTESİ
def parse_roster(path):
    page = pdfplumber.open(path).pages[0]
    table = page.find_tables()[0]
    # vardiya sınırları: üst satırdaki dar (ayırıcı) hücreler
    row1 = [c for c in table.rows[1].cells if c]
    narrow = [c for c in row1 if c[2] - c[0] < 10 and c[0] > 60]
    b1, b2 = (narrow[0][0], narrow[1][0]) if len(narrow) >= 2 else (178.8, 524.4)
    shift = lambda x: 0 if x < b1 else 1 if x < b2 else 2

    # sütun etiketleri (döndürülmüş metin: top'a göre AZALAN sırada oku)
    cols = []
    for c in table.rows[2].cells:
        if not c: continue
        ch = [x for x in page.chars if x['x0'] >= c[0] - .5 and x['x1'] <= c[2] + .5 and x['top'] >= c[1] - .5 and x['bottom'] <= c[3] + .5]
        ch.sort(key=lambda x: -x['top'])
        cols.append([c[0], c[2], re.sub(r'\s+', ' ', ''.join(x['text'] for x in ch)).strip()])
    pu = page.filter(lambda o: o['object_type'] != 'char' or o.get('upright', True))
    W = pu.extract_words(x_tolerance=1.5, y_tolerance=0.6)   # y_tolerance: çok satırlı dar hücreler için şart
    notes = []
    new = []
    for c in cols:
        key = next((k for k in COL_FIX if abs(k - c[0]) < 1.0), None)
        if key is not None:
            labs = COL_FIX[key]
            wd = (c[1] - c[0]) / len(labs)
            for i, l in enumerate(labs): new.append([c[0] + i * wd, c[0] + (i + 1) * wd, l])
            if len(labs) > 1 or 'başlıksız' in labs[0]:
                notes.append('Düzeltilen/ayrılan sütun: ' + ' | '.join(labs))
        elif c[2] == '' and c[0] > 60 and abs(c[0] - b1) > 1 and abs(c[0] - b2) > 1:
            has = [w for w in W if c[0] <= (w['x0'] + w['x1']) / 2 < c[1] and 120 < w['top'] < 495]
            if has:
                new.append([c[0], c[1], f'Başlıksız sütun (x={c[0]:.0f})'])
                notes.append(f'KONTROL: başlıksız ama veri içeren sütun bulundu (x={c[0]:.0f}); COL_FIX içine ad ekleyin.')
        else:
            new.append(c)
    cols = [c for c in new if c[2]]
    print('--- SÜTUN ETİKETLERİ (kontrol edin) ---')
    for c in cols: print(f'  vardiya{shift(c[0])}  x={c[0]:6.1f}-{c[1]:6.1f}  {c[2]}')

    # günler: soldaki gün numarası kelimeleri
    lab = sorted([w for w in W if w['x1'] < 25 and re.fullmatch(r'\d{1,2}', w['text']) and w['top'] > 115], key=lambda w: w['top'])
    edges = [w['top'] - 3 for w in lab] + [lab[-1]['top'] + 11.5]
    res = {}
    day1name = None
    for i, l in enumerate(lab):
        d = int(l['text'])
        ws = [w for w in W if edges[i] <= w['top'] < edges[i + 1] and w['x0'] >= 18.9]
        cells = {}
        for w in sorted(ws, key=lambda w: (round(w['top'], 0), w['x0'])):
            xc = (w['x0'] + w['x1']) / 2
            if xc < 49.2:
                if d == 1 and w['text'] in DAYNAMES: day1name = w['text']
                continue
            c = next((c for c in cols if c[0] <= xc < c[1]), None)
            if c is None: continue
            cells.setdefault((shift(xc), c[2]), []).append(w['text'])
        res[d] = cells
    return cols, res, day1name, notes, shift


# ------------------------------------------------------------------ BİRLEŞTİR
def norm(l):
    l = l.replace('İlerİ', 'İleri').replace('İler Sağlık', 'İleri Sağlık').replace('Tekokent', 'Teknokent')
    return re.sub(r'\s+', ' ', l)


def build(cols, res, people, shift, day1name):
    order = [[], [], []]
    for x0, x1, l in cols: order[shift(x0)].append(norm(l))
    ndays = len(res)
    start = DAYNAMES.index(day1name) if day1name in DAYNAMES else 6
    names = [DAYNAMES[(start + d - 1) % 7] for d in range(1, ndays + 1)]

    def person(k):
        r = people.get(k)
        if not r or not r['isim'].strip('* '): return f'Kod {k} (isim listede yok)', True
        return f"{r['isim']} ({k})" + (' [Çallı MYO]' if r.get('birim') else ''), False

    DATA, FLAGS = {}, []
    for d in range(1, ndays + 1):
        cells = {(s, norm(l)): t for (s, l), t in res[d].items()}
        shifts = []
        for s in range(3):
            seen = collections.defaultdict(list)
            for lab in order[s]:
                for t in cells.get((s, lab), []):
                    if t.isdigit(): seen[t].append(lab)
            dup = {k for k, v in seen.items() if len(v) > 1}
            rows = []
            for lab in order[s]:
                toks = [t for t in cells.get((s, lab), []) if t.isdigit()]
                ppl, fl = [], []
                for t in toks:
                    n, unk = person(t)
                    if unk: fl.append(f'{t} kodu isim listesinde yok')
                    if t in dup: fl.append(f'{t} kodu aynı vardiyada birden fazla noktada/yerde geçiyor')
                    ppl.append(n)
                fl = list(dict.fromkeys(fl))
                for f in fl: FLAGS.append((d, names[d - 1], SHIFTS[s], lab, f))
                rows.append((lab, ppl, toks, fl))
            shifts.append(rows)
        DATA[d] = {'dayname': names[d - 1], 'shifts': shifts}
    return DATA, FLAGS, names


# ------------------------------------------------------------------ EXCEL
def make_xlsx(path, DATA, FLAGS, NOTES, month, year):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook(); ws = wb.active; ws.title = 'Özet'
    thin = Side(style='thin', color='BBBBBB'); B = Border(left=thin, right=thin, top=thin, bottom=thin)
    fn = lambda **k: Font(name='Arial', **k)
    COL = ['1F2A5C', '2F6DB5', '7A4B2A']
    ws['A1'] = f'Akdeniz Üniversitesi Koruma ve Güvenlik – {month} {year} Günlük Görev Listesi (çözümlenmiş)'; ws['A1'].font = fn(bold=True, size=13)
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
        for s in range(3):
            r += 1
            w.cell(r, 1, SHIFTS[s]); w.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
            c = w.cell(r, 1); c.font = fn(bold=True, color='FFFFFF', size=11); c.fill = PatternFill('solid', fgColor=COL[s])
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


def make_pdf(path, DATA, FLAGS, NOTES, month, year):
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
        c.drawString(28, 16, f'Akdeniz Üniversitesi Koruma ve Güvenlik – {month} {year} Günlük Görev Listesi'); c.drawRightString(A4[0] - 28, 16, f'Sayfa {doc.page}'); c.restoreState()

    doc = SimpleDocTemplate(path, pagesize=A4, leftMargin=28, rightMargin=28, topMargin=28, bottomMargin=30, title=f'{month} {year} Günlük Görev Listesi')
    st = [Paragraph(f'{month} {year} Günlük Görev Listesi', ti), Paragraph('Akdeniz Üniversitesi Koruma ve Güvenlik – çözümlenmiş görünüm', nm), Spacer(1, 8),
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
        for s in range(3):
            data = [[Paragraph(f'<font color="white"><b>{SHIFTS[s]}</b></font>', nm), '']]
            sty = [('SPAN', (0, 0), (1, 0)), ('BACKGROUND', (0, 0), (1, 0), COL[s]), ('GRID', (0, 1), (-1, -1), 0.3, colors.lightgrey), ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                   ('TOPPADDING', (0, 0), (-1, -1), 1.5), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.5)]
            for i, (lab, ppl, t_, fl) in enumerate(X['shifts'][s]):
                if ppl: txt = '<br/>'.join(esc(p) for p in ppl); sty_ = rd if fl else nm
                else: txt = '— Boş —'; sty_ = gr
                if fl: txt += '<br/>⚠ ' + esc('; '.join(fl))
                data.append([Paragraph(esc(lab), lb), Paragraph(txt, sty_)])
                if i % 2 == 0: sty.append(('BACKGROUND', (0, i + 1), (1, i + 1), LIGHT[s]))
            tb = Table(data, colWidths=[190, 350]); tb.setStyle(TableStyle(sty))
            st.append(KeepTogether([tb, Spacer(1, 5)]))
        st.append(PageBreak())
    doc.build(st[:-1], onFirstPage=foot, onLaterPages=foot)


# ------------------------------------------------------------------ HTML (kişi takvimi)
HTML = '''<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8"><title>__MONTH__ __YEAR__ – Kişi Nöbet Takvimi</title>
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
</style></head><body><header><h1>__MONTH__ __YEAR__ – Kişi nöbet takvimi</h1><p>Kodu veya ismi yaz, tüm ayın nöbet noktaları tek sayfada görünsün.</p></header>
<main><div class="search"><input id="q" list="dl" inputmode="search" placeholder="Kod veya isim" autocomplete="off"><button id="go">Göster</button></div><datalist id="dl"></datalist><div id="res"><p class="msg">Bir kod yazıp “Göster”e bas.</p></div></main>
<script>
const D=__DATA__,SH=["00:00/08:00","08:00/16:00","16:00/24:00"],GN=__GN__,ND=__ND__,PAD=__PAD__,MON="__MONTH__";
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
 for(let d=1;d<=ND;d++){const w=p.d[d];h+=w?`<div class="c on"><b>${d}</b>`+w.map(x=>`${esc(x[0])}<i class="s${x[1]}">${SH[x[1]]}</i>`).join("")+"</div>":`<div class="c off"><b>${d}</b></div>`}
 h+='</div><h2>Gün detayları</h2><ul>';
 for(let d=1;d<=ND;d++){const w=p.d[d],gn=GN[d-1];h+=w?w.map(x=>`<li>${d} ${MON} ${gn} — ${esc(x[0])}<span class="t t${x[1]}">${SH[x[1]]}</span></li>`).join(""):`<li class="w">${d} ${MON} ${gn} — nöbet yok</li>`}
 r.innerHTML=h+"</ul>"}
$("go").onclick=show;$("q").addEventListener("keydown",e=>{if(e.key==="Enter")show()});
</script></body></html>'''


def make_html(path, DATA, people, names, month, year):
    sched = collections.defaultdict(lambda: collections.defaultdict(list))
    for d in sorted(DATA):
        for s in range(3):
            for lab, ppl, toks, fl in DATA[d]['shifts'][s]:
                short = re.sub(r'\s*\(\d+\)\s*$', '', lab.replace('(başlıksız sütun)', '').strip()).replace('İleri Sağlık Araştırma Merkezi', 'İleri Sağlık Arş. Mrk.')
                for t in toks: sched[t][d].append([short, s])
    out = {}
    for k, v in sched.items():
        r = people.get(k, {})
        out[k] = {'n': (r.get('isim') or '').strip('* ') or 'İsim listede yok', 'ht': r.get('ht', ''), 'd': {str(d): x for d, x in v.items()}}
    pad = DAYNAMES.index(names[0])
    h = (HTML.replace('__DATA__', json.dumps(out, ensure_ascii=False)).replace('__GN__', json.dumps(names, ensure_ascii=False))
         .replace('__ND__', str(len(names))).replace('__PAD__', str(pad)).replace('__MONTH__', month).replace('__YEAR__', str(year)))
    open(path, 'w', encoding='utf-8').write(h)
    return len(out)


# ------------------------------------------------------------------ ANA
def main():
    if len(sys.argv) < 3: raise SystemExit(__doc__)
    roster_pdf, names_pdf = sys.argv[1], sys.argv[2]
    outdir = sys.argv[3] if len(sys.argv) > 3 else 'cikti'
    os.makedirs(outdir, exist_ok=True)
    txt = pdfplumber.open(roster_pdf).pages[0].extract_text() or ''
    m = re.search(r'([A-ZÇĞİÖŞÜ]+)\s+(\d{4})\s+GÜNLÜK', txt)
    month = MONTHS.get(m.group(1), m.group(1).capitalize()) if m else 'Ay'
    year = m.group(2) if m else ''
    print('Ay:', month, year)
    people = parse_names(names_pdf)
    print('İsim sayısı:', len(people))
    cols, res, day1, notes, shift = parse_roster(roster_pdf)
    DATA, FLAGS, names = build(cols, res, people, shift, day1)
    NOTES = notes + ['Çallı Sosyal Bilimler MYO listesindeki kodlar ana listedeki boş (*) kayıtların üzerine yazıldı ve [Çallı MYO] diye etiketlendi.']
    base = f'{month}_{year}_Gorev_Listesi'.replace('ı', 'i').replace('ş', 's').replace('ü', 'u').replace('ğ', 'g').replace('ö', 'o').replace('İ', 'I')
    make_xlsx(os.path.join(outdir, base + '.xlsx'), DATA, FLAGS, NOTES, month, year)
    make_pdf(os.path.join(outdir, base + '.pdf'), DATA, FLAGS, NOTES, month, year)
    n = make_html(os.path.join(outdir, base.split('_')[0].lower() + '_nobet_takvimi.html'), DATA, people, names, month, year)
    print(f'{len(names)} gün, {n} farklı kod')
    print('--- KONTROL EDİLECEKLER ---')
    for d, dn, s, l, f in FLAGS: print(f'  {d} {month} {dn} {s} | {l} | {f}')
    for x in notes: print('  *', x)
    print('Dosyalar:', outdir)


if __name__ == '__main__':
    main()
