# -*- coding: utf-8 -*-
import json, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

data = json.load(open('consolidated.json', encoding='utf-8'))

# ---------- helpers ----------
def first_token(disp):
    return re.sub(r"[‘’`']", '', disp).split()[0].lower() if disp else ''

def daraja_turi(d):
    if 'DSc' in d['dflags']: return 'Fan doktori (DSc)'
    if 'PhD' in d['dflags']: return 'Falsafa doktori (PhD)'
    if 'Nomzod' in d['dflags']: return 'Fan nomzodi'
    return '—'

def unvon_turi(d):
    if 'prof' in d['tflags']: return 'Professor'
    if 'dots' in d['tflags']: return 'Dotsent'
    if 'kix' in d['tflags']: return 'Katta ilmiy xodim'
    return '—'

def has_deg(d):
    return bool(d['dflags'] & {'DSc','PhD','Nomzod'}) if isinstance(d['dflags'], set) else bool(set(d['dflags']) & {'DSc','PhD','Nomzod'})

def toifa(d):
    df = set(d['dflags']); tf = set(d['tflags'])
    dsc = 'DSc' in df; phdnom = bool(df & {'PhD','Nomzod'}); deg = dsc or phdnom
    prof = 'prof' in tf; dots = 'dots' in tf; kix = 'kix' in tf
    if dsc and prof: return ('Fan doktori + Professor', 'full')
    if dsc and dots: return ('Fan doktori, professor EMAS (dotsent)', 'dsc_nodots')
    if dsc and (kix or not tf): return ('Fan doktori, professor unvoni YO‘Q', 'dsc_nodots')
    if phdnom and prof: return ('Professor, fan doktori EMAS (PhD/nomzod)', 'prof_nodsc')
    if phdnom and dots: return ('PhD/Nomzod + Dotsent', 'phd_dots')
    if phdnom and not tf: return ('Ilmiy daraja bor, dotsentlik unvoni YO‘Q', 'phd_nodots')
    if (not deg) and dots: return ('Dotsent, ilmiy daraja kiritilMAGAN', 'dots_nodeg')
    if (not deg) and prof: return ('Professor, ilmiy daraja kiritilMAGAN', 'prof_nodsc')
    return ('—', 'none')

def yn(b): return 'Ha' if b else '—'

def award_years(d, *types):
    ys = []
    aw = d.get('awards', {})
    for t in types:
        for y in aw.get(t, []):
            if y: ys.append(int(y))
    return str(min(ys)) if ys else ''

for d in data:
    d['dflags'] = set(d['dflags']); d['tflags'] = set(d['tflags'])

data.sort(key=lambda d: first_token(d['disp']))

# ---------- styles ----------
NAVY = "1F3864"; BLUE = "2E5496"; LIGHT = "D9E1F2"
thin = Side(style='thin', color='B7C3D9')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
hdr_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
hdr_fill = PatternFill('solid', fgColor=BLUE)
title_font = Font(name='Calibri', size=14, bold=True, color=NAVY)
sub_font = Font(name='Calibri', size=10, italic=True, color='595959')
cell_font = Font(name='Calibri', size=10, color='000000')
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)
zebra = PatternFill('solid', fgColor='F2F6FC')

CAT_FILL = {
    'full':       PatternFill('solid', fgColor='C6EFCE'),  # green
    'dsc_nodots': PatternFill('solid', fgColor='BDD7EE'),  # blue
    'prof_nodsc': PatternFill('solid', fgColor='FCE4D6'),  # orange
    'phd_nodots': PatternFill('solid', fgColor='FFF2CC'),  # yellow
    'dots_nodeg': PatternFill('solid', fgColor='F8CBAD'),  # salmon
    'phd_dots':   PatternFill('solid', fgColor='FFFFFF'),
    'none':       PatternFill('solid', fgColor='FFFFFF'),
}

wb = Workbook()

HEAD = ['№', 'F.I.SH (to‘liq)', 'Fakultet', 'Kafedra', 'Ilmiy daraja', 'Ilmiy unvon',
        'PhD / Nomzod', 'Fan doktori (DSc)', 'Dotsent', 'Professor',
        'Toifa (holati)', 'PhD/DSc tasdiq', 'Dotsent tasdiq', 'Prof. tasdiq']
WIDTHS = [5, 34, 26, 34, 22, 16, 12, 14, 9, 11, 40, 13, 13, 12]

def build_sheet(ws, rows, title, subtitle, color_by_cat=True, show_kafedra=True):
    ncol = len(HEAD)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=title); c.font = title_font
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    c2 = ws.cell(row=2, column=1, value=subtitle); c2.font = sub_font
    c2.alignment = Alignment(horizontal='left', vertical='center')
    # header row = 4
    hr = 4
    for j, h in enumerate(HEAD, 1):
        cc = ws.cell(row=hr, column=j, value=h)
        cc.font = hdr_font; cc.fill = hdr_fill; cc.alignment = center; cc.border = border
    r = hr + 1
    for i, d in enumerate(rows, 1):
        cat_txt, cat_key = toifa(d)
        df = set(d['dflags']); tf = set(d['tflags'])
        vals = [
            i, d['disp'], d['fac'] or '', (d['kaf'] or '') if show_kafedra else '',
            daraja_turi(d), unvon_turi(d),
            yn(bool(df & {'PhD','Nomzod'})), yn('DSc' in df), yn('dots' in tf), yn('prof' in tf),
            cat_txt,
            award_years(d, 'phd', 'dsc'), award_years(d, 'dots'), award_years(d, 'prof'),
        ]
        for j, v in enumerate(vals, 1):
            cc = ws.cell(row=r, column=j, value=v)
            cc.font = cell_font; cc.border = border
            cc.alignment = left if j in (2, 3, 4, 5, 11) else center
        # color the Toifa cell
        if color_by_cat:
            ws.cell(row=r, column=11).fill = CAT_FILL.get(cat_key, CAT_FILL['none'])
        elif i % 2 == 0:
            for j in range(1, ncol + 1):
                if ws.cell(row=r, column=j).fill.fgColor.rgb in (None, '00000000'):
                    ws.cell(row=r, column=j).fill = zebra
        # emphasize Ha
        for col in (7, 8, 9, 10):
            if ws.cell(row=r, column=col).value == 'Ha':
                ws.cell(row=r, column=col).font = Font(name='Calibri', size=10, bold=True, color='1F7244')
        r += 1
    # widths + freeze + filter
    for j, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=hr + 1, column=1)
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(ncol)}{r-1}"
    ws.row_dimensions[hr].height = 32
    ws.sheet_view.showGridLines = False
    return r - 1

# ---- Sheet 1: Umumiy ----
ws1 = wb.active; ws1.title = "Umumiy ro‘yxat"
build_sheet(ws1, data, "Buxoro davlat texnika universiteti — ilmiy daraja va unvon egalari",
            f"Takrorlanmaydigan umumiy ro‘yxat — jami {len(data)} nafar (alifbo tartibida). Manba: №2 va №3 ILOVA.")

# ---- Sheet: Fan doktori va professorlar ----
docs = [d for d in data if ('DSc' in d['dflags']) or ('prof' in d['tflags'])]
ws2 = wb.create_sheet("Fan doktorlari va professorlar")
build_sheet(ws2, docs, "Fan doktorlari va professorlar",
            f"Fan doktori (DSc) yoki professor unvoniga ega — jami {len(docs)} nafar.")

# ---- Sheet: PhD/Nomzod + Dotsentlar ----
nd = [d for d in data if (d['dflags'] & {'PhD','Nomzod'}) and 'DSc' not in d['dflags']]
ws3 = wb.create_sheet("PhD-Nomzod va dotsentlar")
build_sheet(ws3, nd, "Fan nomzodi / PhD va dotsentlar",
            f"Falsafa doktori (PhD) yoki fan nomzodi darajasidagilar — jami {len(nd)} nafar.")

# ---- Sheet: PhD bor, dotsent yo'q ----
g1 = [d for d in data if (d['dflags'] & {'PhD','Nomzod','DSc'}) and not (d['tflags'] & {'dots','prof'})]
ws4 = wb.create_sheet("Ilmiy daraja bor, unvon yo‘q")
build_sheet(ws4, g1, "Ilmiy darajasi bor, lekin ilmiy unvoni (dotsent/professor) YO‘Q",
            f"PhD/Nomzod/DSc olgan, ammo dotsent yoki professor unvonini olmaganlar — {len(g1)} nafar.")

# ---- Sheet: Dotsent bor, daraja yo'q ----
g2 = [d for d in data if ('dots' in d['tflags']) and not (d['dflags'] & {'PhD','Nomzod','DSc'})]
ws5 = wb.create_sheet("Dotsent bor, daraja yo‘q")
build_sheet(ws5, g2, "Dotsent unvoni bor, lekin ilmiy daraja kiritilMAGAN / yo‘q",
            f"Dotsentlik olgan, ammo PhD/daraja ma'lumoti ko‘rsatilmaganlar — {len(g2)} nafar.")

# ---- Sheet: Professor lekin DSc emas ----
g3 = [d for d in data if ('prof' in d['tflags']) and 'DSc' not in d['dflags']]
ws6 = wb.create_sheet("Professor, fan doktori emas")
build_sheet(ws6, g3, "Professor unvoni bor, lekin Fan doktori (DSc) EMAS",
            f"Professor, ammo ilmiy darajasi nomzod/PhD bo‘lganlar — {len(g3)} nafar.")

# ---- Sheet: DSc lekin professor emas ----
g4 = [d for d in data if ('DSc' in d['dflags']) and 'prof' not in d['tflags']]
ws7 = wb.create_sheet("Fan doktori, professor emas")
build_sheet(ws7, g4, "Fan doktori (DSc), lekin professor unvoni EMAS",
            f"Fan doktori, ammo professor unvonini olmaganlar (asosan dotsent) — {len(g4)} nafar.")

# ---------- Statistika ----------
wss = wb.create_sheet("Statistika", 1)
wss.sheet_view.showGridLines = False
wss.merge_cells('A1:C1')
c = wss['A1']; c.value = "Statistika — BDTU ilmiy salohiyat"; c.font = title_font
rows_stat = [
    ("Ko‘rsatkich", "Soni", "Izoh"),
    ("Jami takrorlanmas xodimlar", len(data), "№2 + №3 ILOVA birlashtirilgan"),
    ("Fan doktori (DSc)", sum(1 for d in data if 'DSc' in d['dflags']), "Doctor of Science"),
    ("Falsafa doktori (PhD)", sum(1 for d in data if 'PhD' in d['dflags']), ""),
    ("Fan nomzodi (eski)", sum(1 for d in data if 'Nomzod' in d['dflags']), "PhD ekvivalenti"),
    ("Ilmiy darajasi yo‘q/kiritilmagan", sum(1 for d in data if not (d['dflags'] & {'DSc','PhD','Nomzod'})), ""),
    ("Professor unvoni", sum(1 for d in data if 'prof' in d['tflags']), ""),
    ("Dotsent unvoni", sum(1 for d in data if 'dots' in d['tflags']), ""),
    ("Katta ilmiy xodim", sum(1 for d in data if 'kix' in d['tflags']), ""),
    ("— Toifalar —", "", ""),
    ("Fan doktori + Professor", sum(1 for d in data if 'DSc' in d['dflags'] and 'prof' in d['tflags']), "to‘liq"),
    ("Fan doktori, professor emas", len(g4), ""),
    ("Professor, fan doktori emas", len(g3), "nomzod/PhD asosida"),
    ("Ilmiy daraja bor, unvon yo‘q", len(g1), "dotsent/professor olmagan"),
    ("Dotsent bor, daraja yo‘q", len(g2), ""),
]
hr = 3
for j, h in enumerate(rows_stat[0], 1):
    cc = wss.cell(row=hr, column=j, value=h); cc.font = hdr_font; cc.fill = hdr_fill; cc.alignment = center; cc.border = border
r = hr + 1
for row in rows_stat[1:]:
    for j, v in enumerate(row, 1):
        cc = wss.cell(row=r, column=j, value=v); cc.border = border
        cc.font = Font(bold=('—' in str(row[0])), size=10)
        cc.alignment = center if j == 2 else left
    if '—' in str(row[0]):
        for j in range(1,4): wss.cell(row=r, column=j).fill = PatternFill('solid', fgColor=LIGHT)
    r += 1
wss.column_dimensions['A'].width = 38; wss.column_dimensions['B'].width = 10; wss.column_dimensions['C'].width = 34

# professor reconciliation note
r += 1
wss.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
wss.cell(row=r, column=1, value="Eslatma: \"60 ta professor\" izohi").font = Font(bold=True, color=NAVY)
notes = [
 "• №3 ILOVA (Fan doktori va professorlar) ro‘yxatida 60 ta qator bor.",
 "• Ulardan 1 tasi takror (O‘rinov Uyg‘un Abdullayevich 2 marta) → 59 ta noyob shaxs.",
 "• 59 tadan 44 tasi PROFESSOR unvoniga ega, 15 tasi boshqa unvon (dotsent / katta ilmiy xodim / yo‘q).",
 "• \"Ishdan ketgan\" xodimlar ma'lumoti fayllarda yo‘q — buni qo‘lda tekshirish kerak.",
]
for n in notes:
    r += 1
    wss.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    wss.cell(row=r, column=1, value=n).font = Font(size=10)

# ---------- Izoh / Legend on sheet 1 also? add color legend sheet quick ----------
wb.move_sheet("Statistika", -(wb.sheetnames.index("Statistika")))

OUT = "BDTU_ilmiy_daraja_TAYYOR.xlsx"
wb.save(OUT)
print("Saved", OUT)
print("Sheets:", wb.sheetnames)
print("counts: docs", len(docs), "nd", len(nd), "g1", len(g1), "g2", len(g2), "g3", len(g3), "g4", len(g4))
