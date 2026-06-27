# -*- coding: utf-8 -*-
import openpyxl, re, json
from collections import defaultdict

F2 = "№2 ИЛОВА ИлмийСАЛОХИЯТ (ИлмийдаражаУНВОН).xlsx"
F3 = "№3 ИЛОВА ФанДОКТОРЛАРИ (DSc).xlsx"

# ---- Cyrillic lookalike letters -> Latin ----
CYR = {
 'А':'A','В':'B','Е':'E','К':'K','М':'M','Н':'H','О':'O','Р':'P','С':'C','Т':'T','Х':'X','У':'Y','І':'I',
 'а':'a','в':'b','е':'e','к':'k','м':'m','н':'h','о':'o','р':'p','с':'c','т':'t','х':'x','у':'y',
}
def fix_cyr(s):
    return ''.join(CYR.get(ch, ch) for ch in s)

def clean_disp(name):
    name = fix_cyr(str(name)).strip()
    name = re.sub(r'\s+', ' ', name)
    # normalize apostrophes for display
    name = name.replace('`', '‘').replace('´', '‘').replace('ʻ', '‘').replace("'", '‘')
    # Title-case if ALL CAPS
    letters = [c for c in name if c.isalpha()]
    if letters and all((not c.isalpha()) or c.isupper() for c in name):
        name = name.title()
    return name

def key_strict(name):
    s = fix_cyr(str(name)).lower()
    s = re.sub(r"[‘’`´ʻ'\.\,\(\)\-]", '', s)
    s = re.sub(r'\s+', ' ', s).strip()
    # remove "o'g'li","qizi" suffix tokens for matching
    s = s.replace("o gli", "").replace("og li", "").replace("ogli", "").replace(" qizi", "")
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def key_loose(name):
    s = key_strict(name).replace(' ', '')
    s = s.replace('x', 'h').replace('q', 'k').replace('w', 'v').replace("’", '')
    s = s.replace('dj', 'j').replace('cz', 'c')
    return s

# ---- degree classification ----
def classify_degree(raw):
    if not raw: return ('—', '—')
    t = fix_cyr(str(raw)).lower()
    t = re.sub(r'\s+', ' ', t).strip()
    if t in ('-', '–', '—', '', 'dotsent', 'dosent', 'professor'):
        return ('—', '—')
    has_phd = '(phd)' in t or ' phd' in t or t.endswith('phd') or 'phd' in t
    # DSc markers
    if '(dsc)' in t:
        return ('Fan doktori (DSc)', 'DSc')
    # falsafa doktori PhD vs falsafa fanlari doktori (DSc)
    # abbreviations
    # f.-m.f.b.f.d / t.f.b.f.d => bo'yicha falsafa doktori = PhD
    norm = t.replace(' ', '')
    if 'b.f.d' in norm or 'bfd' in norm:
        return ('Falsafa doktori (PhD)', 'PhD')
    if 'falsafa doktori' in t or "falsafa fanlari doktori phd" in t:
        # "falsafa fanlari doktori" without phd -> DSc (doctor of philosophy sciences)
        if 'fanlari doktori' in t and 'falsafa doktori' not in t:
            return ('Fan doktori (DSc)', 'DSc')
        return ('Falsafa doktori (PhD)', 'PhD')
    if has_phd and 'doktori' in t:
        return ('Falsafa doktori (PhD)', 'PhD')
    if has_phd and 'nomzod' in t:
        return ('Fan nomzodi (PhD)', 'PhD')
    # f.-m.f.d (fan doktori) abbrev (not b.f.d, not f.n)
    if re.search(r'f\.?\s*-?\s*m\.?f\.?d', t) or 'f.d' == norm or norm.endswith('f.d') or 'f.-m.f.d' in t:
        if 'f.d.' in norm and 'b.f.d' not in norm and 'm.f.d' in norm:
            return ('Fan doktori (DSc)', 'DSc')
    if 'f.-m.f.n' in t or 't.f.n' in t or norm.endswith('f.n.') or 'fanlarinomzodi' in norm or 'fanlari nomzodi' in t or 'fanlari bo‘yicha nomzodi' in t:
        return ('Fan nomzodi', 'Nomzod')
    if 'nomzod' in t:
        return ('Fan nomzodi', 'Nomzod')
    if 'fanlari doktori' in t or 'doktori' in t or 'f. - m.f.d' in t or 'f.-m.f.d' in t:
        return ('Fan doktori (DSc)', 'DSc')
    if 'dotsent' in t:  # mistaken entries where degree col has dotsent
        return ('—', '—')
    return (str(raw).strip(), '?')

def classify_title(raw):
    if not raw: return ('—', None)
    t = fix_cyr(str(raw)).lower()
    if 'professor' in t:
        return ('Professor', 'prof')
    if 'dotsent' in t or 'dosent' in t:
        return ('Dotsent', 'dots')
    if 'katta ilmiy xodim' in t:
        return ('Katta ilmiy xodim', 'kix')
    return (str(raw).strip(), 'other')

# ================= parse №2 докторлар (kafedra map) =================
wb2 = openpyxl.load_workbook(F2, data_only=True)
ws_d2 = wb2["докторлар"]
kafedra_map = {}   # loose key -> (fakultet, kafedra)
cur_fac, cur_kaf = '', ''
KAF_HINTS = None
for row in ws_d2.iter_rows(min_row=5, values_only=True):
    vals = [("" if c is None else str(c).strip()) for c in row]
    joined = " ".join(v for v in vals if v)
    if not joined:
        continue
    name = vals[3] if len(vals) > 3 else ''
    daraja = vals[4] if len(vals) > 4 else ''
    unvon = vals[5] if len(vals) > 5 else ''
    facA = vals[0] if len(vals) > 0 else ''
    # faculty header anywhere
    if 'fakultet' in joined.lower():
        # find the token containing fakultet
        for v in vals:
            if 'fakultet' in v.lower():
                cur_fac = v.strip(); cur_kaf=''
                break
        continue
    if facA and 'fakultet' not in facA.lower() and not name:
        # faculty in col A maybe
        cur_fac = facA.strip(); cur_kaf=''
        continue
    if name and not daraja and not unvon:
        cur_kaf = name.strip()
        continue
    if name and (daraja or unvon):
        kafedra_map[key_loose(name)] = (cur_fac, cur_kaf)

# ================= collect people =================
# record: dict key->person
people = {}   # strict key -> record
order = []

def upsert(name, daraja_raw, unvon_raw, source):
    disp = clean_disp(name)
    ks = key_strict(name)
    if not ks or len(ks) < 3:
        return
    dcat, dflag = classify_degree(daraja_raw)
    tcat, tflag = classify_title(unvon_raw)
    # if degree column accidentally holds a title word, use it as title
    if (not unvon_raw or not str(unvon_raw).strip()) and daraja_raw:
        dl = fix_cyr(str(daraja_raw)).lower()
        if 'dotsent' in dl or 'dosent' in dl or 'professor' in dl:
            tcat, tflag = classify_title(daraja_raw)
    if ks not in people:
        people[ks] = {
            'disp': disp, 'kstrict': ks, 'kloose': key_loose(name),
            'daraja_raw': set(), 'unvon_raw': set(),
            'dcats': set(), 'dflags': set(), 'tcats': set(), 'tflags': set(),
            'sources': set(),
        }
        order.append(ks)
    p = people[ks]
    # keep the longer display name (more complete)
    if len(disp) > len(p['disp']):
        p['disp'] = disp
    if daraja_raw and str(daraja_raw).strip(): p['daraja_raw'].add(str(daraja_raw).strip())
    if unvon_raw and str(unvon_raw).strip(): p['unvon_raw'].add(str(unvon_raw).strip())
    if dflag != '—': p['dflags'].add(dflag); p['dcats'].add(dcat)
    if tflag: p['tflags'].add(tflag); p['tcats'].add(tcat)
    p['sources'].add(source)

# номзодлар sheet (flat)
ws_n = wb2["номзодлар"]
for row in ws_n.iter_rows(min_row=5, values_only=True):
    vals = [("" if c is None else str(c).strip()) for c in row]
    tr, name, dar, unv = (vals + ['','','',''])[:4]
    if not name or 'fakultet' in str(name).lower() or 'F.I.SH' in str(name):
        continue
    if not re.match(r'^\d', str(tr).strip()):
        # rows without a number that are headers
        if name and ('nomzod' in name.lower() and 'dotsent' in name.lower()):
            continue
    upsert(name, dar, unv, 'nomzodlar')

# №3 докторлар (flat, 60)
wb3 = openpyxl.load_workbook(F3, data_only=True)
ws_d3 = wb3["докторлар"]
for row in ws_d3.iter_rows(values_only=True):
    vals = [("" if c is None else str(c).strip()) for c in row]
    tr, name, dar, unv = (vals + ['','','',''])[:4]
    if not name or not re.match(r'^\d+$', str(tr).strip()):
        continue
    upsert(name, dar, unv, 'doktorlar3')

# №2 докторлар people too (kafedra grouped)
cur_fac, cur_kaf = '', ''
for row in ws_d2.iter_rows(min_row=5, values_only=True):
    vals = [("" if c is None else str(c).strip()) for c in row]
    joined = " ".join(v for v in vals if v)
    if not joined: continue
    name = vals[3] if len(vals)>3 else ''
    daraja = vals[4] if len(vals)>4 else ''
    unvon = vals[5] if len(vals)>5 else ''
    if 'fakultet' in joined.lower() or (name and not daraja and not unvon):
        continue
    if name and (daraja or unvon):
        upsert(name, daraja, unvon, 'doktorlar2')

# ================= merge loose duplicates (doctor spelling variants) =================
# Merge records that share loose key
loose_groups = defaultdict(list)
for ks in order:
    loose_groups[people[ks]['kloose']].append(ks)

merged_log = []
final_keys = []
removed = set()
for kl, ks_list in loose_groups.items():
    if len(ks_list) == 1:
        if ks_list[0] not in removed:
            final_keys.append(ks_list[0])
        continue
    # merge all into first
    base = ks_list[0]
    for other in ks_list[1:]:
        po = people[other]; pb = people[base]
        if len(po['disp']) > len(pb['disp']): pb['disp'] = po['disp']
        for fld in ['daraja_raw','unvon_raw','dcats','dflags','tcats','tflags','sources']:
            pb[fld] |= po[fld]
        removed.add(other)
        merged_log.append((pb['disp'], po['disp']))
    final_keys.append(base)

# ================= assign kafedra =================
for ks in final_keys:
    p = people[ks]
    fac, kaf = kafedra_map.get(p['kloose'], ('', ''))
    p['fac'] = fac
    p['kaf'] = kaf

# ================= cross-check award lists for dates =================
AWARD_FILES = {
    'Dotsent лар руйхати.xlsx': 'dots',
    'Falsafa doktori(PhD) руйхат.xlsx': 'phd',
    'Fan doktori(DSc) рўйхати.xlsx': 'dsc',
    'Professor лар руйхати.xlsx': 'prof',
}
award_idx = defaultdict(lambda: defaultdict(list))  # loose2key -> type -> [dates]
def k2(name):
    s = key_strict(name)
    toks = s.split()
    base = ' '.join(toks[:2]) if len(toks)>=2 else s
    return key_loose(base)
for fn, typ in AWARD_FILES.items():
    wb = openpyxl.load_workbook(fn, data_only=True)
    ws = wb.worksheets[0]
    for row in ws.iter_rows(min_row=3, values_only=True):
        vals = list(row)
        sana = vals[0]; muallif = vals[7] if len(vals)>7 else None; holat = vals[8] if len(vals)>8 else None
        if not muallif: continue
        if not (holat and str(holat).strip().lower().startswith('tasdiq')):
            continue
        y = ''
        if hasattr(sana, 'year'): y = str(sana.year)
        else:
            m = re.search(r'(\d{4})', str(sana));  y = m.group(1) if m else ''
        award_idx[k2(muallif)][typ].append(y)

stats = {
    'jami': len(final_keys),
}
print("JAMI takrorlanmas:", len(final_keys))
print("Merged (loose) pairs:", len(merged_log))
for a,b in merged_log:
    print("   MERGE:", a, " <= ", b)

# counts
def has(p, flag, kind):
    return flag in p[kind]
prof_cnt = sum(1 for ks in final_keys if 'prof' in people[ks]['tflags'])
dots_cnt = sum(1 for ks in final_keys if 'dots' in people[ks]['tflags'])
dsc_cnt  = sum(1 for ks in final_keys if 'DSc' in people[ks]['dflags'])
phd_cnt  = sum(1 for ks in final_keys if 'PhD' in people[ks]['dflags'])
nomzod_cnt = sum(1 for ks in final_keys if 'Nomzod' in people[ks]['dflags'])
print(f"Professor unvoni: {prof_cnt}")
print(f"Dotsent unvoni: {dots_cnt}")
print(f"DSc (Fan doktori): {dsc_cnt}")
print(f"PhD (falsafa doktori): {phd_cnt}")
print(f"Fan nomzodi: {nomzod_cnt}")

# save consolidated to json for the excel builder
out = []
for ks in final_keys:
    p = people[ks]
    out.append({
        'disp': p['disp'], 'fac': p.get('fac',''), 'kaf': p.get('kaf',''),
        'dcats': sorted(p['dcats']), 'dflags': sorted(p['dflags']),
        'tcats': sorted(p['tcats']), 'tflags': sorted(p['tflags']),
        'daraja_raw': sorted(p['daraja_raw']), 'unvon_raw': sorted(p['unvon_raw']),
        'sources': sorted(p['sources']),
        'awards': award_idx.get(k2(p['disp']), {}),
    })
json.dump(out, open('consolidated.json','w',encoding='utf-8'), ensure_ascii=False, indent=1)
print("saved consolidated.json with", len(out), "records")
