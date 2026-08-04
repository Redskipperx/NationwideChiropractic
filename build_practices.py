# Regenerates nc_practices.js for the homepage map.
# Reads the state CSV/XLSX folders, keeps rows with a website, geocodes each
# address to street level via the free US Census batch geocoder (ZIP-centroid
# fallback via pgeocode), dedupes, and writes window.NC_PRACTICES.
# Usage:  python build_practices.py    (needs internet; pandas, openpyxl, pgeocode)

import pandas as pd, re, csv, io, os, hashlib, json, time, urllib.request
import pgeocode
OUT = os.environ.get('OUT', 'nc_practices.js')
ROOT = os.environ.get('ROOT', '.')

def load(f):
    f = os.path.join(ROOT, f)
    if f.lower().endswith('.csv'):
        return pd.read_csv(f, dtype=str, keep_default_na=False, encoding='utf-8-sig', on_bad_lines='skip', engine='python').fillna('')
    return pd.read_excel(f, dtype=str).fillna('')

def has_url(v):
    v = str(v).strip().lower()
    if v in ('', 'nan', 'none', 'n/a', '-'): return False
    return bool('http' in v or 'www.' in v or re.search(r'\.(com|org|net|us|co|biz|info|health|clinic)\b', v))

def clean_url(v):
    v = str(v).strip()
    if not v: return ''
    v = re.split(r'[?#]', v)[0]
    if not re.match(r'^https?://', v, re.I): v = 'https://' + v
    return v[:90]

def tc(s):
    s = str(s).strip()
    return s.title() if s and (s.isupper() or s.islower()) else s

def split_addr(addr, city_col='', state_col='', zip_col=''):
    addr = str(addr).strip()
    parts = [p.strip() for p in addr.split(',') if p.strip()]
    zc = str(zip_col).strip()[:5]
    st = str(state_col).strip().upper()
    city = str(city_col).strip()
    street = parts[0] if parts else addr
    if parts:
        m = re.search(r'\b([A-Za-z]{2})\s+(\d{5})', parts[-1])
        if m:
            if not st: st = m.group(1).upper()
            if not zc: zc = m.group(2)
            if not city and len(parts) >= 2: city = parts[-2]
            street = ', '.join(parts[:-2]) if len(parts) >= 2 else parts[0]
        elif re.match(r'^\d{5}', parts[-1]):
            if not zc: zc = parts[-1][:5]
            if len(parts) >= 2 and re.match(r'^[A-Za-z]{2}$', parts[-2]):
                if not st: st = parts[-2].upper()
                if not city and len(parts) >= 3: city = parts[-3]
                street = ', '.join(parts[:-3]) if len(parts) >= 3 else parts[0]
            else:
                if not city and len(parts) >= 2: city = parts[-2]
                street = ', '.join(parts[:-2]) if len(parts) >= 2 else parts[0]
        elif len(parts) >= 2 and not city:
            city = parts[1]
    if not zc:
        mm = re.search(r'\b(\d{5})(?:-\d{4})?\b', addr)
        if mm: zc = mm.group(1)
    return street.strip(', '), city.strip(), st[:2], zc[:5]

specs = [
 ('Alabama/AL_output.csv', dict(web='Website', name='Name of Chiropractor', biz='Business Name', addr='Address', phone=['Clinic/LLC Phone Number', 'Owner Phone Number'], typ='Type', city='', state='Address State', zc='', mode='addr')),
 ('Alaksa/AK_output.csv', dict(web='Website', name='Name of Chiropractor', biz='Business Name', addr='Address', phone=['Clinic/LLC Phone Number', 'Owner Phone Number'], typ='Type', city='', state='Address State', zc='', mode='addr')),
 ('Arizona/Arizona_Chiropractors_Combined_enriched.xlsx', dict(web='Website', name='Name', biz='Business Name', addr='Street', phone=['Phone'], typ='', city='City', state='State', zc='Zip', mode='parts')),
 ('California/CA_output.csv', dict(web='Official Website URL', name='Doctor (Authorized Official)', biz='Business Name', addr='Primary Practice Address', phone=['Clinic/LLC Phone', 'Owner Phone'], typ='Type', city='', state='Address State', zc='', mode='addr')),
 ('Nevada/nevada_chiro_enriched.csv', dict(web='Website', name='Matched Name', biz='Matched Name', addr='Address', phone=['Phone'], typ='', city='City', state='', zc='', mode='addr')),
]

recs = []
for f, m in specs:
    df = load(f)
    df = df[df[m['web']].apply(has_url)]
    for _, r in df.iterrows():
        raw = str(r.get(m['addr'], '')).strip()
        city = str(r.get(m['city'], '')) if m['city'] else ''
        state = str(r.get(m['state'], '')) if m['state'] else ''
        zc = str(r.get(m['zc'], '')) if m['zc'] else ''
        if m['mode'] == 'parts':
            street, city2, st2, zc2 = raw.strip(', '), city, state.upper()[:2], zc[:5]
            full = ', '.join(x for x in [raw, city, state, zc] if x)
        else:
            street, city2, st2, zc2 = split_addr(raw, city, state, zc)
            full = raw
        name = tc(r.get(m['name'], '')); biz = tc(r.get(m['biz'], ''))
        phone = ''
        for pc in m['phone']:
            pv = str(r.get(pc, '')).strip()
            if pv and pv.lower() not in ('nan', 'none', '', 'n/a'): phone = pv; break
        recs.append(dict(street=street, city=city2, st=st2, zip=zc2, full=full,
                         name=name, biz=biz, phone=phone, web=clean_url(r.get(m['web'])),
                         typ=str(r.get(m['typ'], ''))[:26] if m['typ'] else ''))
print("records with url:", len(recs))

def akey(r):
    return (r['street'].upper(), r['city'].upper(), r['st'], r['zip'])

uniq = {}
for r in recs:
    if r['street'] and r['st']:
        uniq.setdefault(akey(r), r)
keys = list(uniq.keys())
print("unique geocodable addresses:", len(keys))

def census_batch(chunk):
    buf = io.StringIO(); w = csv.writer(buf); idmap = {}
    for i, k in enumerate(chunk):
        idmap[str(i)] = k
        w.writerow([str(i), k[0], k[1], k[2], k[3]])
    data = buf.getvalue().encode('utf-8')
    boundary = '----ncform' + hashlib.md5(data).hexdigest()[:10]
    body = io.BytesIO()
    def part(name, val, fname=None, ctype=None):
        body.write(('--' + boundary + '\r\n').encode())
        if fname:
            body.write(('Content-Disposition: form-data; name="%s"; filename="%s"\r\n' % (name, fname)).encode())
            body.write(('Content-Type: %s\r\n\r\n' % ctype).encode())
        else:
            body.write(('Content-Disposition: form-data; name="%s"\r\n\r\n' % name).encode())
        body.write(val if isinstance(val, bytes) else val.encode()); body.write(b'\r\n')
    part('benchmark', 'Public_AR_Current')
    part('addressFile', data, 'a.csv', 'text/csv')
    body.write(('--' + boundary + '--\r\n').encode())
    req = urllib.request.Request('https://geocoding.geo.census.gov/geocoder/locations/addressbatch',
        data=body.getvalue(), headers={'Content-Type': 'multipart/form-data; boundary=' + boundary})
    out = {}
    for attempt in range(3):
        try:
            resp = urllib.request.urlopen(req, timeout=400).read().decode('utf-8', 'replace')
            for row in csv.reader(io.StringIO(resp)):
                if len(row) >= 6 and row[2] == 'Match' and ',' in row[5]:
                    lon, lat = row[5].split(',')[:2]
                    out[row[0]] = (round(float(lat), 6), round(float(lon), 6))
            return out, idmap
        except Exception as e:
            print("   retry", attempt, str(e)[:70]); time.sleep(4)
    return out, idmap

coord = {}
CH = 4000
for i in range(0, len(keys), CH):
    chunk = keys[i:i+CH]
    t0 = time.time()
    got, idmap = census_batch(chunk)
    for cid, ll in got.items():
        coord[idmap[cid]] = ll
    print("  batch %d: sent %d, matched %d, %ds (total %d)" % (i//CH+1, len(chunk), len(got), round(time.time()-t0), len(coord)))

nom = pgeocode.Nominatim('us'); gz = nom._data.copy(); gz['postal_code'] = gz['postal_code'].astype(str).str.zfill(5)
zipmap = {r.postal_code: (round(r.latitude, 4), round(r.longitude, 4)) for r in gz.dropna(subset=['latitude', 'longitude']).itertuples()}
zipstate = {r.postal_code: str(r.state_code) for r in gz.itertuples()}
zipcity = {r.postal_code: str(r.place_name) for r in gz.itertuples()}

def jit(seed, amt):
    h = int(hashlib.md5(seed.encode()).hexdigest()[:8], 16)
    return ((h & 0xFFFF) / 0xFFFF - 0.5) * amt, (((h >> 16) & 0xFFFF) / 0xFFFF - 0.5) * amt

out = []; nreal = nzip = nnone = 0
for r in recs:
    k = akey(r); ll = coord.get(k); prec = 'real'
    if ll:
        nreal += 1
    elif r['zip'] and r['zip'] in zipmap:
        ll = zipmap[r['zip']]; prec = 'zip'; nzip += 1
    if not ll:
        nnone += 1; continue
    st = r['st']; cty = r['city']
    if r['zip'] in zipstate and zipstate[r['zip']]: st = zipstate[r['zip']]
    if not cty and r['zip'] in zipcity: cty = tc(zipcity[r['zip']])
    dx, dy = jit((r['biz'] or r['name']) + r['full'], 0.00035 if prec == 'real' else 0.02)
    disp = r['biz'] or r['name']
    dr = r['name'] if (r['name'] and r['name'].lower() != disp.lower()) else ''
    out.append({'n': disp[:70], 'dr': dr[:48], 'a': tc(r['full'])[:110], 'c': tc(cty)[:34],
                'p': r['phone'][:22], 'w': r['web'], 's': (st or r['st'])[:2].upper(),
                't': r['typ'], 'lat': round(ll[0] + dy, 6), 'lng': round(ll[1] + dx, 6), 'g': prec[0]})
print("placed: real=%d zip=%d none=%d" % (nreal, nzip, nnone))

seen = set(); ded = []
for r in out:
    kk = (r['n'].lower(), re.sub(r'\s+', ' ', r['a'].lower()))
    if kk in seen: continue
    seen.add(kk); ded.append(r)
with open(OUT, 'w', encoding='utf-8') as fh:
    fh.write('window.NC_PRACTICES=')
    json.dump(ded, fh, separators=(',', ':'), ensure_ascii=False)
    fh.write(';')
import collections
print("final:", len(ded), "size(MB):", round(os.path.getsize(OUT)/1e6, 2),
      "| precision:", dict(collections.Counter(r['g'] for r in ded)),
      "| states:", dict(collections.Counter(r['s'] for r in ded).most_common(6)))
