#!/usr/bin/env python3
"""
Completeness and channel-mix audit of the Sabang superior micro-enterprise
registry (2026 snapshot).

Reproduces every number reported in:
  "Can an Administrative Registry Support Digital Empowerment Policy?
   An Audit of the Superior Micro-Enterprise Registry in Sabang, Indonesia"

The record-level registry is not redistributed: it contains business contact
details. Run this script against the original workbook to regenerate the
aggregate tables in derived/, which are the inputs to every published figure.

Usage:
    python registry_audit.py path/to/DATA_UMKM_UNGGUL_2026.xlsx [--out derived]
"""
import argparse, csv, math, os, re, sys, unicodedata, collections

import openpyxl
from scipy.stats import fisher_exact, chi2_contingency

# --- column positions in the workbook as received -------------------------
SHEET_A, HEADER_ROWS_A = 'Sheet2', 3      # data start at row 4
SHEET_B, HEADER_ROWS_B = 'Sheet3', 2      # data start at row 3
A = dict(no=0, person=1, name=2, address=3, city=4, coord=5, sector=6,
         tenant=7, digital=8, traditional=9, capital=10, workers=11,
         size=12, nib=13, halal=14, pirt=15, other_cert=16, activity=17,
         contact=18, photo=19)
B = dict(no=0, person=1, name=2, address=3, city=4, coord=5, sector=6,
         size=7, capital=8, nib=9, cert=10, activity=11, contact=12, photo=13)

# Sabang municipal bounding box (Pulau Weh and its islets)
LAT_MIN, LAT_MAX, LON_MIN, LON_MAX = 5.70, 5.95, 95.15, 95.40

PLACEHOLDERS = {'-', '--', '0', 'na', 'n/a', 'nan', 'none', 'null',
                'belum ada', 'tidak ada', 'belum', 'tidak', '.', '–', '—'}

LEGAL_FORMS = (r'\b(cv|pt|ud|koperasi produsen|koperasi konsumen|koperasi|'
               r'kelompok usaha perhutanan sosial|kelompok usaha|kub|poktan|gapoktan)\b')
HONORIFICS = r'\b(h|hj|tgk|drs|dra|ir|st|se|m\.?si|s\.?pd|s\.?e|a\.?md)\.?\b'


def normalise(s):
    """Name key used to merge the two worksheets. Documented in the paper."""
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode()
    s = s.lower()
    s = re.sub(HONORIFICS, ' ', s)
    s = re.sub(LEGAL_FORMS, ' ', s)
    s = re.sub(r'[^a-z0-9 ]', ' ', s)
    return re.sub(r'\s+', ' ', s).strip()


def is_present(v):
    """A value counts as present when it is neither blank nor a placeholder."""
    s = str(v).strip()
    return bool(s) and s.lower() not in PLACEHOLDERS


def parse_coord(s):
    """Return (lat, lon) for a parseable decimal pair, else None."""
    nums = re.findall(r'-?\d+\.?\d*', str(s))
    if len(nums) < 2:
        return None
    return float(nums[0]), float(nums[1])


def in_boundary(latlon):
    if latlon is None:
        return False
    lat, lon = latlon
    return LAT_MIN <= lat <= LAT_MAX and LON_MIN <= lon <= LON_MAX


def read_sheet(wb, title, skip):
    ws = wb[title]
    rows = []
    for r in ws.iter_rows(min_row=skip + 1, values_only=True):
        row = ['' if c is None else str(c).strip() for c in r]
        if any(row):
            rows.append(row)
    return rows


# --- 2x2 statistics -------------------------------------------------------
def crosstab(exposure, outcome):
    a = sum(1 for e, o in zip(exposure, outcome) if e and o)
    b = sum(1 for e, o in zip(exposure, outcome) if e and not o)
    c = sum(1 for e, o in zip(exposure, outcome) if not e and o)
    d = sum(1 for e, o in zip(exposure, outcome) if not e and not o)
    return a, b, c, d


def association(a, b, c, d):
    """Odds ratio and risk ratio with Woolf (log) 95% CIs, phi, Yates chi2, Fisher p."""
    out = {'a': a, 'b': b, 'c': c, 'd': d, 'n': a + b + c + d}
    out['phi'] = ((a * d - b * c) /
                  math.sqrt((a + b) * (c + d) * (a + c) * (b + d))) if (a + b) * (c + d) * (a + c) * (b + d) else float('nan')
    if min(a + b, c + d) == 0:
        return out
    out['risk_exposed'] = a / (a + b)
    out['risk_unexposed'] = c / (c + d)
    out['chi2_yates'] = chi2_contingency([[a, b], [c, d]], correction=True)[0]
    out['fisher_p'] = fisher_exact([[a, b], [c, d]])[1]
    if min(a, b, c, d) == 0:
        # A zero cell makes the Woolf interval and the ratio estimates undefined.
        # The counts are still reported; no correction is applied silently.
        out['note'] = 'zero cell: odds ratio, risk ratio and Woolf intervals undefined'
        return out
    odds = (a * d) / (b * c)
    se = math.sqrt(1 / a + 1 / b + 1 / c + 1 / d)
    out['or'] = odds
    out['or_lo'] = math.exp(math.log(odds) - 1.96 * se)
    out['or_hi'] = math.exp(math.log(odds) + 1.96 * se)
    r1, r0 = out['risk_exposed'], out['risk_unexposed']
    rr = r1 / r0
    se_r = math.sqrt(b / (a * (a + b)) + d / (c * (c + d)))
    out['rr'] = rr
    out['rr_lo'] = math.exp(math.log(rr) - 1.96 * se_r)
    out['rr_hi'] = math.exp(math.log(rr) + 1.96 * se_r)
    return out


def mantel_haenszel(strata):
    """strata: list of (a, b, c, d). Returns MH OR with Robins-Breslow-Greenland CI."""
    num = den = 0.0
    sP = sPQ = sQ = 0.0
    R = S = 0.0
    for a, b, c, d in strata:
        n = a + b + c + d
        if n == 0:
            continue
        num += a * d / n
        den += b * c / n
        P, Q = (a + d) / n, (b + c) / n
        Rk, Sk = a * d / n, b * c / n
        R += Rk
        S += Sk
        sP += P * Rk
        sPQ += P * Sk + Q * Rk
        sQ += Q * Sk
    if den == 0 or R == 0 or S == 0:
        return float('nan'), float('nan'), float('nan')
    or_mh = num / den
    se = math.sqrt(sP / (2 * R * R) + sPQ / (2 * R * S) + sQ / (2 * S * S))
    return or_mh, math.exp(math.log(or_mh) - 1.96 * se), math.exp(math.log(or_mh) + 1.96 * se)


def write_csv(path, header, rows):
    with open(path, 'w', newline='', encoding='utf-8') as fh:
        w = csv.writer(fh)
        w.writerow(header)
        w.writerows(rows)
    print('wrote', path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('workbook')
    ap.add_argument('--out', default='derived')
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)

    wb = openpyxl.load_workbook(args.workbook, data_only=True, read_only=True)
    sa = read_sheet(wb, SHEET_A, HEADER_ROWS_A)
    sb = read_sheet(wb, SHEET_B, HEADER_ROWS_B)
    wb.close()
    n = len(sa)
    print('records: worksheet A = %d, worksheet B = %d' % (n, len(sb)))

    # ---- merge audit -----------------------------------------------------
    ka = [normalise(r[A['name']]) for r in sa]
    kb = [normalise(r[B['name']]) for r in sb]
    dup_a = [k for k, c in collections.Counter(ka).items() if c > 1]
    dup_b = [k for k, c in collections.Counter(kb).items() if c > 1]
    same_addr = sum(1 for p, q in zip(sa, sb)
                    if normalise(p[A['address']]) == normalise(q[B['address']]))
    same_person = sum(1 for p, q in zip(sa, sb)
                      if normalise(p[A['person']]) == normalise(q[B['person']]))
    write_csv(os.path.join(args.out, 'merge_audit.csv'),
              ['check', 'value'],
              [['records_worksheet_a', n],
               ['records_worksheet_b', len(sb)],
               ['distinct_normalised_names_a', len(set(ka))],
               ['distinct_normalised_names_b', len(set(kb))],
               ['duplicate_names_a', ';'.join(dup_a) or 'none'],
               ['duplicate_names_b', ';'.join(dup_b) or 'none'],
               ['one_to_one_name_match', ka == kb],
               ['address_identical', '%d/%d' % (same_addr, n)],
               ['responsible_person_identical', '%d/%d' % (same_person, n)]])

    # ---- placeholder inventory ------------------------------------------
    found = collections.Counter()
    for rows in (sa, sb):
        for r in rows:
            for v in r:
                s = str(v).strip()
                if s and s.lower() in PLACEHOLDERS:
                    found[s] += 1
    write_csv(os.path.join(args.out, 'placeholder_inventory.csv'),
              ['token', 'occurrences'],
              sorted(found.items()) or [['(none found)', 0]])

    # ---- completeness ----------------------------------------------------
    labels = [('Responsible person', A['person']), ('Business name', A['name']),
              ('Address', A['address']), ('Municipality', A['city']),
              ('Coordinates', A['coord']), ('Line of business', A['sector']),
              ('Business capital', A['capital']), ('Number of workers', A['workers']),
              ('Size classification', A['size']), ('Business identification number', A['nib']),
              ('Halal certification', A['halal']), ('P-IRT certification', A['pirt']),
              ('Activity description', A['activity']), ('Contact number', A['contact']),
              ('Product photograph', A['photo'])]
    comp = []
    for label, col in labels:
        if col == A['coord']:
            k = sum(1 for r in sa if in_boundary(parse_coord(r[col])))
        else:
            k = sum(1 for r in sa if is_present(r[col]))
        comp.append([label, k, n, round(100 * k / n, 1)])
    write_csv(os.path.join(args.out, 'completeness.csv'),
              ['field', 'present', 'n', 'percent_present'], comp)

    # ---- coordinate check ------------------------------------------------
    coords = [parse_coord(r[A['coord']]) for r in sa if str(r[A['coord']]).strip()]
    inside = [c for c in coords if in_boundary(c)]
    dup_coord = [k for k, c in collections.Counter(
        str(r[A['coord']]).strip() for r in sa if str(r[A['coord']]).strip()).items() if c > 1]
    write_csv(os.path.join(args.out, 'coordinate_check.csv'),
              ['check', 'value'],
              [['coordinate_strings', len(coords)],
               ['parsed_as_decimal_pair', sum(1 for c in coords if c)],
               ['inside_municipal_boundary', len(inside)],
               ['lat_min', min(c[0] for c in inside)], ['lat_max', max(c[0] for c in inside)],
               ['lon_min', min(c[1] for c in inside)], ['lon_max', max(c[1] for c in inside)],
               ['duplicated_coordinate_strings', ';'.join(dup_coord) or 'none']])

    # ---- channel fields --------------------------------------------------
    ticked = lambda v: 1 if str(v).strip() else 0
    digital = [ticked(r[A['digital']]) for r in sa]
    traditional = [ticked(r[A['traditional']]) for r in sa]
    tenant = [ticked(r[A['tenant']]) for r in sa]
    geocoded = [1 if in_boundary(parse_coord(r[A['coord']])) else 0 for r in sa]
    contact = [1 if is_present(r[A['contact']]) else 0 for r in sa]
    write_csv(os.path.join(args.out, 'channel_structure.csv'),
              ['check', 'value'],
              [['digital_ticked', sum(digital)],
               ['traditional_ticked', sum(traditional)],
               ['tenant_ticked', sum(tenant)],
               ['records_with_no_channel_box', sum(1 for i in range(n)
                 if not (digital[i] or traditional[i] or tenant[i]))],
               ['records_with_both_digital_and_traditional',
                sum(1 for i in range(n) if digital[i] and traditional[i])],
               ['tenant_records_also_carrying_digital_or_traditional',
                sum(1 for i in range(n) if tenant[i] and (digital[i] or traditional[i]))]])

    # ---- associations (Table 4) -----------------------------------------
    rows = []
    for label, exposure in (('Geocoding', geocoded),
                            ('Contact number', contact),
                            ('Tenant programme', tenant)):
        a, b, c, d = crosstab(exposure, digital)
        s = association(a, b, c, d)
        q = lambda key, nd=2: (round(s[key], nd) if key in s else '')
        rows.append([label, a, b, c, d,
                     q('risk_exposed', 4), q('risk_unexposed', 4),
                     q('or'), q('or_lo'), q('or_hi'),
                     q('rr'), q('rr_lo'), q('rr_hi'),
                     q('phi', 4), q('chi2_yates'),
                     ('%.3g' % s['fisher_p']) if 'fisher_p' in s else '',
                     s.get('note', '')])
    write_csv(os.path.join(args.out, 'associations.csv'),
              ['exposure', 'a', 'b', 'c', 'd', 'risk_digital_exposed', 'risk_digital_unexposed',
               'or', 'or_lo', 'or_hi', 'rr', 'rr_lo', 'rr_hi', 'phi', 'chi2_yates', 'fisher_p',
               'note'],
              rows)

    # ---- stratified geocoding association --------------------------------
    strata, srows = [], []
    for s_val in (0, 1):
        idx = [i for i in range(n) if tenant[i] == s_val]
        a, b, c, d = crosstab([geocoded[i] for i in idx], [digital[i] for i in idx])
        strata.append((a, b, c, d))
        odds = (a * d) / (b * c) if b * c else ''
        srows.append(['tenant=%d' % s_val, a, b, c, d, a + b + c + d,
                      round(odds, 2) if odds else 'undefined'])
    or_mh, lo, hi = mantel_haenszel(strata)
    crude = association(*crosstab(geocoded, digital)).get('or', float('nan'))
    srows.append(['Mantel-Haenszel', '', '', '', '', n,
                  '%.2f [%.2f, %.2f]' % (or_mh, lo, hi)])
    srows.append(['crude (unstratified)', '', '', '', '', n, round(crude, 2)])
    write_csv(os.path.join(args.out, 'geocoding_by_tenant_strata.csv'),
              ['stratum', 'a', 'b', 'c', 'd', 'n', 'odds_ratio'], srows)

    # ---- the two line-of-business vocabularies ---------------------------
    pairs = collections.Counter((p[A['sector']].upper().strip(),
                                 q[B['sector']].upper().strip())
                                for p, q in zip(sa, sb))
    agree = sum(v for (x_, y_), v in pairs.items() if x_ == y_)
    write_csv(os.path.join(args.out, 'sector_crosstab.csv'),
              ['worksheet_a_label', 'worksheet_b_label', 'records'],
              [[k[0] or '(blank)', k[1] or '(blank)', v] for k, v in pairs.most_common()] +
              [['TOTAL AGREEING', '', agree], ['TOTAL RECORDS', '', n]])

    print('\nagreement between the two line-of-business vocabularies: %d/%d (%.1f%%)'
          % (agree, n, 100 * agree / n))
    print('Mantel-Haenszel OR = %.2f [%.2f, %.2f]; crude OR = %.2f' % (or_mh, lo, hi, crude))


if __name__ == '__main__':
    main()
