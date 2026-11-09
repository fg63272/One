"""Parse OSBM BD307 certified budget text (pdftotext -layout). Handles 2-col (biennium) and 3-col (revised) layouts.
Each row gets 'vals': list of amounts in column order."""
import re, sys, json
AMT = r'\(?-?\$?[\d,]+(?:\.\d+)?\)?'
AMTD = r'\(?-?\$[\d,]+(?:\.\d+)?\)?'
AMTS = rf'((?:\s+{AMT}){{2,3}})\s*$'
AMTSD = rf'((?:\s+{AMTD}){{2,3}})\s*$'
def num(s):
    neg = s.startswith('(') or s.startswith('-')
    v = float(re.sub(r'[^\d.]', '', s) or 0)
    return -v if neg else v
def nums(s): return [num(x) for x in s.split()]

def parse(path):
    lines = open(path, encoding='utf-8', errors='ignore').read().split('\n')
    out = dict(covers=[], purpose=[], account=[], detail=[], positions=[])
    page = agency = agname = fund = fundtitle = section = None
    postype = False; buf = []; cover = None
    re_ag = re.compile(r'^(\d{5})-(.+?)\s*$')
    re_fund = re.compile(r'^(\d{6})-(.+?)\s*$')
    re_pur = re.compile(rf'^\s*((?=[0-9A-Z]*\d)[0-9A-Z]{{4,6}})\s+(.+?)'+AMTSD)
    re_acc = re.compile(rf'^\s+(\d{{2}}[0-9A-Z]{{6}})\s+(.+?)\s+(\d{{4}})'+AMTS)
    re_tot = re.compile(rf'^\s*(TOTAL [A-Z&/,\- ]+?)'+AMTS)
    def flush(cat):
        nonlocal buf
        for r in buf: r['category'] = cat
        buf = []
    for ln in lines:
        s = ln.strip()
        m = re.search(r'Code:\s*(\d{5})', s)
        if m and ('CAMPUS/AGENCY' in s or s.startswith('Code:')):
            cover = {'code': m.group(1)}
            nm = re.search(r'CAMPUS/AGENCY NAME:\s*(.+?)\s+Code:', s)
            if nm: cover['name'] = nm.group(1).strip()
            continue
        if s.startswith('CAMPUS/AGENCY NAME:') and cover is not None:
            cover['name'] = s.split(':',1)[1].strip(); continue
        m = re.match(rf'^(TOTAL REQUIREMENTS|LESS ESTIMATED RECEIPTS|NET APPROPRIATION|CHANGE IN FUND BALANCE)((?:\s+{AMT})+)$', s)
        if cover is not None and m:
            cover[m.group(1)] = nums(m.group(2))
            if m.group(1) in ('NET APPROPRIATION','CHANGE IN FUND BALANCE'): out['covers'].append(cover); cover=None
            continue
        if s in ('Summary By Purpose','Summary By Account','Detail by Fund'):
            page = s; postype = False; continue
        if s == 'Position Counts': postype = True; continue
        m = re_ag.match(s)
        if m and '$' not in s: agency, agname = m.group(1), m.group(2); continue
        m = re_fund.match(s)
        if m and page == 'Detail by Fund' and '$' not in s:
            fund, fundtitle = m.group(1), m.group(2); continue
        if s in ('REQUIREMENTS','RECEIPTS'):
            if buf and s != section: flush(None)
            section = s; continue
        if page == 'Summary By Purpose' and not postype:
            m = re_pur.match(ln)
            if m and '$' in ln:
                out['purpose'].append(dict(agency=agency, agency_name=agname, section=section, fund=m.group(1), fund_title=m.group(2).strip(), vals=nums(m.group(3)))); continue
        if page in ('Summary By Account','Detail by Fund'):
            m = re_acc.match(ln)
            if m:
                r = dict(agency=agency, agency_name=agname, section=section, account=m.group(1), account_title=m.group(2).strip(), fund_source=m.group(3), vals=nums(m.group(4)))
                if page == 'Detail by Fund': r.update(fund=fund, fund_title=fundtitle)
                if postype or '$' not in ln: out['positions'].append(dict(r, page=page))
                else: out['account' if page=='Summary By Account' else 'detail'].append(r); buf.append(r)
                continue
        m = re_tot.match(ln)
        if m and not postype and '$' in ln:
            lab = m.group(1).strip()
            if lab not in ('TOTAL POSITIONS','TOTAL REQUIREMENTS','TOTAL RECEIPTS'): flush(lab[6:].title())
    return out

if __name__ == '__main__':
    d = parse(sys.argv[1]); json.dump(d, open(sys.argv[2],'w'))
    print({k: len(v) for k,v in d.items()})
