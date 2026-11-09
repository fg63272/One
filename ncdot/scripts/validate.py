import json,sys
d=json.load(open(sys.argv[1])); ci=int(sys.argv[2]) if len(sys.argv)>2 else -1
bad=0
for c in d['covers']:
    a=c['code']
    for sec,key in (('REQUIREMENTS','TOTAL REQUIREMENTS'),('RECEIPTS','LESS ESTIMATED RECEIPTS')):
        cv=c.get(key,[0])[ci if len(c.get(key,[0]))>1 else 0]
        got=[round(sum(r['vals'][ci] for r in d[t] if r['agency']==a and r['section']==sec)) for t in ('purpose','account','detail')]
        ok=all(abs(g-cv)<1 for g in got); bad+= not ok
        print(('OK ' if ok else 'BAD'),a,c.get('name','')[:35].ljust(35),sec[:3],int(cv),got)
print('uncategorized', sum(1 for t in ('account','detail') for r in d[t] if not r.get('category')), 'mismatches', bad)
