import json, html, re
from openpyxl import load_workbook
wb = load_workbook('/mnt/user-data/uploads/Job_Search_Contacts_Full.xlsx', read_only=True, data_only=True)
def rows(ws):
    r = list(ws.iter_rows(values_only=True)); h = r[0]
    return [dict(zip(h, x)) for x in r[1:] if any(x)]
C = rows(wb['Contacts']); P = {(p['Name'], p['Company']): p for p in rows(wb['Profile Details'])}
cl = lambda v: html.unescape(str(v)).strip() if v not in (None, '') else ''
def split(v, sep): return [x.strip() for x in re.split(sep, cl(v)) if x.strip()]
out = []
for c in C:
    p = P.get((c['Name'], c['Company']), {})
    name = cl(c['Name'])
    if not name: continue
    be, pe = cl(c['Business Email']), cl(c['Personal Email'])
    emails = list(dict.fromkeys(split(p.get('All Emails') or '', r',\s*') + [e for e in (be, pe) if e]))
    ph = cl(c['Phone'])
    phones = list(dict.fromkeys(split(p.get('All Phones') or '', r',\s*') + ([ph] if ph else [])))
    skills = split(c['Key Skills'], r',\s*')[:12]
    sm = cl(p.get('Summary')); sm = sm[:700].rsplit(' ', 1)[0] + '…' if len(sm) > 700 else sm
    d = dict(name=name, role=cl(c['Position']), tier=cl(c['Seniority Tier']), co=cl(c['Company']),
      size=cl(c['Company Size']), hq=cl(c['Company HQ']), loc=cl(c['Person Location']),
      exp=cl(c['Years of Experience']), be=be, pe=pe, ph=ph, li=cl(c['LinkedIn']), prev=cl(c['Previous Company']),
      skills=skills, edu=cl(c['Education']), lang=cl(c['Spoken Languages']), since=cl(c['Current Role Since']),
      head=cl(p.get('Headline')).split('\n')[0].strip(), sum=sm, emails=emails, phones=phones)
    d['hay'] = ' '.join([name, d['role'], d['co'], d['loc'], ' '.join(skills)]).lower()
    out.append(d)
js = json.dumps(out, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
open('/mnt/user-data/outputs/profile_cards.html', 'w', encoding='utf-8').write(open('template.html', encoding='utf-8').read().replace('/*DATA*/', js))
print(len(out), len({d['tier'] for d in out}), {d['tier'] for d in out})
