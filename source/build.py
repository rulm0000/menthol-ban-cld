"""Builds ../index.html from template.html, base_data.json (diagrams and evidence), site_intro.json
(titles and descriptions) and slides/*.json (step text). Run:  python source/build.py
Needs Python 3 and openpyxl. Also writes slide_record.json and slide_record.xlsx (what changed from the Kumu slides)."""
import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))
import json,re,openpyxl,copy
from openpyxl.styles import Font,Alignment,PatternFill
base=json.load(open('base_data.json'))
wb=openpyxl.load_workbook('/mnt/user-data/outputs/S1_Dataset_R1_v5.xlsx',data_only=True)
base['docs']={str(r[0]):{'doi':r[1],'cite':r[2]} for r in wb['Documents'].iter_rows(min_row=2,values_only=True)}
_n=lambda s:re.sub(r'[^a-z0-9]','',str(s).lower())
ALIAS={_n('Perceived health risks of tobacco'):_n('Perceived health risks of unbanned tobacco products')}
norm=lambda s:ALIAS.get(_n(s),_n(s))
# (narrative, slide, old, new, why)
EDITS=[
 ('retailer-compliance',2,'[2, 8, 9]','[2, 7, 9]','Study 8 (Booras preprint) was removed as a duplicate; cite the published study (7).'),
 ('retailer-compliance',2,'(R1)','(R8)','Loops are now numbered across all four diagrams.'),
 ('retailer-compliance',3,'(B1)','(B4)','Loops are now numbered across all four diagrams.'),
 ('industry-tactics',5,'[2, 8, 25, 34, 40, 51, 75, 136]','[2, 7, 25, 34, 40, 51, 75, 136]','Study 8 (Booras preprint) was removed as a duplicate; cite the published study (7).'),
 ('industry-tactics',5,'(PCS -3) [6, 8, 36, 55]','(PCS -4) [6, 7, 36, 55]','Revised score for ban to nicotine dependence is -4; study 8 replaced by 7.'),
 ('industry-tactics',8,'(B2)','(B3)','The Kumu text said B2 but the loop drawn on that slide is B3.'),
 ('industry-tactics',9,'(R1)','(R7)','Loops are now numbered across all four diagrams.'),
 ('ban-impacts',3,'(R1)','(R10)','Loops are now numbered across all four diagrams.'),
 ('ban-impacts',4,'(see online supplemental text S6)','(see S1 File, Section B)','Supplement was renumbered.'),
 ('ban-impacts',6,'(B2)','(B7)','Loops are now numbered across all four diagrams.'),
 # v2 corrections of typos carried over from Kumu (issue 17)
 ('ban-motivations',6,'Intiation','Initiation','Typo carried over from Kumu (title).'),
 ('retailer-compliance',1,'includng','including','Typo carried over from Kumu.'),
 ('ban-impacts',6,'adverting poor health outcomes','averting poor health outcomes','Typo carried over from Kumu ("adverting" should be "averting"; the fix brief said "advertising", which does not fit the sentence).'),
 ('industry-tactics',5,'policy analysis[79]','policy analysis [79]','Missing space before the citation.'),
 ('industry-tactics',9,'\n\n1. Use of Green Color','\n\n1. Use of Green Color','Text unchanged; the three paragraphs that start with "1. ", "2. ", "3. " are now displayed as a numbered list.'),
]
# optional per-edge nudge of score labels in the page only (figure source files unchanged): (diagram, edge id): (dx, dy) in diagram units
LABEL_NUDGE={('ban-motivations','quitatt>quitall'):(0,-18),   # "1" sat on "Menthol cigarette..."
             ('ban-impacts','support>ban'):(4,-20),           # "1" over "Comprehensiveness"
             ('retailer-compliance','frust>support'):(16,0),  # "-2" touching "flavor ban"
             ('retailer-compliance','fund>enforce'):(0,-8)}   # "3" touching "Policy enforcement"
REPLACE={('ban-impacts',9):dict(title='A Ban May Lower the Perceived Risk of Unbanned Products',
  text='Trials that switched people who smoke menthol cigarettes to non-menthol cigarettes found that participants rated the cigarettes they used as less risky (PCS -1) [54, 55], which suggests that a ban may lower the perceived health risks of unbanned tobacco products.\n\nLower perceived risk may in turn reinforce use of unbanned products such as non-menthol cigarettes [72], forming a reinforcing loop (R13) with menthol cigarette use.',
  edges=['ban>risk','risk>nonmen'],
  why='NEW TEXT, adapted from the revised manuscript. The Kumu slide described a path (perceived risk to quit intentions to quit attempts to quitting) that is not in the revised Fig 5; the revised diagram has loop R13 instead.')}
TITLES={('ban-motivations',7):('The full diagram','Kumu slide had no text; it shows the whole diagram.')}
OLDNEW={'ban-motivations':{'R1':'R1','R2':'R2','R3':'R3','R4':'R4','R5':'R5','R6':'R6'},
        'retailer-compliance':{'R1':'R8','B1':'B4','R2':'R9','B2':'B5'},
        'industry-tactics':{'R1':'R7','B1':'B1','B2':'B2','B3':'B3'},
        'ban-impacts':{'R1':'R10','B1':'B6','R2':'R11','B2':'B7','B3':'(not in revised Fig 5)','R3':'R12','R4':'R13 (different path)','R5':'R14'}}
def paras(text):
    out=[]
    lines=[l.strip() for l in re.split(r'\n+',text) if l.strip()]
    for l in lines:
        m=re.match(r'(\d+)\.\s+(.*)$',l)
        if m and len(lines)>1:
            out.append({'t':m.group(2),'li':1}); continue
        isH=len(lines)>1 and len(l)<=60 and len(l.split())<=7 and not re.search(r'[.\]:;,]$',l) and not re.match(r'\d',l) and '[' not in l
        out.append({'t':l,'h':1} if isH else {'t':l})
    return out
base['slides']={}; record={}; unused=[]
for key in base['order']:
    F=base['figures'][key]; nm={norm(x['name']):x['id'] for x in F['nodes']}; eids={e['id']:e for e in F['edges']}
    name={x['id']:x['name'] for x in F['nodes']}
    j=json.load(open(f'slides/{key}.json')); seen=[]; S=[]; rec=[]
    for s in j['slides']:
        if s.get('kind','slide')!='slide': continue
        n=s['n']; orig_title,orig_text=s['title'],s['text']; title,text=orig_title,orig_text; notes=[]; gone=[]; new=[]
        for a in s['arrows']:
            eid=f"{nm.get(norm(a['from']))}>{nm.get(norm(a['to']))}"
            if eid in eids:
                if eid not in seen and eid not in new: new.append(eid)
            else:
                lab=f"{a['from']} → {a['to']}"
                if lab not in gone and not any(lab in r['gone'] for r in rec): gone.append(lab)
        for (k,sn,old,newt,why) in EDITS:
            if k==key and sn==n:
                if old==newt:
                    assert old in text,(key,n,old); notes.append(why); continue
                if old in title: title=title.replace(old,newt)
                else:
                    assert old in text,(key,n,old); text=text.replace(old,newt)
                notes.append(f'"{old}" changed to "{newt}". {why}')
        if (key,n) in REPLACE:
            R=REPLACE[(key,n)]; title,text=R['title'],R['text']; new=[e for e in R['edges'] if e not in seen]; notes.append(R['why'])
        if (key,n) in TITLES: title=TITLES[(key,n)][0]; notes.append(f'Title added: "{title}". '+TITLES[(key,n)][1])
        if gone and (key,n) not in REPLACE: notes.append('Arrows on the Kumu slide that are not in the revised diagram: '+'; '.join(gone)+'.')
        for e in new:
            a=[x for x in s['arrows'] if f"{nm.get(norm(x['from']))}>{nm.get(norm(x['to']))}"==e]
            if a:
                old=('S' if a[0]['color']=='same' else 'O')+('d' if a[0]['line']=='dotted' else ''); cur=eids[e]
                def lab(c,sc): return ('Same' if c[0]=='S' else 'Opposite' if c[0]=='O' else 'No direct evidence')+(', dotted' if len(c)>1 or c=='N' else '')+(f', {sc}' if sc not in (None,'') else '')
                if str(a[0]['score'] or '')!=str(cur['score'] if cur['score'] is not None else '') or old[0]!=cur['cls'][0]:
                    notes.append(f"Arrow {name[cur['f']]} → {name[cur['t']]}: Kumu showed {lab(old,a[0]['score'])}; revised diagram shows {lab(cur['cls'],cur['score'])}.")
        seen+=new
        S.append({'title':title,'paras':paras(text),'edges':new,'show':list(seen),'nomap':not new})
        rec.append(dict(n=n,orig_title=orig_title,orig_text=orig_text,title=title,text=text,new=[f"{name[eids[e]['f']]} → {name[eids[e]['t']]}" for e in new],gone=gone,
                        loops=', '.join(f"{l} → {OLDNEW[key].get(l,'?')}" for l in s['loops']),notes=notes,changed=(text!=orig_text or title!=orig_title)))
    for e in F['edges']:
        if (key,e['id']) in LABEL_NUDGE: e['lo']=list(LABEL_NUDGE[(key,e['id'])])
    left=[e for e in eids if e not in seen]
    if left: unused.append((key,left))
    base['slides'][key]=S; record[key]=rec
assert not unused, unused
# every loop's edges exist; every slide edge exists
for key,F in base['figures'].items():
    ids={e['id'] for e in F['edges']}
    for l in F['loops']: assert set(l['edges'])<=ids and l['edges'],(key,l['id'])
    for s in base['slides'][key]: assert set(s['show'])<=ids
intro=json.load(open('site_intro.json',encoding='utf8'))
for k,v in intro.items():
    assert base['figures'][k]['title']==v['title'],(k,)
    base['figures'][k]['desc']=v['desc'].strip()
data=json.dumps(base,ensure_ascii=False,separators=(',',':')).replace('</','<\\/')
html=open('template.html',encoding='utf8').read().replace('__DATA__',data)
open('../index.html','w',encoding='utf8').write(html)
json.dump(record,open('slide_record.json','w'),ensure_ascii=False,indent=1)
# slide record workbook
X=openpyxl.Workbook(); X.remove(X.active)
hf=Font(name='Arial',bold=True,color='FFFFFF'); fill=PatternFill('solid',fgColor='13294B'); bf=Font(name='Arial',size=10); wrap=Alignment(wrap_text=True,vertical='top')
ch=X.create_sheet('Changes to review'); ch.append(['Presentation','Slide','What changed and why'])
for key in base['order']:
    ws=X.create_sheet(base['figures'][key]['short'][:31])
    ws.append(['Slide','Title on Kumu','Text on Kumu (verbatim)','Title in rebuilt page','Text in rebuilt page','Arrows introduced on this slide (revised diagram)','Loops shown on Kumu → label in revised diagram','Notes'])
    for r in record[key]:
        ws.append([r['n'],r['orig_title'],r['orig_text'],r['title'],r['text'] if r['changed'] else '(same as Kumu)','\n'.join(r['new']),r['loops'],'\n'.join(r['notes'])])
        for nt in r['notes']: ch.append([base['figures'][key]['short'],r['n'],nt])
    for c,w in zip('ABCDEFGH',[6,28,70,28,70,48,26,60]): ws.column_dimensions[c].width=w
for c,w in zip('ABC',[24,7,130]): ch.column_dimensions[c].width=w
for ws in X:
    for c in ws[1]: c.font=hf; c.fill=fill; c.alignment=wrap
    for row in ws.iter_rows(min_row=2):
        for c in row: c.font=bf; c.alignment=wrap
    ws.freeze_panes='A2'
X.move_sheet('Changes to review',-(len(X.sheetnames)-1))
X.save('slide_record.xlsx')
import os
print({k:len(v) for k,v in base['slides'].items()}, os.path.getsize('../index.html'), 'changes',ch.max_row-1)
for key in base['order']:
    for r in record[key]:
        for nt in r['notes']: print(f"  [{key} {r['n']}] {nt[:210]}")
